import json
import os
import re
import sqlite3
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin
from urllib.request import Request, urlopen

import pandas as pd


ROOT = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("CANVAS_TASK_CENTER_DATA_DIR", str(ROOT))).expanduser()
DATA_DIR.mkdir(parents=True, exist_ok=True)
CANVAS_DASHBOARD_URL = "https://deanza.instructure.com/"
EXCEL_FILE = DATA_DIR / "accounts.xlsx"
DB_FILE = DATA_DIR / "tasks.db"
SYNC_ALL_COURSES = True
MAX_COURSE_WORKERS = 4
MAX_ACCOUNT_WORKERS = 2


def get_conn():
    return sqlite3.connect(DB_FILE, check_same_thread=False)


def init_db():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            account TEXT NOT NULL,
            student_name TEXT NOT NULL DEFAULT '',
            course TEXT NOT NULL,
            task_name TEXT NOT NULL,
            due_date TEXT NOT NULL,
            status TEXT NOT NULL,
            progress INTEGER NOT NULL DEFAULT 0,
            score REAL,
            points_possible REAL,
            grade TEXT NOT NULL DEFAULT '',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL
        )
        """
    )
    cur.execute("PRAGMA table_info(tasks)")
    columns = {row[1] for row in cur.fetchall()}
    if "student_name" not in columns:
        cur.execute("ALTER TABLE tasks ADD COLUMN student_name TEXT NOT NULL DEFAULT ''")
    if "score" not in columns:
        cur.execute("ALTER TABLE tasks ADD COLUMN score REAL")
    if "points_possible" not in columns:
        cur.execute("ALTER TABLE tasks ADD COLUMN points_possible REAL")
    if "grade" not in columns:
        cur.execute("ALTER TABLE tasks ADD COLUMN grade TEXT NOT NULL DEFAULT ''")
    conn.commit()
    conn.close()


def to_float_or_none(value):
    if value in (None, ""):
        return None
    try:
        return float(value)
    except Exception:
        return None


def normalize_text(text: str) -> str:
    return re.sub(r"[^A-Z0-9]+", "", str(text).upper())


def normalize_due_date(raw_due: str) -> str:
    if not raw_due:
        return ""

    cleaned = re.sub(r"(?i)\bdue\b[:\s]*", "", str(raw_due)).strip()
    cleaned = re.sub(r"(?i)\bby\b", " ", cleaned).strip()
    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    try:
        dt = pd.to_datetime(cleaned, errors="coerce", utc=True)
        if pd.isna(dt):
            return ""
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return ""


def pick_name_column(columns):
    preferred = ["student_name", "name", "student", "student name", "姓名", "名字"]
    lowered = {str(col).strip().lower(): col for col in columns}
    for key in preferred:
        if key in lowered:
            return lowered[key]

    unnamed = [col for col in columns if str(col).strip().lower().startswith("unnamed:")]
    if len(unnamed) >= 2:
        return unnamed[1]
    if unnamed:
        return unnamed[0]
    return None


def load_accounts_from_excel(excel_file: str):
    df = pd.read_excel(excel_file, dtype=str).fillna("")
    df.columns = [str(c).strip().lower() for c in df.columns]

    required = {"account"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Excel missing columns: {', '.join(sorted(missing))}")

    if "password" not in df.columns:
        df["password"] = ""
    if "token" not in df.columns:
        df["token"] = ""
    if "course" not in df.columns:
        df["course"] = ""
    if "student_name" not in df.columns:
        name_col = pick_name_column(df.columns)
        df["student_name"] = df[name_col] if name_col else ""

    for col in ["account", "password", "token", "course", "student_name"]:
        df[col] = df[col].astype(str).str.strip()

    df = df[(df["account"] != "") & ((df["password"] != "") | (df["token"] != ""))]

    grouped = []
    for account, sub in df.groupby("account", dropna=False):
        password = ""
        token = ""
        student_name = ""

        for value in sub["password"].tolist():
            value = str(value).strip()
            if value:
                password = value
                break
        for value in sub["token"].tolist():
            value = str(value).strip()
            if value:
                token = value
                break
        for value in sub["student_name"].tolist():
            value = str(value).strip()
            if value:
                student_name = value
                break

        courses = []
        seen = set()
        for value in sub["course"].tolist():
            course = str(value).strip()
            if course and course not in seen:
                seen.add(course)
                courses.append(course)

        grouped.append(
            {
                "account": account,
                "student_name": student_name,
                "password": password,
                "token": token,
                "courses": courses,
            }
        )

    return grouped


def build_api_url(path: str) -> str:
    return urljoin(CANVAS_DASHBOARD_URL.rstrip("/") + "/", path.lstrip("/"))


def parse_link_header(link_header: str) -> dict:
    links = {}
    if not link_header:
        return links

    for part in link_header.split(","):
        section = part.strip()
        if ";" not in section:
            continue
        url_part, *params = section.split(";")
        url_part = url_part.strip()
        if not (url_part.startswith("<") and url_part.endswith(">")):
            continue
        rel = None
        for param in params:
            name, _, value = param.strip().partition("=")
            if name.lower() == "rel":
                rel = value.strip().strip('"')
                break
        if rel:
            links[rel] = url_part[1:-1]

    return links


def canvas_api_get_json(token: str, path_or_url: str):
    url = path_or_url if path_or_url.startswith("http") else build_api_url(path_or_url)
    req = Request(
        url,
        headers={
            "Authorization": f"Bearer {token}",
            "Accept": "application/json",
            "User-Agent": "canvas-sync-script/1.0",
        },
    )

    try:
        with urlopen(req, timeout=30) as resp:
            body = resp.read().decode("utf-8")
            return json.loads(body), parse_link_header(resp.headers.get("Link", ""))
    except HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Canvas API HTTP {exc.code}: {detail[:300]}") from exc
    except URLError as exc:
        raise RuntimeError(f"Canvas API request failed: {exc}") from exc


def canvas_api_paginate(token: str, path: str):
    results = []
    next_url = build_api_url(path)

    while next_url:
        payload, links = canvas_api_get_json(token, next_url)
        if isinstance(payload, list):
            results.extend(payload)
        else:
            results.append(payload)
        next_url = links.get("next")

    return results


def get_canvas_courses_by_api(token: str):
    return canvas_api_paginate(
        token,
        "/api/v1/courses?per_page=100&enrollment_state=active&state[]=available",
    )


def get_all_courses_for_api_sync(token: str):
    courses = get_canvas_courses_by_api(token)
    results = []
    seen = set()

    for course in courses:
        course_id = course.get("id")
        course_name = str(
            course.get("name")
            or course.get("course_code")
            or course.get("original_name")
            or f"Course {course_id}"
        ).strip()
        key = (course_id, course_name)
        if not course_id or key in seen:
            continue
        seen.add(key)
        results.append({"id": course_id, "name": course_name, "raw": course})

    return results


def build_course_match_keys(course_name: str):
    raw = str(course_name).strip()
    keys = []

    def add(value: str):
        normalized = normalize_text(value)
        if normalized and normalized not in keys:
            keys.append(normalized)

    add(raw)
    add(re.sub(r"^\d+\s+", "", raw))
    add(re.sub(r"^[A-Z]*\d+\s+", "", raw, flags=re.I))

    return keys


def extract_course_numbers(course_name: str):
    return re.findall(r"\b\d{4,6}\b", str(course_name))


def find_course_by_name_api(courses, course_name: str):
    targets = build_course_match_keys(course_name)
    numbers = extract_course_numbers(course_name)
    fallback = None

    for course in courses:
        haystacks = [
            str(course.get("name", "")),
            str(course.get("course_code", "")),
            str(course.get("original_name", "")),
        ]

        if numbers and any(number in hay for number in numbers for hay in haystacks):
            return course

        for candidate in haystacks:
            normalized = normalize_text(candidate)
            if not normalized:
                continue
            for target in targets:
                if target and target in normalized:
                    return course
                if normalized and normalized in target and fallback is None:
                    fallback = course

    return fallback


def derive_status_from_api(assignment: dict) -> str:
    submission = assignment.get("submission") or {}
    workflow_state = str(submission.get("workflow_state", "")).lower()

    if submission.get("grade") not in (None, "") or submission.get("score") is not None:
        return "Completed"
    if workflow_state in {"submitted", "graded"}:
        return "Completed"
    if submission.get("missing") or submission.get("late"):
        return "Not Started"
    if workflow_state in {"unsubmitted", "pending_review"}:
        return "Not Started"
    return "Not Started"


def get_assignments_for_course_api(token: str, account: str, student_name: str, course_name: str, course_id: int):
    assignments = canvas_api_paginate(
        token,
        f"/api/v1/courses/{course_id}/assignments?per_page=100&include[]=submission",
    )

    results = []
    seen = set()

    for assignment in assignments:
        name = str(assignment.get("name", "")).strip()
        if not name:
            continue

        due_date = normalize_due_date(assignment.get("due_at", ""))
        status = derive_status_from_api(assignment)
        progress = 100 if status == "Completed" else 0
        assignment_id = assignment.get("id")

        key = (name, due_date, assignment_id)
        if key in seen:
            continue
        seen.add(key)

        submission = assignment.get("submission") or {}
        score = to_float_or_none(submission.get("score"))
        points_possible = to_float_or_none(assignment.get("points_possible"))
        grade = str(submission.get("grade", "")).strip()
        results.append(
            {
                "account": account,
                "student_name": student_name,
                "course": course_name,
                "task_name": name,
                "due_date": due_date,
                "status": status,
                "progress": progress,
                "score": score,
                "points_possible": points_possible,
                "grade": grade,
                "notes": (
                    "[AUTO] Canvas sync | source=api"
                    f" | assignment_id={assignment_id}"
                    f" | submission_state={submission.get('workflow_state', '')}"
                ),
            }
        )

    return results


def delete_old_auto_tasks_for_account(account: str):
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        "DELETE FROM tasks WHERE account = ? AND notes LIKE '[AUTO] Canvas sync%'",
        (account,),
    )
    conn.commit()
    conn.close()


def save_tasks(tasks):
    if not tasks:
        return

    conn = get_conn()
    cur = conn.cursor()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows = [
        (
            task["account"],
            task.get("student_name", ""),
            task["course"],
            task["task_name"],
            task["due_date"],
            task["status"],
            int(task["progress"]),
            task.get("score"),
            task.get("points_possible"),
            task.get("grade", ""),
            task["notes"],
            now_str,
        )
        for task in tasks
    ]
    cur.executemany(
        """
        INSERT INTO tasks (
            account, student_name, course, task_name, due_date,
            status, progress, score, points_possible, grade, notes, created_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        rows,
    )

    conn.commit()
    conn.close()


def sync_course_entry(token: str, account: str, student_name: str, entry: dict):
    course_id = entry["id"]
    api_course_name = entry["name"]
    course_tasks = get_assignments_for_course_api(
        token, account, student_name, api_course_name, course_id
    )
    return api_course_name, course_tasks


def process_account(item: dict):
    account = item["account"]
    student_name = item.get("student_name", "")
    token = item.get("token", "")
    courses = item["courses"]
    header = f"{student_name} ({account})" if student_name else account
    logs = []

    def log(line: str):
        logs.append(line)

    log(f"\n========== Processing account: {header} ==========")
    log(f"[{account}] Token loaded: {'yes' if bool(token) else 'no'}")

    if not token:
        log(f"[{account}] No token found; skipping account.")
        return {"account": account, "logs": logs, "tasks": [], "skipped": True, "failed": False}

    try:
        all_tasks = []
        log(f"[{account}] Using Canvas API")

        if SYNC_ALL_COURSES:
            course_entries = get_all_courses_for_api_sync(token)
            log(f"[{account}] Found {len(course_entries)} course(s) via API")
        else:
            canvas_courses = get_canvas_courses_by_api(token)
            course_entries = []
            for course_name in courses:
                log(f"[{account}] Looking up course via API: {course_name}")
                course = find_course_by_name_api(canvas_courses, course_name)
                if not course:
                    log(f"[{account}] Course not found via API: {course_name}")
                    preview = []
                    for sample in canvas_courses[:8]:
                        display = sample.get("name") or sample.get("course_code") or str(sample.get("id"))
                        if display:
                            preview.append(display)
                    if preview:
                        log(f"[{account}] API course samples: {' | '.join(preview)}")
                    continue
                course_entries.append(
                    {
                        "id": course.get("id"),
                        "name": str(course.get("name", course_name)).strip(),
                        "raw": course,
                    }
                )

        worker_count = min(MAX_COURSE_WORKERS, max(len(course_entries), 1))
        log(f"[{account}] Course sync workers: {worker_count}")

        if worker_count <= 1 or len(course_entries) <= 1:
            for entry in course_entries:
                course_id = entry["id"]
                api_course_name = entry["name"]
                log(f"[{account}] Syncing API course: {api_course_name} (id={course_id})")
                course_tasks = get_assignments_for_course_api(
                    token, account, student_name, api_course_name, course_id
                )
                log(f"[{account}] {api_course_name} got {len(course_tasks)} task(s) via API")
                all_tasks.extend(course_tasks)
        else:
            with ThreadPoolExecutor(max_workers=worker_count) as executor:
                future_map = {
                    executor.submit(sync_course_entry, token, account, student_name, entry): entry
                    for entry in course_entries
                }
                for future in as_completed(future_map):
                    entry = future_map[future]
                    api_course_name = entry["name"]
                    try:
                        finished_course_name, course_tasks = future.result()
                        log(f"[{account}] {finished_course_name} got {len(course_tasks)} task(s) via API")
                        all_tasks.extend(course_tasks)
                    except Exception as exc:
                        log(f"[{account}] {api_course_name} failed during API sync: {exc}")

        return {"account": account, "logs": logs, "tasks": all_tasks, "skipped": False, "failed": False}
    except Exception as exc:
        log(f"[{account}] Sync failed: {exc}")
        return {"account": account, "logs": logs, "tasks": [], "skipped": False, "failed": True}


def emit_account_result(result: dict):
    for line in result.get("logs", []):
        print(line)

    if result.get("skipped") or result.get("failed"):
        return

    account = result["account"]
    tasks = result.get("tasks", [])
    delete_old_auto_tasks_for_account(account)
    save_tasks(tasks)
    print(f"[{account}] Sync finished, wrote {len(tasks)} task(s)")


def run_sync():
    init_db()

    accounts = load_accounts_from_excel(EXCEL_FILE)
    print(f"Loaded {len(accounts)} account group(s)")

    worker_count = min(MAX_ACCOUNT_WORKERS, max(len(accounts), 1))
    print(f"Account sync workers: {worker_count}")

    if worker_count <= 1 or len(accounts) <= 1:
        for item in accounts:
            emit_account_result(process_account(item))
        return

    with ThreadPoolExecutor(max_workers=worker_count) as executor:
        future_map = {executor.submit(process_account, item): item for item in accounts}
        for future in as_completed(future_map):
            item = future_map[future]
            account = item.get("account", "?")
            try:
                result = future.result()
            except Exception as exc:
                result = {
                    "account": account,
                    "logs": [f"\n========== Processing account: {account} ==========", f"[{account}] Sync failed: {exc}"],
                    "tasks": [],
                    "skipped": False,
                    "failed": True,
                }
            emit_account_result(result)


if __name__ == "__main__":
    run_sync()
