import contextlib
import importlib.util
import os
import sqlite3
import subprocess
import sys
from datetime import date, datetime
from io import BytesIO, StringIO
from pathlib import Path

import pandas as pd
import streamlit as st


ROOT = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("CANVAS_TASK_CENTER_DATA_DIR", str(ROOT))).expanduser()
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_FILE = DATA_DIR / "tasks.db"
EXCEL_FILE = DATA_DIR / "accounts.xlsx"
SYNC_SCRIPT = ROOT / "sync_canvas.py"
VENV_PYTHON = ROOT / ".venv" / "Scripts" / "python.exe"
PYTHON_EXE = VENV_PYTHON if VENV_PYTHON.exists() else Path(sys.executable)


st.set_page_config(
    page_title="Canvas Task Center",
    page_icon="CT",
    layout="wide",
)


def get_conn():
    return sqlite3.connect(DB_FILE, check_same_thread=False)


def build_template_bytes() -> bytes:
    df = pd.DataFrame(
        [
            {"student_name": "Alice", "account": "20710001", "token": "", "course": "", "password": ""},
            {"student_name": "Bob", "account": "20710002", "token": "", "course": "", "password": ""},
        ]
    )
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="students")
    return output.getvalue()


def analyze_accounts_file(file_bytes: bytes):
    df = pd.read_excel(BytesIO(file_bytes), dtype=str).fillna("")
    original_columns = [str(c).strip() for c in df.columns]
    lowered_columns = [str(c).strip().lower() for c in df.columns]
    df.columns = lowered_columns

    issues = []
    if "account" not in df.columns:
        issues.append("Missing required column: account")

    if "student_name" not in df.columns:
        unnamed = [c for c in lowered_columns if c.startswith("unnamed:")]
        if len(unnamed) >= 2:
            df["student_name"] = df[unnamed[1]]
        elif unnamed:
            df["student_name"] = df[unnamed[0]]
        else:
            df["student_name"] = ""

    if "token" not in df.columns:
        df["token"] = ""
    if "password" not in df.columns:
        df["password"] = ""
    if "course" not in df.columns:
        df["course"] = ""

    for col in ["student_name", "account", "token", "password", "course"]:
        df[col] = df[col].astype(str).str.strip()

    if "account" in df.columns:
        empty_account_rows = int((df["account"] == "").sum())
        if empty_account_rows:
            issues.append(f"{empty_account_rows} row(s) have empty account values")

    preview = (
        df[df["account"] != ""]
        .groupby(["account", "student_name"], as_index=False)
        .agg(
            has_token=("token", lambda s: bool(s.astype(str).str.strip().ne("").any())),
            has_password=("password", lambda s: bool(s.astype(str).str.strip().ne("").any())),
            course_count=("course", lambda s: int(s.astype(str).str.strip().ne("").sum())),
        )
        .sort_values(["student_name", "account"], ascending=[True, True])
    )

    summary = {
        "rows": int(len(df)),
        "students": int(len(preview)),
        "with_token": int(preview["has_token"].sum()) if not preview.empty else 0,
        "without_token": int((~preview["has_token"]).sum()) if not preview.empty else 0,
        "issues": issues,
        "original_columns": original_columns,
    }
    return preview, summary


def save_uploaded_accounts(file_bytes: bytes):
    EXCEL_FILE.write_bytes(file_bytes)
    load_accounts_preview.clear()


def replace_current_roster_data() -> int:
    deleted_rows = 0

    if DB_FILE.exists():
        conn = get_conn()
        try:
            cur = conn.cursor()
            cur.execute("DELETE FROM tasks WHERE notes LIKE '[AUTO] Canvas sync%'")
            deleted_rows = cur.rowcount if cur.rowcount is not None else 0
            conn.commit()
        finally:
            conn.close()

    load_tasks.clear()
    return deleted_rows


@st.cache_data(ttl=10)
def load_tasks() -> pd.DataFrame:
    if not DB_FILE.exists():
        return pd.DataFrame(
            columns=[
                "id",
                "account",
                "student_name",
                "course",
                "task_name",
                "due_date",
                "status",
                "progress",
                "score",
                "points_possible",
                "grade",
                "notes",
                "created_at",
            ]
        )

    conn = get_conn()
    try:
        columns = [row[1] for row in conn.execute("PRAGMA table_info(tasks)").fetchall()]
        has_name = "student_name" in columns
        select_name = "student_name" if has_name else "'' AS student_name"
        select_score = "score" if "score" in columns else "NULL AS score"
        select_points = "points_possible" if "points_possible" in columns else "NULL AS points_possible"
        select_grade = "grade" if "grade" in columns else "'' AS grade"
        df = pd.read_sql_query(
            f"""
            SELECT
                id,
                account,
                {select_name},
                course,
                task_name,
                due_date,
                status,
                progress,
                {select_score},
                {select_points},
                {select_grade},
                notes,
                created_at
            FROM tasks
            ORDER BY due_date ASC, id DESC
            """,
            conn,
        )
    finally:
        conn.close()

    df["student_name"] = df["student_name"].fillna("").astype(str).str.strip()
    df["grade"] = df["grade"].fillna("").astype(str).str.strip()
    df["student_label"] = df.apply(
        lambda row: f"{row['student_name']} ({row['account']})" if row["student_name"] else row["account"],
        axis=1,
    )
    df["due_date_dt"] = pd.to_datetime(df["due_date"], errors="coerce")
    df["created_at_dt"] = pd.to_datetime(df["created_at"], errors="coerce")
    df["score_display"] = df.apply(format_score_display, axis=1)
    return df


@st.cache_data(ttl=10)
def load_accounts_preview() -> pd.DataFrame:
    if not EXCEL_FILE.exists():
        return pd.DataFrame(columns=["student_name", "account", "has_token", "has_password"])

    df = pd.read_excel(EXCEL_FILE, dtype=str).fillna("")
    original_columns = list(df.columns)
    df.columns = [str(c).strip().lower() for c in df.columns]

    if "password" not in df.columns:
        df["password"] = ""
    if "token" not in df.columns:
        df["token"] = ""

    name_col = None
    for key in ["student_name", "name", "student", "student name", "姓名", "名字"]:
        lowered = [str(c).strip().lower() for c in original_columns]
        if key in lowered:
            idx = lowered.index(key)
            name_col = df.columns[idx]
            break
    if name_col is None:
        unnamed = [c for c in df.columns if str(c).startswith("unnamed:")]
        name_col = unnamed[1] if len(unnamed) >= 2 else (unnamed[0] if unnamed else None)

    df["student_name"] = df[name_col].astype(str).str.strip() if name_col else ""
    df["account"] = df["account"].astype(str).str.strip()
    df["course"] = df["course"].astype(str).str.strip() if "course" in df.columns else ""
    df["has_token"] = df["token"].astype(str).str.strip().ne("")
    df["has_password"] = df["password"].astype(str).str.strip().ne("")

    preview = (
        df[df["account"] != ""]
        .groupby(["account", "student_name"], as_index=False)
        .agg(
            has_token=("has_token", "max"),
            has_password=("has_password", "max"),
        )
        .sort_values(["student_name", "account"], ascending=[True, True])
    )

    return preview


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    export_df = df.drop(columns=["due_date_dt", "created_at_dt", "student_label"], errors="ignore")
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_df.to_excel(writer, index=False, sheet_name="tasks")
    return output.getvalue()


def format_number(value) -> str:
    if pd.isna(value):
        return ""
    try:
        numeric = float(value)
    except Exception:
        return str(value)
    if numeric.is_integer():
        return str(int(numeric))
    return f"{numeric:.2f}".rstrip("0").rstrip(".")


def format_score_display(row) -> str:
    score = row.get("score")
    points_possible = row.get("points_possible")
    grade = str(row.get("grade", "")).strip()

    score_text = format_number(score)
    points_text = format_number(points_possible)

    if score_text and points_text:
        return f"{score_text} / {points_text}"
    if score_text:
        return score_text
    if grade:
        return grade
    if points_text:
        return f"- / {points_text}"
    return ""


def get_due_bucket(due_date, status: str) -> str:
    if pd.isna(due_date):
        return "No due date"
    today = pd.Timestamp(date.today())
    days = (due_date.date() - today.date()).days
    if status == "Completed":
        return "Completed"
    if days < 0:
        return "Overdue"
    if days <= 3:
        return "Due soon"
    return "Upcoming"


def run_sync_job():
    if not SYNC_SCRIPT.exists():
        return False, "sync_canvas.py not found."

    if getattr(sys, "frozen", False):
        buffer = StringIO()
        try:
            spec = importlib.util.spec_from_file_location("canvas_task_center_sync", SYNC_SCRIPT)
            if spec is None or spec.loader is None:
                return False, "Unable to load sync_canvas.py from packaged app.", summarize_sync_log("")

            sync_module = importlib.util.module_from_spec(spec)
            with contextlib.redirect_stdout(buffer), contextlib.redirect_stderr(buffer):
                spec.loader.exec_module(sync_module)
                sync_module.run_sync()
            output = buffer.getvalue().strip()
            return True, output, summarize_sync_log(output)
        except Exception as exc:
            output = (buffer.getvalue() + f"\n[packaged-sync] {exc}").strip()
            return False, output, summarize_sync_log(output)

    proc = subprocess.run(
        [str(PYTHON_EXE), str(SYNC_SCRIPT)],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    output = (proc.stdout or "") + ("\n" + proc.stderr if proc.stderr else "")
    return proc.returncode == 0, output.strip(), summarize_sync_log(output.strip())


def summarize_sync_log(log_text: str) -> dict:
    lines = [line.strip() for line in str(log_text).splitlines() if line.strip()]
    processed = sum(1 for line in lines if line.startswith("========== Processing account:"))
    skipped = sum(1 for line in lines if "No token found; skipping account." in line)
    failed = sum(1 for line in lines if "Sync failed:" in line)
    wrote_rows = 0
    for line in lines:
        marker = "Sync finished, wrote "
        if marker in line and " task(s)" in line:
            try:
                wrote_rows += int(line.split(marker, 1)[1].split(" task(s)", 1)[0])
            except Exception:
                pass
    succeeded = max(processed - skipped - failed, 0)
    return {
        "processed": processed,
        "succeeded": succeeded,
        "skipped": skipped,
        "failed": failed,
        "wrote_rows": wrote_rows,
    }


def render_metric(label: str, value, note: str = ""):
    st.markdown(
        f"""
        <div class="metric-card">
            <div class="metric-label">{label}</div>
            <div class="metric-value">{value}</div>
            <div class="metric-note">{note}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_sync_center():
    accounts_df = load_accounts_preview()

    left, right = st.columns([1.1, 0.9], gap="large")

    with left:
        st.subheader("Run Sync")
        st.caption("Use the page as your control panel: sync first, then switch to the dashboard tab to review results.")

        uploaded_accounts = st.file_uploader(
            "Upload student Excel",
            type=["xlsx"],
            help="Upload any .xlsx filename. After you confirm, the new file becomes the current roster and existing auto-synced task rows are cleared before the next sync.",
        )
        if uploaded_accounts is not None:
            file_bytes = uploaded_accounts.getvalue()
            review1, review2 = st.columns([1, 1])
            if review1.button("Review Upload", type="secondary", use_container_width=True):
                preview_df, summary = analyze_accounts_file(file_bytes)
                st.session_state["pending_upload_bytes"] = file_bytes
                st.session_state["pending_upload_name"] = uploaded_accounts.name
                st.session_state["pending_upload_preview"] = preview_df
                st.session_state["pending_upload_summary"] = summary
                st.rerun()
            if review2.button("Clear Upload Review", use_container_width=True):
                for key in [
                    "pending_upload_bytes",
                    "pending_upload_name",
                    "pending_upload_preview",
                    "pending_upload_summary",
                ]:
                    st.session_state.pop(key, None)
                st.rerun()

        if st.session_state.get("pending_upload_summary"):
            summary = st.session_state["pending_upload_summary"]
            st.info(
                f"Upload ready for review: {st.session_state.get('pending_upload_name', 'uploaded file')} "
                f"| rows: {summary['rows']} | students: {summary['students']} "
                f"| with token: {summary['with_token']} | without token: {summary['without_token']}"
            )
            if summary["issues"]:
                for issue in summary["issues"]:
                    st.warning(issue)
            else:
                st.success("Validation passed.")

            if summary.get("original_columns"):
                st.caption("Detected columns: " + ", ".join(summary["original_columns"]))

            preview_df = st.session_state.get("pending_upload_preview", pd.DataFrame())
            if not preview_df.empty:
                st.dataframe(
                    preview_df[["student_name", "account", "has_token", "has_password", "course_count"]],
                    use_container_width=True,
                    hide_index=True,
                    height=200,
                    column_config={
                        "student_name": "Student",
                        "account": "Account",
                        "has_token": "Token",
                        "has_password": "Password",
                        "course_count": "Course Rows",
                    },
                )

            confirm1, confirm2 = st.columns([1, 1])
            if confirm1.button("Confirm Import", type="primary", use_container_width=True):
                save_uploaded_accounts(st.session_state["pending_upload_bytes"])
                deleted_rows = replace_current_roster_data()
                load_tasks.clear()
                st.session_state["upload_message"] = (
                    f"Imported {st.session_state.get('pending_upload_name', 'uploaded file')} as accounts.xlsx"
                    + (
                        f" | replaced current roster, cleared {deleted_rows} synced task row(s)"
                        if deleted_rows
                        else " | replaced current roster"
                    )
                )
                for key in [
                    "pending_upload_bytes",
                    "pending_upload_name",
                    "pending_upload_preview",
                    "pending_upload_summary",
                ]:
                    st.session_state.pop(key, None)
                st.rerun()
            if confirm2.button("Cancel Import", use_container_width=True):
                for key in [
                    "pending_upload_bytes",
                    "pending_upload_name",
                    "pending_upload_preview",
                    "pending_upload_summary",
                ]:
                    st.session_state.pop(key, None)
                st.rerun()

        if st.session_state.get("upload_message"):
            st.success(st.session_state["upload_message"])

        tool1, tool2 = st.columns([1, 1])
        tool1.download_button(
            "Download Template",
            data=build_template_bytes(),
            file_name="accounts_template.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        tool2.caption("Template uses `student_name`, `account`, `token`, and optional `course` / `password` columns. Importing a new file replaces the current roster.")

        info1, info2, info3 = st.columns(3)
        with info1:
            render_metric("Accounts", len(accounts_df), "Rows grouped by student/account")
        with info2:
            render_metric("Excel", "Ready" if EXCEL_FILE.exists() else "Missing", EXCEL_FILE.name)
        with info3:
            render_metric("Database", "Ready" if DB_FILE.exists() else "Will create", DB_FILE.name)

        c1, c2 = st.columns([1, 1])
        if c1.button("Run Sync Now", type="primary", use_container_width=True):
            with st.spinner("Sync is running..."):
                ok, log_text, sync_summary = run_sync_job()
            st.session_state["last_sync_ok"] = ok
            st.session_state["last_sync_log"] = log_text
            st.session_state["last_sync_summary"] = sync_summary
            st.session_state["last_sync_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            load_tasks.clear()
            load_accounts_preview.clear()
            st.rerun()

        if c2.button("Reload Files", use_container_width=True):
            load_tasks.clear()
            load_accounts_preview.clear()
            st.rerun()

        if "last_sync_ok" in st.session_state:
            summary = st.session_state.get("last_sync_summary", {})
            s1, s2, s3, s4 = st.columns(4)
            with s1:
                render_metric("Processed", summary.get("processed", 0), "Accounts checked")
            with s2:
                render_metric("Succeeded", summary.get("succeeded", 0), "Accounts synced")
            with s3:
                render_metric("Skipped", summary.get("skipped", 0), "Missing token")
            with s4:
                render_metric("Rows Written", summary.get("wrote_rows", 0), "Tasks inserted")

            if st.session_state["last_sync_ok"]:
                st.success(f"Last sync finished at {st.session_state.get('last_sync_time', '-')}")
            else:
                st.error(f"Last sync failed at {st.session_state.get('last_sync_time', '-')}")

            with st.expander("Last sync log", expanded=not st.session_state["last_sync_ok"]):
                st.code(st.session_state.get("last_sync_log", "No log captured."), language="text")

    with right:
        st.subheader("Account Preview")
        if accounts_df.empty:
            st.info("`accounts.xlsx` not found or no usable rows yet.")
        else:
            preview = accounts_df.copy()
            preview["student"] = preview.apply(
                lambda row: row["student_name"] if str(row["student_name"]).strip() else row["account"],
                axis=1,
            )
            st.dataframe(
                preview[["student", "account", "has_token"]],
                use_container_width=True,
                hide_index=True,
                height=430,
                column_config={
                    "student": "Student",
                    "account": "Account",
                    "has_token": "Token",
                },
            )


def render_dashboard():
    df = load_tasks()
    if df.empty:
        st.info("No tasks found yet. Run sync from the Sync Center tab first.")
        return

    with st.sidebar:
        st.header("Filters")
        selected_students = st.multiselect(
            "Students",
            options=sorted(df["student_label"].dropna().unique().tolist()),
            default=sorted(df["student_label"].dropna().unique().tolist()),
        )
        selected_courses = st.multiselect(
            "Courses",
            options=sorted(df["course"].dropna().unique().tolist()),
            default=sorted(df["course"].dropna().unique().tolist()),
        )
        selected_statuses = st.multiselect(
            "Status",
            options=sorted(df["status"].dropna().unique().tolist()),
            default=sorted(df["status"].dropna().unique().tolist()),
        )
        only_attention = st.checkbox("Only overdue / due soon", value=False)
        search = st.text_input("Search student, course, task, note")

        valid_due = df["due_date_dt"].dropna()
        if not valid_due.empty:
            min_due = valid_due.min().date()
            max_due = valid_due.max().date()
            due_range = st.date_input(
                "Due date range",
                value=(min_due, max_due),
                min_value=min_due,
                max_value=max_due,
            )
        else:
            due_range = ()

        if st.button("Refresh Dashboard Data", use_container_width=True):
            load_tasks.clear()
            st.rerun()

    filtered = df.copy()
    if selected_students:
        filtered = filtered[filtered["student_label"].isin(selected_students)]
    if selected_courses:
        filtered = filtered[filtered["course"].isin(selected_courses)]
    if selected_statuses:
        filtered = filtered[filtered["status"].isin(selected_statuses)]
    if isinstance(due_range, tuple) and len(due_range) == 2:
        start_due = pd.Timestamp(due_range[0])
        end_due = pd.Timestamp(due_range[1])
        filtered = filtered[
            filtered["due_date_dt"].isna()
            | ((filtered["due_date_dt"] >= start_due) & (filtered["due_date_dt"] <= end_due))
        ]
    if search.strip():
        needle = search.strip().lower()
        filtered = filtered[
            filtered["student_label"].str.lower().str.contains(needle, na=False)
            | filtered["course"].str.lower().str.contains(needle, na=False)
            | filtered["task_name"].str.lower().str.contains(needle, na=False)
            | filtered["notes"].str.lower().str.contains(needle, na=False)
        ]

    filtered["due_bucket"] = filtered.apply(
        lambda row: get_due_bucket(row["due_date_dt"], row["status"]), axis=1
    )
    if only_attention:
        filtered = filtered[filtered["due_bucket"].isin(["Overdue", "Due soon"])]

    total_tasks = len(filtered)
    completed_count = int((filtered["status"] == "Completed").sum())
    open_count = int((filtered["status"] != "Completed").sum())
    student_count = int(filtered["student_label"].nunique())
    overdue_count = int((filtered["due_bucket"] == "Overdue").sum())
    due_soon_count = int((filtered["due_bucket"] == "Due soon").sum())

    k1, k2, k3, k4, k5 = st.columns(5)
    with k1:
        render_metric("Visible Tasks", total_tasks, "Current filtered rows")
    with k2:
        render_metric("Students", student_count, "Unique students in view")
    with k3:
        render_metric("Completed", completed_count, "Already submitted or graded")
    with k4:
        render_metric("Open", open_count, "Still needs action")
    with k5:
        render_metric("Attention", f"{due_soon_count} / {overdue_count}", "Due soon / overdue")

    st.subheader("Needs Attention")
    st.caption("Open items are shown in a wider table here so due date, status, and task title stay readable at a glance.")
    urgent = filtered[
        (filtered["status"] != "Completed")
        & (filtered["due_bucket"].isin(["Overdue", "Due soon"]))
    ].sort_values(["due_date_dt", "student_label", "course", "task_name"])

    if urgent.empty:
        st.success("No overdue or due-soon open tasks in the current filter.")
    else:
        st.dataframe(
            urgent[["student_label", "due_date", "status", "task_name", "course", "due_bucket"]],
            use_container_width=True,
            hide_index=True,
            height=380,
            column_config={
                "student_label": "Student",
                "due_date": "Due",
                "status": "Status",
                "task_name": "Task",
                "course": "Course",
                "due_bucket": "Attention",
            },
        )

    st.subheader("Task List")
    display = filtered.sort_values(
        ["student_label", "course", "due_date_dt", "task_name"],
        ascending=[True, True, True, True],
    )
    st.dataframe(
        display[
            [
                "student_name",
                "account",
                "course",
                "task_name",
                "due_date",
                "status",
                "progress",
                "due_bucket",
            ]
        ],
        use_container_width=True,
        hide_index=True,
        height=540,
        column_config={
            "student_name": "Student",
            "account": "Account",
            "course": "Course",
            "task_name": "Task",
            "due_date": "Due",
            "status": st.column_config.SelectboxColumn(
                "Status",
                options=["Completed", "In Progress", "Not Started"],
            ),
            "progress": st.column_config.ProgressColumn("Progress", min_value=0, max_value=100),
            "due_bucket": "Attention",
        },
    )

    lower_left, lower_right = st.columns([1, 1], gap="large")

    with lower_left:
        st.subheader("Students")
        student_summary = (
            filtered.groupby(["student_label", "student_name", "account"], as_index=False)
            .agg(
                tasks=("id", "count"),
                completed=("status", lambda s: int((s == "Completed").sum())),
                open_tasks=("status", lambda s: int((s != "Completed").sum())),
                next_due=("due_date_dt", lambda s: s.dropna().min() if not s.dropna().empty else pd.NaT),
            )
            .sort_values(["open_tasks", "tasks", "student_label"], ascending=[False, False, True])
        )
        if not student_summary.empty:
            student_summary["next_due"] = student_summary["next_due"].dt.strftime("%Y-%m-%d").fillna("-")
            st.dataframe(
                student_summary[["student_label", "tasks", "completed", "open_tasks", "next_due"]],
                use_container_width=True,
                hide_index=True,
                height=220,
                column_config={
                    "student_label": "Student",
                    "tasks": "Tasks",
                    "completed": "Completed",
                    "open_tasks": "Open",
                    "next_due": "Next Due",
                },
            )

    with lower_right:
        st.subheader("Courses")
        course_summary = (
            filtered.groupby("course", as_index=False)
            .agg(
                tasks=("id", "count"),
                open_tasks=("status", lambda s: int((s != "Completed").sum())),
                students=("student_label", "nunique"),
            )
            .sort_values(["open_tasks", "tasks", "course"], ascending=[False, False, True])
        )
        st.dataframe(
            course_summary,
            use_container_width=True,
            hide_index=True,
            height=220,
            column_config={
                "course": "Course",
                "tasks": "Tasks",
                "open_tasks": "Open",
                "students": "Students",
            },
        )

        st.subheader("Export")
        csv_bytes = filtered.drop(
            columns=["due_date_dt", "created_at_dt", "student_label"], errors="ignore"
        ).to_csv(index=False).encode("utf-8-sig")
        excel_bytes = to_excel_bytes(filtered)
        st.download_button(
            "Download CSV",
            data=csv_bytes,
            file_name="canvas_tasks_filtered.csv",
            mime="text/csv",
            use_container_width=True,
        )
        st.download_button(
            "Download Excel",
            data=excel_bytes,
            file_name="canvas_tasks_filtered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def render_student_detail():
    df = load_tasks()
    if df.empty:
        st.info("No tasks found yet. Run sync from the Sync Center tab first.")
        return

    all_student_options = sorted(df["student_label"].dropna().unique().tolist())
    if "focus_student" not in st.session_state:
        st.session_state["focus_student"] = all_student_options[0] if all_student_options else "All students"

    st.subheader("Student Detail")
    st.caption("Student detail has been moved into its own menu so the main dashboard can stay wider and easier to scan.")

    focus_options = ["All students"] + all_student_options
    default_index = (
        focus_options.index(st.session_state["focus_student"])
        if st.session_state["focus_student"] in focus_options
        else 0
    )
    focus_student = st.selectbox("Choose a student", options=focus_options, index=default_index)
    st.session_state["focus_student"] = focus_student

    if focus_student == "All students":
        st.info("Choose a student to view course-level detail. We can refine the logic here next.")
        return

    student_df = df[df["student_label"] == focus_student].copy()
    student_df["due_bucket"] = student_df.apply(
        lambda row: get_due_bucket(row["due_date_dt"], row["status"]), axis=1
    )

    course_options = ["All courses"] + sorted(student_df["course"].dropna().unique().tolist())
    default_course = st.session_state.get("detail_course", "All courses")
    if default_course not in course_options:
        default_course = "All courses"
    focus_course = st.selectbox(
        "Focus course",
        options=course_options,
        index=course_options.index(default_course),
        key="detail_course",
    )

    detail_df = student_df.copy()
    if focus_course != "All courses":
        detail_df = detail_df[detail_df["course"] == focus_course].copy()

    visible_courses = int(detail_df["course"].nunique())
    visible_tasks = int(len(detail_df))
    visible_open = int((detail_df["status"] != "Completed").sum())
    visible_attention = int(detail_df["due_bucket"].isin(["Overdue", "Due soon"]).sum())

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        render_metric("Courses in View", visible_courses, "Current student scope")
    with m2:
        render_metric("Tasks", visible_tasks, "Filtered rows")
    with m3:
        render_metric("Open", visible_open, "Still needs action")
    with m4:
        render_metric("Attention", visible_attention, "Overdue or due soon")

    urgent = detail_df[
        (detail_df["status"] != "Completed")
        & (detail_df["due_bucket"].isin(["Overdue", "Due soon"]))
    ].sort_values(["due_date_dt", "course", "task_name"])
    if not urgent.empty:
        st.caption("Needs attention in the current student / course view")
        st.dataframe(
            urgent[["due_date", "status", "task_name", "course", "due_bucket"]],
            use_container_width=True,
            hide_index=True,
            height=220,
            column_config={
                "due_date": "Due",
                "status": "Status",
                "task_name": "Task",
                "course": "Course",
                "due_bucket": "Attention",
            },
        )

    st.caption("All due items for the selected student")
    due_detail = detail_df.sort_values(["due_date_dt", "course", "task_name"]).copy()
    st.dataframe(
        due_detail[["course", "task_name", "due_date", "status", "score_display", "due_bucket"]],
        use_container_width=True,
        hide_index=True,
        height=360,
        column_config={
            "course": "Course",
            "task_name": "Task",
            "due_date": "Due",
            "status": "Status",
            "score_display": "Score",
            "due_bucket": "Attention",
        },
    )


def main():
    st.markdown(
        """
        <style>
        .block-container {padding-top: 1.1rem; padding-bottom: 1.2rem; max-width: 1520px;}
        .main-header {
            padding: 1.15rem 1.35rem;
            border: 1px solid #eadfcf;
            border-radius: 22px;
            background: linear-gradient(135deg, #fffaf2 0%, #f3ead8 100%);
            margin-bottom: 1rem;
        }
        .metric-card {
            padding: 0.8rem 1rem;
            border-radius: 18px;
            border: 1px solid #ebdfcc;
            background: #fffdf8;
            min-height: 102px;
        }
        .metric-label {
            color: #7d6b59;
            font-size: 0.9rem;
            margin-bottom: 0.3rem;
        }
        .metric-value {
            color: #23395d;
            font-size: 1.95rem;
            font-weight: 700;
            line-height: 1.08;
        }
        .metric-note {
            color: #8d7e6f;
            font-size: 0.82rem;
            margin-top: 0.25rem;
        }
        div[data-testid="stDataFrame"] {
            border: 1px solid #eee3d3;
            border-radius: 16px;
            overflow: hidden;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="main-header">
            <h1 style="margin:0; color:#23395d;">Canvas Task Center</h1>
            <p style="margin:0.45rem 0 0 0; color:#6f6255;">
                One place to run sync, review logs, and inspect student tasks without dropping back to the terminal.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    sync_tab, dashboard_tab, detail_tab = st.tabs(["Sync Center", "Task Dashboard", "Student Detail"])

    with sync_tab:
        render_sync_center()

    with dashboard_tab:
        render_dashboard()

    with detail_tab:
        render_student_detail()


if __name__ == "__main__":
    main()
