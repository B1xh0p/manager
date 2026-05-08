import os
import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path

from streamlit import config as st_config
from streamlit.web import bootstrap


APP_NAME = "CanvasTaskCenter"


def bundle_dir() -> Path:
    if hasattr(sys, "_MEIPASS"):
        return Path(getattr(sys, "_MEIPASS")).resolve()
    return Path(__file__).resolve().parent


def runtime_data_dir() -> Path:
    home = Path.home()
    if sys.platform.startswith("win"):
        base = Path(os.environ.get("APPDATA", home / "AppData" / "Roaming"))
    elif sys.platform == "darwin":
        base = home / "Library" / "Application Support"
    else:
        base = home / ".local" / "share"
    target = base / APP_NAME
    target.mkdir(parents=True, exist_ok=True)
    return target


def ensure_seed_files(source_dir: Path, target_dir: Path):
    seed_pairs = [
        ("accounts.xlsx", "accounts.xlsx"),
        ("accounts_template.xlsx", "accounts.xlsx"),
        ("tasks.db", "tasks.db"),
    ]
    for source_name, target_name in seed_pairs:
        source = source_dir / source_name
        target = target_dir / target_name
        if source.exists() and not target.exists():
            target.write_bytes(source.read_bytes())


def find_open_port(start: int = 8501, end: int = 8599) -> int:
    for port in range(start, end + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            if sock.connect_ex(("127.0.0.1", port)) != 0:
                return port
    raise RuntimeError("No free local port found between 8501 and 8599.")


def log_line(log_file: Path, message: str):
    timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
    log_file.parent.mkdir(parents=True, exist_ok=True)
    with log_file.open("a", encoding="utf-8") as fh:
        fh.write(f"[{timestamp}] {message}\n")


def wait_for_port(port: int, timeout_seconds: float = 45.0) -> bool:
    deadline = time.time() + timeout_seconds
    while time.time() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.settimeout(0.5)
            if sock.connect_ex(("127.0.0.1", port)) == 0:
                return True
        time.sleep(0.4)
    return False


def open_browser_when_ready(url: str, port: int, log_file: Path):
    if wait_for_port(port):
        log_line(log_file, f"Opening browser at {url}")
        webbrowser.open(url)
    else:
        log_line(log_file, f"Timed out waiting for localhost:{port}")


def main() -> int:
    source_dir = bundle_dir()
    data_dir = runtime_data_dir()
    log_file = data_dir / "launcher.log"
    log_line(log_file, "Launcher started")
    ensure_seed_files(source_dir, data_dir)
    log_line(log_file, f"Using data dir: {data_dir}")

    dashboard_path = source_dir / "dashboard.py"
    if not dashboard_path.exists():
        raise FileNotFoundError(f"dashboard.py not found in {source_dir}")

    port = find_open_port()
    url = f"http://127.0.0.1:{port}"
    log_line(log_file, f"Selected port {port}")

    env = os.environ.copy()
    env["CANVAS_TASK_CENTER_DATA_DIR"] = str(data_dir)
    env["BROWSER"] = "none"
    os.environ.update(env)

    browser_thread = threading.Thread(
        target=open_browser_when_ready,
        args=(url, port, log_file),
        daemon=True,
    )
    browser_thread.start()

    log_line(log_file, "Starting Streamlit runtime")
    flag_options = {
        "global.developmentMode": False,
        "server.address": "127.0.0.1",
        "server.port": port,
        "server.headless": True,
        "browser.gatherUsageStats": False,
    }
    main_script_path = str(dashboard_path.resolve())
    log_line(log_file, f"Resolved dashboard path: {main_script_path}")
    st_config._main_script_path = main_script_path
    log_line(log_file, "Loading Streamlit config options")
    bootstrap.load_config_options(flag_options=flag_options)
    log_line(log_file, "Entering bootstrap.run")
    bootstrap.run(
        main_script_path,
        is_hello=False,
        args=[],
        flag_options=flag_options,
    )
    log_line(log_file, "Streamlit runtime exited")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        fallback_dir = runtime_data_dir()
        log_line(fallback_dir / "launcher.log", f"Launcher crashed: {repr(exc)}")
        raise
