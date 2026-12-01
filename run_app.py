import os
import subprocess
import sys
import threading
import time
import urllib.request
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
port = os.getenv("PORT") or os.getenv("STREAMLIT_SERVER_PORT") or "8501"
url = f"http://localhost:{port}/"


def _get_python_executable() -> str:
    if sys.prefix != sys.base_prefix:
        return str(Path(sys.executable).resolve())

    venv_python = BASE_DIR / ".venv" / "Scripts" / "python.exe"
    if venv_python.exists():
        return str(venv_python)
    return str(Path(sys.executable).resolve())


def _is_server_running() -> bool:
    try:
        with urllib.request.urlopen(url, timeout=0.5) as response:
            return response.status < 500
    except Exception:
        return False


def _open_browser() -> None:
    for _ in range(25):
        if _is_server_running():
            break
        time.sleep(0.4)
    try:
        if sys.platform.startswith("win"):
            os.startfile(url)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", url])
        else:
            subprocess.Popen(["xdg-open", url])
    except Exception:
        pass


def main() -> None:
    print("Starting ATS app...")
    if _is_server_running():
        print("ATS app is already running.")
    else:
        cmd = [
            _get_python_executable(),
            "-m",
            "streamlit",
            "run",
            str(BASE_DIR / "app.py"),
            "--server.headless",
            "true",
            "--server.port",
            port,
        ]
        subprocess.Popen(
            cmd,
            cwd=str(BASE_DIR),
            shell=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.STDOUT,
        )

    threading.Thread(target=_open_browser, daemon=True).start()
    print(f"Open this URL in your browser: {url}")


if __name__ == "__main__":
    main()
