"""Streamlit entry point used by source runs and PyInstaller."""
import os
import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path

os.environ["STREAMLIT_BROWSER_GATHER_USAGE_STATS"] = "false"
os.environ["STREAMLIT_SERVER_HEADLESS"] = "true"

if getattr(sys, "frozen", False):
    base = Path(sys.executable).resolve().parent
    app = Path(getattr(sys, "_MEIPASS", base)) / "app.py"
else:
    base = Path(__file__).resolve().parent
    app = base / "app.py"
with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as local_socket:
    local_socket.bind(("127.0.0.1", 0))
    local_port = local_socket.getsockname()[1]

local_url = f"http://127.0.0.1:{local_port}"
sys.argv = ["streamlit", "run", str(app), "--server.address=127.0.0.1",
            f"--server.port={local_port}",
            "--server.headless=true", "--server.enableCORS=true",
            "--server.enableXsrfProtection=true", "--server.fileWatcherType=none",
            "--server.maxUploadSize=200",
            "--browser.gatherUsageStats=false",
            # Дублирует .streamlit/config.toml: в собранный exe он не попадает.
            "--client.toolbarMode=minimal", "--theme.base=light",
            "--theme.primaryColor=#2a6fc4", "--theme.textColor=#16263a",
            "--theme.backgroundColor=#ffffff", "--theme.secondaryBackgroundColor=#edf3f9"]

def open_local_ui():
    deadline = time.monotonic() + 60
    while time.monotonic() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", local_port), timeout=0.25):
                webbrowser.open(local_url, new=1)
                return
        except OSError:
            time.sleep(0.25)

threading.Thread(target=open_local_ui, daemon=True).start()
from streamlit.web.cli import main
main()
