import os
import threading
import time
import webbrowser
from pathlib import Path

HOST = "127.0.0.1"
PORT = 5000

APP_NAME = "SistemaClinicaFlow"

def set_workdir():
    # ✅ pasta gravável do usuário
    base = os.getenv("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    workdir = Path(base) / APP_NAME
    workdir.mkdir(parents=True, exist_ok=True)

    # ✅ muda o diretório atual ANTES de importar o Flask app
    os.chdir(str(workdir))

def open_browser():
    time.sleep(2)
    webbrowser.open(f"http://{HOST}:{PORT}/")

def run_server():
    # importa depois do chdir (isso evita o WinError 5 no import do app.py)
    from app import app
    app.run(host=HOST, port=PORT, debug=False)

if __name__ == "__main__":
    set_workdir()
    threading.Thread(target=open_browser, daemon=True).start()
    run_server()
