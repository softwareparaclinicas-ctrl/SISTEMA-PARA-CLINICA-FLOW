import os
import sys
import threading
import time
import socket
import subprocess


def in_docker() -> bool:
    return os.path.exists("/.dockerenv") or os.getenv("IN_DOCKER") == "1"


def is_windows() -> bool:
    return os.name == "nt"


# ✅ Blindagem SOMENTE quando empacotado (EXE) e fora do Docker
if getattr(sys, "frozen", False) and not in_docker():
    os.environ.pop("DATABASE_URL", None)
    os.environ.pop("SQLALCHEMY_DATABASE_URI", None)


# ✅ Importa o Flask app (assumindo que em app.py existe `app = Flask(...)`)
import app as app_module  # noqa: E402
app = app_module.app


def wait_port(host: str = "127.0.0.1", port: int = 5000, timeout: int = 25) -> bool:
    start = time.time()
    while time.time() - start < timeout:
        try:
            with socket.create_connection((host, port), timeout=1):
                return True
        except OSError:
            time.sleep(0.2)
    return False


def abrir_navegador() -> None:
    # Nunca em Docker / Linux
    if not is_windows() or in_docker():
        return

    url = "http://127.0.0.1:5000/login"
    try:
        os.startfile(url)  # type: ignore[attr-defined]
    except Exception:
        subprocess.Popen(["cmd", "/c", "start", "", url], shell=True)


def open_browser() -> None:
    if wait_port("127.0.0.1", 5000, 25):
        abrir_navegador()


if __name__ == "__main__":
    # Abre navegador automaticamente só no Windows local
    if is_windows() and not in_docker():
        threading.Thread(target=open_browser, daemon=True).start()

    app.run(host="0.0.0.0", port=5000, debug=False, use_reloader=False)