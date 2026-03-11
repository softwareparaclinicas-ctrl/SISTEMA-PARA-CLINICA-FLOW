# -*- coding: utf-8 -*-
"""
Launcher do Sistema Clínica (EXE / Dev)

- Inicia o servidor Flask (Waitress) dentro do próprio processo.
- Aguarda a porta abrir.
- Abre o navegador em /login.
- NÃO usa input() (em EXE windowed não existe stdin).

Se der erro ao iniciar, mostra uma MessageBox com o traceback.
"""
from __future__ import annotations

import socket
import threading
import time
import traceback
import webbrowser
from pathlib import Path
import sys

HOST = "127.0.0.1"
PORT = 5000


def _is_port_open(host: str, port: int) -> bool:
    try:
        with socket.create_connection((host, port), timeout=0.3):
            return True
    except OSError:
        return False


def _show_error(title: str, message: str) -> None:
    """Mostra erro em uma janela (útil quando console=False)."""
    try:
        import ctypes  # noqa
        MB_ICONERROR = 0x10
        ctypes.windll.user32.MessageBoxW(None, message, title, MB_ICONERROR)
    except Exception:
        # fallback: stderr (pode não aparecer em exe windowed)
        try:
            sys.stderr.write(f"{title}\n{message}\n")
        except Exception:
            pass


def _serve() -> None:
    """Thread que sobe o servidor."""
    try:
        # Import aqui para garantir que app.py já esteja no path do exe
        from waitress import serve  # type: ignore
        from app import app  # noqa: WPS433

        serve(app, host=HOST, port=PORT, threads=8)
    except Exception:
        tb = traceback.format_exc()
        _show_error("Erro ao iniciar o servidor", tb)


def main() -> None:
    # Se já tem servidor rodando (ex: usuário abriu duas vezes), só abre o browser.
    if not _is_port_open(HOST, PORT):
        t = threading.Thread(target=_serve, daemon=False)
        t.start()

        # espera até 30s pela porta abrir
        for _ in range(120):
            if _is_port_open(HOST, PORT):
                break
            time.sleep(0.25)

    if not _is_port_open(HOST, PORT):
        _show_error(
            "Servidor não iniciou",
            "O servidor não subiu dentro do tempo esperado.\n\n"
            "Dica: verifique se a porta 5000 está livre e se não houve erro no app.py.",
        )
        return

    webbrowser.open(f"http://{HOST}:{PORT}/login")

    # Mantém o processo vivo enquanto o servidor estiver rodando.
    # (No exe windowed não há console para interromper com Ctrl+C)
    while _is_port_open(HOST, PORT):
        time.sleep(1.0)


if __name__ == "__main__":
    main()
