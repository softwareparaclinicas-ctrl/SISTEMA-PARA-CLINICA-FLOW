from __future__ import annotations

import os
import json
import base64
import hashlib
import platform
import uuid
from pathlib import Path
from datetime import datetime, timezone
from typing import Tuple, Optional

import urllib.request
import urllib.error

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey


# =========================
# Config
# =========================
APP_NAME = "SistemaClinicaFlow"

# ✅ Fallback (se env LICENSE_SERVER_URL estiver vazia)
DEFAULT_SERVER_URL = "https://license-server-z641.onrender.com"

CHECK_INTERVAL_DAYS = int((os.getenv("LICENSE_CHECK_INTERVAL_DAYS", "7") or "7").strip())


# =========================
# Pastas graváveis (Windows)
# =========================
def _writable_app_dir() -> Path:
    """
    Pasta gravável por usuário (não depende de Program Files).
    Preferência: %APPDATA%.
    """
    appdata = os.getenv("APPDATA")  # ex: C:\Users\Junior\AppData\Roaming
    if appdata:
        base = Path(appdata)
    else:
        base = Path.home() / "AppData" / "Roaming"
    return (base / APP_NAME)

APP_DIR = _writable_app_dir()
INSTANCE_DIR = APP_DIR / "instance"
INSTANCE_DIR.mkdir(parents=True, exist_ok=True)

LICENSE_FILE = INSTANCE_DIR / "license.json"


# a public key fica junto do EXE (lida do bundle ou da pasta do exe)
def _is_frozen() -> bool:
    import sys
    return getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS")

def _bundle_dir() -> Path:
    import sys
    return Path(sys._MEIPASS) if _is_frozen() else Path(__file__).resolve().parent

BUNDLE_DIR = _bundle_dir()
PUBLIC_KEY_FILE = BUNDLE_DIR / "public_key.ed25519"


# =========================
# Utilidades
# =========================
def get_machine_hash() -> str:
    """
    Hash estável por máquina.
    Obs: pode mudar se o usuário trocar hardware/OS; preveja reset no painel.
    """
    parts = [
        platform.node() or "",
        platform.system() or "",
        platform.machine() or "",
        hex(uuid.getnode()),  # MAC (ou identificador equivalente)
    ]
    raw = "|".join(parts).encode("utf-8", errors="ignore")
    return hashlib.sha256(raw).hexdigest()

def _utcnow() -> datetime:
    return datetime.now(timezone.utc)

def _parse_dt(dt_str: str) -> Optional[datetime]:
    if not dt_str:
        return None
    try:
        s = dt_str.strip()
        if s.endswith("Z"):
            s = s[:-1] + "+00:00"
        return datetime.fromisoformat(s)
    except Exception:
        return None

def _get_server_url(server_url: str | None = None) -> str:
    """
    Resolve a URL do servidor:
    1) parâmetro explícito
    2) env LICENSE_SERVER_URL
    3) DEFAULT_SERVER_URL (fallback seguro)
    """
    su = (server_url or "").strip()

    if not su:
        su = (os.getenv("LICENSE_SERVER_URL") or "").strip()

    if not su:
        su = DEFAULT_SERVER_URL

    return su.strip().rstrip("/")


# =========================
# Arquivo local
# =========================
def load_license() -> Optional[dict]:
    if not LICENSE_FILE.exists():
        return None
    try:
        return json.loads(LICENSE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return None

def save_license(payload: dict) -> None:
    LICENSE_FILE.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

def remove_local_license() -> None:
    try:
        if LICENSE_FILE.exists():
            LICENSE_FILE.unlink()
    except Exception:
        pass

def _load_public_key() -> Ed25519PublicKey:
    if not PUBLIC_KEY_FILE.exists():
        raise FileNotFoundError(f"public_key.ed25519 não encontrado em: {PUBLIC_KEY_FILE}")
    raw = PUBLIC_KEY_FILE.read_bytes()
    if len(raw) != 32:
        raise ValueError(f"public_key.ed25519 inválido (tamanho {len(raw)} bytes). Esperado 32 bytes.")
    return Ed25519PublicKey.from_public_bytes(raw)


# =========================
# HTTP
# =========================
def _http_post_json(url: str, data: dict, timeout: int = 45) -> Tuple[int, str]:
    body = json.dumps(data).encode("utf-8")
    req = urllib.request.Request(
        url=url,
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", errors="replace")
    except Exception as e:
        # status 0 = erro de rede/DNS/timeout
        return 0, str(e)

def _http_get(url: str, timeout: int = 15) -> Tuple[int, str]:
    req = urllib.request.Request(url=url, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", errors="replace")
    except Exception as e:
        return 0, str(e)

def _wake_server(server_url: str) -> None:
    # Render Free pode dormir; bater no /health ajuda a “acordar”
    try:
        _http_get(f"{server_url}/health", timeout=15)
    except Exception:
        pass


# =========================
# Validação criptográfica
# =========================
def verify_signature(license_obj: dict) -> bool:
    sig_b64 = (license_obj or {}).get("signature") or ""
    if not sig_b64:
        return False

    try:
        sig = base64.b64decode(sig_b64)
    except Exception:
        return False

    data = dict(license_obj)
    data.pop("signature", None)

    msg = json.dumps(data, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")

    try:
        pub = _load_public_key()
        pub.verify(sig, msg)
        return True
    except Exception:
        return False


# =========================
# Check online (revogação)
# =========================
def _needs_online_check(data: dict) -> bool:
    if CHECK_INTERVAL_DAYS <= 0:
        return False
    last = (data or {}).get("last_check_utc") or ""
    dt = _parse_dt(last)
    if not dt:
        return True
    return (_utcnow() - dt).days >= CHECK_INTERVAL_DAYS

def _online_check(server_url: str, activation_key: str, machine_hash: str, timeout: int = 10) -> Tuple[bool, str, int]:
    server_url = _get_server_url(server_url)
    url = f"{server_url}/api/check"
    status, text = _http_post_json(url, {"activation_key": activation_key, "machine_hash": machine_hash}, timeout=timeout)

    if status == 0:
        # offline: não derruba
        return True, f"Servidor offline/erro: {text}", 0

    if status == 200:
        return True, "OK", 200

    if status in (403, 404):
        return False, text, status

    return True, f"HTTP {status}: {text}", status


# =========================
# API principal
# =========================
def activate_license(server_url: str, activation_key: str) -> Tuple[bool, str]:
    # ✅ aceita server_url vazio: usa ENV/default
    server_url = _get_server_url(server_url)

    activation_key = (activation_key or "").strip()
    if not activation_key:
        return False, "Chave de ativação vazia."

    # ✅ acorda o servidor antes
    _wake_server(server_url)

    mh = get_machine_hash()
    payload = {
        "activation_key": activation_key,
        "key": activation_key,        # compatibilidade
        "machine_hash": mh,
        "machine": mh,                # compatibilidade
    }

    url = f"{server_url}/api/activate"

    # ✅ retry: primeira chamada pode time-out quando o Render está acordando
    last_err = ""
    for attempt in (1, 2):
        status, text = _http_post_json(url, payload, timeout=60 if attempt == 1 else 75)

        if status == 0:
            last_err = text
            # tenta “acordar” de novo e repetir
            _wake_server(server_url)
            continue

        if status != 200:
            return False, f"Falha HTTP {status}: {text}"

        try:
            resp = json.loads(text)
        except Exception:
            return False, f"Resposta inválida do servidor: {text}"

        if not resp.get("ok"):
            return False, resp.get("error") or "Servidor recusou a ativação."

        lic = resp.get("license") or {}
        to_save = {
            "license": lic,
            "last_check_utc": _utcnow().isoformat(),
            "server_url": server_url,
        }
        save_license(to_save)

        if not is_license_valid():
            return False, "Ativou no servidor, mas a licença não validou localmente."

        return True, "Ativado com sucesso."

    return False, f"Servidor demorou para responder (timeout). Tente novamente. Detalhe: {last_err}"

def is_license_valid() -> bool:
    data = load_license()
    if not data:
        return False

    lic = (data or {}).get("license") or {}
    if not lic:
        remove_local_license()
        return False

    # 1) amarra na máquina
    if (lic.get("machine_hash") or "") != get_machine_hash():
        remove_local_license()
        return False

    # 2) assinatura ed25519
    if not verify_signature(lic):
        remove_local_license()
        return False

    # 3) expiração
    exp = _parse_dt(lic.get("expires_at") or "")
    if exp and exp < _utcnow():
        remove_local_license()
        return False

    # 4) revogação online (opcional)
    if _needs_online_check(data):
        server_url = (data or {}).get("server_url") or ""
        activation_key = (lic.get("activation_key") or "").strip()
        mh = (lic.get("machine_hash") or "").strip()

        if activation_key:
            ok, _, http_status = _online_check(server_url, activation_key, mh, timeout=10)
            if not ok:
                remove_local_license()
                return False

            if http_status != 0:
                data["last_check_utc"] = _utcnow().isoformat()
                if server_url:
                    data["server_url"] = server_url
                save_license(data)

    return True

def why_license_invalid() -> str:
    if is_license_valid():
        return "OK (licença válida)."

    data = load_license()
    if not data:
        return f"license.json não encontrado em {LICENSE_FILE}"

    lic = (data or {}).get("license") or {}
    if not lic:
        return "Arquivo license.json existe, mas está sem o campo 'license'."

    if (lic.get("machine_hash") or "") != get_machine_hash():
        return "machine_hash diferente desta máquina."

    if not PUBLIC_KEY_FILE.exists():
        return f"public_key.ed25519 não encontrado em {PUBLIC_KEY_FILE}"

    if not verify_signature(lic):
        return "assinatura inválida (public_key ou dados divergentes)."

    exp = _parse_dt(lic.get("expires_at") or "")
    if exp and exp < _utcnow():
        return "licença expirada."

    return "licença inválida (pode ter sido revogada no servidor ou falhou a checagem online)."