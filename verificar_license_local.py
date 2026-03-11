# -*- coding: utf-8 -*-
"""Diagnóstico rápido do problema 'Assinatura inválida'.

Rode NO PC do SISTEMA (cliente), na mesma pasta onde ficam:
  - license_client.py
  - public_key.ed25519

Ele vai:
  1) Buscar uma licença no servidor (api/activate) usando uma chave informada
  2) Tentar validar a assinatura localmente com public_key.ed25519

Se der assinatura inválida aqui, o problema é 99%:
  - public_key.ed25519 do cliente NÃO corresponde ao private_key.ed25519 do servidor
  - ou o servidor está lendo outra private key via ENV LICENSE_PRIVATE_KEY_B64
"""

from __future__ import annotations
import json
import sys
from pprint import pprint

import requests

import license_client as lc

def main():
    if len(sys.argv) < 3:
        print("Uso: python verificar_license_local.py http://127.0.0.1:9010 SUA-CHAVE-AQUI")
        raise SystemExit(2)

    server = sys.argv[1].rstrip("/")
    key = sys.argv[2].strip()

    mh = lc.machine_hash()
    print("machine_hash:", mh)

    r = requests.post(f"{server}/api/activate", json={"activation_key": key, "machine_hash": mh}, timeout=10)
    print("HTTP:", r.status_code)
    data = r.json()
    if not data.get("ok"):
        print("Servidor respondeu erro:")
        pprint(data)
        raise SystemExit(1)

    lic = data.get("license") or {}
    print("--- license recebida (sem signature exibida) ---")
    lic2 = dict(lic); lic2.pop("signature", None)
    print(json.dumps(lic2, ensure_ascii=False, indent=2))

    ok, reason = lc._local_rules_ok(lic)  # noqa: acessar função interna só para debug
    print("\nVALIDAÇÃO LOCAL:", ok, "-", reason)
    if not ok:
        print("\nDica: copie a public_key.ed25519 do LICENSE SERVER para este cliente.")
        print("E confirme se o servidor não está usando LICENSE_PRIVATE_KEY_B64 diferente.")

if __name__ == "__main__":
    main()
