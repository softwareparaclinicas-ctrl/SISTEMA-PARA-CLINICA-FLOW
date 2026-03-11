
import sys
import json
import base64
import requests
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

import license_client as lc


def verify_signature(license_data):
    with open("public_key.ed25519", "rb") as f:
        public_key = Ed25519PublicKey.from_public_bytes(f.read())

    signature_b64 = license_data.get("signature")
    if not signature_b64:
        print("❌ Licença não possui campo 'signature'")
        return False

    signature = base64.b64decode(signature_b64)

    payload = dict(license_data)
    payload.pop("signature", None)

    message = json.dumps(
        payload,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    ).encode("utf-8")

    try:
        public_key.verify(signature, message)
        return True
    except Exception as e:
        print("❌ Assinatura inválida:", e)
        return False


def main():
    if len(sys.argv) != 3:
        print("Uso: python verificar_license_local_v2.py <SERVER_URL> <CHAVE>")
        return

    server_url = sys.argv[1]
    activation_key = sys.argv[2]

    machine_hash = lc.get_machine_hash()
    print("🔹 Machine Hash:", machine_hash)

    r = requests.post(
        f"{server_url}/api/activate",
        json={
            "activation_key": activation_key,
            "machine_hash": machine_hash,
        },
        timeout=10,
    )

    print("🔹 Status HTTP:", r.status_code)
    print("🔹 Resposta:", r.text)

    if r.status_code != 200:
        print("❌ Erro na ativação")
        return

    data = r.json()
    license_data = data.get("license")

    if not license_data:
        print("❌ Resposta não contém 'license'")
        return

    if verify_signature(license_data):
        print("✅ Assinatura válida")
    else:
        print("❌ Assinatura inválida")


if __name__ == "__main__":
    main()
