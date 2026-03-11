import sqlite3
import os

# Ajuste se seu banco tiver outro nome/local
DB_PATHS = [
    os.path.join(os.path.dirname(__file__), "instance", "clinica.db"),
    os.path.join(os.path.dirname(__file__), "clinica.db"),
    os.path.join(os.path.dirname(__file__), "database.db"),
]

def find_db():
    for p in DB_PATHS:
        if os.path.exists(p):
            return p
    return None

def column_exists(conn, table, column):
    cur = conn.execute(f"PRAGMA table_info({table});")
    cols = [row[1] for row in cur.fetchall()]
    return column in cols

def main():
    db_path = find_db()
    if not db_path:
        print("❌ Não encontrei o arquivo do banco. Procurei em:")
        for p in DB_PATHS:
            print(" -", p)
        print("\n➡️ Dica: procure seu .db e coloque o caminho em DB_PATHS.")
        return

    print("✅ Banco encontrado:", db_path)
    conn = sqlite3.connect(db_path)

    # tabela pode estar como usuarios (sem acento). Se no seu estiver "usuários", me avisa.
    table_name = "usuarios"

    # 1) assinatura_path (upload de assinatura/carimbo por usuário)
    if not column_exists(conn, table_name, "assinatura_path"):
        print("➕ Criando coluna usuarios.assinatura_path ...")
        conn.execute("ALTER TABLE usuarios ADD COLUMN assinatura_path TEXT;")
    else:
        print("✔ Coluna usuarios.assinatura_path já existe.")

    # 2) (opcional) evolucao_text se ainda não existir no atendimento
    # Se sua tabela for "atendimentos" e você quiser garantir:
    if os.path.exists(db_path):
        try:
            if not column_exists(conn, "atendimentos", "evolucao_text"):
                print("➕ Criando coluna atendimentos.evolucao_text ...")
                conn.execute("ALTER TABLE atendimentos ADD COLUMN evolucao_text TEXT;")
            else:
                print("✔ Coluna atendimentos.evolucao_text já existe.")
        except Exception:
            # Se sua tabela tiver outro nome, ignora
            pass

    conn.commit()
    conn.close()
    print("\n✅ Patch aplicado com sucesso! Agora rode: python app.py")

if __name__ == "__main__":
    main()
