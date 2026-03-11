"""
Atualizador simples do banco SQLite (sem precisar de Flask-Migrate).
Execute:  python atualizar_banco.py

Ele:
- adiciona colunas novas se não existirem
- cria a tabela tcles se não existir
"""

import os
import sqlite3

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "instance", "database.db")

def coluna_existe(conn, tabela, coluna):
    cur = conn.execute(f"PRAGMA table_info({tabela})")
    cols = [r[1] for r in cur.fetchall()]
    return coluna in cols

def tabela_existe(conn, tabela):
    cur = conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (tabela,))
    return cur.fetchone() is not None

def main():
    os.makedirs(os.path.join(BASE_DIR, "instance"), exist_ok=True)

    if not os.path.exists(DB_PATH):
        print("Banco não encontrado em:", DB_PATH)
        print("Abra o sistema uma vez (python app.py) para ele criar o database.db, e rode novamente.")
        return

    conn = sqlite3.connect(DB_PATH)
    try:
        # usuarios.assinatura_path
        if tabela_existe(conn, "usuarios") and (not coluna_existe(conn, "usuarios", "assinatura_path")):
            print("➕ Adicionando coluna usuarios.assinatura_path ...")
            conn.execute("ALTER TABLE usuarios ADD COLUMN assinatura_path VARCHAR(260)")
        else:
            print("✅ usuarios.assinatura_path ok")

        # clinica_config.tipo
        if tabela_existe(conn, "clinica_config") and (not coluna_existe(conn, "clinica_config", "tipo")):
            print("➕ Adicionando coluna clinica_config.tipo ...")
            conn.execute("ALTER TABLE clinica_config ADD COLUMN tipo VARCHAR(120)")
            conn.execute("UPDATE clinica_config SET tipo = COALESCE(tipo, 'Clínica de Fisioterapia') WHERE id = 1")
        else:
            print("✅ clinica_config.tipo ok")

        # atendimentos.evolucao_text
        if tabela_existe(conn, "atendimentos") and (not coluna_existe(conn, "atendimentos", "evolucao_text")):
            print("➕ Adicionando coluna atendimentos.evolucao_text ...")
            conn.execute("ALTER TABLE atendimentos ADD COLUMN evolucao_text TEXT")
        else:
            print("✅ atendimentos.evolucao_text ok")

        # tcles table
        if not tabela_existe(conn, "tcles"):
            print("➕ Criando tabela tcles ...")
            conn.execute("""
                CREATE TABLE tcles (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    paciente_id INTEGER NOT NULL,
                    conteudo TEXT NOT NULL,
                    data_criacao DATETIME,
                    FOREIGN KEY(paciente_id) REFERENCES pacientes(id)
                )
            """)
            conn.execute("CREATE INDEX idx_tcles_paciente ON tcles(paciente_id)")
            conn.execute("CREATE INDEX idx_tcles_data ON tcles(data_criacao)")
        else:
            print("✅ tabela tcles ok")

        conn.commit()
        print("\n✅ Banco atualizado com sucesso!")
    finally:
        conn.close()

if __name__ == "__main__":
    main()
