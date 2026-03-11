import sqlite3

DB_NAME = "instance/database.db"


def list_tables():
    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()

        # Lista todas as tabelas do banco
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = cursor.fetchall()

        if tables:
            print("📋 Tabelas encontradas no banco:")
            for t in tables:
                print("-", t[0])
        else:
            print("⚠️ Nenhuma tabela encontrada no banco.")

    except Exception as e:
        print("❌ Erro:", e)
    finally:
        conn.close()

if __name__ == "__main__":
    list_tables()
