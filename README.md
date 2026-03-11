# Sistema Clínica Viver Bem (Flask + MySQL)

Este pacote já está organizado para rodar localmente e migrar seus dados do SQLite antigo para um MySQL novo.

## 1) Requisitos
- Python 3.10+ (recomendado)
- MySQL 8+ (ou MariaDB compatível)
- Windows / Linux / Mac

## 2) Instalação (Windows PowerShell)
```powershell
cd "C:\Clinica de fisioterapia"
python -m venv venv
.\venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

## 3) Configurar variáveis (.env)
1. Copie `.env.example` para `.env`
2. Ajuste pelo menos:
- `DATABASE_URL` (MySQL)
- `ADMIN_EMAIL` e `ADMIN_PASSWORD` (login inicial)

Exemplo de DATABASE_URL:
`mysql+pymysql://root:SUA_SENHA@127.0.0.1:3306/clinica_viver_bem`

## 4) Criar tabelas no MySQL (migrations)
```powershell
$env:FLASK_APP="app.py"
flask db upgrade
```

## 5) Migrar dados do SQLite antigo -> MySQL
Por padrão, usa `instance/database.db` como banco antigo (SQLite) e `DATABASE_URL` como destino.

```powershell
.\venv\Scripts\python.exe .\scripts\migrate_sqlite_to_mysql.py
```

### 5.1) Validar se levou 100% dos dados
Após migrar, você pode comparar a contagem de linhas por tabela:

```powershell
.\venv\Scripts\python.exe .\scripts\validar_migracao.py
```

Se quiser migrar só pacientes/agendamentos:
```powershell
.\venv\Scripts\python.exe .\scripts\migrate_sqlite_to_mysql.py --only pacientes agendamentos
```

## 6) Rodar o sistema
```powershell
.\venv\Scripts\python.exe app.py
```
Acesse: http://127.0.0.1:5000

## Login inicial
O sistema cria (opcionalmente) um administrador padrão ao iniciar, controlado por:
- `CREATE_DEFAULT_ADMIN=1`
- `ADMIN_EMAIL`
- `ADMIN_PASSWORD`

## Recuperação de senha por e-mail (opcional)
Configure no `.env`:
- `SMTP_HOST`, `SMTP_PORT`, `SMTP_TLS`, `SMTP_USER`, `SMTP_PASS`, `SMTP_FROM`

Rotas:
- `/esqueci-senha`
- `/redefinir-senha/<token>`

> Se o SMTP não estiver configurado, o sistema imprime o link no console (modo local).

## O que foi removido para limpeza
- `venv/`, `build/`, `dist/`, `__pycache__/` (arquivos gerados/sem função no código-fonte)
