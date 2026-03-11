import os
from datetime import datetime
from flask import Flask
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash

# Caminho absoluto para o banco
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'instance', 'database.db')

# Cria a pasta instance se não existir
if not os.path.exists(os.path.dirname(DB_PATH)):
    os.makedirs(os.path.dirname(DB_PATH))

# Apaga o banco antigo se existir
if os.path.exists(DB_PATH):
    try:
        os.remove(DB_PATH)
        print("Banco antigo apagado.")
    except PermissionError:
        print("Erro: O arquivo está em uso. Feche o Flask ou outro processo que esteja usando o banco.")
        exit()

# Cria app Flask temporário para criar o banco
app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = f'sqlite:///{DB_PATH}'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)

# Modelo de usuário
class Usuario(db.Model):
    __tablename__ = 'usuarios'
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(100), unique=True, nullable=False)
    senha = db.Column(db.String(200), nullable=False)
    tipo = db.Column(db.String(20), nullable=False)  # admin, fisioterapeuta, recepcionista
    criado_em = db.Column(db.DateTime, default=datetime.now)

# Cria todas as tabelas
with app.app_context():
    db.create_all()
    print("Banco criado com sucesso.")

    # Cria usuário admin
    admin_nome = "Administrador"
    admin_email = "admin@teste.com"
    admin_senha = "admin123"
    hashed_password = generate_password_hash(admin_senha, method='pbkdf2:sha256', salt_length=8)

    admin = Usuario(
        nome=admin_nome,
        email=admin_email,
        senha=hashed_password,
        tipo='admin'
    )

    db.session.add(admin)
    db.session.commit()
    print(f"Usuário admin criado: {admin_email} / {admin_senha}")
