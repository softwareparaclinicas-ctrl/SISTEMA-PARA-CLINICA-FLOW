from app import app, db
from models.models import Usuario

with app.app_context():
    if not Usuario.query.filter_by(email="admin@clinica.com").first():
        admin = Usuario(
            nome="Administrador",
            email="admin@clinica.com",
            role="administrador"
        )
        admin.set_senha("123456")  # usa o método certo do model
        db.session.add(admin)
        db.session.commit()
        print("✅ Usuário admin criado com sucesso!")
    else:
        print("⚠️ Usuário admin já existe.")
