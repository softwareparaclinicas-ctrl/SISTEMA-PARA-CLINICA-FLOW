from __future__ import annotations

# =========================
# Imports padrão (Python)
# =========================
import os
import re
import sys
import json
import ssl
import shutil
import smtplib
import sqlite3
import subprocess
import logging
import traceback as _tb
from pathlib import Path
from datetime import date, datetime, timedelta
from typing import Optional, List, Union
from io import BytesIO
from urllib.parse import urlparse, unquote
from functools import wraps
from models.models import AvaliacaoPilates
from urllib.parse import quote

# =========================
# Terceiros
# =========================
from dotenv import load_dotenv

from flask import (
    Flask, render_template, redirect, url_for,
    request, flash, send_file, abort, jsonify,
    send_from_directory
)
from flask_login import (
    LoginManager, login_user, logout_user,
    login_required, current_user
)
from werkzeug.utils import secure_filename
from werkzeug.exceptions import HTTPException

from sqlalchemy import func, case, text
from sqlalchemy.exc import IntegrityError

import openpyxl
from openpyxl.styles import Font, Alignment

from email.message import EmailMessage
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired

# =========================
# ReportLab (PDF)
# =========================
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.units import cm, mm
from reportlab.lib.utils import ImageReader
from reportlab.lib import colors
from reportlab.lib import colors as rl_colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer,
    Table, TableStyle, PageBreak, Image as RLImage
)
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.graphics.shapes import Drawing
from reportlab.graphics.charts.piecharts import Pie
from reportlab.graphics.charts.barcharts import VerticalBarChart

from xml.sax.saxutils import escape
from logging.handlers import RotatingFileHandler

# =========================
# Código interno do projeto
# =========================
from forms import AvaliacaoForm
from footer_stamp import draw_footer_stamp_block_right
from models.models import *
from flask import current_app
from datetime import datetime

# --- SQLite path fix (Windows-safe) ---
def _normalize_sqlite_uri(uri: str) -> str:
    """Ensure sqlite URI points to a writable existing folder.
    Supports DATABASE_URL like sqlite:///instance/clinica.db or absolute paths."""
    if not uri:
        return uri
    u = uri.strip()
    if not u.lower().startswith("sqlite"):
        return u

    # If user provided just sqlite:///relative/path.db, keep relative but ensure folder exists
    # If absolute path is desired, store inside Flask instance folder by default.
    instance_dir = os.path.join(os.path.abspath(os.path.dirname(__file__)), 'instance')
    os.makedirs(instance_dir, exist_ok=True)

    # Prefer instance/clinica.db when uri is empty/invalid or points to non-existent folder
    default_db = os.path.join(instance_dir, "clinica.db").replace("\\", "/")
    default_uri = f"sqlite:///{default_db}"

    # Extract path part
    if u.lower().startswith("sqlite:////"):  # absolute unix-like
        path_part = u[len("sqlite:////"):]
        path_fs = "/" + path_part
    elif u.lower().startswith("sqlite:///"):
        path_part = u[len("sqlite:///"):]
        path_fs = path_part  # may be relative or windows-style
    elif u.lower().startswith("sqlite://"):
        # uncommon, treat as default
        return default_uri
    else:
        return default_uri

    # Convert to filesystem path (windows safe)
    path_fs = path_fs.replace("\\", "/")
    # If looks like Windows drive (C:/...), keep it; else make it relative to project root
    if re.match(r"^[A-Za-z]:/", path_fs):
        fs_path = path_fs
    else:
        fs_path = os.path.join(os.getcwd(), path_fs).replace("\\", "/")

    # Ensure directory exists
    dir_name = os.path.dirname(fs_path)
    try:
        os.makedirs(dir_name, exist_ok=True)
        # quick write test (creates empty file if missing)
        Path(fs_path).touch(exist_ok=True)
        return "sqlite:///" + fs_path
    except Exception:
        # Fallback to instance folder
        return default_uri
# --- /SQLite path fix ---


# =========================
# Helpers WhatsApp
# =========================
from urllib.parse import quote

def _normalize_phone_br(phone: str) -> str:
    if not phone:
        return ""
    digits = re.sub(r"\D+", "", phone).lstrip("0")
    if digits.startswith("55") and len(digits) >= 12:
        return digits
    if len(digits) == 11:
        return "55" + digits
    return ""

def _wa_link(phone: str, message: str) -> str:
    p = _normalize_phone_br(phone)
    if not p:
        return ""
    return f"https://wa.me/{p}?text={quote(message)}"


# =========================
# Now() no Jinja (se quiser usar no template)
# =========================
# =========================
# (IMPORTANTE) ESTE BLOCO DEVE FICAR DEPOIS DE:
# app = Flask(...)
# =========================

BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
load_dotenv(dotenv_path=BASE_DIR / ".env", override=True)


def is_frozen() -> bool:
    return getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS")


def root_dir() -> Path:
    # pasta real onde o EXE está (ou onde está o app.py no modo normal)
    return Path(sys.executable).resolve().parent if is_frozen() else Path(__file__).resolve().parent


def resource_path(rel: str) -> Path:
    # arquivos empacotados (templates/static/assets) ficam no _MEIPASS
    base = Path(sys._MEIPASS) if is_frozen() else Path(__file__).resolve().parent
    return base / rel


ROOT_DIR = root_dir()
INSTANCE_DIR = ROOT_DIR / "instance"
INSTANCE_DIR.mkdir(parents=True, exist_ok=True)


def parse_date_br(s: str):
    """Aceita YYYY-MM-DD (input type=date). Retorna date ou None."""
    if not s:
        return None
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except Exception:
        return None


def daterange_defaults():
    hoje = date.today()
    inicio_mes = hoje.replace(day=1)
    return inicio_mes, hoje


def _parse_hhmm(s: str):
    """Converte 'HH:MM' em datetime.time ou None."""
    if not s:
        return None
    try:
        return datetime.strptime(s.strip(), "%H:%M").time()
    except Exception:
        return None


def time_ago(dt):
    if not dt:
        return "-"

    agora = datetime.now()
    diff = agora - dt

    segundos = int(diff.total_seconds())
    minutos = segundos // 60
    horas = minutos // 60
    dias = horas // 24

    if segundos < 60:
        return "há poucos segundos"
    elif minutos < 60:
        return f"há {minutos} minuto{'s' if minutos != 1 else ''}"
    elif horas < 24:
        return f"há {horas} hora{'s' if horas != 1 else ''}"
    else:
        return f"há {dias} dia{'s' if dias != 1 else ''}"


# --- Suporte a PyInstaller (.exe) ---
def _resource_path(*parts: str) -> str:
    """Retorna caminho absoluto para recursos (templates/static/arquivos) em dev e no .exe."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, *parts)
    return os.path.join(os.path.abspath(os.path.dirname(__file__)), *parts)


def _exe_dir() -> str:
    """Pasta do executável quando congelado; em dev, pasta do projeto."""
    if getattr(sys, "frozen", False):
        return str(Path(sys.executable).resolve().parent)
    return os.path.abspath(os.path.dirname(__file__))

# Flask apontando para templates/static corretos no .exe
app = Flask(__name__, template_folder=_resource_path("templates"), static_folder=_resource_path("static"))

app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "sua_chave_secreta")

basedir = _exe_dir()  # ✅ precisa existir antes da rota /uploads

@app.route("/uploads/<path:filename>")
def uploads(filename):
    base_uploads = os.path.join(basedir, "static", "uploads")
    return send_from_directory(base_uploads, filename)


# === MÓDULOS ATIVADOS ===
# O cliente pediu para remover a área de 'Documentos' do sistema.
DOCUMENTOS_ATIVO = False
app.jinja_env.filters["time_ago"] = time_ago

# Banco de dados SQLite
# Banco de dados (SQLite por padrão; MySQL via variável de ambiente)
basedir = _exe_dir()
instance_dir = os.path.join(basedir, "instance")
os.makedirs(instance_dir, exist_ok=True)

# --- Logging de erros para facilitar diagnóstico (inclui 500 no /login) ---

try:
    os.makedirs(instance_dir, exist_ok=True)
    _log_file = os.path.join(instance_dir, "error.log")
    _handler = RotatingFileHandler(_log_file, maxBytes=2_000_000, backupCount=3, encoding="utf-8")
    _handler.setLevel(logging.DEBUG)
    _fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")
    _handler.setFormatter(_fmt)
    app.logger.setLevel(logging.DEBUG)
    app.logger.addHandler(_handler)

    # Captura também logs do werkzeug (requests + tracebacks)
    logging.getLogger("werkzeug").setLevel(logging.DEBUG)
    logging.getLogger("werkzeug").addHandler(_handler)
except Exception:
    pass

@app.errorhandler(Exception)
def _handle_unexpected_error(e):
    # Se for erro HTTP normal (404, 403, etc.), deixa o Flask responder normalmente
    if isinstance(e, HTTPException):
        return e

    # Aqui sim: erro real 500 (bug no código)
    try:
        app.logger.exception("Erro não tratado: %s", e)
        app.logger.debug(_tb.format_exc())
    except Exception:
        pass

    # Opcional: você pode renderizar um template 500 bonito
    return "Erro interno no servidor (500). Verifique o instance/error.log", 500

# Se estiver rodando como .exe, copiamos um banco inicial embalado (se existir) para a pasta persistente.
bundled_db = _resource_path("instance", "database.db")
if getattr(sys, "frozen", False) and os.path.exists(bundled_db):
    target_db = os.path.join(instance_dir, "database.db")
    if not os.path.exists(target_db):
        try:
            shutil.copy2(bundled_db, target_db)
        except Exception:
            # Se não conseguir copiar, segue usando o que tiver (ou criará ao iniciar).
            pass

# Mantemos db_path para compatibilidade (backup/exports)
db_path = os.path.join(instance_dir, "database.db")

def _get_database_uri() -> str:
    # 1) DATABASE_URL (recomendado) ou SQLALCHEMY_DATABASE_URI
    uri = (os.getenv("DATABASE_URL") or os.getenv("SQLALCHEMY_DATABASE_URI") or "").strip()
    if uri:
        return uri
    # 2) fallback: SQLite local
    return f"sqlite:///{db_path}"

app.config["SQLALCHEMY_DATABASE_URI"] = _normalize_sqlite_uri(_get_database_uri())
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

# Se o ambiente exigir MySQL (ex.: docker-compose.mysql.yml), trava caso alguém
# rode acidentalmente com SQLite.
if os.getenv("REQUIRE_MYSQL", "0").strip() == "1":
    _uri = (app.config.get("SQLALCHEMY_DATABASE_URI") or "").strip().lower()
    if not (_uri.startswith("mysql://") or _uri.startswith("mysql+pymysql://") or _uri.startswith("mysql+mysqlconnector://")):
        raise RuntimeError(
            "REQUIRE_MYSQL=1 está ativo, mas a URL do banco não é MySQL. "
            "Defina DATABASE_URL (ex.: mysql+pymysql://usuario:senha@host:3306/banco)."
        )

# Uploads de imagens (exames)
app.config['UPLOAD_FOLDER'] = os.path.join('static', 'img', 'exames')
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# Uploads de branding (logo/assinatura)
app.config['BRANDING_UPLOAD_FOLDER'] = os.path.join('static', 'uploads', 'branding')
os.makedirs(app.config['BRANDING_UPLOAD_FOLDER'], exist_ok=True)

# Uploads de assinatura/carimbo por usuário
app.config['USER_SIGNATURE_UPLOAD_FOLDER'] = os.path.join('static', 'uploads', 'assinaturas')
os.makedirs(app.config['USER_SIGNATURE_UPLOAD_FOLDER'], exist_ok=True)
app.config['BRANDING_ALLOWED_EXT'] = {'png', 'jpg', 'jpeg', 'webp'}

# Uploads de carimbo/assinatura INDIVIDUAL (por usuário)
app.config['CARIMBO_UPLOAD_FOLDER'] = os.path.join('static', 'uploads', 'carimbos')
os.makedirs(app.config['CARIMBO_UPLOAD_FOLDER'], exist_ok=True)
app.config['CARIMBO_ALLOWED_EXT'] = app.config.get('BRANDING_ALLOWED_EXT', {'png','jpg','jpeg','webp'})

def _allowed_carimbo_file(filename: str) -> bool:
    if not filename or '.' not in filename:
        return False
    ext = filename.rsplit('.', 1)[1].lower()
    return ext in app.config.get('CARIMBO_ALLOWED_EXT', set())

def _allowed_branding_file(filename: str) -> bool:
    if not filename or "." not in filename:
        return False
    ext = filename.rsplit(".", 1)[1].lower()
    return ext in app.config.get("BRANDING_ALLOWED_EXT", set())


class _ClinicaCfgFallback:
    """Fallback simples para templates quando o banco ainda não está pronto."""
    def __init__(self, nome: str = "Clínica de Fisioterapia", logo_path: str | None = None):
        self.nome = nome
        self.logo_path = logo_path


def get_clinica_config():
    """Retorna (e garante) a configuração da clínica (linha id=1).

    - Nunca quebra templates: em caso de erro, retorna um objeto fallback com .nome/.logo_path.
    - Expira a sessão para refletir mudanças recentes após salvar em /configuracoes.
    """
    try:
        try:
            db.session.expire_all()
        except Exception:
            pass

        cfg = ClinicaConfig.query.get(1)
        if not cfg:
            cfg = ClinicaConfig(id=1, nome="Clínica Viver Bem")
            db.session.add(cfg)
            db.session.commit()
        return cfg
    except Exception as e:
        # não deixa o template cair em cfg=None
        app.logger.exception("ERRO get_clinica_config: %s", e) if hasattr(app, "logger") else None
        return _ClinicaCfgFallback()


@app.context_processor
def inject_clinica_cfg():
    """Disponibiliza cfg em TODOS os templates."""
    try:
        return {"cfg": get_clinica_config()}
    except Exception as e:
        try:
            app.logger.exception("ERRO inject_clinica_cfg: %s", e)
        except Exception:
            pass
        return {"cfg": _ClinicaCfgFallback()}
# Inicialização DB e Migrate
db.init_app(app)
# Login
login_manager = LoginManager()
login_manager.login_view = "login"
login_manager.init_app(app)


@login_manager.user_loader
def load_user(user_id):
    return db.session.get(Usuario, int(user_id))



# --------- BOOTSTRAP: cria admin padrão se não existir ---------
def ensure_default_admin():
    """Garante um administrador padrão quando o banco estiver vazio.

    - Sempre garante que as tabelas existam (db.create_all()).
    - Cria admin padrão SOMENTE se não existir nenhum usuário.
    - Você pode desativar setando DISABLE_DEFAULT_ADMIN=1 no ambiente.
    """
    try:
        db.create_all()

        if os.getenv("DISABLE_DEFAULT_ADMIN", "0").strip() == "1":
            return

        # Se já existe qualquer usuário, não mexe
        if db.session.query(Usuario.id).first():
            return

        admin_email = os.getenv("ADMIN_EMAIL", "admin@clinica.com").strip().lower()
        admin_pass = os.getenv("ADMIN_PASSWORD", "admin123").strip()
        admin_nome = os.getenv("ADMIN_NAME", "Administrador").strip() or "Administrador"

        admin = Usuario(nome=admin_nome, email=admin_email, role="administrador")
        admin.set_senha(admin_pass)
        db.session.add(admin)
        db.session.commit()
        print(f"✅ Admin padrão criado: {admin_email} / {admin_pass}")
    except Exception as e:
        # Não quebra a inicialização por causa do bootstrap
        print(f"⚠️ Não foi possível garantir admin padrão automaticamente: {e}")
# --------- BOOTSTRAP: garante colunas novas no SQLite (migração leve) ---------

with app.app_context():
    ensure_default_admin()

@app.route("/admin/apagar-dados", methods=["POST"])
@login_required
def apagar_dados_sistema():
    # Somente admin
    if getattr(current_user, "role_norm", "") != "administrador":
        flash("Acesso negado.", "danger")
        return redirect(url_for("dashboard"))

    try:
        # Apaga tudo mantendo o(s) admin(s)
        # (ajuste o nome das tabelas se o seu model usar outro nome)
        for table in reversed(db.metadata.sorted_tables):
            # Mantém a tabela de usuários (para não apagar o admin)
            if table.name.lower() in ["usuario", "usuarios", "users"]:
                continue
            db.session.execute(table.delete())

        db.session.commit()
        flash("✅ Todos os dados do sistema foram apagados com sucesso.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"❌ Erro ao apagar dados: {e}", "danger")

    # Volta para Configurações (onde está o botão)
    return redirect(url_for("configuracoes"))


@app.before_request
def exigir_login_global():
    """Força autenticação em todo o sistema (exceto login/recuperação e arquivos estáticos)."""
    if request.endpoint is None:
        return

    # ✅ endpoints públicos (não exigem login)
    publicos = {
    "login",
    "index",
}


    if request.endpoint in publicos:
        return

    # arquivos estáticos (css/js/img)
    if request.endpoint.startswith("static"):
        return

    if not current_user.is_authenticated:
        return redirect(url_for("login", next=request.path))

# --------- Controle de Acesso por Perfil ---------
def role_required(roles):
    """
    Decorator de autorização por perfil (role).

    Aceita sinônimos para evitar inconsistências no banco/rotas:
    - admin <-> administrador
    - recepcao <-> recepcionista
    - fisio <-> fisioterapeuta
    """
    def _norm_role(r: str) -> str:
        if not r:
            return ""
        r = str(r).strip().lower()
        mapa = {
            "admin": "administrador",
            "administrador": "administrador",
            "recepcao": "recepcionista",
            "recepção": "recepcionista",
            "recepcionista": "recepcionista",
            "fisio": "fisioterapeuta",
            "fisioterapeuta": "fisioterapeuta",
            "instrutor_pilates": "instrutor_pilates",
            "instrutor de pilates": "instrutor_pilates",
            "instrutor": "instrutor_pilates",
        }
        return mapa.get(r, r)

    roles_norm = {_norm_role(r) for r in roles}

    def wrapper(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                flash("Faça login para continuar.", "warning")
                return redirect(url_for("login"))

            user_role = _norm_role(getattr(current_user, "role", ""))

            if user_role not in roles_norm:
                flash("Você não tem permissão para acessar essa página.", "danger")
                return redirect(url_for("dashboard"))

            return f(*args, **kwargs)

        return decorated_function



    return wrapper

# --- garante now() nos templates ---
@app.context_processor
def inject_now():
    return {"now": datetime.now}


# =========================
# Página de lembretes 24h (WhatsApp)
# =========================
@app.route("/lembretes/whatsapp")
@login_required
@role_required(["administrador", "admin", "recepcionista", "recepcao", "fisioterapeuta", "fisio", "instrutor_pilates"])
def lembretes_whatsapp():
    """Lista agendamentos dentro de uma janela de ~24h e gera link wa.me para envio manual."""
    agora = datetime.now()

    # Janela (tolerância) para "faltando 24h"
    janela_ini = agora + timedelta(hours=23, minutes=50)
    janela_fim = agora + timedelta(hours=24, minutes=10)

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    q = Agendamento.query.join(Paciente).filter(
        Agendamento.data_consulta >= janela_ini,
        Agendamento.data_consulta <= janela_fim
    )

    # Se for fisio/instrutor, mostra apenas os próprios
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        q = q.filter(Agendamento.profissional_id == current_user.id)

    ags = q.order_by(Agendamento.data_consulta.asc()).all()

    itens = []
    for ag in ags:
        paciente = ag.paciente
        dt = ag.data_consulta

        data_fmt = dt.strftime("%d/%m/%Y")
        hora_fmt = dt.strftime("%H:%M")

        msg = (
            f"Olá {paciente.nome}, tudo bem? 😊\n\n"
            f"Lembrete: você tem atendimento agendado para amanhã.\n"
            f"📅 Data: {data_fmt}\n"
            f"🕒 Horário: {hora_fmt}\n\n"
            f"Se precisar remarcar, responda por aqui."
        )

        tel = getattr(paciente, "telefone", "") or ""
        wa = _wa_link(tel, msg)

        itens.append({
            "paciente_nome": paciente.nome,
            "paciente_tel": tel,
            "data_fmt": data_fmt,
            "hora_fmt": hora_fmt,
            "wa": wa
        })

    return render_template(
        "lembretes_whatsapp.html",
        itens=itens,
        janela_ini=janela_ini,
        janela_fim=janela_fim,
    )



def paciente_permitido(paciente: Paciente) -> bool:
    """Controle simples: fisioterapeuta só acessa pacientes atribuídos a ele."""
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        return getattr(paciente, "profissional_id", None) == current_user.id
    return True

@app.post("/api/agendamentos/remarcar")
@login_required
@role_required(["administrador", "recepcionista", "fisioterapeuta", "instrutor_pilates"])
def api_agendamento_remarcar():
    data = request.get_json(silent=True) or {}
    ag_id = data.get("id")
    start = (data.get("start") or "").strip()
    end = (data.get("end") or "").strip()

    if not ag_id or not start:
        return jsonify(ok=False, message="Dados inválidos."), 400

    ag = Agendamento.query.get(int(ag_id))
    if not ag:
        return jsonify(ok=False, message="Agendamento não encontrado."), 404

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    # fisio/pilates só mexe na própria agenda
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and ag.profissional_id != current_user.id:
        return jsonify(ok=False, message="Sem permissão para alterar este agendamento."), 403

    try:
        new_start = datetime.fromisoformat(start.replace("Z", "+00:00")).replace(tzinfo=None)
        new_end = None
        if end:
            new_end = datetime.fromisoformat(end.replace("Z", "+00:00")).replace(tzinfo=None)
    except Exception:
        return jsonify(ok=False, message="Data inválida."), 400

    ag.data_consulta = new_start

    # se o resize enviou end, salva duração
    if new_end and new_end > new_start:
        ag.data_fim = new_end
        ag.duracao_min = int((new_end - new_start).total_seconds() // 60)
    else:
        ag.data_fim = None  # volta a usar duracao_min padrão

    db.session.commit()
    return jsonify(ok=True)


# --------- Auditoria ---------
def registrar_log(modulo: str, acao: str, detalhe: str = ""):
    """Registra ações críticas (apenas admin enxerga no módulo Auditoria)."""
    try:
        usuario_nome = None
        if current_user and getattr(current_user, "is_authenticated", False):
            usuario_nome = f"{getattr(current_user, 'nome', '')} ({getattr(current_user, 'email', '')})"
        log = AuditoriaLog(
            usuario=usuario_nome,
            modulo=str(modulo)[:60],
            acao=str(acao)[:60],
            detalhe=(detalhe or "")
        )
        db.session.add(log)
        db.session.commit()
    except Exception:
        db.session.rollback()





def current_user_role_label() -> str:
    """Retorna o perfil do usuário logado em formato amigável."""
    role = (getattr(current_user, "role_norm", None) or getattr(current_user, "role", "") or "").strip()
    return role.title() if role else "Usuário"

# --------- PDF (com logo/assinatura) ---------
def gerar_pdf_texto(
    titulo: str,
    linhas: List[str],
    *,
    cfg=None,
    solicitante_nome: Optional[str] = None,
    solicitante_funcao: Optional[str] = None,
    assinatura_linha: Optional[str] = None,  # compatibilidade
) -> BytesIO:
    """Gera um PDF ABNT (A4, margens 3/2/3/2) com cabeçalho em todas as páginas e carimbo apenas na última.

    - Cabeçalho (todas as páginas): logo (esquerda), nome da clínica centralizado e linha separadora.
    - Conteúdo com quebra automática por largura real (Paragraph).
    - Rodapé (somente última página): "Emitido em ..." + bloco [ CARIMBO / ASSINATURA ] com imagem + linha + cargo.
    - Remove duplicidade de título quando o corpo já traz um título específico (ex.: "DECLARAÇÃO DE COMPARECIMENTO").
    """

    buffer = BytesIO()
    c = canvas.Canvas(buffer, pagesize=A4)
    page_w, page_h = A4

    # --- ABNT ---
    M_LEFT = 3 * cm
    M_RIGHT = 2 * cm
    M_TOP = 3 * cm
    M_BOTTOM = 2 * cm
    usable_w = page_w - M_LEFT - M_RIGHT

    # Resolve config
    assinatura_cfg = getattr(cfg, "assinatura_path", None) if cfg is not None else None
    assinatura_user = getattr(current_user, "assinatura_path", None)
    assinatura_path = assinatura_cfg or assinatura_user

    # Nome/Função
    nome = (solicitante_nome or "").strip() or None
    funcao = (solicitante_funcao or "").strip() or None

    # compatibilidade (se alguém ainda passar "assinatura_linha" tipo "Nome - Função")
    if (not nome and not funcao) and assinatura_linha:
        assinatura_linha = assinatura_linha.strip()
        if " - " in assinatura_linha:
            a, b = assinatura_linha.split(" - ", 1)
            nome = a.strip() or None
            funcao = b.strip() or None
        else:
            nome = assinatura_linha or None

    if nome and funcao and nome.lower() == funcao.lower():
        nome = None

    # --- Styles ---
    styles = getSampleStyleSheet()
    style_body = ParagraphStyle(
        "BodyABNT",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=12,
        leading=15,
        spaceAfter=10,
    )
    style_title = ParagraphStyle(
        "TitleABNT",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=18,
        spaceAfter=12,
    )
    style_subtitle = ParagraphStyle(
        "SubtitleABNT",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=15,
        spaceAfter=12,
    )

    # --- Remove duplicidade de títulos ---
    body_lines = ["" if l is None else str(l) for l in (linhas or [])]
    first_nonempty_idx = next((i for i, l in enumerate(body_lines) if l.strip()), None)
    if first_nonempty_idx is not None:
        first_line = body_lines[first_nonempty_idx].strip()
        # se o primeiro conteúdo for um "título específico" (geralmente em caixa alta), usa ele como título único
        if len(first_line) <= 80 and first_line.upper() == first_line and any(ch.isalpha() for ch in first_line):
            titulo = first_line
            body_lines.pop(first_nonempty_idx)
    # se o corpo repetir exatamente o título (ou vice-versa), remove a repetição
    body_lines = [l for l in body_lines if l.strip().lower() != (titulo or "").strip().lower()]

    # --- Header / paging ---
    def start_page() -> float:
        _draw_header_logo(c, cfg, margin_left=M_LEFT, margin_right=M_RIGHT, margin_top=M_TOP)
        return page_h - (M_TOP + 1.6 * cm)  # abaixo da linha do cabeçalho

    y = start_page()

    def new_page():
        nonlocal y
        c.showPage()
        y = start_page()

    def ensure_space(required_h_pt: float):
        nonlocal y
        if (y - required_h_pt) < M_BOTTOM:
            new_page()

    # --- Title (único) ---
    if (titulo or "").strip():
        p = Paragraph((titulo or "").strip(), style_title)
        w, h = p.wrap(usable_w, page_h)
        ensure_space(h)
        p.drawOn(c, M_LEFT, y - h)
        y -= h + 4

    # --- Body ---
    for raw in body_lines:
        if raw is None:
            raw = ""
        if str(raw).strip() == "":
            # parágrafo em branco
            y -= 10
            if y < M_BOTTOM + 20:
                new_page()
            continue

        # preserva quebras do usuário
        for part in str(raw).splitlines():
            p = Paragraph(part.replace("\t", "    "), style_body)
            w, h = p.wrap(usable_w, page_h)
            ensure_space(h)
            p.drawOn(c, M_LEFT, y - h)
            y -= h



    # --- Linha para assinatura do(a) paciente (somente TCLE) ---
    if (titulo or "").strip().upper().startswith("TERMO DE CONSENTIMENTO"):
        # Garante espaço para a linha do paciente + rodapé
        sig_block_h = 2.2 * cm
        ensure_space(sig_block_h + (3.5 * cm))

        line_y = y - 0.8 * cm
        line_w = 11.0 * cm
        x0 = M_LEFT
        c.setStrokeColor(colors.black)
        c.setLineWidth(1)
        c.line(x0, line_y, x0 + line_w, line_y)

        c.setFont("Helvetica", 10)
        c.drawString(x0, line_y - 0.55 * cm, "Assinatura do(a) paciente")

        y = line_y - 1.1 * cm
    # --- Footer (somente última página) ---
    # reserva espaço para o rodapé
    footer_reserved = 3.5 * cm
    if y < (M_BOTTOM + footer_reserved):
        new_page()

    c.setFont("Helvetica", 8)
    c.setFillColor(colors.grey)
    c.drawString(M_LEFT, 1.2 * cm, f"Emitido em {_br_datetime_now()}")
    # "Gerado por" à direita (quando disponível)
    if nome:
        c.drawRightString(page_w - M_RIGHT, 1.2 * cm, f"Gerado por: {nome}")
    c.setFillColor(colors.black)

    cargo = (funcao or "").strip()
    draw_footer_stamp_block_right(
        c,
        cargo=cargo,
        assinatura_path=assinatura_path,
        margin_right=M_RIGHT,
        margin_bottom=M_BOTTOM,
    )

    c.save()
    buffer.seek(0)
    return buffer


def _pdf_draw_header_footer(cnv, doc, *, cfg=None, solicitante_nome=None, solicitante_funcao=None):
    """
    Desenha cabeçalho/rodapé padronizado (logo + nome da clínica + linha + solicitante/função + data).
    """
    try:
        # Fallback: se cfg não vier, tenta buscar do banco
        if cfg is None:
            try:
                from models import ClinicaConfig
                cfg = ClinicaConfig.query.first()
            except Exception:
                cfg = None

        largura, altura = A4
        margem_x = 1.6 * cm

        # --- Cabeçalho (logo + nome) ---
        y_topo = altura - 1.6 * cm
        logo_path = getattr(cfg, "logo_path", None) if cfg is not None else None
        nome_clinica = getattr(cfg, "nome", None) if cfg is not None else None

        # Logo
        logo_w = 0
        try:
            if logo_path:
                abs_logo = os.path.join(basedir, logo_path) if not os.path.isabs(logo_path) else logo_path
                if os.path.exists(abs_logo):
                    img = ImageReader(abs_logo)
                    h = 1.6 * cm
                    iw, ih = img.getSize()
                    w = (iw / ih) * h if ih else 0
                    cnv.drawImage(img, margem_x, y_topo - h, width=w, height=h, mask="auto")
                    logo_w = w + 0.5 * cm
        except Exception:
            logo_w = 0

        # Nome da clínica CENTRALIZADO (igual seu exemplo)
        if nome_clinica:
            cnv.setFont("Helvetica-Bold", 14)
            cnv.drawCentredString(largura / 2, y_topo - 0.35 * cm, str(nome_clinica))

        # Linha separadora
        cnv.setLineWidth(0.6)
        cnv.setStrokeColorRGB(0.2, 0.2, 0.2)
        cnv.line(margem_x, y_topo - 2.0 * cm, largura - margem_x, y_topo - 2.0 * cm)

        # --- Rodapé (solicitante/função + data) ---
        nome = (solicitante_nome or "").strip() or None

        cnv.setFont("Helvetica", 8.8)
        y = 1.35 * cm
        cnv.drawString(margem_x, y, datetime.now().strftime("Emitido em %d/%m/%Y às %H:%M"))

        cnv.setFont("Helvetica", 9.2)
        y2 = 1.65 * cm
        if nome:
            cnv.drawRightString(largura - margem_x, y2, f"Gerado por: {nome}")

    except Exception:
        # não quebra geração de PDF por branding
        pass

def registrar_evolucao_atendimento(atendimento: Atendimento, texto: str) -> bool:
    """Registra uma evolução vinculada ao atendimento (sem duplicar).

    Retorna True se salvou algo novo.
    """
    texto = (texto or "").strip()
    if not texto:
        return False

    # Data da sessão = data_inicio do atendimento (se existir)
    data_ev = (atendimento.data_inicio.date() if getattr(atendimento, "data_inicio", None) else date.today())

    # Evita duplicar a mesma evolução para o mesmo atendimento
    existe = (
        Evolucao.query
        .filter(Evolucao.atendimento_id == atendimento.id, Evolucao.descricao == texto)
        .first()
    )
    if existe:
        return False

    ev = Evolucao(
        paciente_id=atendimento.paciente_id,
        atendimento_id=atendimento.id,
        data=data_ev,
        descricao=texto,
        criado_em=datetime.utcnow(),
    )
    db.session.add(ev)
    return True




@app.route("/configuracoes/minha-assinatura", methods=["GET", "POST"])
@login_required
def minha_assinatura():
    """Tela para cada usuário enviar seu próprio carimbo/assinatura (usado nos PDFs gerados por ele).

    - Salva o caminho em Usuario.assinatura_path
    - Arquivo fica em static/uploads/assinaturas/
    """
    if request.method == "POST":
        acao = (request.form.get("acao") or "").strip().lower()

        if acao == "remover":
            try:
                current_user.assinatura_path = None
                db.session.commit()
                flash("Assinatura/carimbo removido com sucesso.", "success")
            except Exception:
                db.session.rollback()
                flash("Não foi possível remover a assinatura.", "danger")
            return redirect(url_for("minha_assinatura"))

        arquivo = request.files.get("assinatura")
        if not arquivo or not arquivo.filename:
            flash("Selecione um arquivo para enviar.", "warning")
            return redirect(url_for("minha_assinatura"))

        if not _allowed_branding_file(arquivo.filename):
            flash("Formato inválido. Use PNG/JPG/JPEG/WEBP.", "danger")
            return redirect(url_for("minha_assinatura"))

        fname = secure_filename(arquivo.filename)
        _, ext = os.path.splitext(fname)
        fname = f"assinatura_user_{current_user.id}_{int(datetime.now().timestamp())}{ext.lower()}"
        save_path = os.path.join(app.config['USER_SIGNATURE_UPLOAD_FOLDER'], fname)

        try:
            abs_save = os.path.join(basedir, save_path)
            os.makedirs(os.path.dirname(abs_save), exist_ok=True)
            arquivo.save(abs_save)

            current_user.assinatura_path = save_path
            db.session.commit()
            flash("Assinatura/carimbo atualizado com sucesso!", "success")
        except Exception:
            db.session.rollback()
            flash("Erro ao salvar a assinatura. Tente novamente.", "danger")

        return redirect(url_for("minha_assinatura"))

    return render_template("minha_assinatura.html", cfg=get_clinica_config())

""" ==================== ROTAS ==================== """

# --- Trocar Senha ---
@app.route("/trocar_senha", methods=["GET", "POST"])
@login_required
def trocar_senha():
    if request.method == "POST":
        senha_atual = request.form.get("senha_atual")
        nova_senha = request.form.get("nova_senha")
        confirmar_senha = request.form.get("confirmar_senha")

        # Verifica senha atual
        if not current_user.check_senha(senha_atual):
            flash("A senha atual está incorreta.", "danger")
            return redirect(url_for("trocar_senha"))

        # Verifica confirmação
        if nova_senha != confirmar_senha:
            flash("A nova senha e a confirmação não coincidem.", "danger")
            return redirect(url_for("trocar_senha"))

        # Atualiza senha
        current_user.set_senha(nova_senha)
        db.session.commit()

        flash("Senha atualizada com sucesso!", "success")
        return redirect(url_for("dashboard"))

    return render_template("trocar_senha.html")


# --- Usuários (exemplo de listagem administrativa) ---
@app.route("/usuarios")
@login_required
@role_required(["administrador"])
def listar_usuarios():
    usuarios = Usuario.query.all()
    return render_template("listar.html", usuarios=usuarios)


# --- Configurações (somente administrador) ---
@app.route("/configuracoes", methods=["GET", "POST"])
@login_required
@role_required(["administrador"])
def configuracoes():
    cfg = get_clinica_config()
    doc_modelos = DocumentoModelo.query.order_by(DocumentoModelo.tipo.asc(), DocumentoModelo.nome.asc()).all()

    if request.method == "POST":
        acao = (request.form.get("acao") or "").strip().lower()

        # =======================
        # 1) PERSONALIZAÇÃO (PDF)
        # =======================
        if acao == "branding":
            cfg.nome = (request.form.get("clinica_nome") or cfg.nome or "").strip() or cfg.nome
            cfg.telefone = (request.form.get("clinica_telefone") or "").strip()
            cfg.email = (request.form.get("clinica_email") or "").strip()
            cfg.endereco = (request.form.get("clinica_endereco") or "").strip()

            # Upload logo
            logo = request.files.get("logo")
            if logo and logo.filename:
                if not _allowed_branding_file(logo.filename):
                    flash("Formato de logo inválido. Use PNG/JPG/JPEG/WEBP.", "danger")
                    return redirect(url_for("configuracoes"))
                fname = secure_filename(logo.filename)
                _, ext = os.path.splitext(fname)
                fname = f"logo_{int(datetime.now().timestamp())}{ext.lower()}"
                save_path = os.path.join(app.config['BRANDING_UPLOAD_FOLDER'], fname)
                logo.save(os.path.join(basedir, save_path))
                cfg.logo_path = save_path

            # Upload assinatura
            assinatura = request.files.get("assinatura")
            if assinatura and assinatura.filename:
                if not _allowed_branding_file(assinatura.filename):
                    flash("Formato de assinatura inválido. Use PNG/JPG/JPEG/WEBP.", "danger")
                    return redirect(url_for("configuracoes"))
                fname = secure_filename(assinatura.filename)
                _, ext = os.path.splitext(fname)
                fname = f"assinatura_{int(datetime.now().timestamp())}{ext.lower()}"
                save_path = os.path.join(app.config['BRANDING_UPLOAD_FOLDER'], fname)
                assinatura.save(os.path.join(basedir, save_path))
                cfg.assinatura_path = save_path

            # Remoções (checkbox)
            if request.form.get("remover_logo") == "1":
                cfg.logo_path = None
            if request.form.get("remover_assinatura") == "1":
                cfg.assinatura_path = None

            try:
                db.session.commit()
                flash("Configurações de PDF salvas com sucesso!", "success")
            except Exception:
                db.session.rollback()
                flash("Não foi possível salvar as configurações de PDF.", "danger")

            return redirect(url_for("configuracoes"))

        # =======================
        # 2) CONFIG. PACIENTES
        # =======================
        if acao == "pacientes":
            cfg.paciente_email_obrigatorio = True if request.form.get("paciente_email_obrigatorio") == "1" else False
            cfg.paciente_telefone_obrigatorio = True if request.form.get("paciente_telefone_obrigatorio") == "1" else False

            try:
                db.session.commit()
                flash("Configurações de pacientes salvas!", "success")
            except Exception:
                db.session.rollback()
                flash("Não foi possível salvar as configurações de pacientes.", "danger")
            return redirect(url_for("configuracoes"))

        # =======================
        # 3) CONFIG. AGENDAMENTOS
        # =======================
        if acao == "agendamentos":
            abertura = (request.form.get("agendamento_abertura") or "").strip()
            fechamento = (request.form.get("agendamento_fechamento") or "").strip()

            # valida HH:MM
            if abertura and not _parse_hhmm(abertura):
                flash("Horário de abertura inválido.", "danger")
                return redirect(url_for("configuracoes"))
            if fechamento and not _parse_hhmm(fechamento):
                flash("Horário de fechamento inválido.", "danger")
                return redirect(url_for("configuracoes"))

            cfg.agendamento_abertura = abertura or cfg.agendamento_abertura or "08:00"
            cfg.agendamento_fechamento = fechamento or cfg.agendamento_fechamento or "18:00"
            cfg.agendamento_lembrete_whatsapp = True if request.form.get("agendamento_lembrete_whatsapp") == "1" else False

            try:
                db.session.commit()
                flash("Configurações de agendamentos salvas!", "success")
            except Exception:
                db.session.rollback()
                flash("Não foi possível salvar as configurações de agendamentos.", "danger")

            return redirect(url_for("configuracoes"))

        flash("Ação inválida.", "warning")
        return redirect(url_for("configuracoes"))

    return render_template("configuracoes.html", cfg=cfg, doc_modelos=doc_modelos)






# ==============================
# Backup + Limpeza de dados (admin)
# ==============================
def _is_mysql_uri(uri: str) -> bool:
    u = (uri or "").lower()
    return u.startswith("mysql://") or u.startswith("mysql+pymysql://") or u.startswith("mysql+mysqlconnector://")

def _backup_dir() -> str:
    p = os.path.join(basedir, "backups")
    os.makedirs(p, exist_ok=True)
    return p

def _run_cmd(cmd_list: list[str]) -> None:
    # executa sem abrir janela no Windows (quando empacotado)
    kwargs = {}
    if os.name == "nt":
        kwargs["creationflags"] = 0x08000000  # CREATE_NO_WINDOW
    subprocess.run(cmd_list, check=True, **kwargs)

def _backup_sqlite() -> str:
    if not os.path.exists(db_path):
        raise FileNotFoundError("Arquivo do SQLite não encontrado.")
    nome = f"sistema_clinica_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
    out = os.path.join(_backup_dir(), nome)
    # copia o arquivo do banco (backup simples)
    shutil.copy2(db_path, out)
    return out

def _parse_mysql_uri(uri: str) -> dict:
    # Aceita mysql+pymysql://user:pass@host:3306/dbname
    p = urlparse(uri)
    return {
        "user": unquote(p.username or ""),
        "password": unquote(p.password or ""),
        "host": p.hostname or "127.0.0.1",
        "port": str(p.port or 3306),
        "db": (p.path or "").lstrip("/"),
    }

def _backup_mysql() -> str:
    uri = app.config.get("SQLALCHEMY_DATABASE_URI")
    info = _parse_mysql_uri(uri)
    if not info["db"]:
        raise RuntimeError("DATABASE_URL/MySQL inválido (sem nome do banco).")

    mysqldump = os.getenv("MYSQLDUMP_PATH", "mysqldump")
    nome = f"sistema_clinica_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.sql"
    out = os.path.join(_backup_dir(), nome)

    # dica: evite expor senha no log/console
    # mysqldump --user=... --password=... --host=... --port=... db > out
    cmd = [
        mysqldump,
        f"--user={info['user']}",
        f"--password={info['password']}",
        f"--host={info['host']}",
        f"--port={info['port']}",
        "--routines",
        "--events",
        "--single-transaction",
        info["db"],
    ]
    # redirecionamento para arquivo
    with open(out, "wb") as f:
        kwargs = {"stdout": f}
        if os.name == "nt":
            kwargs["creationflags"] = 0x08000000
        subprocess.run(cmd, check=True, **kwargs)
    return out

def _backup_now() -> str:
    uri = app.config.get("SQLALCHEMY_DATABASE_URI", "")
    if _is_mysql_uri(uri):
        return _backup_mysql()
    return _backup_sqlite()

def _auto_backup_if_needed():
    """Faz 1 backup por dia (quando o servidor inicia)."""
    if os.getenv("AUTO_BACKUP", "0").strip() != "1":
        return
    stamp_file = os.path.join(_backup_dir(), ".last_auto_backup")
    now = datetime.now()
    last = None
    try:
        if os.path.exists(stamp_file):
            txt = open(stamp_file, "r", encoding="utf-8").read().strip()
            if txt:
                last = datetime.fromisoformat(txt)
    except Exception:
        last = None

    if (last is None) or ((now - last).total_seconds() >= 24 * 3600):
        try:
            _backup_now()
            with open(stamp_file, "w", encoding="utf-8") as f:
                f.write(now.isoformat())
        except Exception as e:
            print(f"⚠️ Auto-backup falhou: {e}")

def _purge_operational_data():
    """Apaga dados gerados no sistema (mantém usuários e configurações)."""
    # Ordem importa por FK. Ajuste se você adicionou novas tabelas.
    tabelas = [
        "evolucao",
        "exame",
        "avaliacao_completa",
        "atendimento",
        "agendamento",
        "lancamento_financeiro",
        "auditoria_log",
    ]
    # Tentamos apagar via SQL direto para não depender do modelo.
    for t in tabelas:
        try:
            db.session.execute(text(f"DELETE FROM {t};"))
        except Exception:
            # tabela pode não existir (dependendo da versão)
            db.session.rollback()
    db.session.commit()

# --- Backup: exportar banco (admin) ---
@app.route("/configuracoes/exportar-banco", methods=["GET"])
@login_required
@role_required(["administrador"])
def exportar_banco():
    try:
        backup_path = _backup_now()
    except Exception as e:
        flash(f"Não foi possível gerar o backup: {e}", "danger")
        return redirect(url_for("configuracoes"))

    nome = os.path.basename(backup_path)
    return send_file(backup_path, as_attachment=True, download_name=nome, mimetype="application/octet-stream")

@app.route("/configuracoes/limpar-dados", methods=["GET", "POST"])
@login_required
@role_required(["administrador"])
def limpar_dados():
    """Página para apagar dados gerados no sistema (mantém usuários/config)."""
    if request.method == "POST":
        senha_admin = request.form.get("senha_admin") or ""
        if not current_user.check_senha(senha_admin):
            flash("Senha do administrador incorreta.", "danger")
            return redirect(url_for("limpar_dados"))

        confirm = (request.form.get("confirmar") or "").strip().lower()
        if confirm != "APAGAR".lower():
            flash("Digite APAGAR para confirmar.", "warning")
            return redirect(url_for("limpar_dados"))

        try:
            _purge_operational_data()
            flash("Dados apagados com sucesso.", "success")
        except Exception as e:
            db.session.rollback()
            flash(f"Não foi possível apagar os dados: {e}", "danger")

        return redirect(url_for("configuracoes"))

    return render_template("limpar_dados.html")


# --- Modelos de Documentos (admin) ---
@app.route("/configuracoes/modelos-documentos/novo", methods=["GET", "POST"])
@login_required
@role_required(["administrador"])
def modelos_documentos_novo():
    if request.method == "POST":
        nome = (request.form.get("nome") or "").strip()
        tipo = (request.form.get("tipo") or "").strip().lower()
        titulo = (request.form.get("titulo") or "").strip()
        corpo = (request.form.get("corpo") or "").strip()
        ativo = True if request.form.get("ativo") == "1" else False

        if not nome or not tipo or not titulo:
            flash("Preencha Nome, Tipo e Título.", "danger")
            return redirect(url_for("modelos_documentos_novo"))

        m = DocumentoModelo(nome=nome, tipo=tipo, titulo=titulo, corpo=corpo, ativo=ativo)
        db.session.add(m)
        db.session.commit()
        flash("Modelo criado!", "success")
        return redirect(url_for("configuracoes"))

    return render_template("modelo_documento_form.html", modo="novo", modelo=None)

@app.route("/configuracoes/modelos-documentos/editar/<int:modelo_id>", methods=["GET", "POST"])
@login_required
@role_required(["administrador"])
def modelos_documentos_editar(modelo_id):
    modelo = DocumentoModelo.query.get_or_404(modelo_id)

    if request.method == "POST":
        modelo.nome = (request.form.get("nome") or "").strip()
        modelo.tipo = (request.form.get("tipo") or "").strip().lower()
        modelo.titulo = (request.form.get("titulo") or "").strip()
        modelo.corpo = (request.form.get("corpo") or "").strip()
        modelo.ativo = True if request.form.get("ativo") == "1" else False

        if not modelo.nome or not modelo.tipo or not modelo.titulo:
            flash("Preencha Nome, Tipo e Título.", "danger")
            return redirect(url_for("modelos_documentos_editar", modelo_id=modelo.id))

        db.session.commit()
        flash("Modelo atualizado!", "success")
        return redirect(url_for("configuracoes"))

    return render_template("modelo_documento_form.html", modo="editar", modelo=modelo)

@app.route("/configuracoes/modelos-documentos/excluir/<int:modelo_id>", methods=["POST"])
@login_required
@role_required(["administrador"])
def modelos_documentos_excluir(modelo_id):
    modelo = DocumentoModelo.query.get_or_404(modelo_id)
    db.session.delete(modelo)
    db.session.commit()
    flash("Modelo excluído!", "success")
    return redirect(url_for("configuracoes"))



# Lista usuários (atalho dentro de configurações)
@app.route("/configuracoes/usuarios")
@login_required
@role_required(["administrador"])
def usuarios():
    usuarios = Usuario.query.all()
    return render_template("listar.html", usuarios=usuarios)


# Cadastro de novo usuário (admin)
@app.route("/configuracoes/usuarios/novo", methods=["GET", "POST"])
@login_required
@role_required(["administrador"])
def novo_usuario():
    if request.method == "POST":
        nome = (request.form.get("nome") or "").strip()
        email = (request.form.get("email") or "").strip().lower()
        role = (request.form.get("role") or "recepcionista").strip().lower()
        senha = (request.form.get("senha") or "").strip()

        # validações
        if not nome or not email or not senha:
            flash("Preencha Nome, E-mail e Senha.", "danger")
            return redirect(url_for("novo_usuario"))

        # valida duplicidade
        if Usuario.query.filter(db.func.lower(Usuario.email) == email).first():
            flash("Já existe um usuário com esse e-mail (login).", "warning")
            return redirect(url_for("novo_usuario"))

        novo = Usuario(nome=nome, email=email, role=role)
        novo.set_senha(senha)  # gera senha_hash

        try:
            db.session.add(novo)
            db.session.commit()
            flash("Usuário cadastrado com sucesso! O login dele é o e-mail.", "success")
            return redirect(url_for("usuarios"))
        except IntegrityError:
            db.session.rollback()
            flash("Erro ao salvar usuário. Verifique se o e-mail já existe.", "danger")
            return redirect(url_for("novo_usuario"))

    return render_template("novo_usuario.html")

# Editar usuário (admin)
@app.route("/configuracoes/usuarios/editar/<int:user_id>", methods=["GET", "POST"])
@login_required
@role_required(["administrador"])
def editar_usuario(user_id):
    user = Usuario.query.get_or_404(user_id)

    if request.method == "POST":
        user.nome = request.form.get("nome", "").strip()
        user.email = request.form.get("email", "").strip()
        user.role = request.form.get("role", "").strip()

        nova_senha = request.form.get("senha", "").strip()
        if nova_senha:
            user.set_senha(nova_senha)

        try:
            db.session.commit()
            flash("Usuário atualizado com sucesso!", "success")
            return redirect(url_for("usuarios"))
        except IntegrityError:
            db.session.rollback()
            flash("Já existe um usuário com este e-mail.", "danger")

    return render_template("editar_usuario.html", usuario=user)

# Excluir usuário (admin)
@app.route("/configuracoes/usuarios/excluir/<int:user_id>")
@login_required
@role_required(["administrador"])
def excluir_usuario(user_id):
    user = Usuario.query.get(user_id)
    if user:
        db.session.delete(user)
        db.session.commit()
        flash("Usuário excluído!", "success")
    return redirect(url_for("usuarios"))


# ----------- LOGIN -----------

@app.route("/")
def index():
    # Página inicial -> login (você pode mudar para dashboard se preferir)
    return redirect(url_for("login"))

@app.route("/login", methods=["GET", "POST"])
def login():
    # Se já estiver logado, vai direto pro dashboard
    if current_user.is_authenticated:
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        email = (request.form.get("email") or "").strip().lower()
        senha = request.form.get("senha") or ""

        usuario = Usuario.query.filter_by(email=email).first()
        if usuario and usuario.check_senha(senha):
            login_user(usuario)
            proximo = request.args.get("next")
            return redirect(proximo or url_for("dashboard"))

        flash("E-mail ou senha inválidos.", "danger")

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    flash("Você saiu do sistema.", "info")
    return redirect(url_for("login"))


# --- Dashboard ---
@app.route("/dashboard")
@login_required
def dashboard():
    """Início: agenda (calendário)"""
    hoje = date.today()

    # filtros
    data_raw = (request.args.get("data") or hoje.strftime("%Y-%m-%d")).strip()
    try:
        data_ref = date.fromisoformat(data_raw)
    except Exception:
        data_ref = hoje

    prof_raw = (request.args.get("profissional_id") or "").strip()
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    # lista de fisioterapeutas (para selects)
    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()

    # se for fisio OU instrutor de pilates, força visualizar só o próprio
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        profissional_id = current_user.id
    else:
        profissional_id = int(prof_raw) if prof_raw.isdigit() else None

    # agendamentos do dia (lista)
    inicio = datetime.combine(data_ref, datetime.min.time())
    fim = datetime.combine(data_ref, datetime.max.time())

    q = Agendamento.query.join(Paciente)
    if profissional_id:
        q = q.filter(Agendamento.profissional_id == profissional_id)

    agendamentos_dia = q.filter(
        Agendamento.data_consulta >= inicio,
        Agendamento.data_consulta <= fim
    ).order_by(Agendamento.data_consulta.asc()).all()

    # para lançamento rápido de pagamentos no início (recepção/admin)
    pode_lancar_pagamento = role in ["administrador", "admin", "recepcionista", "recepcao"]
    pacientes = Paciente.query.order_by(Paciente.nome.asc()).all() if pode_lancar_pagamento else []

    return render_template(
        "dashboard.html",
        hoje=hoje,
        data_ref=data_ref,
        agendamentos=agendamentos_dia,
        fisios=fisios,
        profissional_id=profissional_id,
        pode_lancar_pagamento=pode_lancar_pagamento,
        pacientes=pacientes
    )

@app.route("/inicio")
@login_required
def inicio():
    return redirect(url_for("dashboard"))


# --- API: busca rápida de pacientes (barra superior) ---
@app.get("/api/pacientes/search")
@login_required
def api_pacientes_search():
    """Retorna até 8 pacientes para autocomplete.

    Busca por nome/telefone/e-mail/CPF e também por ID (quando o usuário cola um número).
    Respeita o perfil: fisioterapeuta só vê seus pacientes.
    """
    q = (request.args.get("q") or "").strip()
    if not q:
        return jsonify([])

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    query = Paciente.query
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        query = query.filter(Paciente.profissional_id == current_user.id)

    # Se for número, tenta por ID direto
    if q.isdigit():
        p = query.filter(Paciente.id == int(q)).first()
        if p:
            return jsonify([{"id": p.id, "nome": p.nome, "telefone": p.telefone or "", "email": p.email or "", "cpf": getattr(p, "cpf", "") or ""}])

    like = f"%{q}%"
    resultados = query.filter(
        db.or_(
            Paciente.nome.ilike(like),
            Paciente.telefone.ilike(like),
            Paciente.email.ilike(like),
            getattr(Paciente, "cpf").ilike(like),
        )
    ).order_by(Paciente.nome.asc()).limit(8).all()

    return jsonify([
        {"id": p.id, "nome": p.nome, "telefone": p.telefone or "", "email": p.email or "", "cpf": getattr(p, "cpf", "") or ""}
        for p in resultados
    ])



# --- Módulos extras (estrutura profissional) ---
@app.route("/atendimentos", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])

def atendimentos():
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    data_raw = (request.args.get("data") or date.today().isoformat()).strip()
    try:
        data_ref = date.fromisoformat(data_raw)
    except Exception:
        data_ref = date.today()

    # Pacientes que o usuário pode ver (admin vê todos; fisio vê os próprios)
    pacientes_q = Paciente.query.order_by(Paciente.nome.asc())
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        pacientes_q = pacientes_q.filter(Paciente.profissional_id == current_user.id)
    pacientes = pacientes_q.all()

    # Iniciar atendimento (POST)
    if request.method == "POST":
        paciente_id = request.form.get("paciente_id")
        if not paciente_id:
            flash("Selecione um paciente para iniciar o atendimento.", "danger")
            return redirect(url_for("atendimentos"))

        paciente = Paciente.query.get_or_404(int(paciente_id))
        prof_id = current_user.id if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] else getattr(paciente, "profissional_id", None)

        novo = Atendimento(paciente_id=paciente.id, status="em_andamento", profissional_id=prof_id)
        db.session.add(novo)
        db.session.commit()

        flash(f"✅ Atendimento iniciado para {paciente.nome}.", "success")
        return redirect(url_for("atendimento_detalhe", atendimento_id=novo.id))

    # Lista compacta: 1 linha por paciente com último atendimento + contagens
    q = (
        db.session.query(
            Paciente.id.label("paciente_id"),
            Paciente.nome.label("paciente_nome"),
            func.max(Atendimento.data_inicio).label("ultimo_inicio"),
            func.count(Atendimento.id).label("qtd_total"),
            func.sum(case((Atendimento.status == "finalizado", 1), else_=0)).label("qtd_finalizados"),
        )
        .join(Atendimento, Atendimento.paciente_id == Paciente.id)
    )
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        q = q.filter(Paciente.profissional_id == current_user.id)

    pacientes_atendimentos = (
        q.group_by(Paciente.id, Paciente.nome)
         .order_by(func.max(Atendimento.data_inicio).desc())
         .all()
    )

    return render_template(
        "atendimentos.html",
        pacientes=pacientes,
        pacientes_atendimentos=pacientes_atendimentos,
        data_ref=data_ref,
    )



@app.route("/atendimentos/paciente/<int:paciente_id>")
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def atendimentos_por_paciente(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and getattr(paciente, "profissional_id", None) != current_user.id:
        flash("Você não pode acessar este paciente.", "danger")
        return redirect(url_for("atendimentos"))

    atendimentos_paciente = (
        Atendimento.query
        .filter_by(paciente_id=paciente.id)
        .order_by(Atendimento.data_inicio.asc())
        .all()
    )
    return render_template(
        "atendimentos_paciente.html",
        paciente=paciente,
        atendimentos_paciente=atendimentos_paciente
    )

@app.route("/atendimentos/<int:atendimento_id>", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def atendimento_detalhe(atendimento_id):
    atendimento = Atendimento.query.get_or_404(atendimento_id)

    # fisioterapeuta só mexe no próprio atendimento
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and atendimento.profissional_id != current_user.id:
        flash("Você não pode acessar este atendimento.", "danger")
        return redirect(url_for("atendimentos"))

    if request.method == "POST":
        # Observações removidas da tela (mantemos campo no banco por compatibilidade)
        evolucao_txt = (request.form.get("evolucao") or "").strip()
        atendimento.evolucao_text = evolucao_txt
        acao = (request.form.get("acao") or "").strip().lower()

        try:
            # Salva evolução SEMPRE que clicar em Salvar ou Finalizar
            salvou_evolucao = registrar_evolucao_atendimento(atendimento, evolucao_txt)

            if acao == "finalizar":
                atendimento.status = "finalizado"
                atendimento.data_fim = datetime.now()
                db.session.commit()
                flash(
                    "✅ Atendimento finalizado! (evolução salva)" if salvou_evolucao else "✅ Atendimento finalizado!",
                    "success"
                )
                return redirect(url_for("atendimentos"))

            # padrão: salvar
            db.session.commit()
            flash("✅ Evolução salva!" if salvou_evolucao else "✅ Atendimento atualizado!", "success")

        except Exception as e:
           db.session.rollback()
           app.logger.exception("Erro ao salvar evolução:")
           flash("Não foi possível salvar a evolução. Tente novamente.", "danger")



    paciente = atendimento.paciente
    atend_paciente = (Atendimento.query.filter_by(paciente_id=atendimento.paciente_id)
                      .order_by(Atendimento.data_inicio.asc()).all())
    return render_template("atendimento_detalhe.html", atendimento=atendimento, paciente=paciente, atendimentos_paciente=atend_paciente)


@app.route("/documentos")
@login_required
def documentos():
    abort(404)

def _modelo_documento(tipo: str, paciente: Paciente, profissional_nome: str, profissional_registro: str, cid: Optional[str]):
    hoje = date.today().strftime("%d/%m/%Y")
    cid_txt = f"CID: {cid}" if cid else ""

    if tipo == "declaracao":
        titulo = "Declaração de Comparecimento"
        corpo = (
            f"Declaro, para os devidos fins, que o(a) paciente {paciente.nome} "
            f"compareceu à Clínica de Fisioterapia nesta data ({hoje}) para atendimento fisioterapêutico.\n\n"
            f"{cid_txt}"
        )
    elif tipo == "atestado":
        titulo = "Atestado"
        corpo = (
            f"Atesto, para os devidos fins, que o(a) paciente {paciente.nome} "
            f"foi atendido(a) em {hoje}, necessitando afastamento/repouso conforme avaliação profissional.\n\n"
            f"{cid_txt}"
        )
    elif tipo == "laudo":
        titulo = "Laudo / Relatório Fisioterapêutico"
        corpo = (
            f"Paciente: {paciente.nome}\n"
            f"Data: {hoje}\n\n"
            f"Descrição/Objetivo do relatório:\n\n"
            f"{cid_txt}"
        )
    elif tipo == "termo_lgpd":
        titulo = "Termo de Consentimento (LGPD)"
        corpo = (
            f"Eu, {paciente.nome}, autorizo o tratamento dos meus dados pessoais e dados sensíveis "
            f"(informações de saúde) pela Clínica de Fisioterapia, exclusivamente para fins de "
            f"atendimento, prontuário e obrigações legais.\n\n"
            f"Data: {hoje}"
        )
    elif tipo == "plano_tratamento":
        titulo = "Plano de Tratamento"
        corpo = (
            f"Paciente: {paciente.nome}\n"
            f"Data: {hoje}\n\n"
            f"Objetivos, frequência, condutas e metas do tratamento:\n"
        )
    else:
        titulo = "Documento"
        corpo = ""

    assinatura = "\n\n" + (profissional_nome or "")
    if profissional_registro:
        assinatura += f"\nRegistro: {profissional_registro}"

    return titulo, (corpo + assinatura).strip()


@app.route("/documentos/gerar", methods=["POST"])
@login_required
def documentos_gerar():
    abort(404)

@app.route("/documentos/paciente/<int:paciente_id>")
@login_required
def documentos_paciente(paciente_id):
    abort(404)

@app.route("/documentos/download/<int:doc_id>")
@login_required
def documentos_download(doc_id):
    abort(404)

@app.route("/documentos/upload", methods=["POST"])
@login_required
def documentos_upload():
    abort(404)

@app.route("/financeiro")
@login_required
@role_required(["admin", "recepcionista"])
def financeiro():
    # ==========================
    # 1) RESUMO DO DIA (caixa do dia)
    # ==========================
    hoje = date.today()
    ini_dia = datetime.combine(hoje, datetime.min.time())
    fim_dia = datetime.combine(hoje, datetime.max.time())

    lancamentos_hoje = LancamentoFinanceiro.query.filter(
        LancamentoFinanceiro.criado_em >= ini_dia,
        LancamentoFinanceiro.criado_em <= fim_dia,
    ).order_by(LancamentoFinanceiro.criado_em.desc()).all()

    entradas_hoje = sum(l.valor for l in lancamentos_hoje if l.tipo == "entrada")
    saidas_hoje = sum(l.valor for l in lancamentos_hoje if l.tipo == "saida")
    saldo_hoje = entradas_hoje - saidas_hoje

    # ==========================
    # 2) CAIXA GERAL (histórico com filtros)
    # ==========================
    cg_data_ini = parse_date_br(request.args.get("cg_data_ini"))
    cg_data_fim = parse_date_br(request.args.get("cg_data_fim"))
    if not cg_data_ini or not cg_data_fim:
        cg_data_ini, cg_data_fim = daterange_defaults()

    cg_tipo = (request.args.get("cg_tipo") or "").strip().lower()  # entrada/saida/''(ambos)
    cg_forma = (request.args.get("cg_forma") or "").strip().lower()
    cg_paciente_id = (request.args.get("cg_paciente_id") or "").strip()
    cg_busca = (request.args.get("cg_busca") or "").strip()

    cg_dt_ini = datetime.combine(cg_data_ini, datetime.min.time())
    cg_dt_fim = datetime.combine(cg_data_fim, datetime.max.time())

    q = LancamentoFinanceiro.query.filter(
        LancamentoFinanceiro.criado_em.between(cg_dt_ini, cg_dt_fim)
    )

    if cg_tipo in {"entrada", "saida"}:
        q = q.filter(LancamentoFinanceiro.tipo == cg_tipo)

    if cg_forma:
        q = q.filter(LancamentoFinanceiro.forma_pagamento == cg_forma)

    if cg_paciente_id:
        try:
            pid = int(cg_paciente_id)
            q = q.filter(LancamentoFinanceiro.paciente_id == pid)
        except Exception:
            pass

    if cg_busca:
        like = f"%{cg_busca}%"
        q = q.filter(LancamentoFinanceiro.descricao.ilike(like))

    caixa_lancamentos = q.order_by(LancamentoFinanceiro.criado_em.desc()).limit(500).all()

    caixa_entradas = sum(l.valor for l in caixa_lancamentos if l.tipo == "entrada")
    caixa_saidas = sum(l.valor for l in caixa_lancamentos if l.tipo == "saida")
    caixa_saldo = caixa_entradas - caixa_saidas

    pacientes = Paciente.query.order_by(Paciente.nome.asc()).all()

    return render_template(
        "financeiro.html",
        lancamentos=lancamentos_hoje,
        entradas=entradas_hoje,
        saidas=saidas_hoje,
        saldo=saldo_hoje,
        pacientes=pacientes,
        # caixa geral
        cg_data_ini=cg_data_ini,
        cg_data_fim=cg_data_fim,
        cg_tipo=cg_tipo,
        cg_forma=cg_forma,
        cg_paciente_id=cg_paciente_id,
        cg_busca=cg_busca,
        caixa_lancamentos=caixa_lancamentos,
        caixa_entradas=caixa_entradas,
        caixa_saidas=caixa_saidas,
        caixa_saldo=caixa_saldo,
    )


@app.route("/financeiro/lancamento", methods=["POST"])
@login_required
@role_required(["admin", "recepcionista"])
def financeiro_lancamento():
    tipo = (request.form.get("tipo") or "").strip().lower()
    descricao = (request.form.get("descricao") or "").strip()
    valor_raw = (request.form.get("valor") or "").replace(",", ".").strip()
    forma = (request.form.get("forma_pagamento") or "").strip().lower() or None
    paciente_id = request.form.get("paciente_id")

    if tipo not in {"entrada", "saida"}:
        flash("Tipo inválido.", "danger")
        return redirect(url_for("financeiro"))
    if not descricao:
        flash("Informe uma descrição.", "danger")
        return redirect(url_for("financeiro"))
    try:
        valor = float(valor_raw)
    except Exception:
        flash("Valor inválido.", "danger")
        return redirect(url_for("financeiro"))

    pid = None
    if paciente_id:
        try:
            pid = int(paciente_id)
        except Exception:
            pid = None

    lanc = LancamentoFinanceiro(
        tipo=tipo,
        descricao=descricao,
        valor=valor,
        forma_pagamento=forma,
        paciente_id=pid,
    )
    db.session.add(lanc)
    db.session.commit()

    registrar_log("financeiro", "lancamento", f"{tipo}: {descricao} - R$ {valor:.2f}")
    flash("✅ Lançamento registrado!", "success")
    return redirect(url_for("financeiro"))

# ==========================
# RELATÓRIOS - Helpers
# ==========================
def _relatorios_filters_from_request():
    """Lê filtros padrão de relatórios (período e profissional) e aplica restrição de fisioterapeuta."""
    data_ini = parse_date_br(request.args.get("data_ini"))
    data_fim = parse_date_br(request.args.get("data_fim"))
    profissional_id = request.args.get("profissional_id") or ""

    if not data_ini or not data_fim:
        data_ini, data_fim = daterange_defaults()

    dt_ini = datetime.combine(data_ini, datetime.min.time())
    dt_fim = datetime.combine(data_fim, datetime.max.time())

    role = (getattr(current_user, "role_norm", None) or getattr(current_user, "role", "") or "").strip().lower()
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        profissional_id = str(current_user.id)

    return data_ini, data_fim, dt_ini, dt_fim, profissional_id


def _fmt_money(v):
    try:
        return f"R$ {float(v or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "R$ 0,00"


@app.route("/relatorios")
@login_required
def relatorios():
    data_ini, data_fim, dt_ini, dt_fim, profissional_id = _relatorios_filters_from_request()

    # profissionais (fisios)
    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()
    # cards principais
    total_pacientes = Paciente.query.count()
    total_agendamentos = Agendamento.query.filter(
        Agendamento.data_consulta.between(dt_ini, dt_fim)
    ).count()

    total_documentos = (
        DocumentoClinico.query.filter(
            DocumentoClinico.criado_em.between(dt_ini, dt_fim)
        ).count()
        + DocumentoArquivo.query.filter(
            DocumentoArquivo.criado_em.between(dt_ini, dt_fim)
        ).count()
    )

    total_lancamentos = LancamentoFinanceiro.query.filter(
        LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim)
    ).count()

    # atendimentos (com filtro por profissional)
    q_at = Atendimento.query.filter(Atendimento.data_inicio.between(dt_ini, dt_fim))
    if profissional_id:
        q_at = q_at.filter(Atendimento.profissional_id == int(profissional_id))

    atendimentos_total = q_at.count()
    atendimentos_finalizados = q_at.filter(Atendimento.status == "finalizado").count()
    atendimentos_cancelados = q_at.filter(Atendimento.status.in_(["cancelado", "cancelada"])).count()

    # agendamentos (faltas/cancelados)
    q_ag = Agendamento.query.filter(Agendamento.data_consulta.between(dt_ini, dt_fim))
    if profissional_id:
        q_ag = q_ag.filter(Agendamento.profissional_id == int(profissional_id))

    ag_total = q_ag.count()
    ag_cancelados = q_ag.filter(Agendamento.status.in_(["cancelado", "cancelada"])).count()
    ag_faltas = q_ag.filter(Agendamento.status.in_(["falta", "faltou"])).count()
    ag_confirmados = q_ag.filter(Agendamento.status.in_(["confirmado", "confirmada"])).count()

    # financeiro: entradas / saídas / saldo (no período)
    entradas_periodo = (
        db.session.query(func.coalesce(func.sum(LancamentoFinanceiro.valor), 0))
        .filter(
            LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim),
            LancamentoFinanceiro.tipo == "entrada",
        )
        .scalar()
    ) or 0

    saidas_periodo = (
        db.session.query(func.coalesce(func.sum(LancamentoFinanceiro.valor), 0))
        .filter(
            LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim),
            LancamentoFinanceiro.tipo == "saida",
        )
        .scalar()
    ) or 0

    saldo_periodo = float(entradas_periodo or 0) - float(saidas_periodo or 0)

    faturamento_total = entradas_periodo

    faturamento_por_forma = (
        db.session.query(
            LancamentoFinanceiro.forma_pagamento,
            func.coalesce(func.sum(LancamentoFinanceiro.valor), 0).label("total"),
        )
        .filter(
            LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim),
            LancamentoFinanceiro.tipo == "entrada",
        )
        .group_by(LancamentoFinanceiro.forma_pagamento)
        .order_by(func.sum(LancamentoFinanceiro.valor).desc())
        .all()
    )

    # pacientes novos vs recorrentes
    first_at = (
        db.session.query(
            Atendimento.paciente_id,
            func.min(Atendimento.data_inicio).label("primeiro"),
        )
        .group_by(Atendimento.paciente_id)
        .subquery()
    )

    pacientes_novos = (
        db.session.query(func.count(first_at.c.paciente_id))
        .filter(first_at.c.primeiro.between(dt_ini, dt_fim))
        .scalar()
    ) or 0

    pacientes_recorrentes = (
        db.session.query(func.count(first_at.c.paciente_id))
        .filter(first_at.c.primeiro < dt_ini)
        .scalar()
    ) or 0

    # ==========================
    # Dados para gráficos (Chart.js)
    # ==========================
    forma_labels = []
    forma_values = []
    for forma, total in faturamento_por_forma:
        forma_labels.append((forma or "não informado").title())
        forma_values.append(float(total or 0))

    chart_pagamentos = {"labels": forma_labels, "values": forma_values}

    chart_agendamentos = {
        "labels": ["Total", "Confirmados", "Cancelados", "Faltas"],
        "values": [int(ag_total), int(ag_confirmados), int(ag_cancelados), int(ag_faltas)],
    }

    chart_atendimentos = {
        "labels": ["Total", "Finalizados", "Cancelados"],
        "values": [int(atendimentos_total), int(atendimentos_finalizados), int(atendimentos_cancelados)],
    }

    # faturamento diário (entradas por dia)
    # SQLite: usa date() na coluna
    fat_diario = (
        db.session.query(
            func.date(LancamentoFinanceiro.criado_em).label("dia"),
            func.coalesce(func.sum(LancamentoFinanceiro.valor), 0).label("total"),
        )
        .filter(
            LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim),
            LancamentoFinanceiro.tipo == "entrada",
        )
        .group_by(func.date(LancamentoFinanceiro.criado_em))
        .order_by(func.date(LancamentoFinanceiro.criado_em).asc())
        .all()
    )

    chart_faturamento_diario = {
        "labels": [str(dia) for dia, _ in fat_diario],
        "values": [float(total or 0) for _, total in fat_diario],
    }

    # ==========================
    # Textos explicativos (resumo automático)
    # ==========================
    taxa_conclusao = (atendimentos_finalizados / atendimentos_total * 100) if atendimentos_total else 0
    taxa_faltas = (ag_faltas / ag_total * 100) if ag_total else 0
    forma_top = forma_labels[0] if forma_labels else "não informado"
    forma_top_val = forma_values[0] if forma_values else 0

    texto_financeiro = (
        f"No período selecionado, o sistema registrou { _fmt_money(entradas_periodo) } em entradas e "
        f"{ _fmt_money(saidas_periodo) } em saídas, resultando em saldo de { _fmt_money(saldo_periodo) }. "
        f"A forma de pagamento mais utilizada foi {forma_top} ({ _fmt_money(forma_top_val) })."
    )

    texto_operacional = (
        f"Foram registrados {atendimentos_total} atendimentos, com taxa de conclusão de {taxa_conclusao:.0f}%. "
        f"Nos agendamentos, a taxa de faltas foi de {taxa_faltas:.0f}% (faltas: {ag_faltas} de {ag_total})."
    )

    texto_pacientes = (
        f"No período, {pacientes_novos} pacientes apareceram pela primeira vez em atendimento. "
        f"Pacientes recorrentes (já existentes antes do período): {pacientes_recorrentes}."
    )

    return render_template(
        "relatorios.html",
        data_ini=data_ini,
        data_fim=data_fim,
        profissional_id=profissional_id,
        fisios=fisios,
        total_pacientes=total_pacientes,
        total_agendamentos=total_agendamentos,
        total_documentos=total_documentos,
        total_lancamentos=total_lancamentos,
        atendimentos_total=atendimentos_total,
        atendimentos_finalizados=atendimentos_finalizados,
        ag_total=ag_total,
        ag_cancelados=ag_cancelados,
        ag_faltas=ag_faltas,
        faturamento_total=faturamento_total,
        faturamento_por_forma=faturamento_por_forma,
        pacientes_novos=pacientes_novos,
        pacientes_recorrentes=pacientes_recorrentes,
        faturamento_por_profissional=[],  # model não possui profissional_id
        # novos: textos + gráficos
        texto_financeiro=texto_financeiro,
        texto_operacional=texto_operacional,
        texto_pacientes=texto_pacientes,
        chart_pagamentos=json.dumps(chart_pagamentos, ensure_ascii=False),
        chart_agendamentos=json.dumps(chart_agendamentos, ensure_ascii=False),
        chart_atendimentos=json.dumps(chart_atendimentos, ensure_ascii=False),
        chart_faturamento_diario=json.dumps(chart_faturamento_diario, ensure_ascii=False),
    )



@app.route("/relatorios/export")
@login_required
def relatorios_export():
    """Exporta relatórios em PDF/Excel (geral ou individual), sempre respeitando o período selecionado."""
    formato = (request.args.get("formato") or "pdf").strip().lower()
    modulo = (request.args.get("modulo") or "geral").strip().lower()

    params = {
        "data_ini": request.args.get("data_ini") or "",
        "data_fim": request.args.get("data_fim") or "",
        "profissional_id": request.args.get("profissional_id") or "",
        "modulo": modulo,
    }

    if formato == "excel":
        return redirect(url_for("relatorios_excel", **params))
    return redirect(url_for("relatorios_pdf", **params))

@app.route("/relatorios/excel")
@login_required
def relatorios_excel():
    data_ini, data_fim, dt_ini, dt_fim, profissional_id = _relatorios_filters_from_request()
    modulo = (request.args.get("modulo") or "geral").strip().lower()

    wb = openpyxl.Workbook()
    # remove default sheet and create explicitly
    default = wb.active
    wb.remove(default)

    def add_resumo_sheet(nome="Resumo"):
        ws = wb.create_sheet(nome)
        ws["A1"] = "Relatório - Clínica Viver Bem"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells("A1:F1")

        ws["A3"] = "Período:"
        ws["B3"] = f"{data_ini.strftime('%d/%m/%Y')} a {data_fim.strftime('%d/%m/%Y')}"
        ws["A3"].font = Font(bold=True)

        # métricas principais
        total_pacientes = Paciente.query.count()
        total_agendamentos = Agendamento.query.filter(Agendamento.data_consulta.between(dt_ini, dt_fim)).count()
        total_documentos = (
            DocumentoClinico.query.filter(DocumentoClinico.criado_em.between(dt_ini, dt_fim)).count()
            + DocumentoArquivo.query.filter(DocumentoArquivo.criado_em.between(dt_ini, dt_fim)).count()
        )
        total_lancamentos = LancamentoFinanceiro.query.filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim)).count()

        entradas = (
            db.session.query(func.coalesce(func.sum(LancamentoFinanceiro.valor), 0))
            .filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim), LancamentoFinanceiro.tipo == "entrada")
            .scalar()
        ) or 0
        saidas = (
            db.session.query(func.coalesce(func.sum(LancamentoFinanceiro.valor), 0))
            .filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim), LancamentoFinanceiro.tipo == "saida")
            .scalar()
        ) or 0
        saldo = float(entradas) - float(saidas)

        q_at = Atendimento.query.filter(Atendimento.data_inicio.between(dt_ini, dt_fim))
        if profissional_id:
            q_at = q_at.filter(Atendimento.profissional_id == int(profissional_id))
        atend_total = q_at.count()
        atend_final = q_at.filter(Atendimento.status == "finalizado").count()

        q_ag = Agendamento.query.filter(Agendamento.data_consulta.between(dt_ini, dt_fim))
        if profissional_id:
            q_ag = q_ag.filter(Agendamento.profissional_id == int(profissional_id))
        ag_total = q_ag.count()
        ag_cancel = q_ag.filter(Agendamento.status.in_(["cancelado", "cancelada"])).count()
        ag_faltas = q_ag.filter(Agendamento.status.in_(["falta", "faltou"])).count()

        dados = [
            ("Pacientes (total)", total_pacientes),
            ("Agendamentos (no período)", total_agendamentos),
            ("Documentos (no período)", total_documentos),
            ("Lançamentos financeiros (no período)", total_lancamentos),
            ("Entradas (no período)", float(entradas)),
            ("Saídas (no período)", float(saidas)),
            ("Saldo (no período)", float(saldo)),
            ("Atendimentos (no período)", atend_total),
            ("Atendimentos finalizados", atend_final),
            ("Agendamentos cancelados", ag_cancel),
            ("Agendamentos faltas", ag_faltas),
        ]

        row = 5
        ws["A5"] = "Indicador"
        ws["B5"] = "Valor"
        ws["A5"].font = Font(bold=True)
        ws["B5"].font = Font(bold=True)
        row = 6
        for label, valor in dados:
            ws.cell(row=row, column=1, value=label)
            ws.cell(row=row, column=2, value=valor)
            row += 1

        for col in ["A", "B", "C", "D", "E", "F"]:
            ws.column_dimensions[col].width = 34

        return ws

    def add_financeiro_sheet():
        ws = wb.create_sheet("Financeiro")
        ws["A1"] = "Financeiro - Lançamentos"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells("A1:F1")

        ws.append(["Data/Hora", "Tipo", "Descrição", "Paciente", "Forma", "Valor (R$)"])
        for cell in ws[2]:
            cell.font = Font(bold=True)

        q = LancamentoFinanceiro.query.filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim)).order_by(LancamentoFinanceiro.criado_em.desc())
        lancs = q.all()
        for l in lancs:
            ws.append([
                l.criado_em.strftime("%d/%m/%Y %H:%M") if l.criado_em else "",
                "Entrada" if l.tipo == "entrada" else "Saída",
                l.descricao,
                l.paciente.nome if getattr(l, "paciente", None) else "-",
                l.forma_pagamento or "-",
                float(l.valor or 0),
            ])

        for col in ["A","B","C","D","E","F"]:
            ws.column_dimensions[col].width = 28

        return ws

    def add_atendimentos_sheet():
        ws = wb.create_sheet("Atendimentos")
        ws["A1"] = "Atendimentos - Lista"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells("A1:F1")

        ws.append(["Data/Hora início", "Paciente", "Profissional", "Status", "Observação"])
        for cell in ws[2]:
            cell.font = Font(bold=True)

        q = Atendimento.query.filter(Atendimento.data_inicio.between(dt_ini, dt_fim)).order_by(Atendimento.data_inicio.desc())
        if profissional_id:
            q = q.filter(Atendimento.profissional_id == int(profissional_id))
        for a in q.all():
            ws.append([
                a.data_inicio.strftime("%d/%m/%Y %H:%M") if a.data_inicio else "",
                a.paciente.nome if a.paciente else "-",
                a.profissional.nome if getattr(a, "profissional", None) else "-",
                a.status or "-",
                (a.observacoes or "")[:120],
            ])

        for col in ["A","B","C","D","E","F"]:
            ws.column_dimensions[col].width = 28
        return ws

    def add_agendamentos_sheet():
        ws = wb.create_sheet("Agendamentos")
        ws["A1"] = "Agendamentos - Lista"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells("A1:F1")

        ws.append(["Data/Hora", "Paciente", "Profissional", "Status", "Observação"])
        for cell in ws[2]:
            cell.font = Font(bold=True)

        q = Agendamento.query.filter(Agendamento.data_consulta.between(dt_ini, dt_fim)).order_by(Agendamento.data_consulta.desc())
        if profissional_id:
            q = q.filter(Agendamento.profissional_id == int(profissional_id))
        for ag in q.all():
            ws.append([
                ag.data_consulta.strftime("%d/%m/%Y %H:%M") if ag.data_consulta else "",
                ag.paciente.nome if ag.paciente else "-",
                ag.profissional.nome if getattr(ag, "profissional", None) else "-",
                ag.status or "-",
                (ag.observacoes or "")[:120],
            ])
        for col in ["A","B","C","D","E","F"]:
            ws.column_dimensions[col].width = 28
        return ws

    def add_pacientes_sheet():
        ws = wb.create_sheet("Pacientes")
        ws["A1"] = "Pacientes - Lista"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells("A1:F1")
        ws.append(["Nome", "CPF", "Telefone", "E-mail", "Criado em"])
        for cell in ws[2]:
            cell.font = Font(bold=True)

        for p in Paciente.query.order_by(Paciente.nome.asc()).all():
            ws.append([
                p.nome,
                p.cpf or "-",
                p.telefone or "-",
                p.email or "-",
                p.criado_em.strftime("%d/%m/%Y") if getattr(p, "criado_em", None) else "-",
            ])
        for col in ["A","B","C","D","E","F"]:
            ws.column_dimensions[col].width = 28
        return ws

    def add_documentos_sheet():
        ws = wb.create_sheet("Documentos")
        ws["A1"] = "Documentos - Registros"
        ws["A1"].font = Font(size=14, bold=True)
        ws.merge_cells("A1:F1")

        ws.append(["Tipo", "Paciente", "Criado em", "Gerado por"])
        for cell in ws[2]:
            cell.font = Font(bold=True)

        docs = []
        docs += DocumentoClinico.query.filter(DocumentoClinico.criado_em.between(dt_ini, dt_fim)).all()
        docs += DocumentoArquivo.query.filter(DocumentoArquivo.criado_em.between(dt_ini, dt_fim)).all()
        # ordena por data se existir
        def _doc_dt(d):
            return getattr(d, "criado_em", None) or datetime.min
        docs.sort(key=_doc_dt, reverse=True)

        for d in docs:
            tipo = getattr(d, "tipo", None) or getattr(d, "nome_original", None) or "documento"
            paciente = "-"
            if getattr(d, "paciente", None):
                paciente = d.paciente.nome
            elif getattr(d, "paciente_id", None):
                p = Paciente.query.get(d.paciente_id)
                paciente = p.nome if p else "-"
            ws.append([
                str(tipo),
                paciente,
                d.criado_em.strftime("%d/%m/%Y %H:%M") if getattr(d, "criado_em", None) else "-",
                getattr(d, "criado_por", None) or getattr(d, "enviado_por", None) or "-",
            ])
        for col in ["A","B","C","D","E","F"]:
            ws.column_dimensions[col].width = 28
        return ws

    # Montagem por módulo
    if modulo == "geral":
        add_resumo_sheet("Resumo")
        add_financeiro_sheet()
        add_atendimentos_sheet()
        add_agendamentos_sheet()
        add_pacientes_sheet()
        add_documentos_sheet()
    elif modulo in ["financeiro", "lancamentos"]:
        add_resumo_sheet("Resumo Financeiro")
        add_financeiro_sheet()
    elif modulo == "atendimentos":
        add_resumo_sheet("Resumo")
        add_atendimentos_sheet()
    elif modulo == "agendamentos":
        add_resumo_sheet("Resumo")
        add_agendamentos_sheet()
    elif modulo == "pacientes":
        add_resumo_sheet("Resumo")
        add_pacientes_sheet()
    elif modulo == "documentos":
        add_resumo_sheet("Resumo")
        add_documentos_sheet()
    else:
        add_resumo_sheet("Resumo")
        add_financeiro_sheet()

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    return send_file(
        buf,
        as_attachment=True,
        download_name=f"relatorios_{modulo}_{data_ini}_{data_fim}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/relatorios/pdf")
@login_required
def relatorios_pdf():
    data_ini, data_fim, dt_ini, dt_fim, profissional_id = _relatorios_filters_from_request()
    modulo = (request.args.get("modulo") or "geral").strip().lower()

    # ---- métricas (mesma base da tela) ----
    total_pacientes = Paciente.query.count()
    total_agendamentos = Agendamento.query.filter(Agendamento.data_consulta.between(dt_ini, dt_fim)).count()

    total_documentos = (
        DocumentoClinico.query.filter(DocumentoClinico.criado_em.between(dt_ini, dt_fim)).count()
        + DocumentoArquivo.query.filter(DocumentoArquivo.criado_em.between(dt_ini, dt_fim)).count()
    )

    total_lancamentos = LancamentoFinanceiro.query.filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim)).count()

    q_at = Atendimento.query.filter(Atendimento.data_inicio.between(dt_ini, dt_fim))
    if profissional_id:
        q_at = q_at.filter(Atendimento.profissional_id == int(profissional_id))
    atendimentos_total = q_at.count()
    atendimentos_finalizados = q_at.filter(Atendimento.status == "finalizado").count()
    atendimentos_cancelados = q_at.filter(Atendimento.status.in_(["cancelado", "cancelada"])).count()

    q_ag = Agendamento.query.filter(Agendamento.data_consulta.between(dt_ini, dt_fim))
    if profissional_id:
        q_ag = q_ag.filter(Agendamento.profissional_id == int(profissional_id))
    ag_total = q_ag.count()
    ag_cancelados = q_ag.filter(Agendamento.status.in_(["cancelado", "cancelada"])).count()
    ag_faltas = q_ag.filter(Agendamento.status.in_(["falta", "faltou"])).count()
    ag_confirmados = q_ag.filter(Agendamento.status.in_(["confirmado", "confirmada"])).count()

    entradas_periodo = (
        db.session.query(func.coalesce(func.sum(LancamentoFinanceiro.valor), 0))
        .filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim), LancamentoFinanceiro.tipo == "entrada")
        .scalar()
    ) or 0
    saidas_periodo = (
        db.session.query(func.coalesce(func.sum(LancamentoFinanceiro.valor), 0))
        .filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim), LancamentoFinanceiro.tipo == "saida")
        .scalar()
    ) or 0
    saldo_periodo = float(entradas_periodo) - float(saidas_periodo)

    faturamento_por_forma = (
        db.session.query(
            LancamentoFinanceiro.forma_pagamento,
            func.coalesce(func.sum(LancamentoFinanceiro.valor), 0).label("total"),
        )
        .filter(LancamentoFinanceiro.criado_em.between(dt_ini, dt_fim), LancamentoFinanceiro.tipo == "entrada")
        .group_by(LancamentoFinanceiro.forma_pagamento)
        .order_by(func.sum(LancamentoFinanceiro.valor).desc())
        .all()
    )

    forma_labels = [((f or "não informado").title()) for f, _ in faturamento_por_forma]
    forma_values = [float(t or 0) for _, t in faturamento_por_forma]

    taxa_conclusao = (atendimentos_finalizados / atendimentos_total * 100) if atendimentos_total else 0
    taxa_faltas = (ag_faltas / ag_total * 100) if ag_total else 0

    forma_top = forma_labels[0] if forma_labels else "Não informado"
    forma_top_val = forma_values[0] if forma_values else 0

    texto_financeiro = (
        f"No período, foram registradas { _fmt_money(entradas_periodo) } em entradas e "
        f"{ _fmt_money(saidas_periodo) } em saídas, com saldo de { _fmt_money(saldo_periodo) }. "
        f"A forma de pagamento mais utilizada foi {forma_top} ({ _fmt_money(forma_top_val) })."
    )

    texto_operacional = (
        f"Foram registrados {atendimentos_total} atendimentos, com taxa de conclusão de {taxa_conclusao:.0f}%. "
        f"Nos agendamentos, a taxa de faltas foi de {taxa_faltas:.0f}% (faltas: {ag_faltas} de {ag_total})."
    )

    # ---- PDF com ReportLab (texto + gráficos) ----

    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=90, bottomMargin=60)
    styles = getSampleStyleSheet()
    story = []

    titulo_map = {
        "geral": "Relatório completo",
        "financeiro": "Relatório financeiro",
        "lancamentos": "Relatório de lançamentos (caixa)",
        "atendimentos": "Relatório de atendimentos",
        "agendamentos": "Relatório de agendamentos",
        "pacientes": "Relatório de pacientes",
        "documentos": "Relatório de documentos",
    }
    titulo = titulo_map.get(modulo, "Relatório")
    story.append(Spacer(1, 18))
    story.append(Paragraph(f"<b>{titulo}</b>", styles["Title"]))
    story.append(Paragraph(f"Período: <b>{data_ini.strftime('%d/%m/%Y')}</b> a <b>{data_fim.strftime('%d/%m/%Y')}</b>", styles["Normal"]))
    story.append(Spacer(1, 10))

    # resumo
    if modulo in ["geral", "financeiro", "lancamentos"]:
        story.append(Paragraph("<b>Resumo financeiro</b>", styles["Heading2"]))
        story.append(Paragraph(texto_financeiro, styles["BodyText"]))
        story.append(Spacer(1, 8))

        tabela = [
            ["Indicador", "Valor"],
            ["Entradas", _fmt_money(entradas_periodo)],
            ["Saídas", _fmt_money(saidas_periodo)],
            ["Saldo", _fmt_money(saldo_periodo)],
            ["Lançamentos (qtd.)", str(total_lancamentos)],
        ]
        t = Table(tabela, colWidths=[10*cm, 5*cm])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#E8F5E9")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.black),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#FAFAFA")]),
        ]))
        story.append(t)
        story.append(Spacer(1, 10))

        # gráfico: pagamentos (pizza) se tiver dados
        if forma_values and sum(forma_values) > 0:
            # Mostra % dentro do gráfico e legenda abaixo
            labels_src = forma_labels[:6]
            values_src = [float(v or 0) for v in forma_values[:6]]
            total_src = sum(values_src) or 1.0
            perc = [(v / total_src) * 100 for v in values_src]

            d = Drawing(400, 220)
            pie = Pie()
            pie.x = 120
            pie.y = 40
            pie.width = 150
            pie.height = 150
            pie.data = values_src
            pie.labels = [f"{p:.0f}%" for p in perc]
            pie.slices.strokeWidth = 0.5
            pie.simpleLabels = 1
            # Compatibilidade entre versões do reportlab:
            # algumas versões não possuem pie.labelRadius, então aplicamos nas slices
            try:
                pie.labelRadius = 0.65
            except Exception:
                for i in range(len(pie.data or [])):
                    try:
                        pie.slices[i].labelRadius = 0.65
                    except Exception:
                        pass
            d.add(pie)
            story.append(Paragraph("<b>Faturamento por forma de pagamento</b>", styles["Heading3"]))
            story.append(d)

            # legenda
            legenda = [["Forma", "Total", "%"]]
            for lab, val, p in zip(labels_src, values_src, perc):
                legenda.append([lab, _fmt_money(val), f"{p:.0f}%"])
            lt = Table(legenda, colWidths=[7*cm, 4*cm, 2*cm])
            lt.setStyle(TableStyle([
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#F1F8E9")),
                ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
                ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
                ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#FAFAFA")]),
                ("ALIGN", (1,1), (-1,-1), "RIGHT"),
            ]))
            story.append(lt)
            story.append(Spacer(1, 10))
    if modulo in ["geral", "atendimentos", "agendamentos"]:
        story.append(Paragraph("<b>Resumo operacional</b>", styles["Heading2"]))
        story.append(Paragraph(texto_operacional, styles["BodyText"]))
        story.append(Spacer(1, 8))

        tabela2 = [
            ["Indicador", "Valor"],
            ["Atendimentos (total)", str(atendimentos_total)],
            ["Atendimentos finalizados", str(atendimentos_finalizados)],
            ["Atendimentos cancelados", str(atendimentos_cancelados)],
            ["Agendamentos (total)", str(ag_total)],
            ["Agendamentos confirmados", str(ag_confirmados)],
            ["Agendamentos cancelados", str(ag_cancelados)],
            ["Agendamentos faltas", str(ag_faltas)],
        ]
        t2 = Table(tabela2, colWidths=[10*cm, 5*cm])
        t2.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#E3F2FD")),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#FAFAFA")]),
        ]))
        story.append(t2)
        story.append(Spacer(1, 10))

        # gráfico: barras (agendamentos)
        d2 = Drawing(420, 220)
        bc = VerticalBarChart()
        bc.x = 40
        bc.y = 30
        bc.height = 160
        bc.width = 330
        bc.data = [[ag_total, ag_confirmados, ag_cancelados, ag_faltas]]
        bc.categoryAxis.categoryNames = ["Total", "Confirm.", "Cancel.", "Faltas"]
        bc.valueAxis.valueMin = 0
        d2.add(bc)
        story.append(Paragraph("<b>Agendamentos — visão geral</b>", styles["Heading3"]))
        story.append(d2)
        story.append(Spacer(1, 10))

    if modulo in ["geral", "pacientes"]:
        story.append(Paragraph("<b>Pacientes</b>", styles["Heading2"]))
        story.append(Paragraph(f"Total de pacientes cadastrados: <b>{total_pacientes}</b>.", styles["BodyText"]))
        story.append(Spacer(1, 6))

    if modulo in ["geral", "documentos"]:
        story.append(Paragraph("<b>Documentos</b>", styles["Heading2"]))
        story.append(Paragraph(f"Documentos gerados/anexados no período: <b>{total_documentos}</b>.", styles["BodyText"]))
        story.append(Spacer(1, 6))


    # Dados do cabeçalho/rodapé do PDF (evita NameError no onFirstPage/onLaterPages)
    cfg = get_clinica_config()
    _nome_u = getattr(current_user, "nome", None) or getattr(current_user, "username", None) or "Usuário"
    _func_u = getattr(current_user, "role", None) or getattr(current_user, "tipo", None) or "Sistema"
    solicitante_nome = str(_nome_u)
    solicitante_funcao = str(_func_u).replace("_", " ").title()

    def _hf(cnv, d):
        _pdf_draw_header_footer(cnv, d, cfg=cfg, solicitante_nome=solicitante_nome, solicitante_funcao=solicitante_funcao)

    # Remove quebra de página final (evita página em branco)
    try:
        while story and isinstance(story[-1], PageBreak):
            story.pop()
    except Exception:
        pass

    doc.build(story, onFirstPage=_hf, onLaterPages=_hf)
    buf.seek(0)

    nome = f"relatorio_{modulo}_{data_ini}_{data_fim}.pdf"
    return send_file(buf, mimetype="application/pdf", as_attachment=True, download_name=nome)


@app.route("/profissionais")
@login_required
@role_required(["admin"])
def profissionais():
    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()
    return render_template("profissionais.html", profissionais=fisios)

@app.route("/convenios")
@login_required
@role_required(["admin"])
def convenios():
    convenios = Convenio.query.order_by(Convenio.nome.asc()).all()
    pacientes = Paciente.query.order_by(Paciente.nome.asc()).all()
    autorizacoes = AutorizacaoConvenio.query.order_by(AutorizacaoConvenio.criado_em.desc()).limit(50).all()
    return render_template(
        "convenios.html",
        convenios=convenios,
        pacientes=pacientes,
        autorizacoes=autorizacoes,
    )


@app.route("/convenios/novo", methods=["POST"])
@login_required
@role_required(["admin"])
def convenios_novo():
    nome = (request.form.get("nome") or "").strip()
    if not nome:
        flash("Informe o nome do convênio.", "danger")
        return redirect(url_for("convenios"))
    if Convenio.query.filter(db.func.lower(Convenio.nome) == nome.lower()).first():
        flash("Esse convênio já existe.", "warning")
        return redirect(url_for("convenios"))
    c = Convenio(nome=nome, regras=(request.form.get("regras") or "").strip() or None)
    db.session.add(c)
    db.session.commit()
    registrar_log("convenios", "criou_convenio", nome)
    flash("✅ Convênio cadastrado!", "success")
    return redirect(url_for("convenios"))


@app.route("/convenios/autorizacao", methods=["POST"])
@login_required
@role_required(["admin", "recepcionista"])
def convenios_autorizacao():
    convenio_id = request.form.get("convenio_id")
    paciente_id = request.form.get("paciente_id")
    if not convenio_id or not paciente_id:
        flash("Selecione convênio e paciente.", "danger")
        return redirect(url_for("convenios"))

    aut = AutorizacaoConvenio(
        convenio_id=int(convenio_id),
        paciente_id=int(paciente_id),
        numero_guia=(request.form.get("numero_guia") or "").strip() or None,
        sessoes_autorizadas=int(request.form.get("sessoes_autorizadas") or 0) or None,
        status=(request.form.get("status") or "Pendente").strip(),
    )
    validade = (request.form.get("validade") or "").strip()
    if validade:
        try:
            aut.validade = datetime.strptime(validade, "%Y-%m-%d").date()
        except Exception:
            aut.validade = None

    db.session.add(aut)
    db.session.commit()
    registrar_log("convenios", "criou_autorizacao", f"paciente_id={paciente_id}; convenio_id={convenio_id}")
    flash("✅ Autorização/Guia cadastrada!", "success")
    return redirect(url_for("convenios"))

@app.route("/auditoria")
@login_required
@role_required(["admin"])
def auditoria():
    q_user = (request.args.get("usuario") or "").strip().lower()
    q_mod = (request.args.get("modulo") or "").strip().lower()

    q = AuditoriaLog.query
    if q_user:
        q = q.filter(db.func.lower(AuditoriaLog.usuario).contains(q_user))
    if q_mod:
        q = q.filter(db.func.lower(AuditoriaLog.modulo).contains(q_mod))

    logs = q.order_by(AuditoriaLog.criado_em.desc()).limit(300).all()
    return render_template("auditoria.html", logs=logs, q_user=q_user, q_mod=q_mod)


# --- Pacientes (lista) ---
@app.route("/pacientes", endpoint="listar_pacientes")
@login_required
@role_required(["administrador", "fisioterapeuta", "recepcionista", "instrutor_pilates"])
def listar_pacientes():
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    q = Paciente.query
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        q = q.filter(Paciente.profissional_id == current_user.id)

    pacientes = q.order_by(Paciente.data_cadastro.desc()).all()
    return render_template("pacientes.html", pacientes=pacientes)


# --- Novo Paciente (criar) ---
@app.route("/pacientes/novo", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "recepcionista", "instrutor_pilates"])
def novo_paciente():
    # lista de fisioterapeutas para atribuição do paciente
    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()
    if request.method == "POST":

        nome = (request.form.get("nome") or "").strip()
        email = (request.form.get("email") or "").strip().lower() or None
        telefone = (request.form.get("telefone") or "").strip() or None
        cpf = (request.form.get("cpf") or "").strip() or None
        data_nascimento = (request.form.get("data_nascimento") or "").strip()
        sexo = (request.form.get("sexo") or "").strip() or None
        prof_raw = (request.form.get("profissional_id") or "").strip()

        if not nome:
            flash("O nome é obrigatório.", "danger")
            return redirect(url_for("novo_paciente"))


        cfg = get_clinica_config()
        if cfg.paciente_email_obrigatorio and not email:
            flash("O e-mail é obrigatório (configuração da clínica).", "danger")
            return redirect(url_for("novo_paciente"))
        if cfg.paciente_telefone_obrigatorio and not telefone:
            flash("O telefone é obrigatório (configuração da clínica).", "danger")
            return redirect(url_for("novo_paciente"))


        # CPF: limpa máscara básica
        if cpf:
            cpf = cpf.replace(".", "").replace("-", "").replace(" ", "")
            # mantém formato com 11 dígitos ou deixa como veio
            if len(cpf) == 11:
                cpf = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"

        prof_id = int(prof_raw) if prof_raw.isdigit() else None

        dn = None
        if data_nascimento:
            try:
                dn = datetime.strptime(data_nascimento, "%Y-%m-%d").date()
            except Exception:
                flash("Data inválida. Use o formato YYYY-MM-DD.", "danger")
                return redirect(url_for("novo_paciente"))

        # valida CPF único (se informado)
        if cpf:
            existe = Paciente.query.filter(db.func.lower(Paciente.cpf) == cpf.lower()).first()
            if existe:
                flash("Já existe um paciente com esse CPF.", "danger")
                return redirect(url_for("novo_paciente"))

        # valida E-mail único (se informado)
        if email:
            existe_email = Paciente.query.filter(db.func.lower(Paciente.email) == email.lower()).first()
            if existe_email:
                flash("Já existe um paciente com esse e-mail.", "danger")
                return redirect(url_for("novo_paciente"))

        novo = Paciente(
            nome=nome,
            email=email,
            telefone=telefone,
            cpf=cpf,
            data_nascimento=dn,
            sexo=sexo,
            profissional_id=prof_id,
            data_cadastro=datetime.now()
        )
        db.session.add(novo)
        try:
            db.session.commit()
        except IntegrityError:
            db.session.rollback()
            # fallback: se o banco tiver UNIQUE em email/cpf, mostra mensagem amigável
            flash("Não foi possível salvar: e-mail ou CPF já estão cadastrados.", "danger")
            return redirect(url_for("novo_paciente"))

        flash("✅ Paciente cadastrado com sucesso!", "success")
        return redirect(url_for("listar_pacientes"))

    return render_template("novo_paciente.html", fisios=fisios)



# --- Editar Paciente ---
@app.route("/pacientes/editar/<int:id>", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "recepcionista", "instrutor_pilates"])
def editar_paciente(id):
    paciente = Paciente.query.get_or_404(id)

    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    # fisioterapeuta só pode editar seus próprios pacientes
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and paciente.profissional_id != current_user.id:
        flash("Você não pode editar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    if request.method == "POST":
        paciente.nome = (request.form.get("nome") or "").strip()
        email = (request.form.get("email") or "").strip().lower() or None
        paciente.telefone = (request.form.get("telefone") or "").strip() or None
        data_nascimento_raw = (request.form.get("data_nascimento") or "").strip()
        paciente.sexo = (request.form.get("sexo") or "").strip() or None

        cpf = (request.form.get("cpf") or "").strip() or None
        if cpf:
            cpf = cpf.replace(".", "").replace("-", "").replace(" ", "")
            if len(cpf) == 11:
                cpf = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"
        paciente.cpf = cpf

        prof_raw = (request.form.get("profissional_id") or "").strip()
        if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
            paciente.profissional_id = current_user.id
        else:
            paciente.profissional_id = int(prof_raw) if prof_raw.isdigit() else None

        if not paciente.nome:
            flash("O nome é obrigatório.", "danger")
            return render_template("editar_paciente.html", paciente=paciente, fisios=fisios)

        if data_nascimento_raw:
            try:
                paciente.data_nascimento = date.fromisoformat(data_nascimento_raw)
            except ValueError:
                flash("Data de nascimento inválida.", "danger")
                return render_template("editar_paciente.html", paciente=paciente, fisios=fisios)
        else:
            paciente.data_nascimento = None

        if email and Paciente.query.filter(
            db.func.lower(Paciente.email) == email,
            Paciente.id != paciente.id
        ).first():
            flash("Já existe outro paciente com esse e-mail.", "danger")
            return render_template("editar_paciente.html", paciente=paciente, fisios=fisios)

        if cpf and Paciente.query.filter(
            db.func.lower(Paciente.cpf) == cpf.lower(),
            Paciente.id != paciente.id
        ).first():
            flash("Já existe outro paciente com esse CPF.", "danger")
            return render_template("editar_paciente.html", paciente=paciente, fisios=fisios)

        paciente.email = email

        try:
            db.session.commit()
            flash("✅ Dados atualizados com sucesso!", "success")
            return redirect(url_for("listar_pacientes"))
        except IntegrityError:
            db.session.rollback()
            flash("Erro de integridade ao salvar.", "danger")
            return render_template("editar_paciente.html", paciente=paciente, fisios=fisios)

    return render_template("editar_paciente.html", paciente=paciente, fisios=fisios)


# --- Excluir Paciente ---
@app.route("/pacientes/excluir/<int:paciente_id>", methods=["POST"])
@login_required
@role_required(["administrador"])
def excluir_paciente(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)

    # IMPORTANTE:
    # O Paciente possui registros vinculados (declarações, atestados, laudos, exames, etc.).
    # Como as FKs desses registros são NOT NULL, precisamos excluir os dependentes antes.
    # (Alternativa seria configurar cascade delete nos relacionamentos e FKs.)
    try:
        # Exames (remove também imagens associadas, se existirem)
        exames = Exame.query.filter_by(paciente_id=paciente.id).all()
        for ex in exames:
            if ex.imagem:
                img_path = os.path.join(basedir, ex.imagem) if not ex.imagem.startswith("static") else os.path.join(basedir, ex.imagem)
                # Se o caminho vier como "static/...", resolve corretamente; se vier só o nome, tenta na pasta de upload
                if not os.path.isabs(img_path):
                    # tenta pasta padrão
                    alt_path = os.path.join(basedir, app.config['UPLOAD_FOLDER'], ex.imagem)
                    if os.path.exists(alt_path):
                        img_path = alt_path
                if os.path.exists(img_path):
                    try:
                        os.remove(img_path)
                    except OSError:
                        pass

        # Delete em cascata manual (ordem não é crítica aqui)
        Declaracao.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)
        Atestado.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)
        Laudo.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)
        Evolucao.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)
        Exame.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)
        AvaliacaoCompleta.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)
        Agendamento.query.filter_by(paciente_id=paciente.id).delete(synchronize_session=False)

        db.session.delete(paciente)
        db.session.commit()
        flash("Paciente excluído com sucesso!", "success")
    except IntegrityError:
        db.session.rollback()
        flash(
            "Não foi possível excluir o paciente porque existem registros vinculados. "
            "Tente novamente ou remova primeiro os registros (laudos/atestados/declarações/exames).",
            "danger",
        )

    return redirect(url_for("listar_pacientes"))


# --- Agendamentos ---
@app.get("/api/agendamentos")
@login_required
def api_agendamentos():
    start_raw = (request.args.get("start") or "").strip()
    end_raw = (request.args.get("end") or "").strip()

    def _parse_iso(s: str):
        if not s:
            return None
        try:
            return datetime.fromisoformat(s.replace("Z", "+00:00")).replace(tzinfo=None)
        except Exception:
            return None

    start_dt = _parse_iso(start_raw)
    end_dt = _parse_iso(end_raw)

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    prof_raw = (request.args.get("profissional_id") or "").strip()
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        profissional_id = current_user.id
    else:
        profissional_id = int(prof_raw) if prof_raw.isdigit() else None

    q = Agendamento.query.join(Paciente)

    if start_dt:
        q = q.filter(Agendamento.data_consulta >= start_dt)
    if end_dt:
        q = q.filter(Agendamento.data_consulta < end_dt)

    if profissional_id:
        q = q.filter(Agendamento.profissional_id == profissional_id)

    itens = q.order_by(Agendamento.data_consulta.asc()).all()

    def _color_by_status(status: str) -> str:
        s = (status or "").lower()
        if s in ["pendente", "nao_atendido", "não atendido"]:
            return "#dc3545"
        if s in ["em_atendimento", "em atendimento"]:
            return "#ffc107"
        if s in ["finalizado"]:
            return "#198754"
        if s in ["cancelado", "nao_compareceu"]:
            return "#6c757d"
        return "#0d6efd"

    eventos = []
    for a in itens:
        prof_nome = a.profissional.nome if a.profissional else ""
        eventos.append({
            "id": a.id,
            "title": a.paciente.nome,
            "start": a.inicio.isoformat(),  # usa property do seu model
            "end": a.fim.isoformat(),        # usa property do seu model
            "url": url_for("editar_agendamento", agendamento_id=a.id),
            "backgroundColor": _color_by_status(a.status),
            "borderColor": _color_by_status(a.status),
            "extendedProps": {
                "paciente": a.paciente.nome,
                "profissional": prof_nome,
                "status": a.status,
                "descricao": a.descricao or ""
            }
        })

    return jsonify(eventos)


@app.route("/agendamentos", endpoint="agendamentos")
@login_required
@role_required(["administrador", "fisioterapeuta", "recepcionista", "instrutor_pilates"])
def listar_agendamentos():
    """Lista de agendamentos (tabela)."""
    hoje = date.today()

    data_raw = (request.args.get("data") or hoje.strftime("%Y-%m-%d")).strip()
    try:
        data_ref = date.fromisoformat(data_raw)
    except Exception:
        data_ref = hoje

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()

    prof_raw = (request.args.get("profissional_id") or "").strip()
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        profissional_id = current_user.id
    else:
        profissional_id = int(prof_raw) if prof_raw.isdigit() else None

    inicio = datetime.combine(data_ref, datetime.min.time())
    fim = datetime.combine(data_ref, datetime.max.time())

    q = Agendamento.query.join(Paciente)
    if profissional_id:
        q = q.filter(Agendamento.profissional_id == profissional_id)

    agendamentos = (
        q.filter(Agendamento.data_consulta >= inicio, Agendamento.data_consulta <= fim)
         .order_by(Agendamento.data_consulta.asc())
         .all()
    )

    return render_template(
        "agendamentos.html",
        hoje=hoje,
        data_ref=data_ref,
        fisios=fisios,
        profissional_id=profissional_id,
        agendamentos=agendamentos,
    )


@app.route("/agendamentos/novo", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "recepcionista", "fisioterapeuta", "instrutor_pilates"])
def novo_agendamento():
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_([
            "fisioterapeuta",
            "fisio",
            "instrutor_pilates",
            "instrutor de pilates",
            "pilates"
        ])
    ).order_by(Usuario.nome.asc()).all()

    pacientes_q = Paciente.query.order_by(Paciente.nome.asc())
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        pacientes_q = pacientes_q.filter(Paciente.profissional_id == current_user.id)
    pacientes = pacientes_q.all()

    # =========================
    # PRÉ-PREENCHIMENTO (GET)
    # FullCalendar envia ?start=ISO&end=ISO. Vamos preparar pro datetime-local.
    # =========================
    start_q = (request.args.get("start") or "").strip()
    if not start_q:
        # fallback antigo (?data=YYYY-MM-DD)
        start_q = (request.args.get("data") or "").strip()

    data_pref = ""
    if start_q:
        try:
            dt_pref = datetime.fromisoformat(start_q.replace("Z", "+00:00")).replace(tzinfo=None)
            data_pref = dt_pref.strftime("%Y-%m-%dT%H:%M")
        except Exception:
            # se vier só YYYY-MM-DD
            try:
                d = date.fromisoformat(start_q[:10])
                dt_pref = datetime.combine(d, datetime.strptime("08:00", "%H:%M").time())
                data_pref = dt_pref.strftime("%Y-%m-%dT%H:%M")
            except Exception:
                data_pref = ""

    # =========================
    # POST (criar agendamento)
    # =========================
    if request.method == "POST":
        paciente_id = request.form.get("paciente_id")
        data_consulta = request.form.get("data_consulta")
        descricao = (request.form.get("descricao") or "").strip() or None
        prof_raw = (request.form.get("profissional_id") or "").strip()

        if not paciente_id or not data_consulta:
            flash("Selecione paciente e data/hora.", "danger")
            return redirect(url_for("novo_agendamento"))

        paciente = Paciente.query.get_or_404(int(paciente_id))

        # regra: fisioterapeuta só agenda para seus pacientes
        if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and paciente.profissional_id != current_user.id:
            flash("Você não pode agendar para este paciente.", "danger")
            return redirect(url_for("novo_agendamento"))

        try:
            # datetime-local vem como "YYYY-MM-DDTHH:MM"
            dt = datetime.fromisoformat(data_consulta)
        except Exception:
            flash("Data/hora inválida.", "danger")
            return redirect(url_for("novo_agendamento"))

        # valida horário permitido (configurações da clínica)
        cfg = get_clinica_config()
        t_ab = _parse_hhmm(getattr(cfg, "agendamento_abertura", "") or "")
        t_fc = _parse_hhmm(getattr(cfg, "agendamento_fechamento", "") or "")
        if t_ab and t_fc:
            t = dt.time()
            if not (t_ab <= t <= t_fc):
                flash(f"Horário fora do funcionamento ({t_ab.strftime('%H:%M')} - {t_fc.strftime('%H:%M')}).", "danger")
                return redirect(url_for("novo_agendamento"))

        # resolve profissional
        if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
            profissional_id = current_user.id
        else:
            profissional_id = int(prof_raw) if prof_raw.isdigit() else None

        if not profissional_id:
            profissional_id = getattr(paciente, "profissional_id", None)

        ag = Agendamento(
            paciente_id=paciente.id,
            data_consulta=dt,
            descricao=descricao,
            profissional_id=profissional_id,
        )
        db.session.add(ag)
        db.session.commit()

        flash("✅ Agendamento criado!", "success")
        return redirect(url_for("agendamentos", data=dt.date().isoformat()))

    # =========================
    # GET (render)
    # =========================
    return render_template(
        "novo_agendamento.html",
        pacientes=pacientes,
        fisios=fisios,
        data_pref=data_pref,
    )


@app.route("/agendamentos/editar/<int:agendamento_id>", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "recepcionista", "fisioterapeuta", "instrutor_pilates"])
def editar_agendamento(agendamento_id):
    ag = Agendamento.query.get_or_404(agendamento_id)

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    # regra: fisio só pode editar agendamento próprio
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and ag.profissional_id != current_user.id:
        flash("Você não pode editar este agendamento.", "danger")
        return redirect(url_for("agendamentos"))

    fisios = Usuario.query.filter(
        db.func.lower(Usuario.role).in_(["fisioterapeuta", "fisio", "instrutor_pilates", "instrutor de pilates", "pilates"])
    ).order_by(Usuario.nome.asc()).all()

    pacientes_q = Paciente.query.order_by(Paciente.nome.asc())
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
        pacientes_q = pacientes_q.filter(Paciente.profissional_id == current_user.id)
    pacientes = pacientes_q.all()

    if request.method == "POST":
        paciente_id = request.form.get("paciente_id")
        data_consulta = request.form.get("data_consulta")
        descricao = (request.form.get("descricao") or "").strip() or None
        prof_raw = (request.form.get("profissional_id") or "").strip()

        if not paciente_id or not data_consulta:
            flash("Selecione paciente e data/hora.", "danger")
            return redirect(url_for("editar_agendamento", agendamento_id=ag.id))

        paciente = Paciente.query.get_or_404(int(paciente_id))

        if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and paciente.profissional_id != current_user.id:
            flash("Você não pode usar este paciente.", "danger")
            return redirect(url_for("editar_agendamento", agendamento_id=ag.id))

        try:
            dt = datetime.fromisoformat(data_consulta)
        except Exception:
            flash("Data/hora inválida.", "danger")
            return redirect(url_for("editar_agendamento", agendamento_id=ag.id))

        ag.paciente_id = paciente.id
        ag.data_consulta = dt
        ag.descricao = descricao

        if role in ["fisioterapeuta", "fisio", "instrutor_pilates"]:
            ag.profissional_id = current_user.id
        else:
            ag.profissional_id = int(prof_raw) if prof_raw.isdigit() else None

        if not ag.profissional_id:
            ag.profissional_id = getattr(paciente, "profissional_id", None)

        db.session.commit()
        flash("✅ Agendamento atualizado!", "success")
        return redirect(url_for("agendamentos", data=dt.date().isoformat()))

    return render_template(
        "editar_agendamento.html",
        agendamento=ag,
        pacientes=pacientes,
        fisios=fisios,
    )



# --- Detalhes Paciente ---
@app.route("/paciente/<int:paciente_id>")
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def paciente_detalhes(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))
    return render_template("paciente_detalhes.html", paciente=paciente)



# --- Evolução ---
@app.route("/paciente/<int:paciente_id>/evolucao", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def paciente_evolucao(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))


    if request.method == "POST":
        # Aceita tanto input type="date" (YYYY-MM-DD) quanto DD/MM/AAAA
        data_str = (request.form.get("data") or request.form.get("data_evolucao") or request.form.get("data_sessao") or "").strip()

        data_convertida = None
        if data_str:
            # tenta YYYY-MM-DD
            try:
                data_convertida = datetime.strptime(data_str, "%Y-%m-%d").date()
            except Exception:
                data_convertida = None
            # tenta DD/MM/AAAA
            if data_convertida is None:
                try:
                    data_convertida = datetime.strptime(data_str, "%d/%m/%Y").date()
                except Exception:
                    data_convertida = None

        if data_convertida is None:
            # se não veio data ou veio inválida, usa hoje (não trava o salvamento)
            data_convertida = date.today()

        descricao = (request.form.get("descricao") or request.form.get("evolucao") or "").strip()
        if not descricao:
            flash("A descrição é obrigatória.", "danger")
            return redirect(url_for("paciente_evolucao", paciente_id=paciente.id))

        nova_evolucao = Evolucao(
            data=data_convertida,
            descricao=descricao,
            paciente_id=paciente.id
        )
        try:
            db.session.add(nova_evolucao)
            db.session.commit()
            flash("✅ Evolução salva com sucesso!", "success")
        except Exception as e:
            db.session.rollback()
            flash("⚠️ Não foi possível salvar a evolução.", "danger")

        return redirect(url_for("paciente_evolucao", paciente_id=paciente.id))


    evolucoes = Evolucao.query.filter_by(paciente_id=paciente.id).order_by(Evolucao.id.desc()).all()
    return render_template("paciente_evolucao.html", paciente=paciente, evolucoes=evolucoes)


# --- Exames (em página própria) ---
@app.route('/paciente/<int:paciente_id>/exames', methods=['GET'])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def paciente_exames(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    exames = Exame.query.filter_by(paciente_id=paciente.id).order_by(Exame.id.desc()).all()
    return render_template('form_exame.html', paciente=paciente, exames=exames)


@app.route('/paciente/<int:paciente_id>/exames/salvar', methods=['POST'])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def salvar_exame(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))


    tipo_exame = request.form.get('tipo_exame')
    resultados = request.form.get('resultados')
    laudo = request.form.get('laudo')

    imagem_file = request.files.get('imagem')
    imagem_filename = None
    if imagem_file and imagem_file.filename.strip():
        imagem_filename = secure_filename(imagem_file.filename)
        imagem_file.save(os.path.join(app.config['UPLOAD_FOLDER'], imagem_filename))

    exame = Exame(
        paciente_id=paciente.id,
        tipo_exame=tipo_exame,
        resultados=resultados,
        laudo=laudo,
        imagem=imagem_filename
    )
    db.session.add(exame)
    db.session.commit()
    flash('Exame salvo com sucesso!', "success")
    return redirect(url_for('paciente_exames', paciente_id=paciente.id))


# --- Laudos ---
@app.route("/paciente/<int:paciente_id>/laudos", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def paciente_laudos(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))


    if request.method == "POST":
        laudo = Laudo(
            paciente_id=paciente.id,
            titulo=request.form["titulo"],
            conteudo=request.form["conteudo"]
        )
        db.session.add(laudo)
        db.session.commit()
        flash("✅ Laudo salvo com sucesso!", "success")
        return redirect(url_for("paciente_laudos", paciente_id=paciente.id))

    laudos = Laudo.query.filter_by(paciente_id=paciente.id).order_by(Laudo.data.desc()).all()

    # Modelo pré-estabelecido (pode editar antes de salvar)
    cfg = get_clinica_config()
    agora = datetime.now()

    modelo_laudo = f"""
    LAUDO / RELATÓRIO FISIOTERAPÊUTICO

    Data: {agora.strftime('%d/%m/%Y')}

    Paciente: {paciente.nome}
    CPF: {paciente.cpf or '-'}
    Data de nascimento: {paciente.data_nascimento.strftime('%d/%m/%Y') if paciente.data_nascimento else '-'}

    1) Queixa principal:
    -

    2) Avaliação / Achados:
    -

    3) Conduta / Plano terapêutico:
    -

    4) Recomendações:
    -

    Observações:
    -
    """

    return render_template("form_laudo.html", paciente=paciente, laudos=laudos, modelo_laudo=modelo_laudo)
# --- Declarações e Atestados (página única) ---
@app.route("/paciente/<int:paciente_id>/declaracoes", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def paciente_declaracoes(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    # =========================
    # POSTS (mesma página)
    # =========================
    # Declaração
    if request.method == "POST" and request.form.get("form_tipo") == "declaracao":
        conteudo = (request.form.get("conteudo") or "").strip()
        if conteudo:
            nova = Declaracao(paciente_id=paciente.id, conteudo=conteudo)
            db.session.add(nova)
            db.session.commit()
            flash("Declaração cadastrada com sucesso!", "success")
        else:
            flash("Informe o conteúdo da declaração.", "danger")
        return redirect(url_for("paciente_declaracoes", paciente_id=paciente.id))

    # Atestado
    if request.method == "POST" and request.form.get("form_tipo") == "atestado":
        conteudo = (request.form.get("conteudo") or "").strip()
        if conteudo:
            novo = Atestado(paciente_id=paciente.id, conteudo=conteudo)
            db.session.add(novo)
            db.session.commit()
            flash("Atestado cadastrado com sucesso!", "success")
        else:
            flash("Informe o conteúdo do atestado.", "danger")
        return redirect(url_for("paciente_declaracoes", paciente_id=paciente.id))

    # TCLE (DocumentoClinico tipo='tcle')
    if request.method == "POST" and request.form.get("form_tipo") == "tcle":
        conteudo = (request.form.get("conteudo") or "").strip()
        if conteudo:
            doc = DocumentoClinico(
                paciente_id=paciente.id,
                tipo="tcle",
                titulo="TERMO DE CONSENTIMENTO LIVRE E ESCLARECIDO",
                conteudo=conteudo,
                profissional_nome=getattr(current_user, "nome", None),
                profissional_registro=getattr(current_user, "registro", None),
            )
            db.session.add(doc)
            db.session.commit()
            flash("TCLE cadastrado com sucesso!", "success")
        else:
            flash("Informe o conteúdo do TCLE.", "danger")
        return redirect(url_for("paciente_declaracoes", paciente_id=paciente.id))

    # =========================
    # LISTAS
    # =========================
    declaracoes = Declaracao.query.filter_by(paciente_id=paciente.id).order_by(Declaracao.id.desc()).all()
    atestados = Atestado.query.filter_by(paciente_id=paciente.id).order_by(Atestado.id.desc()).all()
    tcles = DocumentoClinico.query.filter_by(paciente_id=paciente.id, tipo="tcle").order_by(DocumentoClinico.criado_em.desc()).all()

    # =========================
    # MODELOS (pré-preenchidos)
    # =========================
    agora = datetime.now()
    nome_clinica = "Clínica Viver Bem"
    prof_nome = getattr(current_user, "nome", "Profissional")
    paciente_nome = paciente.nome or ""
    paciente_cpf = getattr(paciente, "cpf", None) or "__________"

    # Ajusta linguagem conforme o perfil (Fisioterapia x Pilates)
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()

    if role == "instrutor_pilates":
        atendimento_txt = "para sessão/atendimento de Pilates."
        acompanhamento_txt = "está em acompanhamento/sessões de Pilates nesta clínica,"
        tratamento_txt = "pilates"
    else:
        atendimento_txt = "para atendimento fisioterapêutico."
        acompanhamento_txt = "está em acompanhamento/atendimento fisioterapêutico nesta clínica,"
        tratamento_txt = "tratamento fisioterapêutico"

    modelo_declaracao = (
        f"DECLARAÇÃO DE COMPARECIMENTO\n\n"
        f"Declaro para os devidos fins que o(a) paciente {paciente_nome}, CPF {paciente_cpf}, "
        f"compareceu a {nome_clinica} em {agora.strftime('%d/%m/%Y')} às {agora.strftime('%H:%M')} "
        f"{atendimento_txt}\n\n"
        f"Sem mais.\n\n"
        f"{nome_clinica}\n\n"
        f"Profissional responsável: {prof_nome}"
    )

    modelo_atestado = (
        f"ATESTADO\n\n"
        f"Atesto para os devidos fins que o(a) paciente {paciente_nome}, CPF {paciente_cpf}, "
        f"{acompanhamento_txt} "
        f"necessitando de ____ dias de afastamento, a partir de {agora.strftime('%d/%m/%Y')}.\n\n"
        f"{nome_clinica}\n\n"
        f"Profissional responsável: {prof_nome}"
    )

    modelo_tcle = f"""TERMO DE CONSENTIMENTO LIVRE E ESCLARECIDO

Declaro que eu, ____________________________________________, CPF __________________________, RG __________________________, nascido(a) em ____/____/________, fui devidamente informado(a) e esclarecido(a) sobre o {tratamento_txt} ao qual serei submetido(a), compreendendo seus objetivos, procedimentos, possíveis benefícios, riscos e desconfortos, bem como a necessidade de minha colaboração para o sucesso do tratamento.

Estou ciente de que os resultados podem variar de acordo com minha condição clínica e que não há garantia de cura.

Autorizo, de forma livre e consciente, a realização do {tratamento_txt} proposto, comprometendo-me a fornecer informações verdadeiras sobre meu estado de saúde e a seguir as orientações do profissional responsável.

Declaro, ainda, que tive a oportunidade de esclarecer todas as minhas dúvidas e que concordo com a realização do atendimento fisioterapêutico, firmando o presente aceite no local _______________________________, na data ____/____/________, mediante minha assinatura.
"""

    return render_template(
        "declaracoes_atestados.html",
        paciente=paciente,
        declaracoes=declaracoes,
        atestados=atestados,
        tcles=tcles,
        modelo_declaracao=modelo_declaracao,
        modelo_atestado=modelo_atestado,
        modelo_tcle=modelo_tcle,
    )
@app.route("/paciente/<int:paciente_id>/atestados", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "instrutor_pilates"])
def paciente_atestados(paciente_id):
    """
    Mantido para compatibilidade com templates que usam
    url_for('paciente_atestados', paciente_id=...).
    GET -> redireciona para a página unificada de declarações/atestados.
    POST -> cria o atestado e volta para a página unificada.
    """
    paciente = Paciente.query.get_or_404(paciente_id)

    if request.method == "POST":
        conteudo = (request.form.get("conteudo") or "").strip()
        if conteudo:
            novo = Atestado(paciente_id=paciente.id, conteudo=conteudo)
            db.session.add(novo)
            db.session.commit()
            flash("Atestado cadastrado com sucesso!", "success")
        else:
            flash("Informe o conteúdo do atestado.", "danger")

    return redirect(url_for("paciente_declaracoes", paciente_id=paciente.id))


# --- Avaliações (mantida) ---
@app.route("/paciente/<int:paciente_id>/avaliacao", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "fisioterapeuta", "fisio"])
def paciente_avaliacao(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if role == "instrutor_pilates":
        flash("Seu perfil não tem acesso à avaliação fisioterapêutica.", "danger")
        return redirect(url_for("paciente_detalhes", paciente_id=paciente.id))
    if not paciente_permitido(paciente):
        ...
    form = AvaliacaoForm()

    if request.method == "POST":
        avaliacao = AvaliacaoCompleta(
            paciente_id=paciente.id,
            pa=request.form.get("pa"),
            fc=request.form.get("fc"),
            spo2=request.form.get("spo2"),
            apresentacao=request.form.get("apresentacao"),
            hda=request.form.get("hda"),
            hpp=request.form.get("hpp"),
            cp=request.form.get("cp"),
            medicamentos_exames=request.form.get("medicamentos_exames"),
            tratamentos_previos=request.form.get("tratamentos_previos"),
            postura=request.form.get("postura"),
            edema=request.form.get("edema"),
            marcha=request.form.get("marcha"),
            simetria=request.form.get("simetria"),
            palpacao=request.form.get("palpacao"),
            tonus=request.form.get("tonus"),
            crepitacao=request.form.get("crepitacao"),
            forca_mmss=request.form.get("forca_mmss"),
            forca_mmii=request.form.get("forca_mmii"),
            forca_tronco=request.form.get("forca_tronco"),
            forca_outros=request.form.get("forca_outros"),
            testes_especiais=request.form.get("testes_especiais"),
            resultados_testes=request.form.get("resultados_testes"),
            diagnostico=request.form.get("diagnostico"),
            plano_tratamento=request.form.get("plano_tratamento"),
            observacoes=request.form.get("observacoes"),
        )
        db.session.add(avaliacao)
        db.session.commit()
        flash("✅ Avaliação salva com sucesso!", "success")
        return redirect(url_for("paciente_avaliacao", paciente_id=paciente.id))

    avaliacoes = AvaliacaoCompleta.query.filter_by(paciente_id=paciente.id).all()
    return render_template("paciente_avaliacao.html", paciente=paciente, form=form, avaliacoes=avaliacoes)




# --- Avaliação (Pilates) ---
@app.route("/paciente/<int:paciente_id>/avaliacao-pilates", methods=["GET", "POST"])
@login_required
@role_required(["administrador", "instrutor_pilates"])
def paciente_avaliacao_pilates(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)

    # Bloqueia fisio de ver avaliação de Pilates
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if role in ["fisioterapeuta", "fisio"]:
        flash("Seu perfil não tem acesso à avaliação de Pilates.", "danger")
        return redirect(url_for("paciente_detalhes", paciente_id=paciente_id))

    # Regra: instrutor só acessa pacientes dele
    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    if request.method == "POST":
        avaliacao = AvaliacaoPilates(
            paciente_id=paciente.id,
            objetivo=(request.form.get("objetivo") or "").strip() or None,
            queixa_principal=(request.form.get("queixa_principal") or "").strip() or None,
            historico=(request.form.get("historico") or "").strip() or None,
            nivel=(request.form.get("nivel") or "").strip() or None,
            postura=(request.form.get("postura") or "").strip() or None,
            respiracao=(request.form.get("respiracao") or "").strip() or None,
            mobilidade=(request.form.get("mobilidade") or "").strip() or None,
            flexibilidade=(request.form.get("flexibilidade") or "").strip() or None,
            estabilidade_centro=(request.form.get("estabilidade_centro") or "").strip() or None,
            controle_motor=(request.form.get("controle_motor") or "").strip() or None,
            testes_funcionais=(request.form.get("testes_funcionais") or "").strip() or None,
            plano=(request.form.get("plano") or "").strip() or None,
            observacoes=(request.form.get("observacoes") or "").strip() or None,
        )
        db.session.add(avaliacao)
        db.session.commit()
        flash("✅ Avaliação de Pilates salva com sucesso!", "success")
        return redirect(url_for("paciente_avaliacao_pilates", paciente_id=paciente.id))

    avaliacoes = (
        AvaliacaoPilates.query
        .filter_by(paciente_id=paciente.id)
        .order_by(AvaliacaoPilates.data.desc())
        .all()
    )

    return render_template(
        "paciente_avaliacao_pilates.html",
        paciente=paciente,
        avaliacoes=avaliacoes
    )


# --- Detalhes da Avaliação (Pilates) ---
@app.route("/avaliacao-pilates/<int:avaliacao_id>")
@login_required
@role_required(["administrador", "instrutor_pilates"])
def avaliacao_pilates_detalhe(avaliacao_id):
    avaliacao = AvaliacaoPilates.query.get_or_404(avaliacao_id)
    paciente = Paciente.query.get_or_404(avaliacao.paciente_id)

    # Bloqueia fisio de ver avaliação de Pilates
    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if role in ["fisioterapeuta", "fisio"]:
        flash("Seu perfil não tem acesso à avaliação de Pilates.", "danger")
        return redirect(url_for("paciente_detalhes", paciente_id=paciente.id))

    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    return render_template(
        "avaliacao_pilates_detalhes.html",
        paciente=paciente,
        avaliacao=avaliacao,
    )


@app.route("/avaliacao-pilates/<int:avaliacao_id>/pdf")
@login_required
def avaliacao_pilates_pdf(avaliacao_id):
    """Gera PDF da Avaliação de Pilates em padrão ABNT (margens 3/2/3/2),
    com cabeçalho em todas as páginas e carimbo/linha/cargo apenas na última.
    """

    av = AvaliacaoPilates.query.get_or_404(avaliacao_id)
    paciente = Paciente.query.get_or_404(av.paciente_id)
    cfg = get_clinica_config()

    # Cargo (rótulo amigável)
    cargo_raw = (getattr(current_user, "tipo", None) or getattr(current_user, "role", "") or "").strip().lower()
    cargo = {
        "admin": "Administrador",
        "administrador": "Administrador",
        "fisioterapeuta": "Fisioterapeuta",
        "recepcionista": "Recepcionista",
        "secretario": "Recepcionista",
        "secretária": "Recepcionista",
        "secretária(o)": "Recepcionista",
        "instrutor_pilates": "Instrutor de Pilates",
        "instrutor de pilates": "Instrutor de Pilates",
        "pilates": "Instrutor de Pilates",
    }.get(cargo_raw, (cargo_raw.capitalize() if cargo_raw else ""))

    assinatura_path = getattr(cfg, "assinatura_path", None) or getattr(current_user, "assinatura_path", None)

    # arquivo de saída
    base_dir = os.path.abspath(os.path.dirname(__file__))
    os.makedirs(os.path.join(base_dir, "instance"), exist_ok=True)
    out_path = os.path.join(base_dir, "instance", f"avaliacao_pilates_{avaliacao_id}.pdf")

    c = canvas.Canvas(out_path, pagesize=A4)
    page_w, page_h = A4

    # --- ABNT ---
    M_LEFT = 3 * cm
    M_RIGHT = 2 * cm
    M_TOP = 3 * cm
    M_BOTTOM = 2 * cm
    usable_w = page_w - M_LEFT - M_RIGHT

    styles = getSampleStyleSheet()
    style_section = ParagraphStyle(
        "SectionTitlePilates",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#1f5fbf"),
        spaceAfter=6,
        spaceBefore=10,
    )
    style_label = ParagraphStyle(
        "LabelPilates",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=10,
        leading=13,
        spaceAfter=2,
    )
    style_value = ParagraphStyle(
        "ValuePilates",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=11,
        leading=14,
        leftIndent=0.35 * cm,
        spaceAfter=6,
    )
    style_title = ParagraphStyle(
        "DocTitlePilates",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=18,
        spaceAfter=10,
    )

    def start_page() -> float:
        _draw_header_logo(c, cfg, margin_left=M_LEFT, margin_right=M_RIGHT, margin_top=M_TOP)
        return page_h - (M_TOP + 1.6 * cm)

    y = start_page()

    def new_page():
        nonlocal y
        c.showPage()
        y = start_page()

    def ensure_space(h_needed: float):
        nonlocal y
        if (y - h_needed) < M_BOTTOM:
            new_page()

    def draw_paragraph(p: Paragraph):
        nonlocal y
        w, h = p.wrap(usable_w, y - M_BOTTOM)
        ensure_space(h + 2)
        p.drawOn(c, M_LEFT, y - h)
        y -= (h + 2)

    def section(title: str):
        draw_paragraph(Paragraph(title, style_section))

    def field(label: str, value):
        draw_paragraph(Paragraph(label, style_label))
        vv = (value or "").strip() or "-"
        draw_paragraph(Paragraph(vv.replace("\n", "<br/>") , style_value))

    # Cabeçalho do documento
    draw_paragraph(Paragraph("AVALIAÇÃO DE PILATES", style_title))
    field("Paciente", paciente.nome)
    field("Data", av.data.strftime("%d/%m/%Y"))

    section("Dados gerais")
    field("Objetivo", av.objetivo)
    field("Nível", av.nivel)
    field("Queixa principal", av.queixa_principal)
    field("Histórico / Anamnese", av.historico)

    section("Avaliação")
    field("Postura", av.postura)
    field("Respiração", av.respiracao)
    field("Mobilidade", av.mobilidade)
    field("Flexibilidade", av.flexibilidade)
    field("Estabilidade do centro", av.estabilidade_centro)
    field("Controle motor", av.controle_motor)
    field("Testes funcionais", av.testes_funcionais)

    section("Conduta")
    field("Plano", av.plano)
    field("Observações", av.observacoes)

    # rodapé apenas na última página
    draw_footer_stamp_block_right(
        c,
        cargo,
        assinatura_path,
        margin_right=M_RIGHT,
        margin_bottom=M_BOTTOM,
    )

    c.save()
    filename = f"avaliacao_pilates_{paciente.id}_{paciente.nome}.pdf"
    return send_file(out_path, as_attachment=False, download_name=filename, mimetype="application/pdf")

# --- Detalhes da Avaliação ---
@app.route("/avaliacao/<int:avaliacao_id>")
@login_required
@role_required(["administrador", "fisioterapeuta"])
def avaliacao_detalhe(avaliacao_id):
    avaliacao = AvaliacaoCompleta.query.get_or_404(avaliacao_id)
    return render_template("avaliacao_detalhes.html", avaliacao=avaliacao)


# Mantido para compatibilidade com links antigos.
@app.route('/alterar_senha', methods=['GET', 'POST'])
@login_required
def alterar_senha():
    return trocar_senha()


@app.route('/minha_conta', methods=['GET', 'POST'])
@login_required
@role_required(['fisioterapeuta'])
def minha_conta():
    """Configurações limitadas ao profissional (fisioterapeuta)."""
    if request.method == 'POST':
        nome = (request.form.get('nome') or '').strip()
        telefone = (request.form.get('telefone') or '').strip()

        if nome:
            current_user.nome = nome
        if telefone is not None:
            # campo opcional
            try:
                current_user.telefone = telefone
            except Exception:
                pass

        # Upload do carimbo/assinatura individual
        file = request.files.get('carimbo')
        if file and file.filename:
            if not _allowed_carimbo_file(file.filename):
                flash('Formato de arquivo não permitido. Use PNG/JPG/JPEG/WEBP.', 'danger')
                return redirect(url_for('minha_conta'))

            ext = file.filename.rsplit('.', 1)[1].lower()
            filename = secure_filename(f'usuario_{current_user.id}_carimbo.{ext}')
            save_abs = os.path.join(app.config['CARIMBO_UPLOAD_FOLDER'], filename)
            file.save(save_abs)

            # salva caminho relativo
            rel_path = os.path.join('static', 'uploads', 'carimbos', filename).replace('\\', '/')
            try:
                current_user.assinatura_path = rel_path
            except Exception:
                pass

        try:
            db.session.commit()
            flash('Dados atualizados com sucesso.', 'success')
        except Exception:
            db.session.rollback()
            flash('Não foi possível salvar suas alterações. Tente novamente.', 'danger')

        return redirect(url_for('minha_conta'))

    return render_template('minha_conta.html')





# --- PDF: Declaração ---
@app.route("/declaracao/<int:declaracao_id>/pdf", methods=["GET"])
@login_required
@role_required(["administrador", "fisioterapeuta"])
def pdf_declaracao(declaracao_id):
    declaracao = Declaracao.query.get_or_404(declaracao_id)
    paciente = Paciente.query.get_or_404(declaracao.paciente_id)

    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    linhas = (declaracao.conteudo or "").splitlines()
    cfg = get_clinica_config()
    assinatura_linha = f"{current_user.nome} - {current_user_role_label()}"
    buffer = gerar_pdf_texto("Declaração", linhas, cfg=cfg, solicitante_nome=getattr(current_user, "nome", None), solicitante_funcao=current_user_role_label())
    buffer.seek(0)

    nome = (paciente.nome or "paciente").strip().replace(" ", "_")
    arquivo = f"declaracao_{nome}_{declaracao.id}.pdf"
    return send_file(buffer, as_attachment=True, download_name=arquivo, mimetype="application/pdf")


# --- PDF: Atestado ---
@app.route("/atestado/<int:atestado_id>/pdf", methods=["GET"])
@login_required
@role_required(["administrador", "fisioterapeuta"])
def pdf_atestado(atestado_id):
    atestado = Atestado.query.get_or_404(atestado_id)
    paciente = Paciente.query.get_or_404(atestado.paciente_id)

    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    linhas = (atestado.conteudo or "").splitlines()
    cfg = get_clinica_config()
    assinatura_linha = f"{current_user.nome} - {current_user_role_label()}"
    buffer = gerar_pdf_texto("Atestado", linhas, cfg=cfg, solicitante_nome=getattr(current_user, "nome", None), solicitante_funcao=current_user_role_label())
    buffer.seek(0)

    nome = (paciente.nome or "paciente").strip().replace(" ", "_")
    arquivo = f"atestado_{nome}_{atestado.id}.pdf"
    return send_file(buffer, as_attachment=True, download_name=arquivo, mimetype="application/pdf")


# --- PDF: Laudo ---
@app.route("/laudo/<int:laudo_id>/pdf", methods=["GET"])
@login_required
@role_required(["administrador", "fisioterapeuta"])
def pdf_laudo(laudo_id):
    laudo = Laudo.query.get_or_404(laudo_id)
    paciente = Paciente.query.get_or_404(laudo.paciente_id)

    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    titulo_pdf = f"Laudo - {laudo.titulo}" if laudo.titulo else "Laudo"
    linhas = (laudo.conteudo or "").splitlines()

    cfg = get_clinica_config()
    assinatura_linha = f"{current_user.nome} - {current_user_role_label()}"
    buffer = gerar_pdf_texto(titulo_pdf, linhas, cfg=cfg, solicitante_nome=getattr(current_user, "nome", None), solicitante_funcao=current_user_role_label())
    buffer.seek(0)

    nome = (paciente.nome or "paciente").strip().replace(" ", "_")
    arquivo = f"laudo_{nome}_{laudo.id}.pdf"
    return send_file(buffer, as_attachment=True, download_name=arquivo, mimetype="application/pdf")

# --- PDF: TCLE ---
@app.route("/tcle/<int:tcle_id>/pdf", methods=["GET"])
@login_required
@role_required(["administrador", "fisioterapeuta"])
def pdf_tcle(tcle_id):
    tcle = DocumentoClinico.query.get_or_404(tcle_id)
    paciente = Paciente.query.get_or_404(tcle.paciente_id)

    if not paciente_permitido(paciente):
        flash("Você não tem permissão para acessar este paciente.", "danger")
        return redirect(url_for("listar_pacientes"))

    # segurança: só gera PDF para documentos do tipo TCLE
    if (tcle.tipo or "").strip().lower() != "tcle":
        abort(404)

    linhas = (tcle.conteudo or "").splitlines()
    cfg = get_clinica_config()

    buffer = gerar_pdf_texto(
        "TERMO DE CONSENTIMENTO LIVRE E ESCLARECIDO",
        linhas,
        cfg=cfg,
        solicitante_nome=getattr(current_user, "nome", None),
        solicitante_funcao=current_user_role_label(),
    )
    buffer.seek(0)

    nome = (paciente.nome or "paciente").strip().replace(" ", "_")
    arquivo = f"tcle_{nome}_{tcle.id}.pdf"
    return send_file(buffer, as_attachment=True, download_name=arquivo, mimetype="application/pdf")

@app.route("/pacientes/<int:paciente_id>/documentos/modelo", methods=["GET"])
@login_required
@role_required(["administrador", "fisioterapeuta", "recepcionista"])
def carregar_modelo_documento(paciente_id):
    """Carrega um modelo HTML de documento (AJAX) já preenchido."""
    modelo = (request.args.get("modelo") or "").strip()

    # Segurança básica contra path traversal
    if (not modelo) or (".." in modelo) or ("/" in modelo) or ("\\" in modelo) or (not modelo.endswith(".html")):
        return jsonify({"error": "Modelo inválido"}), 400

    paciente = Paciente.query.get_or_404(paciente_id)
    if not paciente_permitido(paciente):
        return jsonify({"error": "Sem permissão para este paciente"}), 403

    cfg = get_clinica_config()
    clinica = {
        "nome": getattr(cfg, "nome", "Clínica Viver Bem"),
        "endereco": getattr(cfg, "endereco", "") or "",
        "telefone": getattr(cfg, "telefone", "") or "",
        "email": getattr(cfg, "email", "") or "",
    }

    profissional = {
        "nome": getattr(current_user, "nome", "Profissional"),
        "crefito": getattr(current_user, "registro", "") if hasattr(current_user, "registro") else "",
    }

    agora = datetime.now()
    contexto = {
        "paciente": paciente,
        "clinica": clinica,
        "profissional": profissional,
        "data_hoje": agora.strftime("%d/%m/%Y"),
        "hora_hoje": agora.strftime("%H:%M"),
        "dias_afastamento": 3,
    }

    caminho = os.path.join(app.root_path, "templates", "modelos_documentos", modelo)
    if not os.path.exists(caminho):
        return jsonify({"error": "Modelo não encontrado"}), 404

    html_preenchido = render_template(f"modelos_documentos/{modelo}", **contexto)
    return jsonify({"html": html_preenchido})



@app.route("/atendimento/<int:atendimento_id>/pdf")
@login_required
@role_required(["administrador", "fisioterapeuta"])
def atendimento_pdf(atendimento_id):
    atendimento = Atendimento.query.get_or_404(atendimento_id)
    paciente = atendimento.paciente

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and atendimento.profissional_id != current_user.id:
        flash("Você não pode acessar este PDF.", "danger")
        return redirect(url_for("atendimentos"))


    cfg = get_clinica_config()
    solicitante_nome = getattr(current_user, "nome", None)
    solicitante_funcao = current_user_role_label()

    # Se houver evolução no atendimento, garante registro em "evolucoes" ao gerar o PDF
    evolucao_txt = (getattr(atendimento, "evolucao_text", "") or "").strip()
    if evolucao_txt:
        ja_existe = (
            Evolucao.query
            .filter_by(paciente_id=atendimento.paciente_id, data=date.today(), descricao=evolucao_txt)
            .first()
        )
        if not ja_existe:
            db.session.add(Evolucao(paciente_id=atendimento.paciente_id, data=date.today(), descricao=evolucao_txt))
            db.session.commit()

# Geração de PDF (A4) com layout compacto

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=14*mm, rightMargin=14*mm, topMargin=34*mm, bottomMargin=24*mm
    )
    styles = getSampleStyleSheet()
    h = ParagraphStyle("h", parent=styles["Heading2"], spaceAfter=6)
    s = ParagraphStyle("s", parent=styles["Normal"], fontSize=10, leading=12)
    mono = ParagraphStyle("mono", parent=styles["Normal"], fontSize=10, leading=12)

    inicio = atendimento.data_inicio.strftime("%d/%m/%Y %H:%M") if atendimento.data_inicio else "-"
    fim = atendimento.data_fim.strftime("%d/%m/%Y %H:%M") if atendimento.data_fim else "-"
    status = "Finalizado" if atendimento.status == "finalizado" else "Em andamento"
    evol = (getattr(atendimento, "evolucao_text", "") or "").strip()

    story = []
    story.append(Paragraph("Evolução do Paciente", h))
    story.append(Paragraph(f"<b>Paciente:</b> {paciente.nome}", s))
    story.append(Paragraph(f"<b>Atendimento</b> &nbsp;&nbsp; <b>Status:</b> {status}", s))
    story.append(Paragraph(f"<b>Início:</b> {inicio} &nbsp;&nbsp; <b>Fim:</b> {fim}", s))
    story.append(Spacer(1, 8))


    # Carimbo/assinatura ao final de CADA evolução

    def _stamp_flowable(cargo_txt: str, assinatura_path: Optional[str]):
        w = 7.5 * cm
        img_h = 1.2 * cm
        linha_h = 0.35 * cm
        cargo_h = 0.45 * cm

        img = ""
        if assinatura_path:
            try:
                abs_ass = os.path.join(basedir, assinatura_path) if not os.path.isabs(assinatura_path) else assinatura_path
                if os.path.exists(abs_ass):
                    img = RLImage(abs_ass, width=w, height=img_h, kind="proportional")
            except Exception:
                img = ""

        tbl = Table(
            [[ "", img ],
             [ "", "" ],
             [ "", cargo_txt or "" ]],
            colWidths=[None, w],
            rowHeights=[img_h, linha_h, cargo_h],
            hAlign="LEFT",
        )
        tbl.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("ALIGN", (1,0), (1,2), "CENTER"),
            ("LINEABOVE", (1,1), (1,1), 0.8, rl_colors.black),
            ("FONTSIZE", (1,2), (1,2), 9),
        ]))
        return tbl

    # Busca evoluções vinculadas ao atendimento (ordem cronológica)
    evolucoes = (
        Evolucao.query
        .filter(Evolucao.atendimento_id == atendimento.id)
        .order_by(Evolucao.data.asc(), Evolucao.criado_em.asc(), Evolucao.id.asc())
        .all()
    )

    # Compatibilidade: se ainda não existir registro antigo, cai no texto do atendimento
    if not evolucoes:
        evol_txt = (getattr(atendimento, "evolucao_text", "") or "").strip()
        if evol_txt:
            # tenta registrar para manter histórico e ordem
            try:
                registrar_evolucao_atendimento(atendimento, evol_txt)
                db.session.commit()
                evolucoes = (
                    Evolucao.query
                    .filter(Evolucao.atendimento_id == atendimento.id)
                    .order_by(Evolucao.data.asc(), Evolucao.criado_em.asc(), Evolucao.id.asc())
                    .all()
                )
            except Exception:
                db.session.rollback()

    if not evolucoes:
        story.append(Paragraph("<b>Evolução:</b> (não informada)", s))
    else:
        assinatura_path = getattr(current_user, "assinatura_path", None) or getattr(cfg, "assinatura_path", None)
        for i, ev in enumerate(evolucoes, start=1):
            dt_txt = ev.criado_em.strftime("%d/%m/%Y %H:%M") if getattr(ev, "criado_em", None) else (ev.data.strftime("%d/%m/%Y") if ev.data else "")
            story.append(Paragraph(f"<b>Evolução {i}:</b> <span fontSize='9'>({dt_txt})</span>", s))
            story.append(Spacer(1, 4))
            ev_html = "<br/>".join([escape(line) for line in (ev.descricao or "").splitlines()])
            story.append(Paragraph(ev_html, mono))
            story.append(Spacer(1, 10))
            story.append(_stamp_flowable("", assinatura_path))
            if i != len(evolucoes):
                story.append(Spacer(1, 14))



    def _hf(cnv, d):
        _pdf_draw_header_footer(cnv, d, cfg=cfg, solicitante_nome=solicitante_nome, solicitante_funcao=solicitante_funcao)

    doc.build(story, onFirstPage=_hf, onLaterPages=_hf)
    buf.seek(0)
    filename = f"atendimento_{atendimento.id}_{paciente.nome}.pdf"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")


@app.route("/paciente/<int:paciente_id>/evolucoes/pdf", methods=["GET","POST"])
@login_required
@role_required(["administrador", "fisioterapeuta"])
def atendimentos_pdf_selecao(paciente_id):
    paciente = Paciente.query.get_or_404(paciente_id)

    role = (getattr(current_user, "role_norm", None) or "").strip().lower()
    if not role:
        role = (getattr(current_user, "role", "") or "").strip().lower()
    if role in ["fisioterapeuta", "fisio", "instrutor_pilates"] and getattr(paciente, "profissional_id", None) != current_user.id:
        flash("Você não pode acessar este paciente.", "danger")
        return redirect(url_for("atendimentos"))

    # Aceita GET (links/botões) e POST (form com checkboxes)
    if request.method == "GET":
        ids = request.args.getlist("atendimentos_ids") or request.args.getlist("ids")
        at_id = (request.args.get("atendimento_id") or request.args.get("id") or "").strip()
        if at_id.isdigit():
            ids = ids + [at_id]
    else:
        ids = request.form.getlist("atendimentos_ids")

    ids_int = [int(i) for i in ids if str(i).isdigit()]

    if not ids_int:
        flash("Selecione pelo menos um atendimento finalizado para baixar o PDF.", "danger")
        return redirect(url_for("atendimentos_por_paciente", paciente_id=paciente.id))

    atendimentos_sel = (
        Atendimento.query
        .filter(Atendimento.paciente_id == paciente.id, Atendimento.id.in_(ids_int), Atendimento.status == "finalizado")
        .order_by(Atendimento.data_inicio.asc())
        .all()
    )

    if not atendimentos_sel:
        flash("Nenhum atendimento finalizado selecionado.", "danger")
        return redirect(url_for("atendimentos_por_paciente", paciente_id=paciente.id))

    cfg = get_clinica_config()
    solicitante_nome = getattr(current_user, "nome", None)
    solicitante_funcao = current_user_role_label()


    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        # ABNT: 3cm (esq/top) e 2cm (dir/inf). Topo maior para caber o cabeçalho.
        leftMargin=3*cm, rightMargin=2*cm, topMargin=4.8*cm, bottomMargin=2.2*cm
    )
    styles = getSampleStyleSheet()
    title = ParagraphStyle("title", parent=styles["Heading2"], spaceAfter=6)
    small = ParagraphStyle("small", parent=styles["Normal"], fontSize=9.5, leading=11)
    mono = ParagraphStyle("mono", parent=styles["Normal"], fontSize=9.5, leading=11)

    # Para evitar "Evolução: (...)" ficar no fim da página anterior:
    ev_header = ParagraphStyle("ev_header", parent=small, keepWithNext=1, spaceAfter=0)
    ev_session = ParagraphStyle("ev_session", parent=small, keepWithNext=1, spaceAfter=0)

    # --- Carimbo/assinatura ao final de CADA evolução (como no exemplo) ---

    def _stamp_flowable(cargo_txt: str, assinatura_path: Optional[str]):
        # bloco à direita: área para assinatura + linha + cargo
        w = 7.5 * cm
        img_h = 1.2 * cm
        linha_h = 0.35 * cm
        cargo_h = 0.45 * cm

        img = ""
        if assinatura_path:
            try:
                abs_ass = os.path.join(basedir, assinatura_path) if not os.path.isabs(assinatura_path) else assinatura_path
                if os.path.exists(abs_ass):
                    img = RLImage(abs_ass, width=w, height=img_h, kind="proportional")
            except Exception:
                img = ""

        # Linha (traço) via TableStyle LINEABOVE
        tbl = Table(
            [[ "", img ],
             [ "", "" ],
             [ "", cargo_txt or "" ]],
            colWidths=[None, w],
            rowHeights=[img_h, linha_h, cargo_h],
            hAlign="LEFT",
        )
        tbl.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("ALIGN", (1,0), (1,2), "CENTER"),
            ("LINEABOVE", (1,1), (1,1), 0.8, rl_colors.black),
            ("FONTSIZE", (1,2), (1,2), 9),
        ]))
        return tbl

    story = []
    story.append(Paragraph("Evoluções do Paciente", title))
    story.append(Paragraph(f"<b>Paciente:</b> {paciente.nome}", small))
    story.append(Spacer(1, 8))


    # Coleta todas as evoluções ligadas aos atendimentos selecionados (ordem cronológica)
    atend_ids = [a.id for a in atendimentos_sel]
    evolucoes_sel = (
        Evolucao.query
        .filter(Evolucao.atendimento_id.in_(atend_ids))
        .order_by(Evolucao.data.asc(), Evolucao.criado_em.asc(), Evolucao.id.asc())
        .all()
    )

    # Compatibilidade: se algum atendimento antigo tiver apenas evolucao_text, registra 1 evolução
    precisa_commit = False
    for a in atendimentos_sel:
        if (getattr(a, "evolucao_text", "") or "").strip():
            existe = Evolucao.query.filter(Evolucao.atendimento_id == a.id).first()
            if not existe:
                if registrar_evolucao_atendimento(a, a.evolucao_text):
                    precisa_commit = True

    if precisa_commit:
        db.session.commit()
        evolucoes_sel = (
            Evolucao.query
            .filter(Evolucao.atendimento_id.in_(atend_ids))
            .order_by(Evolucao.data.asc(), Evolucao.criado_em.asc(), Evolucao.id.asc())
            .all()
        )
    if not evolucoes_sel:
        story.append(Paragraph("Nenhuma evolução registrada para as sessões selecionadas.", small))
    else:
        for idx, ev in enumerate(evolucoes_sel, start=1):
            a = ev.atendimento
            evol_txt = (ev.descricao or '').strip()
            inicio = a.data_inicio.strftime("%d/%m/%Y %H:%M") if a.data_inicio else "-"
            fim = a.data_fim.strftime("%d/%m/%Y %H:%M") if a.data_fim else "-"

            dt_ev = ev.criado_em.strftime('%d/%m/%Y %H:%M') if getattr(ev, 'criado_em', None) else ''

            # Cabeçalho da evolução (mantém junto do próximo parágrafo)
            story.append(Paragraph(f"<b>Evolução:</b> ({dt_ev})", ev_header))
            story.append(Paragraph(f"<b>Sessão</b> &nbsp;&nbsp; <b>Início:</b> {inicio} &nbsp;&nbsp; <b>Fim:</b> {fim}", ev_session))
            story.append(Spacer(1, 4))

            # Corpo: quebra por linhas preservando parágrafos
            lines = [ln.rstrip() for ln in (evol_txt.splitlines() if evol_txt else [])]
            if not any(ln.strip() for ln in lines):
                story.append(Paragraph("—", mono))
            else:
                for ln in lines:
                    if not ln.strip():
                        story.append(Spacer(1, 6))
                        continue
                    story.append(Paragraph(escape(ln), mono))

            # Carimbo/assinatura INDIVIDUAL (por profissional do atendimento)
            prof_user = None
            try:
                if getattr(a, "profissional_id", None):
                    prof_user = Usuario.query.get(a.profissional_id)
            except Exception:
                prof_user = None

            assinatura_individual = getattr(prof_user, "assinatura_path", None) if prof_user else None
            assinatura_final = assinatura_individual or getattr(cfg, "assinatura_path", None)

            cargo_txt = ""
            if prof_user:
                cargo_txt = f"{prof_user.nome} — Fisioterapeuta"

            story.append(Spacer(1, 10))
            story.append(_stamp_flowable(cargo_txt, assinatura_final))

            if idx != len(evolucoes_sel):
                story.append(Spacer(1, 18))
    def _hf(cnv, d):
        _pdf_draw_header_footer(cnv, d, cfg=cfg, solicitante_nome=solicitante_nome, solicitante_funcao=solicitante_funcao)

    doc.build(story, onFirstPage=_hf, onLaterPages=_hf)
    buf.seek(0)
    filename = f"evolucoes_{paciente.id}_{paciente.nome}.pdf"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/pdf")

def _br_datetime_now():
    return datetime.now().strftime("%d/%m/%Y às %H:%M")

def _resolve_fs_path(p: str):
    """Resolve caminho relativo/absoluto para arquivo no projeto."""
    if not p:
        return None
    p = str(p).strip()
    if not p:
        return None
    # já é absoluto
    if os.path.isabs(p) and os.path.exists(p):
        return p
    # tenta relativo ao diretório do app.py
    base = os.path.abspath(os.path.dirname(__file__))
    cand = os.path.join(base, p)
    if os.path.exists(cand):
        return cand
    # tenta direto
    if os.path.exists(p):
        return p
    return None

def draw_footer_stamp_block_right(
    c: canvas.Canvas,
    cargo: str,
    assinatura_path: str = None,
    *,
    margin_right: float = 2 * cm,
    margin_bottom: float = 2 * cm,
):
    """Desenha o bloco de carimbo no rodapé, lado direito.

    Observação: o chamador deve garantir que este rodapé seja desenhado SOMENTE na última página.
    """
    w, h = A4

    # área do bloco no rodapé direito (dentro das margens)
    block_w = 9.0 * cm
    block_x0 = w - margin_right - block_w
    center_x = block_x0 + block_w / 2

    # altura base dentro do rodapé (não encostar no limite inferior)
    y_base = 1.0 * cm  # posição "visual" padrão (mantém igual ao layout já aprovado)

    # título entre colchetes
    c.setFillColor(colors.black)
    c.setFont("Helvetica-Bold", 9)
    # título entre colchetes (REMOVIDO)
    # c.drawCentredString(center_x, y_base + 1.65 * cm, "[ CARIMBO / ASSINATURA ]")


    # linha contínua
    c.setStrokeColor(colors.black)
    c.setLineWidth(1)
    c.line(block_x0, y_base + 1.25 * cm, block_x0 + block_w, y_base + 1.25 * cm)

    # carimbo acima da linha (centralizado)
    sig = _resolve_fs_path(assinatura_path)
    if sig:
        try:
            img = ImageReader(sig)
            stamp_w = 6.0 * cm
            stamp_h = 2.0 * cm
            c.drawImage(
                img,
                center_x - stamp_w / 2,
                y_base + 1.35 * cm,
                width=stamp_w,
                height=stamp_h,
                preserveAspectRatio=True,
                mask="auto",
            )
        except Exception:
            pass

    # cargo abaixo da linha (centralizado)
    c.setFont("Helvetica-Bold", 12)
    c.drawCentredString(center_x, y_base + 0.35 * cm, cargo or "")
def _draw_header_logo(
    c: canvas.Canvas,
    cfg,
    *,
    margin_left: float = 3 * cm,
    margin_right: float = 2 * cm,
    margin_top: float = 3 * cm,
):
    """Cabeçalho padronizado (ABNT): logo à esquerda, nome centralizado e linha separadora."""
    w, h = A4
    logo_path = _resolve_fs_path(getattr(cfg, "logo_path", None))
    nome = getattr(cfg, "nome", None) or getattr(cfg, "nome_clinica", None) or "Clínica Viver"

    # Logo (fica dentro da margem superior)
    if logo_path:
        try:
            img = ImageReader(logo_path)
            c.drawImage(img, margin_left, h - (margin_top), width=3 * cm, height=2 * cm, mask="auto")
        except Exception:
            pass

    # Nome centralizado
    c.setFont("Helvetica-Bold", 12)
    c.setFillColor(colors.black)
    c.drawCentredString(w / 2, h - (margin_top - 0.9 * cm), nome)

    # Linha separadora
    c.setStrokeColor(colors.lightgrey)
    c.setLineWidth(1)
    y_line = h - (margin_top + 0.6 * cm)
    c.line(margin_left, y_line, w - margin_right, y_line)

@app.route("/avaliacao/<int:avaliacao_id>/pdf")
@login_required
def avaliacao_pdf(avaliacao_id):
    """Gera PDF da Avaliação (Avaliação Completa) em padrão ABNT (margens 3/2/3/2),
    com cabeçalho em todas as páginas e carimbo/linha/cargo apenas na última.
    """

    av = AvaliacaoCompleta.query.get_or_404(avaliacao_id)
    cfg = get_clinica_config()

    # Cargo (rótulo amigável)
    cargo_raw = (getattr(current_user, "tipo", None) or getattr(current_user, "role", "") or "").strip().lower()
    cargo = {
        "admin": "Administrador",
        "administrador": "Administrador",
        "fisioterapeuta": "Fisioterapeuta",
        "recepcionista": "Recepcionista",
        "secretario": "Recepcionista",
        "secretária": "Recepcionista",
        "secretária(o)": "Recepcionista",
    }.get(cargo_raw, (cargo_raw.capitalize() if cargo_raw else ""))

    assinatura_path = getattr(cfg, "assinatura_path", None) or getattr(current_user, "assinatura_path", None)

    # arquivo de saída
    base_dir = os.path.abspath(os.path.dirname(__file__))
    os.makedirs(os.path.join(base_dir, "instance"), exist_ok=True)
    out_path = os.path.join(base_dir, "instance", f"avaliacao_{avaliacao_id}.pdf")

    c = canvas.Canvas(out_path, pagesize=A4)
    page_w, page_h = A4

    # --- ABNT ---
    M_LEFT = 3 * cm
    M_RIGHT = 2 * cm
    M_TOP = 3 * cm
    M_BOTTOM = 2 * cm
    usable_w = page_w - M_LEFT - M_RIGHT

    # Styles
    styles = getSampleStyleSheet()
    style_section = ParagraphStyle(
        "SectionTitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=15,
        textColor=colors.HexColor("#1f5fbf"),
        spaceAfter=6,
        spaceBefore=10,
    )
    style_label = ParagraphStyle(
        "Label",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=10,
        leading=13,
        spaceAfter=2,
    )
    style_value = ParagraphStyle(
        "Value",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=11,
        leading=14,
        leftIndent=0.35 * cm,
        spaceAfter=6,
    )
    style_title = ParagraphStyle(
        "DocTitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=18,
        spaceAfter=10,
    )

    def start_page() -> float:
        _draw_header_logo(c, cfg, margin_left=M_LEFT, margin_right=M_RIGHT, margin_top=M_TOP)
        # início do conteúdo abaixo da linha do cabeçalho
        return page_h - (M_TOP + 1.6 * cm)

    y = start_page()

    def new_page():
        nonlocal y
        c.showPage()
        y = start_page()

    def ensure_space(h_needed: float):
        nonlocal y
        if (y - h_needed) < M_BOTTOM:
            new_page()

    def draw_paragraph(p: Paragraph):
        nonlocal y
        w, h = p.wrap(usable_w, page_h)
        ensure_space(h)
        p.drawOn(c, M_LEFT, y - h)
        y -= h

    # --- Título do documento ---
    draw_paragraph(Paragraph("Avaliação", style_title))

    # Dados base
    paciente_nome = ""
    paciente_tel = ""
    try:
        paciente_nome = av.paciente.nome if getattr(av, "paciente", None) else ""
        paciente_tel = av.paciente.telefone if getattr(av, "paciente", None) else ""
    except Exception:
        pass

    data_val = getattr(av, "data", None) or getattr(av, "criado_em", None) or ""
    if isinstance(data_val, datetime):
        data_str = data_val.strftime("%d/%m/%Y %H:%M")
    elif isinstance(data_val, date):
        data_str = data_val.strftime("%d/%m/%Y")
    else:
        data_str = str(data_val)

    topo = [
        ("Paciente", paciente_nome),
        ("Telefone", paciente_tel),
        ("Data", data_str),
    ]
    for lab, val in topo:
        if str(val).strip():
            draw_paragraph(Paragraph(f"{lab}:", style_label))
            draw_paragraph(Paragraph(str(val), style_value))

    # Linha separadora
    y -= 4
    c.setStrokeColor(colors.lightgrey)
    c.setLineWidth(1)
    c.line(M_LEFT, y, page_w - M_RIGHT, y)
    y -= 6

    def fmt(v):
        return "" if v is None else str(v).strip()

    def draw_section(title: str, items: list[tuple[str, str]]):
        nonlocal y
        clean = [(lab, fmt(val)) for lab, val in items if fmt(val)]
        if not clean:
            return
        draw_paragraph(Paragraph(title, style_section))
        # separador leve
        c.setStrokeColor(colors.lightgrey)
        c.setLineWidth(0.8)
        c.line(M_LEFT, y, page_w - M_RIGHT, y)
        y -= 8

        for lab, val in clean:
            draw_paragraph(Paragraph(f"{lab}:", style_label))
            # preserva quebras do usuário
            for part in (val.splitlines() or [""]):
                draw_paragraph(Paragraph(part, style_value))
        y -= 2

    draw_section("Dados vitais", [
        ("Pressão arterial", getattr(av, "pa", "")),
        ("Frequência cardíaca", getattr(av, "fc", "")),
        ("Saturação de oxigênio", getattr(av, "spo2", "")),
    ])

    draw_section("Histórico clínico", [
        ("Apresentação", getattr(av, "apresentacao", "")),
        ("História da doença atual", getattr(av, "hda", "")),
        ("História patológica pregressa", getattr(av, "hpp", "")),
        ("Queixa principal", getattr(av, "cp", "")),
        ("Medicamentos e exames", getattr(av, "medicamentos_exames", "")),
        ("Tratamentos prévios", getattr(av, "tratamentos_previos", "")),
    ])

    draw_section("Avaliação física", [
        ("Postura", getattr(av, "postura", "")),
        ("Edema", getattr(av, "edema", "")),
        ("Marcha", getattr(av, "marcha", "")),
        ("Simetria", getattr(av, "simetria", "")),
        ("Palpação", getattr(av, "palpacao", "")),
        ("Tônus", getattr(av, "tonus", "")),
        ("Crepitação", getattr(av, "crepitacao", "")),
    ])

    draw_section("Força muscular", [
        ("Membros superiores", getattr(av, "forca_mmss", "")),
        ("Membros inferiores", getattr(av, "forca_mmii", "")),
        ("Tronco", getattr(av, "forca_tronco", "")),
        ("Outros", getattr(av, "forca_outros", "")),
    ])

    draw_section("Testes", [
        ("Testes especiais", getattr(av, "testes_especiais", "")),
        ("Resultados dos testes", getattr(av, "resultados_testes", "")),
    ])

    draw_section("Diagnóstico e plano", [
        ("Diagnóstico", getattr(av, "diagnostico", "")),
        ("Plano de tratamento", getattr(av, "plano_tratamento", "")),
        ("Observações", getattr(av, "observacoes", "")),
    ])

    # --- Rodapé SOMENTE na última página ---
    footer_reserved = 3.5 * cm
    if y < (M_BOTTOM + footer_reserved):
        new_page()

    c.setFont("Helvetica", 8)
    c.setFillColor(colors.grey)
    c.drawString(M_LEFT, 1.2 * cm, f"Emitido em {_br_datetime_now()}")
    c.setFillColor(colors.black)

    draw_footer_stamp_block_right(
        c,
        cargo=cargo,
        assinatura_path=assinatura_path,
        margin_right=M_RIGHT,
        margin_bottom=M_BOTTOM,
    )

    c.save()
    return send_file(
        out_path,
        as_attachment=True,
        download_name=f"avaliacao_{avaliacao_id}.pdf",
        mimetype="application/pdf",
    )

def time_ago(dt):
    """Retorna tempo decorrido em pt-BR: 'há 3 minutos'."""
    if not dt:
        return "-"
    try:
        now = datetime.now(dt.tzinfo) if getattr(dt, "tzinfo", None) else datetime.now()
    except Exception:
        now = datetime.now()
    diff = now - dt
    seconds = int(diff.total_seconds())
    if seconds < 0:
        seconds = abs(seconds)
        prefix = "em "
    else:
        prefix = "há "
    def _fmt(n, singular, plural):
        return f"{prefix}{n} {singular if n==1 else plural}"
    if seconds < 60:
        return _fmt(seconds, "segundo", "segundos")
    minutes = seconds // 60
    if minutes < 60:
        return _fmt(minutes, "minuto", "minutos")
    hours = minutes // 60
    if hours < 24:
        return _fmt(hours, "hora", "horas")
    days = hours // 24
    if days < 30:
        return _fmt(days, "dia", "dias")
    months = days // 30
    if months < 12:
        return _fmt(months, "mês", "meses")
    years = months // 12
    return _fmt(years, "ano", "anos")


if __name__ == "__main__":
    with app.app_context():
        db.create_all()
        # cria admin padrão apenas se CREATE_DEFAULT_ADMIN=1
        ensure_default_admin()
        # auto-backup diário se AUTO_BACKUP=1
        _auto_backup_if_needed()

    host = os.getenv("FLASK_HOST", "0.0.0.0")
    port = int(os.getenv("FLASK_PORT", "5000"))
    app.run(host=host, port=port, debug=False)

# ------------------ RECUPERAÇÃO DE SENHA (via e-mail) ------------------

def _get_serializer() -> URLSafeTimedSerializer:
    secret = app.config.get("SECRET_KEY") or "sua_chave_secreta"
    return URLSafeTimedSerializer(secret_key=secret, salt=os.getenv("RESET_SALT","reset-senha"))

def _smtp_settings():
    return {
        "host": os.getenv("SMTP_HOST",""),
        "port": int(os.getenv("SMTP_PORT","587")),
        "user": os.getenv("SMTP_USER",""),
        "password": os.getenv("SMTP_PASS",""),
        "from": os.getenv("SMTP_FROM", os.getenv("SMTP_USER","")),
        "tls": os.getenv("SMTP_TLS","1").strip() == "1",
    }

def send_reset_email(to_email: str, reset_link: str) -> None:
    cfg = _smtp_settings()
    if not cfg["host"] or not cfg["from"]:
        # Sem SMTP configurado: apenas loga (modo local).
        print("⚠️ SMTP não configurado. Link de redefinição:", reset_link)
        return

    msg = EmailMessage()
    msg["Subject"] = "Redefinição de senha - Clínica Viver Bem"
    msg["From"] = cfg["from"]
    msg["To"] = to_email
    msg.set_content(
        f"Olá!\n\nPara redefinir sua senha, acesse o link abaixo (válido por 30 minutos):\n{reset_link}\n\nSe você não solicitou isso, ignore este e-mail."
    )

    context = ssl.create_default_context()
    if cfg["tls"]:
        with smtplib.SMTP(cfg["host"], cfg["port"]) as server:
            server.starttls(context=context)
            if cfg["user"]:
                server.login(cfg["user"], cfg["password"])
            server.send_message(msg)
    else:
        with smtplib.SMTP_SSL(cfg["host"], cfg["port"], context=context) as server:
            if cfg["user"]:
                server.login(cfg["user"], cfg["password"])
            server.send_message(msg)

@app.route("/esqueci-senha", methods=["GET","POST"])
def esqueci_senha():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip().lower()
        if not email:
            flash("Informe seu e-mail.", "danger")
            return redirect(url_for("esqueci_senha"))
        user = Usuario.query.filter(func.lower(Usuario.email) == email).first()
        # Para não vazar se existe ou não, sempre responde igual
        if user:
            token = _get_serializer().dumps({"uid": user.id, "email": user.email})
            link = url_for("redefinir_senha", token=token, _external=True)
            send_reset_email(user.email, link)
        flash("Se o e-mail estiver cadastrado, você receberá um link para redefinir a senha.", "info")
        return redirect(url_for("login"))
    return render_template("auth/esqueci_senha.html")

@app.route("/redefinir-senha/<token>", methods=["GET","POST"])
def redefinir_senha(token):
    try:
        data = _get_serializer().loads(token, max_age=30*60)  # 30 min
        uid = int(data.get("uid"))
    except SignatureExpired:
        flash("Link expirado. Solicite novamente.", "danger")
        return redirect(url_for("esqueci_senha"))
    except BadSignature:
        flash("Link inválido.", "danger")
        return redirect(url_for("esqueci_senha"))

    user = db.session.get(Usuario, uid)
    if not user:
        flash("Usuário não encontrado.", "danger")
        return redirect(url_for("login"))

    if request.method == "POST":
        senha = (request.form.get("senha") or "").strip()
        senha2 = (request.form.get("senha2") or "").strip()
        if not senha or len(senha) < 6:
            flash("A senha deve ter pelo menos 6 caracteres.", "danger")
            return redirect(url_for("redefinir_senha", token=token))
        if senha != senha2:
            flash("As senhas não conferem.", "danger")
            return redirect(url_for("redefinir_senha", token=token))
        user.set_senha(senha)
        db.session.commit()
        flash("Senha atualizada com sucesso. Faça login.", "success")
        return redirect(url_for("login"))

    return render_template("auth/redefinir_senha.html", token=token)
