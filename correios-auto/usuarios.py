"""Login, usuários e acesso por região.

- Admin: vê e faz tudo (faturas, sincronizar, usuários, relatórios mensais).
- Usuário regional: só vê os envios dos estados (UFs) que o admin liberou.
Senhas guardadas com hash (nunca em texto puro).
"""
import hashlib
import hmac
import smtplib
import threading
from email.message import EmailMessage
import re
import secrets
import time
from datetime import datetime
import os
from functools import wraps

from flask import Blueprint, abort, flash, g, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

# regiões da operação (cada uma atendida por uma regional)
REGIOES = {
    "PA/AP": ["PA", "AP"],
    "AM/RR/RO/AC": ["AM", "RR", "RO", "AC"],
    "DF/GO": ["DF", "GO"],
    "MT/MS": ["MT", "MS"],
    "CE/PI": ["CE", "PI"],
    "MA/TO": ["MA", "TO"],
    "MATRIZ": ["MATRIZ"],  # equipe da Matriz: estoque/notas/inventário da Matriz e todos os envios
}
TODAS_UFS = sorted(uf for ufs in REGIOES.values() for uf in ufs)

# páginas que só o admin acessa
SO_ADMIN = {"faturas", "fatura_pdf", "rota_sincronizar", "rota_atualizar", "rota_remover", "rota_adicionar",
            "rota_importar", "rota_relatorio_mensal", "baixar_relatorio_mensal", "relatorio", "exportar",
            "usuarios.lista", "usuarios.salvar", "usuarios.excluir", "usuarios.aprovar", "usuarios.link_senha",
            "notas_importar", "decidir_nota", "rota_backup", "baixar_backup"}
LIVRES = {"usuarios.login", "usuarios.primeiro_acesso", "usuarios.cadastro", "usuarios.esqueci", "usuarios.redefinir", "usuarios.entrar_codigo", "static", "instalar", "api_notas"}

bp = Blueprint("usuarios", __name__)
_db = None  # recebe a função db() do app


def init(app, db):
    global _db
    _db = db
    with db() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT, usuario TEXT UNIQUE NOT NULL, nome TEXT,
            senha_hash TEXT NOT NULL, admin INTEGER DEFAULT 0, ufs TEXT DEFAULT '',
            ativo INTEGER DEFAULT 1, criado_em TEXT, ultimo_acesso TEXT)""")
        cols = {r[1] for r in con.execute("PRAGMA table_info(usuarios)")}
        for col, tipo in (("email", "TEXT"), ("aguardando", "INTEGER DEFAULT 0"), ("regiao_pedida", "TEXT"), ("pediu_senha", "TEXT"), ("reset_hash", "TEXT"), ("reset_expira", "TEXT"), ("codigo_hash", "TEXT"), ("codigo_expira", "TEXT"), ("codigo_tentativas", "INTEGER DEFAULT 0")):
            if col not in cols:
                con.execute(f"ALTER TABLE usuarios ADD COLUMN {col} {tipo}")
    app.register_blueprint(bp)
    app.before_request(_exigir_login)

    @app.context_processor
    def _ctx():
        pedidos = senhas = 0
        if eh_admin():
            with _db() as con:
                pedidos = con.execute("SELECT COUNT(*) n FROM usuarios WHERE aguardando=1").fetchone()["n"]
                senhas = con.execute("SELECT COUNT(*) n FROM usuarios WHERE pediu_senha IS NOT NULL AND ativo=1").fetchone()["n"]
        return {"usuario_atual": g.get("user"), "eh_admin": eh_admin(), "regioes": REGIOES, "todas_ufs": TODAS_UFS,
                "cadastros_pendentes": pedidos, "senhas_pendentes": senhas, "email_ligado": email_ligado()}


def _exigir_login():
    if request.endpoint in LIVRES or request.endpoint is None:
        return
    with _db() as con:
        if not con.execute("SELECT 1 FROM usuarios LIMIT 1").fetchone():
            if os.getenv("CHAVE_INSTALACAO"):
                return redirect(url_for("instalar"))
            return redirect(url_for("usuarios.primeiro_acesso"))
        uid = session.get("uid")
        g.user = con.execute("SELECT * FROM usuarios WHERE id=? AND ativo=1", (uid,)).fetchone() if uid else None
    if not g.user:
        return redirect(url_for("usuarios.login", proximo=request.full_path))
    if request.endpoint in SO_ADMIN and not g.user["admin"]:
        abort(403)


def eh_admin():
    u = g.get("user")
    return bool(u and u["admin"])


def ufs_permitidas():
    """None = vê tudo (admin). Lista = só esses estados."""
    u = g.get("user")
    if not u or u["admin"]:
        return None
    return [x for x in (u["ufs"] or "").split(",") if x]


def ufs_envios():
    """Escopo para envios dos Correios: a Matriz despacha para todas as regiões, então vê todos."""
    escopo = ufs_permitidas()
    return None if escopo is not None and "MATRIZ" in escopo else escopo


def so_admin(f):
    @wraps(f)
    def w(*a, **k):
        if not eh_admin():
            abort(403)
        return f(*a, **k)
    return w


# ---------------- proteção contra tentativas de senha ----------------
MAX_ERROS, BLOQUEIO_SEG = 5, 5 * 60
_erros = {}  # chave (ip ou usuário) -> [horários das tentativas erradas]


def _ip():
    # atrás do Cloudflare Tunnel o IP real vem no CF-Connecting-IP; atrás do Tailscale Funnel
    # (que conecta pelo próprio PC) vem no X-Forwarded-For. Só confia nesses cabeçalhos se a
    # conexão veio do próprio PC, senão todo mundo dividiria o mesmo limite de tentativas.
    remoto = request.remote_addr or "?"
    if remoto in ("127.0.0.1", "::1"):
        real = request.headers.get("CF-Connecting-IP") or request.headers.get("X-Forwarded-For", "").split(",")[0].strip()
        if real:
            return real
    return remoto


def _bloqueado(*chaves):
    agora = time.time()
    for k in chaves:
        _erros[k] = [t for t in _erros.get(k, []) if agora - t < BLOQUEIO_SEG]
        if len(_erros[k]) >= MAX_ERROS:
            return True
    return False


# ---------------- rotas ----------------
@bp.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        usuario = request.form.get("usuario", "").strip().lower()
        senha = request.form.get("senha", "")
        chaves = ("ip:" + _ip(), "user:" + usuario)
        if _bloqueado(*chaves):
            flash("Muitas tentativas erradas. Aguarde 5 minutos e tente de novo.", "erro")
            return render_template("login.html"), 429
        with _db() as con:
            u = con.execute("SELECT * FROM usuarios WHERE (usuario=? OR lower(email)=?) ORDER BY ativo DESC",
                            (usuario, usuario)).fetchone()
            if u and not u["ativo"] and check_password_hash(u["senha_hash"], senha):
                for k in chaves:
                    _erros.pop(k, None)
                flash("Seu cadastro está aguardando a aprovação do administrador." if u["aguardando"]
                      else "Seu acesso está bloqueado. Fale com o administrador.", "erro")
                return render_template("login.html")
            if u and u["ativo"] and check_password_hash(u["senha_hash"], senha):
                session.clear()
                session["uid"] = u["id"]
                session.permanent = True
                con.execute("UPDATE usuarios SET ultimo_acesso=? WHERE id=?",
                            (datetime.now().isoformat(timespec="seconds"), u["id"]))
                proximo = request.args.get("proximo") or ""
                for k in chaves:
                    _erros.pop(k, None)
                return redirect(proximo if proximo.startswith("/") and not proximo.startswith("//") else url_for("index"))
        for k in chaves:
            _erros.setdefault(k, []).append(time.time())
        time.sleep(1)  # atrasa tentativas de adivinhar senha
        flash("Usuário ou senha incorretos.", "erro")
    return render_template("login.html")


@bp.route("/sair")
def sair():
    session.clear()
    return redirect(url_for("usuarios.login"))


@bp.route("/primeiro-acesso", methods=["GET", "POST"])
def primeiro_acesso():
    """Só funciona enquanto não existe nenhum usuário: cria o admin."""
    if os.getenv("CHAVE_INSTALACAO"):  # na nuvem: instalação só com a chave (rota /instalar)
        return redirect(url_for("instalar"))
    with _db() as con:
        if con.execute("SELECT 1 FROM usuarios LIMIT 1").fetchone():
            return redirect(url_for("usuarios.login"))
        if request.method == "POST":
            usuario = request.form.get("usuario", "").strip().lower()
            senha = request.form.get("senha", "")
            if len(usuario) < 3 or len(senha) < 8 or senha != request.form.get("senha2"):
                flash("Usuário com 3+ letras, senha com 8+ caracteres e as duas senhas iguais.", "erro")
            else:
                con.execute("""INSERT INTO usuarios (usuario, nome, senha_hash, admin, criado_em)
                               VALUES (?,?,?,1,?)""", (usuario, request.form.get("nome") or usuario,
                                                       generate_password_hash(senha), datetime.now().isoformat(timespec="seconds")))
                flash("Administrador criado. Entre com seu usuário e senha.", "ok")
                return redirect(url_for("usuarios.login"))
    return render_template("login.html", primeiro=True)


EMAIL_OK = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
MAX_CADASTROS_HORA = 5
_cadastros = {}  # ip -> horários dos cadastros feitos


@bp.route("/cadastro", methods=["GET", "POST"])
def cadastro():
    """Qualquer pessoa pede acesso; a conta só funciona depois que o admin aprovar e escolher a região."""
    form = {}
    if request.method == "POST":
        form = {k: request.form.get(k, "").strip() for k in ("nome", "email", "regiao")}
        email = form["email"].lower()
        senha, senha2 = request.form.get("senha", ""), request.form.get("senha2", "")
        agora, ip = time.time(), _ip()
        _cadastros[ip] = [t for t in _cadastros.get(ip, []) if agora - t < 3600]
        erro = None
        if len(_cadastros[ip]) >= MAX_CADASTROS_HORA:
            erro = "Muitos cadastros feitos daqui. Tente de novo mais tarde."
        elif len(form["nome"]) < 3:
            erro = "Informe o seu nome completo."
        elif not EMAIL_OK.match(email) or len(email) > 120:
            erro = "Informe um e-mail válido."
        elif form["regiao"] not in REGIOES:
            erro = "Escolha a sua região."
        elif len(senha) < 8:
            erro = "A senha precisa ter pelo menos 8 caracteres."
        elif senha != senha2:
            erro = "As duas senhas não são iguais."
        if not erro:
            with _db() as con:
                if con.execute("SELECT 1 FROM usuarios WHERE usuario=? OR lower(email)=?", (email, email)).fetchone():
                    erro = "Já existe um cadastro com esse e-mail."
                else:
                    con.execute("""INSERT INTO usuarios (usuario, nome, email, senha_hash, admin, ufs, ativo, aguardando,
                                   regiao_pedida, criado_em) VALUES (?,?,?,?,0,'',0,1,?,?)""",
                                (email, form["nome"][:80], email, generate_password_hash(senha), form["regiao"],
                                 datetime.now().isoformat(timespec="seconds")))
            if not erro:
                _cadastros[ip].append(agora)
                flash("Cadastro enviado! Assim que o administrador aprovar, entre com o seu e-mail e senha.", "ok")
                return redirect(url_for("usuarios.login"))
        flash(erro, "erro")
    return render_template("login.html", cadastro=True, form=form)


# ---------------- e-mail (Gmail) ----------------
# No .env: GMAIL_USUARIO=conta@gmail.com e GMAIL_SENHA_APP=<senha de app de 16 letras do Google>
def email_ligado():
    return bool(os.getenv("GMAIL_USUARIO") and os.getenv("GMAIL_SENHA_APP"))


def _mandar(para, assunto, texto, html):
    msg = EmailMessage()
    msg["From"] = f"Painel de Envios <{os.getenv('GMAIL_USUARIO')}>"
    msg["To"], msg["Subject"] = para, assunto
    msg.set_content(texto)
    msg.add_alternative(html, subtype="html")
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as s:
            s.login(os.getenv("GMAIL_USUARIO"), os.getenv("GMAIL_SENHA_APP").replace(" ", ""))
            s.send_message(msg)
        print(f"[email] enviado para {para}: {assunto.split(' ')[-1]}", flush=True)
    except Exception as e:  # não derruba a página; fica no log do servidor
        print(f"[email] falhou ao enviar para {para}: {e}", flush=True)


def enviar_email(para, assunto, texto, html):
    """Envia em segundo plano: a resposta da página não espera o Gmail (nem revela se o e-mail existe)."""
    threading.Thread(target=_mandar, args=(para, assunto, texto, html), daemon=True).start()


def _html_email(titulo, corpo):
    return (f'<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;padding:24px;color:#0f1f18">'
            f'<h2 style="color:#007a52;margin:0 0 12px">{titulo}</h2>{corpo}'
            f'<p style="color:#64748b;font-size:12px;margin-top:24px">Se não foi você, ignore este e-mail. 如非本人操作，请忽略。</p></div>')


def url_publica(endpoint, **kw):
    """Endereço completo para links em e-mail: PAINEL_URL do .env ou o endereço que a pessoa está usando."""
    base = (os.getenv("PAINEL_URL") or "").rstrip("/")
    if not base:
        https = request.headers.get("X-Forwarded-Proto") == "https" or "https" in request.headers.get("CF-Visitor", "")
        base = f"{'https' if https else request.scheme}://{request.host}"
    return base + url_for(endpoint, **kw)


# ---------------- esqueci a senha ----------------
# Sem e-mail no painel: a pessoa pede, o admin gera um link de uso único (24 h) e manda por WhatsApp/Feishu.
RESET_HORAS = 24
_pedidos_senha = {}  # ip -> horários


def _hash_token(t):
    return hashlib.sha256(t.encode()).hexdigest()


@bp.route("/esqueci-a-senha", methods=["GET", "POST"])
def esqueci():
    if request.method == "POST":
        quem = request.form.get("email", "").strip().lower()
        agora, ip = time.time(), _ip()
        _pedidos_senha[ip] = [t for t in _pedidos_senha.get(ip, []) if agora - t < 3600]
        if len(_pedidos_senha[ip]) < 5 and quem:
            _pedidos_senha[ip].append(agora)
            with _db() as con:
                u = con.execute("SELECT * FROM usuarios WHERE (usuario=? OR lower(email)=?) AND ativo=1",
                                (quem, quem)).fetchone()
                if u and u["email"] and email_ligado():
                    token = secrets.token_urlsafe(24)
                    expira = datetime.fromtimestamp(agora + 3600).isoformat(timespec="seconds")
                    con.execute("UPDATE usuarios SET reset_hash=?, reset_expira=? WHERE id=?",
                                (_hash_token(token), expira, u["id"]))
                    link = url_publica("usuarios.redefinir", token=token)
                    enviar_email(u["email"], "Criar senha nova · 设置新密码 — Painel de Envios",
                                 f"Olá, {u['nome']}!\n\nPara criar uma senha nova, abra o link (vale 1 hora, uso único):\n{link}\n\n"
                                 "Se não foi você, ignore este e-mail.",
                                 _html_email("Criar senha nova · 设置新密码",
                                             f"<p>Olá, <b>{u['nome']}</b>! Clique no botão para criar uma senha nova. "
                                             f"O link vale <b>1 hora</b> e funciona uma vez só.<br>点击按钮设置新密码，链接 1 小时内有效，仅可使用一次。</p>"
                                             f'<p><a href="{link}" style="display:inline-block;background:#007a52;color:#fff;padding:12px 20px;'
                                             f'border-radius:10px;text-decoration:none;font-weight:bold">Criar senha nova 设置新密码</a></p>'))
                elif u:
                    con.execute("UPDATE usuarios SET pediu_senha=? WHERE id=?",
                                (datetime.now().isoformat(timespec="seconds"), u["id"]))
        # mesma resposta sempre, para não revelar quais e-mails existem
        flash("Pedido enviado! Confira o seu e-mail (e a caixa de spam). Se não chegar em alguns minutos, "
              "o administrador vai te mandar o link." if email_ligado() else
              "Pedido enviado! O administrador vai te mandar um link para criar uma senha nova.", "ok")
        return redirect(url_for("usuarios.login"))
    return render_template("login.html", esqueci=True)


@bp.route("/redefinir-senha/<token>", methods=["GET", "POST"])
def redefinir(token):
    agora = datetime.now().isoformat(timespec="seconds")
    with _db() as con:
        u = con.execute("SELECT * FROM usuarios WHERE reset_hash=? AND reset_expira>? AND ativo=1",
                        (_hash_token(token), agora)).fetchone()
        if not u:
            flash("Este link de senha é inválido ou já expirou. Peça um novo.", "erro")
            return redirect(url_for("usuarios.login"))
        if request.method == "POST":
            senha = request.form.get("senha", "")
            if len(senha) < 8:
                flash("A senha precisa ter pelo menos 8 caracteres.", "erro")
            elif senha != request.form.get("senha2", ""):
                flash("As duas senhas não são iguais.", "erro")
            else:
                con.execute("UPDATE usuarios SET senha_hash=?, reset_hash=NULL, reset_expira=NULL, pediu_senha=NULL "
                            "WHERE id=?", (generate_password_hash(senha), u["id"]))
                session.clear()
                flash("Senha nova criada! Entre com o seu e-mail e a senha nova.", "ok")
                return redirect(url_for("usuarios.login"))
    return render_template("login.html", redefinir=True, nome=u["nome"])


# ---------------- entrar com código por e-mail ----------------
CODIGO_MIN, CODIGO_TENTATIVAS = 10, 5
_codigos_ip = {}  # ip -> horários de envio de código


@bp.route("/entrar-com-codigo", methods=["GET", "POST"])
def entrar_codigo():
    if not email_ligado():
        flash("O envio de e-mail ainda não está configurado. Entre com a senha.", "erro")
        return redirect(url_for("usuarios.login"))
    if request.method == "GET":
        return render_template("login.html", codigo_etapa=1)
    email = request.form.get("email", "").strip().lower()
    codigo = re.sub(r"\D", "", request.form.get("codigo", ""))
    agora = time.time()
    if not codigo:  # etapa 1: mandar o código
        ip = _ip()
        _codigos_ip[ip] = [t for t in _codigos_ip.get(ip, []) if agora - t < 3600]
        if len(_codigos_ip[ip]) < 8 and email:
            _codigos_ip[ip].append(agora)
            with _db() as con:
                u = con.execute("SELECT * FROM usuarios WHERE lower(email)=? AND ativo=1", (email,)).fetchone()
                # no máximo 1 código por minuto por pessoa
                if u and not (u["codigo_expira"] and u["codigo_expira"] > datetime.fromtimestamp(
                        agora + (CODIGO_MIN - 1) * 60).isoformat(timespec="seconds")):
                    cod = f"{secrets.randbelow(1_000_000):06d}"
                    con.execute("UPDATE usuarios SET codigo_hash=?, codigo_expira=?, codigo_tentativas=0 WHERE id=?",
                                (_hash_token(f"{u['id']}:{cod}"),
                                 datetime.fromtimestamp(agora + CODIGO_MIN * 60).isoformat(timespec="seconds"), u["id"]))
                    enviar_email(u["email"], f"{cod} é o seu código de acesso · 登录验证码",
                                 f"Olá, {u['nome']}!\n\nSeu código para entrar no Painel de Envios: {cod}\n"
                                 f"Vale {CODIGO_MIN} minutos. Não passe este código para ninguém.",
                                 _html_email("Código de acesso · 登录验证码",
                                             f"<p>Olá, <b>{u['nome']}</b>! Use este código para entrar no painel:</p>"
                                             f'<p style="font-size:34px;font-weight:bold;letter-spacing:8px;margin:16px 0">{cod}</p>'
                                             f"<p>Vale <b>{CODIGO_MIN} minutos</b>. Não passe este código para ninguém.<br>"
                                             f"{CODIGO_MIN} 分钟内有效，请勿告诉他人。</p>"))
        flash("Se o e-mail estiver cadastrado, enviamos um código de 6 números. Confira também o spam.", "ok")
        return render_template("login.html", codigo_etapa=2, email=email)
    # etapa 2: conferir o código
    chaves = ("ip:" + _ip(), "user:" + email)
    if _bloqueado(*chaves):
        flash("Muitas tentativas erradas. Aguarde 5 minutos e tente de novo.", "erro")
        return render_template("login.html", codigo_etapa=2, email=email), 429
    agora_iso = datetime.now().isoformat(timespec="seconds")
    with _db() as con:
        u = con.execute("SELECT * FROM usuarios WHERE lower(email)=? AND ativo=1", (email,)).fetchone()
        ok = (u and u["codigo_hash"] and u["codigo_expira"] and u["codigo_expira"] > agora_iso
              and (u["codigo_tentativas"] or 0) < CODIGO_TENTATIVAS
              and hmac.compare_digest(u["codigo_hash"], _hash_token(f"{u['id']}:{codigo}")))
        if ok:
            con.execute("UPDATE usuarios SET codigo_hash=NULL, codigo_expira=NULL, codigo_tentativas=0, ultimo_acesso=? "
                        "WHERE id=?", (agora_iso, u["id"]))
            session.clear()
            session["uid"] = u["id"]
            session.permanent = True
            for k in chaves:
                _erros.pop(k, None)
            return redirect(url_for("index"))
        if u:
            con.execute("UPDATE usuarios SET codigo_tentativas=COALESCE(codigo_tentativas,0)+1 WHERE id=?", (u["id"],))
    for k in chaves:
        _erros.setdefault(k, []).append(time.time())
    time.sleep(1)
    flash("Código errado ou vencido. Confira o e-mail ou peça um código novo.", "erro")
    return render_template("login.html", codigo_etapa=2, email=email)


@bp.post("/usuarios/<int:uid>/link-senha")
def link_senha(uid):
    token = secrets.token_urlsafe(24)
    expira = datetime.fromtimestamp(time.time() + RESET_HORAS * 3600).isoformat(timespec="seconds")
    with _db() as con:
        u = con.execute("SELECT * FROM usuarios WHERE id=? AND ativo=1", (uid,)).fetchone()
        if not u:
            flash("Usuário não encontrado ou bloqueado.", "erro")
            return redirect(url_for("usuarios.lista"))
        con.execute("UPDATE usuarios SET reset_hash=?, reset_expira=?, pediu_senha=NULL WHERE id=?",
                    (_hash_token(token), expira, uid))
    link = url_publica("usuarios.redefinir", token=token)
    if request.form.get("por_email") and u["email"] and email_ligado():
        enviar_email(u["email"], "Criar senha nova · 设置新密码 — Painel de Envios",
                     f"Olá, {u['nome']}!\n\nO administrador gerou um link para você criar uma senha nova (vale 24 horas):\n{link}",
                     _html_email("Criar senha nova · 设置新密码",
                                 f"<p>Olá, <b>{u['nome']}</b>! O administrador gerou um link para você criar uma senha nova. "
                                 f"Vale <b>24 horas</b>, uso único.<br>管理员为你生成了设置新密码的链接，24 小时内有效。</p>"
                                 f'<p><a href="{link}" style="display:inline-block;background:#007a52;color:#fff;padding:12px 20px;'
                                 f'border-radius:10px;text-decoration:none;font-weight:bold">Criar senha nova 设置新密码</a></p>'))
        flash(f"Link de senha enviado para o e-mail de {u['nome']}.", "ok")
        return redirect(url_for("usuarios.lista"))
    return lista(link_gerado={"nome": u["nome"], "link": link})


@bp.route("/usuarios")
def lista(link_gerado=None):
    with _db() as con:
        us = con.execute("SELECT * FROM usuarios WHERE aguardando=0 ORDER BY admin DESC, nome").fetchall()
        pedidos = con.execute("SELECT * FROM usuarios WHERE aguardando=1 ORDER BY criado_em").fetchall()
        senhas = con.execute("SELECT * FROM usuarios WHERE pediu_senha IS NOT NULL AND ativo=1 ORDER BY pediu_senha").fetchall()
    return render_template("usuarios.html", usuarios=us, pedidos=pedidos, senhas=senhas, link_gerado=link_gerado)


@bp.post("/usuarios/<int:uid>/aprovar")
def aprovar(uid):
    ufs = set(request.form.getlist("uf"))
    for r in request.form.getlist("regiao"):
        ufs |= set(REGIOES.get(r, []))
    ufs = ",".join(sorted(u for u in ufs if u in TODAS_UFS))
    if not ufs:
        flash("Escolha pelo menos uma região ou estado para esse usuário.", "erro")
        return redirect(url_for("usuarios.lista"))
    with _db() as con:
        u = con.execute("SELECT * FROM usuarios WHERE id=? AND aguardando=1", (uid,)).fetchone()
        if u:
            con.execute("UPDATE usuarios SET ativo=1, aguardando=0, ufs=? WHERE id=?", (ufs, uid))
            flash(f"Acesso de {u['nome']} aprovado.", "ok")
    return redirect(url_for("usuarios.lista"))


@bp.post("/usuarios/salvar")
def salvar():
    uid = request.form.get("id")
    usuario = request.form.get("usuario", "").strip().lower()
    nome = request.form.get("nome", "").strip() or usuario
    email = request.form.get("email", "").strip().lower() or None
    senha = request.form.get("senha", "")
    admin = 1 if request.form.get("admin") else 0
    ufs = set(request.form.getlist("uf"))
    for r in request.form.getlist("regiao"):
        ufs |= set(REGIOES.get(r, []))
    ufs = ",".join(sorted(u for u in ufs if u in TODAS_UFS))
    ativo = 1 if request.form.get("ativo", "1") == "1" else 0
    if len(usuario) < 3:
        flash("O usuário precisa ter pelo menos 3 letras.", "erro")
        return redirect(url_for("usuarios.lista"))
    if email and not EMAIL_OK.match(email):
        flash("Informe um e-mail válido.", "erro")
        return redirect(url_for("usuarios.lista"))
    if senha and len(senha) < 8:
        flash("A senha precisa ter pelo menos 8 caracteres.", "erro")
        return redirect(url_for("usuarios.lista"))
    if not admin and not ufs:
        flash("Escolha pelo menos uma região ou estado para esse usuário.", "erro")
        return redirect(url_for("usuarios.lista"))
    with _db() as con:
        if email and con.execute("SELECT 1 FROM usuarios WHERE lower(email)=? AND id<>?", (email, uid or 0)).fetchone():
            flash("Já existe um cadastro com esse e-mail.", "erro")
            return redirect(url_for("usuarios.lista"))
        if uid:
            if int(uid) == g.user["id"] and (not admin or not ativo):
                flash("Você não pode tirar o seu próprio acesso de admin.", "erro")
                return redirect(url_for("usuarios.lista"))
            con.execute("UPDATE usuarios SET usuario=?, nome=?, admin=?, ufs=?, ativo=?, aguardando=0 WHERE id=?",
                        (usuario, nome, admin, ufs, ativo, uid))
            con.execute("UPDATE usuarios SET email=? WHERE id=?", (email, uid))
            if senha:
                con.execute("UPDATE usuarios SET senha_hash=? WHERE id=?", (generate_password_hash(senha), uid))
            flash(f"Usuário {usuario} atualizado.", "ok")
        else:
            if not senha:
                flash("Defina uma senha para o novo usuário.", "erro")
                return redirect(url_for("usuarios.lista"))
            try:
                con.execute("""INSERT INTO usuarios (usuario, nome, email, senha_hash, admin, ufs, ativo, criado_em)
                               VALUES (?,?,?,?,?,?,?,?)""", (usuario, nome, email, generate_password_hash(senha), admin, ufs,
                                                            ativo, datetime.now().isoformat(timespec="seconds")))
                flash(f"Usuário {usuario} criado.", "ok")
            except Exception:
                flash(f"Já existe um usuário chamado {usuario}.", "erro")
    return redirect(url_for("usuarios.lista"))


@bp.post("/usuarios/<int:uid>/excluir")
def excluir(uid):
    if uid == g.user["id"]:
        flash("Você não pode excluir o seu próprio usuário.", "erro")
    else:
        with _db() as con:
            con.execute("DELETE FROM usuarios WHERE id=?", (uid,))
        flash("Pedido de acesso recusado." if request.form.get("recusar") else "Usuário excluído.", "ok")
    return redirect(url_for("usuarios.lista"))
