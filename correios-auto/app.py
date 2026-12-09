"""Painel de envios automático - Correios.

Rodar:  python app.py   ->  abre http://localhost:5000
"""
import io
import json
import re
import os
import secrets
import sqlite3
import threading
import time
from datetime import date, datetime, timedelta

from dotenv import load_dotenv
from flask import Flask, abort, flash, g, redirect, render_template, request, send_file, url_for
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))
from correios import Correios, CorreiosError  # noqa: E402
import feishu  # noqa: E402
import nfe  # noqa: E402
import i18n  # noqa: E402
import usuarios  # noqa: E402
import termo  # noqa: E402
from usuarios import ufs_envios, ufs_permitidas  # noqa: E402

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET", "troque-isto")
app.permanent_session_lifetime = timedelta(days=7)
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax",
                  SESSION_COOKIE_SECURE=os.getenv("HTTPS") == "1",
                  MAX_CONTENT_LENGTH=20 * 1024 * 1024)  # uploads de até 20 MB


@app.after_request
def _cabecalhos_seguranca(resp):
    resp.headers.setdefault("X-Frame-Options", "DENY")
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("Referrer-Policy", "same-origin")
    if request.headers.get("X-Forwarded-Proto") == "https":  # acesso pela internet (Cloudflare)
        resp.headers.setdefault("Strict-Transport-Security", "max-age=31536000")
    return resp
# DATA_DIR: onde ficam banco, XMLs, relatórios e backups. Local: pasta do código / pasta acima.
# Na nuvem: aponte para o disco permanente (ex.: DATA_DIR=/data).
DATA_DIR = os.getenv("DATA_DIR") or ""
DB = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "envios.db")
api = Correios()
INTERVALO_MIN = int(os.getenv("ATUALIZAR_A_CADA_MIN", "60"))
SYNC_HORAS = float(os.getenv("SINCRONIZAR_A_CADA_HORAS", "6"))
ETIQUETAS_MIN = float(os.getenv("ETIQUETAS_NOVAS_A_CADA_MIN", "5"))  # busca rápida só de etiquetas novas
INICIO = date.fromisoformat(os.getenv("DATA_INICIO", "2025-12-01"))  # envios antes disso ficam fora do painel
DIAS_ETIQUETA = int(os.getenv("DIAS_ETIQUETA_SEM_POSTAR", "5"))
DIAS_PARADO = int(os.getenv("DIAS_SEM_MOVIMENTO_ALERTA", "5"))
# notas fiscais (XML de NF-e): pasta vigiada e onde guardamos uma cópia de cada XML importado
PASTA_NFE = os.getenv("PASTA_NFE") or ("" if DATA_DIR else os.path.join(os.path.expanduser("~"), "Downloads"))
PASTA_XML = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "notas_xml")
PASTA_FOTOS = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "fotos_recebimento")
FOTOS_MAX, FOTO_MAX_MB = 1, 8  # 1 foto: a nota fiscal / termo de recebimento
# fotos dos produtos: cópia local das imagens coladas na coluna B da aba ESTOQUE (para o painel mostrar rápido)
PASTA_FOTOS_PROD = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "fotos_produtos")
# backup diário do banco + XMLs das notas (fora da pasta do código; padrão: ..\Backups do painel)
PASTA_BACKUP = os.getenv("PASTA_BACKUP") or os.path.join(
    DATA_DIR or os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Backups do painel")
BACKUP_DIAS = int(os.getenv("BACKUP_MANTER_DIAS", "30"))

SERVICOS = {"03220": "SEDEX (contrato)", "03298": "PAC (contrato)"}

# status que pedem ação de alguém
# devolvido ao remetente há mais de DIAS_DEVOLVIDO dias: encerrado (sai de atenção/trânsito, mas o frete continua contando)
SQL_DEVOLVIDO = ("(entregue = 0 AND COALESCE(status,'') LIKE '%remetente%' AND ultima_data < "
                 "strftime('%Y-%m-%dT%H:%M:%S', 'now', 'localtime', '-' || " + os.getenv("DIAS_DEVOLVIDO", "5") + " || ' days'))")
SQL_EXPIRADO = f"(COALESCE(status,'') LIKE 'SRO-012%' OR {SQL_DEVOLVIDO})"  # não consulta mais o rastreio
SQL_ATENCAO = """(entregue = 0 AND (status LIKE '%remetente%' OR status LIKE '%retirada%' OR status LIKE '%devolvido%' OR status LIKE '%devolução%'
    OR status LIKE '%ausente%' OR status LIKE '%não entregue%' OR status LIKE '%não procurado%'
    OR status LIKE '%extraviado%' OR status LIKE '%incorreto%' OR status LIKE '%recusado%')) AND NOT """ + SQL_DEVOLVIDO

# colunas disponíveis para relatório: chave -> (título, largura)
COLUNAS = {
    "codigo": ("Rastreio", 16), "loja": ("Loja", 12), "material": ("Material", 24),
    "destinatario": ("Destinatário", 26), "cidade_destino": ("Cidade", 18), "uf_destino": ("UF", 6),
    "servico": ("Serviço", 12), "postado_em": ("Postado em", 18), "data_postagem": ("Etiqueta criada", 18), "valor_frete": ("Frete", 11),
    "valor_seguro": ("Seguro (valor declarado)", 12), "frete_real": ("Frete conferido na fatura", 12),
    "fatura": ("Fatura", 11), "valor_declarado": ("Valor declarado", 14), "status": ("Status", 45), "ultima_data": ("Último evento", 18),
    "local": ("Local", 20), "entregue": ("Entregue", 9), "observacao": ("Observação", 30),
    "atualizado_em": ("Atualizado em", 18),
}
COLUNAS_PADRAO = ["codigo", "loja", "material", "uf_destino", "postado_em", "valor_frete", "valor_seguro", "status", "entregue"]


# ---------------- banco ----------------
def db():
    con = sqlite3.connect(DB, timeout=30)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    with db() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS envios (
            codigo TEXT PRIMARY KEY,
            loja TEXT, material TEXT, uf_destino TEXT,
            valor_frete REAL, valor_caixa REAL,
            status TEXT, ultima_data TEXT, local TEXT,
            entregue INTEGER DEFAULT 0, eventos TEXT,
            criado_em TEXT, atualizado_em TEXT)""")
        existentes = {r["name"] for r in con.execute("PRAGMA table_info(envios)")}
        for col in ("destinatario", "cidade_destino", "servico", "data_postagem", "observacao", "origem", "postado_em", "fatura", "frete_real", "valor_declarado", "valor_seguro", "rastreio_encerrado", "material_editado", "data_prevista"):
            if col not in existentes:
                con.execute(f"ALTER TABLE envios ADD COLUMN {col} TEXT")
        con.execute("""CREATE TABLE IF NOT EXISTS faturas (
            chave TEXT PRIMARY KEY, fatura TEXT, item TEXT, dr TEXT, tipo_documento TEXT,
            valor REAL, valor_aberto TEXT, status TEXT, fechamento TEXT, vencimento TEXT,
            pagamento TEXT, dados TEXT, vista INTEGER DEFAULT 0, criado_em TEXT, atualizado_em TEXT)""")
        fat_cols = {r["name"] for r in con.execute("PRAGMA table_info(faturas)")}
        for col in ("detalhada", "objetos", "ajustes", "servicos_ciclo"):
            if col not in fat_cols:
                con.execute(f"ALTER TABLE faturas ADD COLUMN {col} TEXT")
        con.execute("CREATE TABLE IF NOT EXISTS config (chave TEXT PRIMARY KEY, valor TEXT)")
        con.execute("""CREATE TABLE IF NOT EXISTS feishu_regional (codigo TEXT PRIMARY KEY, uf TEXT,
                       itens INTEGER, lancado_em TEXT)""")
        con.execute("""CREATE TABLE IF NOT EXISTS notas_fiscais (
            chave TEXT PRIMARY KEY, numero TEXT, serie TEXT, emissao TEXT, emitente TEXT, cnpj_emit TEXT,
            destinatario TEXT, valor REAL, obs TEXT, uf_sugerida TEXT, itens TEXT, origem TEXT, arquivo TEXT,
            status TEXT DEFAULT 'pendente', destino TEXT, criado_em TEXT, decidido_em TEXT, decidido_por TEXT)""")
        # memória: código do produto no fornecedor -> nome usado na planilha
        con.execute("""CREATE TABLE IF NOT EXISTS nf_nomes (cnpj_emit TEXT, cprod TEXT, nome TEXT, zh TEXT,
                       PRIMARY KEY (cnpj_emit, cprod))""")
        # inventário (contagem física): aberto -> enviado -> aprovado | descartado (ou devolvido para aberto)
        con.execute("""CREATE TABLE IF NOT EXISTS inventarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT, local TEXT, status TEXT DEFAULT 'aberto',
            criado_em TEXT, criado_por TEXT, enviado_em TEXT, enviado_por TEXT,
            decidido_em TEXT, decidido_por TEXT, obs TEXT, itens TEXT)""")
        # saída de material das regionais (lojas, tutores...): enviado -> entregue | cancelada
        con.execute("""CREATE TABLE IF NOT EXISTS saidas (
            id INTEGER PRIMARY KEY AUTOINCREMENT, local TEXT, modalidade TEXT, destino TEXT, responsavel TEXT,
            transportadora TEXT, rastreio TEXT, data_envio TEXT, itens TEXT, obs TEXT,
            status TEXT DEFAULT 'enviado', status_correios TEXT, recebido_por TEXT, entregue_em TEXT,
            criado_por TEXT, criado_em TEXT, decidido_por TEXT, decidido_em TEXT,
            aba INTEGER, linha_ini INTEGER, linha_fim INTEGER, backup TEXT)""")
        # recebimento nas regionais: pendente -> confirmado (lançado na planilha) ou cancelado
        con.execute("""CREATE TABLE IF NOT EXISTS recebimentos (
            codigo TEXT PRIMARY KEY, uf TEXT, itens TEXT, status TEXT DEFAULT 'pendente', chegada TEXT,
            criado_em TEXT, decidido_em TEXT, decidido_por TEXT, obs TEXT)""")
        rec_cols = {r["name"] for r in con.execute("PRAGMA table_info(recebimentos)")}
        for col in ("tipo", "titulo", "nf_chave", "fotos"):
            if col not in rec_cols:
                con.execute(f"ALTER TABLE recebimentos ADD COLUMN {col} TEXT")
        # entrada avulsa: material que chegou sem ter sido enviado pelo painel (fornecedor direto, outra regional...)
        # pendente -> aprovada (lançada na planilha) | recusada
        con.execute("""CREATE TABLE IF NOT EXISTS entradas_avulsas (
            id INTEGER PRIMARY KEY AUTOINCREMENT, local TEXT, origem TEXT, chegada TEXT, itens TEXT, obs TEXT,
            anexo TEXT, anexo_nome TEXT, nf_numero TEXT, status TEXT DEFAULT 'pendente',
            criado_por TEXT, criado_em TEXT, decidido_por TEXT, decidido_em TEXT, motivo TEXT, linhas INTEGER)""")


def cfg(chave, valor=None):
    with db() as con:
        if valor is None:
            r = con.execute("SELECT valor FROM config WHERE chave=?", (chave,)).fetchone()
            return r["valor"] if r else None
        con.execute("INSERT OR REPLACE INTO config VALUES (?,?)", (chave, str(valor)))


# ---------------- rastreio ----------------
def atualizar(codigos=None):
    with db() as con:
        if codigos is None:
            codigos = [r["codigo"] for r in con.execute(f"""SELECT codigo FROM envios WHERE entregue = 0 AND NOT {SQL_EXPIRADO}
                                                             AND COALESCE(rastreio_encerrado, 0) = 0""")]
    if not codigos:
        return 0
    dados = api.rastrear(codigos)
    agora = datetime.now().isoformat(timespec="seconds")
    with db() as con:
        for cod, d in dados.items():
            if not d.get("eventos") and str(d.get("status", "")).startswith("SRO-"):
                # Correios não mostram mais (ex.: +180 dias): se já temos histórico, guarda o último status e para de consultar
                tem = con.execute("SELECT eventos FROM envios WHERE codigo=?", (cod,)).fetchone()
                if tem and tem["eventos"] and tem["eventos"] != "[]":
                    con.execute("UPDATE envios SET rastreio_encerrado=1, atualizado_em=? WHERE codigo=?", (agora, cod))
                    continue
            con.execute("""UPDATE envios SET status=?, ultima_data=?, local=?, entregue=?, eventos=?,
                           uf_destino=COALESCE(NULLIF(uf_destino,''), ?), atualizado_em=?,
                           postado_em=COALESCE(?, postado_em), data_prevista=COALESCE(?, data_prevista) WHERE codigo=?""",
                        (d["status"], d["data"], d["local"], int(d["entregue"]),
                         json.dumps(d["eventos"], ensure_ascii=False), d.get("uf_destino", ""), agora,
                         data_postado(d["eventos"]), d.get("previsto"), cod))
    cfg("ultimo_rastreio", agora)
    return len(dados)


def data_postado(eventos):
    """Data em que o objeto foi postado na agência (é ela que define em qual fatura ele entra)."""
    postados = [e for e in eventos or [] if "postado" in (e.get("descricao") or "").lower()]
    return postados[-1]["data"] if postados else None


def adicionar(linhas, origem="manual", rastrear=True):
    """linhas: lista de dicts com ao menos 'codigo'. Campos vazios não apagam o que já existe."""
    agora = datetime.now().isoformat(timespec="seconds")
    novos = []
    campos = ["loja", "material", "uf_destino", "valor_frete", "valor_caixa", "destinatario",
              "cidade_destino", "servico", "data_postagem", "observacao", "valor_declarado", "valor_seguro"]
    with db() as con:
        for l in linhas:
            cod = str(l.get("codigo") or "").strip().upper()
            if len(cod) < 10:
                continue
            vals = {c: l.get(c) for c in campos}
            vals["valor_frete"], vals["valor_caixa"] = _num(vals["valor_frete"]), _num(vals["valor_caixa"])
            vals = {c: (None if v in ("", None) else v) for c, v in vals.items()}
            set_sql = ", ".join(f"{c}=CASE WHEN material_editado=1 THEN material ELSE COALESCE(excluded.{c}, {c}) END"
                                if c == "material" and origem != "manual" else f"{c}=COALESCE(excluded.{c}, {c})"
                                for c in campos)
            con.execute(f"""INSERT INTO envios (codigo, {', '.join(campos)}, origem, criado_em)
                            VALUES (?, {', '.join('?' * len(campos))}, ?, ?)
                            ON CONFLICT(codigo) DO UPDATE SET {set_sql}""",
                        (cod, *[vals[c] for c in campos], origem, agora))
            novos.append(cod)
    if novos and rastrear:
        atualizar(novos)
    return len(novos)


def _num(v):
    """Aceita 12.5, '12,50', 'R$ 1.234,56', '12.50'."""
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("R$", "").replace(" ", "").strip()
    if "," in s:  # formato brasileiro: ponto é milhar
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


# ---------------- sincronização com a API (faturas + pré-postagem) ----------------
def sincronizar_faturas():
    itens = api.faturas()
    agora = datetime.now().isoformat(timespec="seconds")
    novas = 0
    with db() as con:
        for f in itens:
            f["fatura"] = f.get("fatura") or f.get("id")  # a API real devolve o número em "id"
            chave ="-".join(str(f.get(k) or "") for k in ("fatura", "itemFatura", "drFatura", "tipoDocumento"))
            existe = con.execute("SELECT 1 FROM faturas WHERE chave=?", (chave,)).fetchone()
            valores = (f.get("fatura"), f.get("itemFatura"), f.get("drFatura"), f.get("tipoDocumento"),
                       _num(f.get("valor")), f.get("valorEmAberto"), f.get("status"), f.get("dataFechamento"),
                       f.get("vencimento"), f.get("dataPagamento"), json.dumps(f, ensure_ascii=False), agora)
            if existe:
                con.execute("""UPDATE faturas SET fatura=?, item=?, dr=?, tipo_documento=?, valor=?, valor_aberto=?,
                               status=?, fechamento=?, vencimento=?, pagamento=?, dados=?, atualizado_em=?
                               WHERE chave=?""", (*valores, chave))
            else:
                con.execute("""INSERT INTO faturas (fatura, item, dr, tipo_documento, valor, valor_aberto, status,
                               fechamento, vencimento, pagamento, dados, atualizado_em, chave, criado_em, vista)
                               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,0)""", (*valores, chave, agora))
                novas += 1
    cfg("ultima_sync_faturas", agora)
    if novas:
        notificar_windows("Correios: fatura nova", f"{novas} fatura(s) nova(s) no painel.")
    return novas


def detalhar_faturas(limite=24):
    """Para cada fatura ainda não detalhada, baixa o extrato analítico e grava o frete REAL de cada objeto.
    Objetos que não estavam no painel (ex.: postados no balcão sem pré-postagem) entram também."""
    with db() as con:
        pend = con.execute("""SELECT * FROM faturas WHERE detalhada IS NULL
                              ORDER BY fechamento DESC LIMIT ?""", (limite,)).fetchall()
    total = 0
    for f in pend:
        try:
            objs = api.fatura_analitico(f["fatura"], f["tipo_documento"], f["dr"], f["item"])
        except CorreiosError as e:  # instabilidade dos Correios: tenta de novo na próxima sincronização
            print("Extrato", f["fatura"], e)
            continue
        agora = datetime.now().isoformat(timespec="seconds")
        with db() as con:
            for o in objs:
                con.execute("""INSERT INTO envios (codigo, servico, postado_em, valor_frete, frete_real, fatura,
                               valor_declarado, origem, criado_em) VALUES (?,?,?,?,1,?,?,'fatura',?)
                               ON CONFLICT(codigo) DO UPDATE SET valor_frete=excluded.valor_frete, frete_real=1,
                               fatura=excluded.fatura, valor_declarado=excluded.valor_declarado,
                               postado_em=COALESCE(postado_em, excluded.postado_em),
                               servico=COALESCE(servico, excluded.servico)""",
                            (o["codigo"], o["servico"], o["postado_em"], o["valor"], f["fatura"],
                             o["valor_declarado"], agora))
            aj = getattr(api, "ultimo_ajustes", None) or {}
            con.execute("UPDATE faturas SET detalhada=?, objetos=?, ajustes=?, servicos_ciclo=? WHERE chave=?",
                        (agora, len(objs), json.dumps(aj, ensure_ascii=False),
                         (aj.get("totais") or {}).get("Servicos do ciclo atual"), f["chave"]))
        total += len(objs)
    return total


def limpar_antigos():
    """Remove do painel o que foi postado antes de INICIO e etiquetas emitidas há mais de DIAS_ETIQUETA dias
    que nunca foram postadas (não serão cobradas). Se forem postadas depois, voltam na sincronização."""
    corte = (datetime.now() - timedelta(days=DIAS_ETIQUETA)).isoformat()
    with db() as con:
        n = con.execute("DELETE FROM envios WHERE COALESCE(postado_em, data_postagem, criado_em) < ?",
                        (INICIO.isoformat(),)).rowcount
        n += con.execute("""DELETE FROM envios WHERE postado_em IS NULL AND COALESCE(frete_real,0) = 0
                            AND COALESCE(status,'') LIKE 'Etiqueta emitida%'
                            AND COALESCE(data_postagem, criado_em) < ?""", (corte,)).rowcount
        return n


_descartadas = set()  # etiquetas que a limpeza tira do painel: a busca rápida não fica trazendo de volta


def sincronizar_envios(so_novas=False):
    """so_novas=True: busca rápida (a cada poucos minutos) que só traz etiquetas que ainda não estão no painel."""
    itens = api.prepostagens(desde=INICIO - timedelta(days=20))  # etiquetas de fim de nov. postadas em dez.
    corte = (datetime.now() - timedelta(days=DIAS_ETIQUETA)).isoformat()
    itens = [i for i in itens if not ("pr" in i.get("_status", "").lower()[:3] and (i.get("data_postagem") or "") < corte)]
    with db() as con:
        ja = {r["codigo"] for r in con.execute("SELECT codigo FROM envios")}
        sem_frete = {r["codigo"] for r in con.execute("SELECT codigo FROM envios WHERE COALESCE(frete_real,0) = 0")}
    if so_novas:
        itens = [i for i in itens if i["codigo"] not in ja and i["codigo"] not in _descartadas]
        if not itens:
            return 0, 0
    for i in itens:  # a pré-postagem não traz o preço: calcula pela API de Preço do contrato
        if i.get("valor_frete") is None and (i["codigo"] not in ja or i["codigo"] in sem_frete) and i.get("_servico"):
            try:
                p = api.preco(i["_servico"], i["_cep_destino"], i["_peso"] or 300, i["_comp"] or 20,
                              i["_larg"] or 15, i["_alt"] or 10, i["_cep_origem"], i.get("valor_declarado"))
                i["valor_frete"] = p.get("pcFinal")
                i["valor_seguro"] = sum(_num(a.get("pcServicoAdicional")) or 0 for a in p.get("servicoAdicional") or []
                                        if a.get("coServAdicional") == "019")
            except Exception as e:
                print("Não consegui calcular o frete de", i["codigo"], e)
    n = adicionar(itens, origem="prepostagem", rastrear=False)
    novos = [i["codigo"] for i in itens if i["codigo"] not in ja]
    if novos:
        atualizar(novos)
    limpar_antigos()
    with db() as con:  # o que entrou e a limpeza tirou (postado antes do início) não conta como novo
        ficou = {r["codigo"] for r in con.execute("SELECT codigo FROM envios")}
    _descartadas.update(c for c in novos if c not in ficou)
    novos = [c for c in novos if c in ficou]
    if not so_novas:
        cfg("ultima_sync_envios", datetime.now().isoformat(timespec="seconds"))
    return n, len(novos)


def notificar_windows(titulo, texto):
    """Pop-up no Windows se o pacote 'win11toast' estiver instalado; senão, só o aviso no painel."""
    try:
        from win11toast import toast  # type: ignore
        threading.Thread(target=toast, args=(titulo, texto), daemon=True).start()
    except Exception:
        pass


# ---------------- atualização automática ----------------
def loop_automatico():
    prox_rastreio = time.time() + INTERVALO_MIN * 60
    prox_sync = time.time() + 30  # primeira sincronização logo após abrir
    prox_etiquetas = time.time() + ETIQUETAS_MIN * 60
    primeira = True
    while True:
        if not primeira:  # 1ª volta sem esperar: já deixa o estoque lido para a página abrir rápido após reiniciar
            time.sleep(30)
        primeira = False
        agora = time.time()
        try:
            vigiar_pasta_nfe()
        except Exception as e:
            print("Erro ao ler pasta de notas fiscais:", e)
        backup_diario()
        for l in feishu.destinos() if feishu.configurado() else []:  # mantém o estoque já lido para a página abrir rápido
            c = _cache_estoque.get(l)
            if not c or agora - c[0] >= (CACHE_ESTOQUE_MIN * 60 - 40):
                try:
                    estoque_de(l, forcar=True)
                except Exception as e:
                    print(f"Erro ao ler estoque {l}:", e)
        if agora >= prox_etiquetas and agora < prox_sync:  # etiquetas novas, sem esperar a sincronização completa
            prox_etiquetas = agora + ETIQUETAS_MIN * 60
            try:
                n, novos = sincronizar_envios(so_novas=True)
                if novos:
                    print(f"[{datetime.now():%H:%M}] etiquetas novas: {novos}")
                cfg("erro_sync_envios", "")
            except Exception as e:
                print("Erro ao buscar etiquetas novas:", e)
        if agora >= prox_sync:
            prox_sync = agora + SYNC_HORAS * 3600
            prox_etiquetas = agora + ETIQUETAS_MIN * 60
            for nome, fn in (("envios", sincronizar_envios), ("faturas", sincronizar_faturas),
                             ("extratos", detalhar_faturas)):
                try:
                    print(f"[{datetime.now():%H:%M}] sincronização de {nome}: {fn()}")
                    cfg(f"erro_sync_{nome}", "")
                except Exception as e:
                    cfg(f"erro_sync_{nome}", str(e)[:300])
                    print(f"Erro ao sincronizar {nome}:", e)
            limpar_antigos()
            try:
                if c := relatorio_mensal_automatico():
                    print("Relatório mensal gerado:", c)
            except Exception as e:
                print("Erro ao gerar relatório mensal:", e)
        if agora >= prox_rastreio:
            prox_rastreio = agora + INTERVALO_MIN * 60
            try:
                print(f"[{datetime.now():%H:%M}] rastreio automático: {atualizar()} objetos")
            except Exception as e:
                print("Erro no rastreio automático:", e)
            sincronizar_planilha()


_vistos_nfe = {}  # caminho -> mtime já processado


def registrar_nota(conteudo, origem, nome_arquivo=""):
    """Lê um XML de NF-e e guarda como nota pendente de lançamento.
    Retorna ("nova"|"duplicada", dados). Levanta nfe.NotaInvalida se não for NF-e."""
    d = nfe.ler(conteudo, list(feishu.regionais()))
    with db() as con:
        ja = con.execute("SELECT status FROM notas_fiscais WHERE chave=?", (d["chave"],)).fetchone()
        if ja:
            return "duplicada", dict(d, status=ja["status"])
        os.makedirs(PASTA_XML, exist_ok=True)
        with open(os.path.join(PASTA_XML, d["chave"] + ".xml"), "wb") as fh:
            fh.write(conteudo)
        con.execute("""INSERT INTO notas_fiscais (chave, numero, serie, emissao, emitente, cnpj_emit, destinatario,
                       valor, obs, uf_sugerida, itens, origem, arquivo, criado_em)
                       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,datetime('now','localtime'))""",
                    (d["chave"], d["numero"], d["serie"], d["emissao"], d["emitente"], d["cnpj_emit"],
                     d["destinatario"], d["valor"], d["obs"], d["uf_sugerida"],
                     json.dumps(d["itens"], ensure_ascii=False), origem, nome_arquivo))
    return "nova", d


def vigiar_pasta_nfe():
    """Procura XML de NF-e novos na pasta (padrão: Downloads). Só arquivos de até 3 dias antes de o recurso
    ser ligado em diante, para não puxar notas antigas."""
    if not PASTA_NFE or not os.path.isdir(PASTA_NFE):
        return []
    inicio = cfg("nfe_inicio")
    if not inicio:
        inicio = str(time.time() - 3 * 86400)
        cfg("nfe_inicio", inicio)
    novas = []
    for nome in os.listdir(PASTA_NFE):
        if not nome.lower().endswith(".xml"):
            continue
        p = os.path.join(PASTA_NFE, nome)
        try:
            mt = os.path.getmtime(p)
            if mt < float(inicio) or _vistos_nfe.get(p) == mt or os.path.getsize(p) > 5 * 1024 * 1024:
                continue
            with open(p, "rb") as fh:
                conteudo = fh.read()
            _vistos_nfe[p] = mt
            st, d = registrar_nota(conteudo, "pasta", nome)
        except nfe.NotaInvalida:
            continue  # XML que não é NF-e
        except OSError:
            continue  # arquivo ainda sendo baixado; tenta na próxima volta
        if st == "nova":
            novas.append(d)
            print(f"[{datetime.now():%H:%M}] NF {d['numero']} ({d['emitente']}) importada da pasta: {nome}")
            notificar_windows("Nota fiscal nova", f"NF {d['numero']} - {len(d['itens'])} item(ns). Confira no painel.")
    return novas


def fazer_backup():
    """Cópia consistente do banco (API de backup do SQLite) + XMLs das notas num .zip datado.
    Mantém os últimos BACKUP_DIAS arquivos. Retorna o caminho do .zip."""
    import zipfile
    os.makedirs(PASTA_BACKUP, exist_ok=True)
    agora = datetime.now()
    tmp = os.path.join(PASTA_BACKUP, f".envios_{agora:%Y%m%d%H%M%S}.db")
    origem = sqlite3.connect(DB, timeout=30)
    destino = sqlite3.connect(tmp)
    try:
        origem.backup(destino)
    finally:
        destino.close()
        origem.close()
    arq = os.path.join(PASTA_BACKUP, f"backup_painel_{agora:%Y-%m-%d_%H%M}.zip")
    try:
        with zipfile.ZipFile(arq, "w", zipfile.ZIP_DEFLATED) as z:
            z.write(tmp, "envios.db")
            if os.path.isdir(PASTA_XML):
                for nome in os.listdir(PASTA_XML):
                    z.write(os.path.join(PASTA_XML, nome), f"notas_xml/{nome}")
            if os.path.isdir(PASTA_FOTOS):
                for raiz, _, arqs in os.walk(PASTA_FOTOS):
                    for nome in arqs:
                        p = os.path.join(raiz, nome)
                        z.write(p, "fotos_recebimento/" + os.path.relpath(p, PASTA_FOTOS).replace(os.sep, "/"))
    finally:
        os.remove(tmp)
    antigos = sorted(f for f in os.listdir(PASTA_BACKUP) if f.startswith("backup_painel_") and f.endswith(".zip"))
    for f in antigos[:-BACKUP_DIAS]:
        os.remove(os.path.join(PASTA_BACKUP, f))
    cfg("ultimo_backup", agora.strftime("%Y-%m-%d %H:%M:%S"))
    cfg("erro_backup", "")
    return arq


def backup_diario():
    if (cfg("ultimo_backup") or "")[:10] != date.today().isoformat():
        try:
            print(f"[{datetime.now():%H:%M}] backup: {fazer_backup()}")
        except Exception as e:
            cfg("erro_backup", str(e)[:300])
            print("Erro no backup:", e)


def _brl_txt(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def completar_cortados(con):
    """A API dos Correios corta o conteúdo em 60 caracteres. Completa os itens que faltam com a
    lista da aba Saída da Matriz (mesmo código de rastreio). Retorna quantos envios completou."""
    cands = []
    for r in con.execute("""SELECT codigo, material, valor_declarado FROM envios
                            WHERE COALESCE(material_editado,0)=0 AND material IS NOT NULL AND valor_declarado IS NOT NULL"""):
        achados = _RX_ITEM.findall(r["material"])
        vd = _num(r["valor_declarado"])
        soma = sum(float(v.replace(".", "").replace(",", ".").rstrip(".") or 0) for _, _, v in achados)
        if achados and vd and vd - soma > 0.009:
            cands.append((r["codigo"], r["material"], achados, round(vd - soma, 2)))
    if not cands:
        return 0
    matriz = feishu.itens_saida_matriz()
    n = 0
    for codigo, material, achados, falta in cands:
        lista = matriz.get(codigo) or []
        resto = lista[len(achados):]
        if not resto:
            continue
        completos = "  ".join(f"{q} x {d.strip()} = {v}" for q, d, v in achados)
        extra = []
        for k, (nome, _zh, q) in enumerate(resto):
            qtd = feishu._qtd(q)
            val = falta if len(resto) == 1 else 0.0  # mais de um item cortado: o valor que falta fica em "outros itens"
            extra.append(f"{int(qtd) if qtd and float(qtd).is_integer() else (q or 1)} x {nome.strip()} = {_brl_txt(val)}")
        con.execute("UPDATE envios SET material=?, material_editado=1 WHERE codigo=?",
                    ("  ".join([completos] + extra), codigo))
        n += 1
    return n


def sincronizar_planilha():
    """Leva status/data de chegada dos Correios para a aba Saída do Feishu."""
    try:
        with db() as con:
            n = feishu.atualizar_saida(con)
            novos = feishu.preparar_recebimentos(con)
            if c := completar_cortados(con):
                print(f"[{datetime.now():%H:%M}] {c} envio(s) com itens cortados pelos Correios completados pela Matriz")
        cfg("erro_sync_feishu", "")
        if n:
            print(f"[{datetime.now():%H:%M}] planilha Feishu: {n} célula(s) atualizada(s)")
        for codigo, uf, itens in novos:
            print(f"[{datetime.now():%H:%M}] recebimento aguardando conferência em {uf}: {codigo} ({itens} item(ns))")
            notificar_windows("Recebimento para conferir", f"{codigo} → {uf}: {itens} item(ns)")
        return n
    except Exception as e:
        cfg("erro_sync_feishu", str(e)[:300])
        print("Erro ao atualizar a planilha do Feishu:", e)
        return None


@app.context_processor
def contexto_global():
    with db() as con:
        novas = con.execute("SELECT COUNT(*) n FROM faturas WHERE vista = 0").fetchone()["n"]
        sql, params = "SELECT COUNT(*) n FROM recebimentos WHERE status = 'pendente'", []
        escopo = ufs_permitidas()
        if escopo is not None:
            sql += f" AND uf IN ({','.join('?' * len(escopo)) or 'NULL'})"
            params = escopo
        receb = con.execute(sql, params).fetchone()["n"]
        if escopo is None:  # admin: notas esperando liberação
            notas = con.execute("SELECT COUNT(*) n FROM notas_fiscais WHERE status='pendente'").fetchone()["n"]
        else:  # regional: notas liberadas para ela e ainda a caminho
            notas = con.execute(f"SELECT COUNT(*) n FROM notas_fiscais WHERE status='liberada' AND destino IN "
                                f"({','.join('?' * len(escopo)) or 'NULL'})", escopo).fetchone()["n"]
        if escopo is None:  # admin: entradas avulsas esperando aprovação contam em Recebimentos
            avulsas = con.execute("SELECT COUNT(*) n FROM entradas_avulsas WHERE status='pendente'").fetchone()["n"]
            receb += avulsas
        else:
            avulsas = 0
        if escopo is None:  # admin: contagens enviadas esperando aprovação
            inv = con.execute("SELECT COUNT(*) n FROM inventarios WHERE status='enviado'").fetchone()["n"]
        else:  # regional: contagens abertas dela
            inv = con.execute(f"SELECT COUNT(*) n FROM inventarios WHERE status='aberto' AND local IN "
                              f"({','.join('?' * len(escopo)) or 'NULL'})", escopo).fetchone()["n"]
    return {"faturas_novas": novas, "recebimentos_pendentes": receb, "notas_pendentes": notas,
            "inventarios_pendentes": inv, "avulsas_pendentes": avulsas, "demo": api.demo,
            # admin: falhas das rotinas automáticas (antes ficavam no quadro de sincronização do painel)
            "erros_sync": [(nome, msg) for nome, chave in (("Etiquetas dos Correios", "erro_sync_envios"),
                                                            ("Faturas", "erro_sync_faturas"), ("Backup", "erro_backup"))
                           if escopo is None and (msg := cfg(chave))]}


# ---------------- rotas: painel ----------------
def filtrar_envios(args):
    """Monta o WHERE a partir dos filtros da URL (painel e relatório usam o mesmo)."""
    sql, params = " WHERE 1=1", []
    escopo = ufs_envios()
    if escopo is not None:  # usuário regional: só os estados liberados
        sql += f" AND uf_destino IN ({','.join('?' * len(escopo)) or 'NULL'})"
        params += escopo
    f = args.get("f", "todos")
    if f == "transito":
        sql += f" AND entregue = 0 AND NOT {SQL_EXPIRADO}"
    elif f == "expirados":
        sql += " AND " + SQL_EXPIRADO
    elif f == "entregues":
        sql += " AND entregue = 1"
    elif f == "atencao":
        sql += " AND " + SQL_ATENCAO
    elif f == "parados":
        sql += f" AND entregue = 0 AND NOT {SQL_EXPIRADO} AND COALESCE(status,'') NOT LIKE '%remetente%' AND ultima_data < ?"
        params.append((datetime.now() - timedelta(days=DIAS_PARADO)).isoformat())
    if q := args.get("q", "").strip():
        sql += " AND (codigo LIKE ? OR loja LIKE ? OR material LIKE ? OR destinatario LIKE ?)"
        params += [f"%{q}%"] * 4
    # regiões da operação (PA/AP, DF/GO...): pode vir mais de uma, separadas por vírgula ou repetidas
    regs = [r for v in (args.getlist("reg") if hasattr(args, "getlist") else [args.get("reg", "")])
            for r in str(v or "").split(",") if r.strip()]
    if regs:
        ufs_reg = sorted({uf for r in regs for uf in usuarios.REGIOES.get(r.strip(), []) if uf != "MATRIZ"})
        conds = []
        if ufs_reg:
            conds.append(f"uf_destino IN ({','.join('?' * len(ufs_reg))})")
            params += ufs_reg
        if "MATRIZ" in [r.strip() for r in regs]:  # envios para fora das regionais (ex.: SP)
            todas = [uf for uf in usuarios.TODAS_UFS if uf != "MATRIZ"]
            conds.append(f"COALESCE(uf_destino,'') NOT IN ({','.join('?' * len(todas))})")
            params += todas
        if conds:
            sql += " AND (" + " OR ".join(conds) + ")"
    for campo in ("loja", "uf_destino"):
        if v := args.get(campo, "").strip():
            sql += f" AND {campo} = ?"
            params.append(v)
    if v := args.get("fatura"):  # mês da fatura: tudo postado do dia 1º ao último dia
        sql += " AND substr(COALESCE(postado_em, data_postagem, criado_em),1,7) = ?"
        params.append(v)
    if v := args.get("ano"):
        sql += " AND substr(COALESCE(postado_em, data_postagem, criado_em),1,4) = ?"
        params.append(v)
    if v := args.get("mes"):
        sql += " AND substr(COALESCE(postado_em, data_postagem, criado_em),6,2) = ?"
        params.append(v.zfill(2))
    if v := args.get("dia"):
        sql += " AND substr(COALESCE(postado_em, data_postagem, criado_em),1,10) = ?"
        params.append(v)
    if v := args.get("de"):
        sql += " AND COALESCE(postado_em, data_postagem, criado_em) >= ?"
        params.append(v)
    if v := args.get("ate"):
        sql += " AND COALESCE(postado_em, data_postagem, criado_em) < ?"
        params.append((datetime.fromisoformat(v) + timedelta(days=1)).date().isoformat())
    return sql, params


def _dias_uteis(a, b):
    n, d = 0, a
    while d < b:
        d += timedelta(days=1)
        n += d.weekday() < 5
    return n


def _somar_uteis(d, n):
    while n > 0:
        d += timedelta(days=1)
        n -= d.weekday() < 5
    return d


def prazo_historico(con):
    """Mediana de dias úteis (postagem -> entrega) por UF, a partir dos envios já entregues."""
    por_uf = {}
    for r in con.execute("SELECT uf_destino, postado_em, eventos FROM envios WHERE entregue = 1 AND postado_em IS NOT NULL"):
        ent = [e["data"] for e in json.loads(r["eventos"] or "[]")
               if "entregue ao destinat" in (e.get("descricao") or "").lower() and e.get("data")]
        if ent:
            a, b = date.fromisoformat(r["postado_em"][:10]), date.fromisoformat(min(ent)[:10])
            por_uf.setdefault(r["uf_destino"] or "", []).append(_dias_uteis(a, b))
    return {uf: sorted(v)[len(v) // 2] for uf, v in por_uf.items() if len(v) >= 3}


def previsoes(where, params):
    """Envios em trânsito separados em 'no prazo' (com a previsão) e 'atrasados' (dias além da data prevista)."""
    hoje = date.today()
    with db() as con:
        hist = prazo_historico(con)
        abertos = con.execute(f"""SELECT * FROM envios {where} AND entregue = 0 AND NOT {SQL_EXPIRADO}
                                  AND COALESCE(status,'') NOT LIKE '%remetente%'""", params).fetchall()
    no_prazo, atrasados = [], []
    for e in abertos:
        postado = date.fromisoformat(e["postado_em"][:10]) if e["postado_em"] else None
        estimada = _somar_uteis(postado, hist[e["uf_destino"]]) if postado and e["uf_destino"] in hist else None
        prevista = date.fromisoformat(e["data_prevista"][:10]) if e["data_prevista"] else estimada
        if not prevista:
            continue  # ainda não postado e sem previsão
        item = {"e": e, "prevista": prevista, "estimada": estimada, "oficial": bool(e["data_prevista"]),
                "faltam": (prevista - hoje).days}
        if prevista < hoje:
            item["atraso"] = (hoje - prevista).days
            atrasados.append(item)
        else:
            no_prazo.append(item)
    no_prazo.sort(key=lambda i: i["prevista"])
    atrasados.sort(key=lambda i: -i["atraso"])
    return no_prazo, atrasados


@app.route("/")
def index():
    filtro, busca = request.args.get("f", "todos"), request.args.get("q", "").strip()
    where, params = filtrar_envios(request.args)
    limite = (datetime.now() - timedelta(days=DIAS_PARADO)).isoformat()
    try:  # a lista abre com os 50 mais recentes; "Mostrar mais" traz o resto aos poucos (página leve no celular)
        mostrar = max(50, min(int(request.args.get("n", 50)), 2000))
    except ValueError:
        mostrar = 50
    with db() as con:
        envios = con.execute(f"SELECT * FROM envios {where} ORDER BY COALESCE(postado_em, data_postagem, criado_em) DESC LIMIT ?",
                             params + [mostrar + 1]).fetchall()
        total_lista = len(envios) if len(envios) <= mostrar else \
            con.execute(f"SELECT COUNT(*) FROM envios {where}", params).fetchone()[0]
        envios = envios[:mostrar]
        datas = {k: request.args.get(k, "") for k in ("fatura", "de", "ate", "uf_destino")}
        datas["reg"] = ",".join(r for v in request.args.getlist("reg") for r in v.split(",") if r.strip())
        escopo = ufs_envios()  # regional só vê os grupos dos estados dela
        regioes = [r for r, ufs in usuarios.REGIOES.items()
                   if escopo is None or (r != "MATRIZ" and set(ufs) & set(escopo))]
        wd, pd = filtrar_envios(datas)
        tot = con.execute(f"""SELECT COUNT(*) t, SUM(entregue) e,
                              SUM(CASE WHEN {SQL_ATENCAO} THEN 1 ELSE 0 END) a,
                              SUM(CASE WHEN entregue=0 AND NOT {SQL_EXPIRADO} AND COALESCE(status,'') NOT LIKE '%remetente%' AND ultima_data < ? THEN 1 ELSE 0 END) p,
                              SUM(CASE WHEN {SQL_EXPIRADO} THEN 1 ELSE 0 END) x,
                              SUM(COALESCE(valor_frete,0)) frete, SUM(COALESCE(valor_seguro,0)) seguro
                              FROM envios {wd}""", [limite] + pd).fetchone()
        por_uf = con.execute(f"""SELECT uf_destino uf, COUNT(*) n, SUM(COALESCE(valor_frete,0)) frete FROM envios {wd} AND uf_destino != ''
                                GROUP BY uf_destino ORDER BY frete DESC LIMIT 10""", pd).fetchall()
        por_mes = con.execute(f"""SELECT substr(COALESCE(postado_em, data_postagem, criado_em),1,7) mes, COUNT(*) n,
                                 SUM(COALESCE(valor_frete,0)) custo
                                 FROM envios {wd} GROUP BY mes ORDER BY mes DESC LIMIT 12""", pd).fetchall()[::-1]
        meses_fat = [m for m in con.execute("""SELECT DISTINCT substr(COALESCE(postado_em, data_postagem, criado_em),1,7) m
                                                   FROM envios ORDER BY 1 DESC""")]
        fat_mes = {r["m"]: r for r in con.execute("SELECT substr(fechamento,1,7) m, fatura, valor FROM faturas")}
        anos = [r[0] for r in con.execute("""SELECT DISTINCT substr(COALESCE(postado_em, data_postagem, criado_em),1,4)
                                             FROM envios ORDER BY 1 DESC""")]
        fde = (datas["fatura"] + "-01") if datas.get("fatura") else (datas.get("de") or INICIO.isoformat())
        fate = (datas["fatura"] + "-28") if datas.get("fatura") else (datas.get("ate") or "9999-12-31")
        # fatura entra no período pelo mês que ela cobra (fechamento = último dia do mês)
        pagas = resumo_faturas(con.execute("""SELECT * FROM faturas WHERE fechamento >= ? AND substr(fechamento,1,7) <= ?""",
                                           (fde[:7] + "-01", fate[:7])).fetchall())
        fat_aberto = con.execute("""SELECT COUNT(*) n, SUM(valor) v FROM faturas
                                    WHERE UPPER(COALESCE(status,'')) NOT LIKE '%PAG%'
                                    AND pagamento IS NULL""").fetchone()
    sync = {k: cfg(k) for k in ("ultima_sync_envios", "ultima_sync_faturas", "erro_sync_envios",
                                "erro_sync_faturas", "ultimo_rastreio", "ultimo_backup", "erro_backup")}
    no_prazo, atrasados = previsoes(*filtrar_envios({"uf_destino": datas["uf_destino"], "reg": datas["reg"]}))
    return render_template("index.html", envios=envios, total_lista=total_lista, mostrar=mostrar, tot=tot, por_uf=por_uf, por_mes=por_mes,
                           no_prazo=no_prazo, atrasados=atrasados, hoje=date.today(),
                           now_mes=datetime.now().strftime("%Y-%m"),
                           fat_aberto=fat_aberto, filtro=filtro, busca=busca, intervalo=INTERVALO_MIN,
                           sync=sync, dias_parado=DIAS_PARADO, datas=datas, regioes=regioes, anos=anos, pagas=pagas, meses_fat=[m[0] for m in meses_fat], fat_mes=fat_mes)


@app.post("/adicionar")
def rota_adicionar():
    texto = request.form.get("codigos", "")
    extra = {k: request.form.get(k) or None for k in ("loja", "material", "valor_frete", "valor_caixa",
                                                       "destinatario", "observacao")}
    linhas = [{"codigo": c, **extra} for c in texto.replace(",", "\n").replace(";", "\n").split()]
    try:
        flash(f"{adicionar(linhas)} envio(s) cadastrados e rastreados.", "ok")
    except CorreiosError as e:
        flash(str(e), "erro")
    return redirect(url_for("index"))


def importar_conteudo_portal(rows):
    """Usa a coluna CONTEUDO do relatório do Portal Postal (lista completa, sem o corte de 60
    caracteres dos Correios) como material dos envios. Marca como editado para a sincronização
    não sobrescrever e refaz os relatórios mensais já gerados dos meses afetados."""
    cab = [str(c or "").strip().lower() for c in rows[0]]
    i_obj, i_cont = cab.index("objeto"), cab.index("conteudo")
    novos = {}
    for r in rows[1:]:
        cod = str(r[i_obj] or "").strip().upper()
        cont = " ".join(str(r[i_cont] or "").split())
        if not cod or not cont:
            continue
        itens = _RX_ITEM.findall(cont)
        novos[cod] = "  ".join(f"{q} x {d.strip()} = {v}" for q, d, v in itens) if itens else cont
    alterados, meses = 0, set()
    with db() as con:
        for cod, mat in novos.items():
            row = con.execute("SELECT material, data_postagem FROM envios WHERE codigo=?", (cod,)).fetchone()
            if not row or (row["material"] or "") == mat:
                continue
            con.execute("UPDATE envios SET material=?, material_editado=1 WHERE codigo=?", (mat, cod))
            alterados += 1
            if row["data_postagem"]:
                meses.add(str(row["data_postagem"])[:7])
    refeitos = []
    for m in sorted(meses):
        ano, mes = map(int, m.split("-"))
        if os.path.exists(arquivo_mensal(ano, mes)):
            gerar_relatorio_mensal(ano, mes)
            refeitos.append(f"{MESES[mes]}/{ano}")
    return alterados, refeitos


@app.post("/importar")
def rota_importar():
    f = request.files.get("arquivo")
    if not f or not f.filename:
        flash("Escolha um arquivo .xlsx para importar.", "erro")
        return redirect(url_for("index"))
    try:
        ws = load_workbook(f, data_only=True).active
        rows = list(ws.iter_rows(values_only=True))
    except Exception:
        flash("Não consegui ler o arquivo. Use uma planilha .xlsx.", "erro")
        return redirect(url_for("index"))
    if len(rows) < 2:
        flash("A planilha está vazia.", "erro")
        return redirect(url_for("index"))
    cab = [str(c or "").strip().lower() for c in rows[0]]
    if "objeto" in cab and "conteudo" in cab:  # relatório analítico exportado do Portal Postal
        n, meses = importar_conteudo_portal(rows)
        flash(f"Portal Postal: lista completa de produtos aplicada em {n} envio(s)."
              + (f" Relatórios mensais refeitos: {', '.join(meses)}." if meses else ""), "ok")
        return redirect(url_for("index"))

    def col(*nomes):
        for n in nomes:
            for i, c in enumerate(cab):
                if n in c:
                    return i
        return None

    idx = {"codigo": col("rastreio", "código", "codigo", "objeto"), "loja": col("loja"),
           "material": col("material", "produto"), "uf_destino": col("uf", "estado"),
           "valor_frete": col("frete"), "valor_caixa": col("caixa"), "destinatario": col("destinat"),
           "observacao": col("obs")}
    if idx["codigo"] is None:
        flash("Não achei a coluna de código de rastreio (use um cabeçalho como 'Rastreio' ou 'Código').", "erro")
        return redirect(url_for("index"))
    linhas = [{k: (r[i] if i is not None and i < len(r) else None) for k, i in idx.items()} for r in rows[1:]]
    try:
        flash(f"{adicionar(linhas, origem='planilha')} linha(s) importadas da planilha.", "ok")
    except CorreiosError as e:
        flash(str(e), "erro")
    return redirect(url_for("index"))


@app.post("/backup")
def rota_backup():
    try:
        arq = fazer_backup()
        flash(f"Backup feito: {os.path.basename(arq)}", "ok")
    except Exception as e:
        cfg("erro_backup", str(e)[:300])
        flash(f"Não consegui fazer o backup: {e}", "erro")
    return redirect(url_for("index"))


@app.route("/backup/baixar")
def baixar_backup():
    """Admin baixa o backup mais recente (útil na nuvem, onde a pasta não sincroniza com o OneDrive)."""
    arq = fazer_backup()
    return send_file(arq, as_attachment=True, download_name=os.path.basename(arq))


@app.post("/api/notas")
def api_notas():
    """Recebe XML de NF-e do programinha do PC (enviar_notas.py). Autenticação: cabeçalho X-Chave = CHAVE_NOTAS."""
    import hmac
    chave = os.getenv("CHAVE_NOTAS") or ""
    if not chave or not hmac.compare_digest(request.headers.get("X-Chave", ""), chave):
        return {"erro": "não autorizado"}, 401
    try:
        st, d = registrar_nota(request.get_data(), "pasta", request.headers.get("X-Arquivo", "")[:200])
    except nfe.NotaInvalida as e:
        return {"status": "ignorado", "motivo": str(e)}, 200
    if st == "nova":
        print(f"[{datetime.now():%H:%M}] NF {d['numero']} recebida do PC")
    return {"status": st, "numero": d["numero"]}, 200


@app.route("/instalar", methods=["GET", "POST"])
def instalar():
    """Primeira instalação na nuvem: com a CHAVE_INSTALACAO, sobe um backup do painel (zip) e restaura
    banco + XMLs. Só funciona enquanto não existe nenhum usuário."""
    import hmac
    import zipfile
    chave = os.getenv("CHAVE_INSTALACAO") or ""
    with db() as con:
        tem_usuario = con.execute("SELECT 1 FROM usuarios LIMIT 1").fetchone()
    if tem_usuario or not chave:
        return redirect(url_for("usuarios.login"))
    erro = None
    if request.method == "POST":
        f = request.files.get("backup")
        if not hmac.compare_digest(request.form.get("chave", ""), chave):
            erro = "Chave de instalação incorreta. 安装密钥错误。"
        elif not f or not f.filename.lower().endswith(".zip"):
            erro = "Escolha o arquivo .zip do backup. 请选择备份 .zip 文件。"
        else:
            try:
                with zipfile.ZipFile(f) as z:
                    if "envios.db" not in z.namelist():
                        raise ValueError("o zip não tem envios.db")
                    tmp = DB + ".restaurar"
                    with open(tmp, "wb") as out:
                        out.write(z.read("envios.db"))
                    teste = sqlite3.connect(tmp)
                    ok = teste.execute("PRAGMA integrity_check").fetchone()[0] == "ok" and \
                        teste.execute("SELECT COUNT(*) FROM usuarios").fetchone()[0] > 0
                    teste.close()
                    if not ok:
                        os.remove(tmp)
                        raise ValueError("banco do backup inválido ou sem usuários")
                    origem, destino = sqlite3.connect(tmp), sqlite3.connect(DB, timeout=30)
                    try:
                        origem.backup(destino)  # sobrescreve o conteúdo do banco atual (vazio)
                    finally:
                        destino.close()
                        origem.close()
                    os.remove(tmp)
                    os.makedirs(PASTA_XML, exist_ok=True)
                    for nome in z.namelist():
                        if nome.startswith("notas_xml/") and nome.endswith(".xml") and "/" not in nome[10:] and ".." not in nome:
                            with open(os.path.join(PASTA_XML, os.path.basename(nome)), "wb") as out:
                                out.write(z.read(nome))
                init_db()  # cria tabelas novas que o backup ainda não tenha
                flash("Backup restaurado. Entre com seu usuário e senha de sempre.", "ok")
                return redirect(url_for("usuarios.login"))
            except Exception as e:
                erro = f"Não consegui restaurar: {e}"
    return render_template("instalar.html", erro=erro)


@app.post("/atualizar")
def rota_atualizar():
    try:
        flash(f"{atualizar()} objeto(s) em trânsito atualizados.", "ok")
    except CorreiosError as e:
        flash(str(e), "erro")
    n = sincronizar_planilha()
    if n is None:
        flash("Planilha do Feishu: não consegui atualizar (veja o log do servidor).", "erro")
    elif n:
        flash(f"Planilha do Feishu: {n} célula(s) atualizada(s) na aba de Saída.", "ok")
    return redirect(url_for("index"))


@app.post("/sincronizar")
def rota_sincronizar():
    for nome, fn in (("Envios (pré-postagem)", sincronizar_envios), ("Faturas", sincronizar_faturas),
                     ("Frete real (extratos)", detalhar_faturas)):
        try:
            r = fn()
            msg = (f"{r[0]} envio(s) lidos, {r[1]} novo(s)" if isinstance(r, tuple) else
                   f"{r} objeto(s) com valor exato" if fn is detalhar_faturas else f"{r} fatura(s) nova(s)")
            flash(f"{nome}: {msg}.", "ok")
        except CorreiosError as e:
            flash(f"{nome}: {e}", "erro")
    return redirect(request.referrer or url_for("index"))


@app.post("/remover/<codigo>")
def rota_remover(codigo):
    with db() as con:
        con.execute("DELETE FROM envios WHERE codigo = ?", (codigo,))
    flash(f"{codigo} removido.", "ok")
    return redirect(url_for("index"))


@app.route("/objeto/<codigo>", methods=["GET", "POST"])
def objeto(codigo):
    if request.method == "POST" and usuarios.eh_admin():
        campos = ["loja", "destinatario", "uf_destino", "cidade_destino", "servico", "observacao"]
        qs, ds, vs = request.form.getlist("item_q"), request.form.getlist("item_d"), request.form.getlist("item_v")
        partes = []
        for q, d, v in zip(qs, ds, vs):
            d, val = d.strip(), _num(v)
            if not d:
                continue
            partes.append(f"{int(_num(q) or 1)} x {d} = " + f"{val or 0:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
        with db() as con:
            antigo = con.execute("SELECT material FROM envios WHERE codigo=?", (codigo,)).fetchone()
            material = "  ".join(partes) or None
            if antigo and material != antigo["material"]:
                con.execute("UPDATE envios SET material=?, material_editado=1 WHERE codigo=?", (material, codigo))
            con.execute(f"UPDATE envios SET {', '.join(c + '=?' for c in campos)}, valor_frete=?, valor_caixa=? "
                        "WHERE codigo=?",
                        (*[request.form.get(c) or None for c in campos], _num(request.form.get("valor_frete")),
                         _num(request.form.get("valor_caixa")), codigo))
        flash("Dados do envio salvos.", "ok")
        return redirect(url_for("objeto", codigo=codigo))
    with db() as con:
        e = con.execute("SELECT * FROM envios WHERE codigo = ?", (codigo,)).fetchone()
    escopo = ufs_envios()
    if not e or (escopo is not None and e["uf_destino"] not in escopo):
        return redirect(url_for("index"))
    return render_template("objeto.html", e=e, eventos=json.loads(e["eventos"] or "[]"))


# ---------------- rotas: termo de recebimento (PDF para o destinatário assinar) ----------------
def _envios_termo(args, limite=300):
    sql, params = "SELECT * FROM envios WHERE COALESCE(destinatario,'') != ''", []
    escopo = ufs_envios()
    if escopo is not None:
        sql += f" AND uf_destino IN ({','.join('?' * len(escopo)) or 'NULL'})"
        params += escopo
    if q := args.get("q", "").strip():
        sql += " AND (codigo LIKE ? OR destinatario LIKE ? OR material LIKE ? OR loja LIKE ?)"
        params += [f"%{q}%"] * 4
    if uf := args.get("uf", "").strip():
        sql += " AND uf_destino = ?"
        params.append(uf)
    if mes := args.get("mes", "").strip():
        sql += " AND substr(COALESCE(postado_em, data_postagem, criado_em),1,7) = ?"
        params.append(mes)
    sql += " ORDER BY COALESCE(postado_em, data_postagem, criado_em) DESC LIMIT ?"
    with db() as con:
        return con.execute(sql, (*params, limite)).fetchall()


@app.route("/termos")
def termos():
    lista = _envios_termo(request.args)
    escopo = ufs_envios()
    with db() as con:
        ufs = [r[0] for r in con.execute("SELECT DISTINCT uf_destino FROM envios WHERE uf_destino != '' ORDER BY 1")]
    if escopo is not None:
        ufs = [u for u in ufs if u in escopo]
    return render_template("termos.html", lista=lista, ufs=ufs, a=request.args)


@app.route("/termo/<codigo>.pdf")
def termo_pdf(codigo):
    with db() as con:
        e = con.execute("SELECT * FROM envios WHERE codigo = ?", (codigo,)).fetchone()
    escopo = ufs_envios()
    if not e or (escopo is not None and e["uf_destino"] not in escopo):
        return redirect(url_for("termos"))
    pdf = termo.pdf_termo(e, itens_do_envio(e["material"], e["valor_declarado"]))
    return send_file(io.BytesIO(pdf), mimetype="application/pdf", download_name=f"Termo de recebimento {codigo}.pdf",
                     as_attachment=request.args.get("baixar") == "1")


@app.route("/termos/varios.pdf")
def termos_varios():
    """Todos os termos da lista filtrada num PDF só (um por página), para imprimir de uma vez."""
    cods = set(request.args.getlist("c"))
    lista = [e for e in _envios_termo(request.args) if not cods or e["codigo"] in cods]
    if not lista:
        flash("Nenhum envio para gerar termo.", "erro")
        return redirect(url_for("termos", **request.args))
    saida = termo.fitz.open()
    for e in lista:
        with termo.fitz.open(stream=termo.pdf_termo(e, itens_do_envio(e["material"], e["valor_declarado"])),
                             filetype="pdf") as d:
            saida.insert_pdf(d)
    pdf = saida.tobytes()
    saida.close()
    return send_file(io.BytesIO(pdf), mimetype="application/pdf", as_attachment=True,
                     download_name=f"Termos de recebimento ({len(lista)}).pdf")


# ---------------- rotas: recebimentos (envios dos Correios e notas fiscais liberadas) ----------------
def _receb_permitido(r):
    escopo = ufs_permitidas()
    return r and (escopo is None or r["uf"] in escopo)


@app.route("/recebimentos")
def recebimentos():
    escopo = ufs_permitidas()
    filtro, params = "", []
    if escopo is not None:
        filtro, params = f" AND r.uf IN ({','.join('?' * len(escopo)) or 'NULL'})", escopo
    with db() as con:
        base = ("SELECT r.*, e.loja, e.destinatario, e.cidade_destino FROM recebimentos r "
                "LEFT JOIN envios e ON e.codigo = r.codigo WHERE ")
        pend = con.execute(base + "r.status = 'pendente'" + filtro + " ORDER BY r.chegada", params).fetchall()
        hist = con.execute(base + "r.status != 'pendente'" + filtro + " ORDER BY r.decidido_em DESC LIMIT 50",
                           params).fetchall()
    conv = lambda rows: [dict(r, itens=json.loads(r["itens"] or "[]"), fotos=json.loads(r["fotos"] or "[]"))  # noqa: E731
                         for r in rows]
    hoje = date.today()
    pend = conv(pend)
    for r in pend:
        try:
            r["dias"] = (hoje - datetime.fromisoformat(r["chegada"][:19]).date()).days
        except (TypeError, ValueError):
            r["dias"] = None
    return render_template("recebimentos.html", pendentes=pend, historico=conv(hist),
                           avulsas=_avulsas("status = 'pendente'"), avulsas_hist=_avulsas("status != 'pendente'", 30))


# ---------------- entrada avulsa (material que chegou sem passar pelo painel) ----------------
ANEXO_MAX_MB = 15
_TIPOS_ANEXO = {".pdf": "application/pdf", ".xml": "application/xml", ".jpg": "image/jpeg", ".png": "image/png",
                ".webp": "image/webp"}


def entrada_ctx():
    """Dados da janela 'Registrar entrada': locais do usuário e nomes do estoque (só o que já está em cache)."""
    locais = _locais_usuario()
    nomes = {}
    for l in locais:
        c = _cache_estoque.get(l)
        nomes[l] = sorted({it["material"] for it in c[1]}) if c else []
    return {"locais": locais, "nomes": nomes, "hoje": date.today().isoformat()}


app.jinja_env.globals["entrada_ctx"] = entrada_ctx


def _avulsas(onde, limite=200):
    locais = _locais_usuario()
    if not locais:
        return []
    with db() as con:
        rows = con.execute(f"SELECT * FROM entradas_avulsas WHERE {onde} AND local IN ({','.join('?' * len(locais))}) "
                           "ORDER BY id DESC LIMIT ?", (*locais, limite)).fetchall()
    return [dict(r, itens=json.loads(r["itens"] or "[]")) for r in rows]


def _avulsa(eid):
    with db() as con:
        r = con.execute("SELECT * FROM entradas_avulsas WHERE id=?", (eid,)).fetchone()
    if not r or r["local"] not in _locais_usuario():
        return None
    return dict(r, itens=json.loads(r["itens"] or "[]"))


def _itens_do_xml(conteudo):
    """XML de NF-e -> (número da nota, [{material, qtd}]) usando os nomes já ensinados para aquele fornecedor."""
    d = nfe.ler(conteudo)
    with db() as con:
        mem = {r["cprod"]: r for r in con.execute("SELECT * FROM nf_nomes WHERE cnpj_emit=?", (d["cnpj_emit"],))}
    itens = [{"material": (mem[it["cprod"]]["nome"] if it["cprod"] in mem else nfe.nome_curto(it["xprod"])),
              "qtd": it["qtd"]} for it in d["itens"]]
    return d, itens


def _ler_anexo(f):
    """Arquivo do formulário -> (extensão, bytes, erro). Aceita foto, PDF ou XML da nota; confere o conteúdo."""
    dados = f.read(ANEXO_MAX_MB * 1024 * 1024 + 1)
    if len(dados) > ANEXO_MAX_MB * 1024 * 1024:
        return None, None, f"Anexo muito grande (máximo {ANEXO_MAX_MB} MB)."
    ext = _tipo_imagem(dados)
    if not ext and dados.startswith(b"%PDF"):
        ext = ".pdf"
    if not ext and dados.lstrip()[:1] == b"<" and b"infNFe" in dados:
        ext = ".xml"
    if not ext:
        return None, None, "Anexo deve ser foto (JPG, PNG, WEBP), PDF ou XML da nota fiscal."
    return ext, dados, None


def _itens_do_form(prefixo=""):
    itens = []
    for m, q in zip(request.form.getlist(prefixo + "material"), request.form.getlist(prefixo + "qtd")):
        m, q = " ".join(m.split()).upper(), _num(q)
        if m and q and q > 0:
            itens.append({"material": m, "qtd": q})
    return itens


@app.post("/entradas/ler-xml")
def entrada_ler_xml():
    """Lê o XML escolhido no formulário e devolve os itens para preencher a tabela."""
    f = request.files.get("anexo")
    if not f:
        return {"erro": "Nenhum arquivo."}, 400
    try:
        d, itens = _itens_do_xml(f.read(ANEXO_MAX_MB * 1024 * 1024))
    except nfe.NotaInvalida as e:
        return {"erro": str(e)}, 400
    return {"numero": d["numero"], "emitente": d["emitente"], "itens": itens}


@app.post("/entradas/nova")
def entrada_nova():
    local = (request.form.get("local") or "").upper()
    origem = " ".join((request.form.get("origem") or "").split())[:150]
    destino = request.form.get("voltar") or ""
    volta = redirect(destino if destino.startswith("/") and not destino.startswith("//")
                     else url_for("recebimentos") + "#avulsa")
    if local not in _locais_usuario():
        flash("Escolha para qual estoque o material chegou.", "erro")
        return volta
    if not origem:
        flash("Informe de onde veio o material.", "erro")
        return volta
    itens = _itens_do_form()
    anexo = request.files.get("anexo")
    ext = dados = None
    nf_numero = None
    if anexo and anexo.filename:
        ext, dados, erro = _ler_anexo(anexo)
        if erro:
            flash(erro, "erro")
            return volta
        if ext == ".xml":
            try:
                d, do_xml = _itens_do_xml(dados)
            except nfe.NotaInvalida as e:
                flash(f"XML da nota não pôde ser lido: {e}", "erro")
                return volta
            with db() as con:
                ja = con.execute("SELECT numero, status FROM notas_fiscais WHERE chave=?", (d["chave"],)).fetchone()
            if ja:
                flash(f"A NF {d['numero']} já está no painel em Notas fiscais ({STATUS_NF.get(ja['status'], ja['status'])}). "
                      "Use o “Chegou, conferir” dela em vez de uma entrada avulsa.", "erro")
                return volta
            nf_numero = d["numero"]
            itens = itens or do_xml
    if not itens and not dados:
        flash("Coloque os produtos que chegaram ou anexe a nota/foto.", "erro")
        return volta
    chegada = request.form.get("chegada") or date.today().isoformat()
    u = g.user
    with db() as con:
        eid = con.execute("""INSERT INTO entradas_avulsas (local, origem, chegada, itens, obs, anexo_nome, nf_numero,
                             criado_por, criado_em) VALUES (?,?,?,?,?,?,?,?,datetime('now','localtime'))""",
                          (local, origem, chegada, json.dumps(itens, ensure_ascii=False),
                           (request.form.get("obs") or "").strip()[:500] or None,
                           (anexo.filename[:120] if dados else None), nf_numero, u["nome"] or u["usuario"])).lastrowid
        if dados:
            pasta = _pasta_fotos(f"EA-{eid}")
            os.makedirs(pasta, exist_ok=True)
            nome = f"anexo{ext}"
            with open(os.path.join(pasta, nome), "wb") as fh:
                fh.write(dados)
            con.execute("UPDATE entradas_avulsas SET anexo=? WHERE id=?", (nome, eid))
    notificar_windows("Entrada avulsa", f"EA-{eid}: {local} registrou material vindo de {origem}")
    flash(f"Entrada EA-{eid} registrada. Ela entra no estoque {'da Matriz' if local == 'MATRIZ' else 'de ' + local} "
          "depois que o administrador aprovar.", "ok")
    return volta


@app.route("/entradas/<int:eid>/anexo")
def entrada_anexo(eid):
    e = _avulsa(eid)
    if not e or not e["anexo"]:
        abort(404)
    ext = os.path.splitext(e["anexo"])[1]
    return send_file(os.path.join(_pasta_fotos(f"EA-{eid}"), e["anexo"]), mimetype=_TIPOS_ANEXO.get(ext),
                     download_name=e["anexo_nome"] or e["anexo"], as_attachment=ext == ".xml")


@app.post("/entradas/<int:eid>/<acao>")
def entrada_decidir(eid, acao):
    volta = redirect(url_for("recebimentos") + "#avulsa")
    e = _avulsa(eid)
    if not e or e["status"] != "pendente":
        flash("Entrada não encontrada ou já decidida.", "erro")
        return volta
    u = g.user
    quem = u["nome"] or u["usuario"]
    if acao == "excluir" and e["criado_por"] == quem:  # quem registrou pode desistir enquanto está pendente
        with db() as con:
            con.execute("UPDATE entradas_avulsas SET status='excluida', decidido_por=?, "
                        "decidido_em=datetime('now','localtime') WHERE id=?", (quem, eid))
        flash(f"Entrada EA-{eid} excluída.", "ok")
        return volta
    if not usuarios.eh_admin() or acao not in ("aprovar", "recusar"):
        return volta
    motivo = (request.form.get("motivo") or "").strip()[:500] or None
    if acao == "recusar":
        if not motivo:
            flash("Escreva o motivo da recusa.", "erro")
            return volta
        with db() as con:
            con.execute("UPDATE entradas_avulsas SET status='recusada', motivo=?, decidido_por=?, "
                        "decidido_em=datetime('now','localtime') WHERE id=?", (motivo, quem, eid))
        flash(f"Entrada EA-{eid} recusada. Nada foi lançado.", "ok")
        return volta
    itens = _itens_do_form()
    if not itens:
        flash("Coloque pelo menos um produto com quantidade para aprovar.", "erro")
        return volta
    planilha = feishu.destinos().get(e["local"])
    nome_dest = "Matriz" if e["local"] == "MATRIZ" else f"planilha {e['local']}"
    c = _cache_estoque.get(e["local"])
    zh = {it["chave"]: it["zh"] for it in (c[1] if c else [])}
    ref = f"ENTRADA EA-{eid}" + (f" NF {e['nf_numero']}" if e["nf_numero"] else "")
    st = f"Entrada avulsa – veio de {e['origem']} (registrada por {e['criado_por']}, aprovada por {quem})"
    lancar = [dict(it, zh=zh.get(feishu._chave(it["material"]), ""), status=st) for it in itens]
    onde = {}
    try:
        if not planilha:
            raise RuntimeError(f"sem planilha configurada para {e['local']}")
        n = feishu.lancar_entrada(planilha, ref, lancar, feishu._data_br(e["chegada"] or date.today().isoformat()),
                                  nome_dest, info=onde)
    except Exception as ex:
        flash(f"Não foi possível lançar na {nome_dest}: {ex}", "erro")
        return volta
    if onde.get("col_foto") and e["anexo"] and os.path.splitext(e["anexo"])[1] in (".jpg", ".png", ".webp"):
        with open(os.path.join(_pasta_fotos(f"EA-{eid}"), e["anexo"]), "rb") as fh:
            foto = (os.path.splitext(e["anexo"])[1], fh.read())
        threading.Thread(target=_fotos_na_planilha, args=(f"EA-{eid}", onde, [foto]), daemon=True).start()
    _cache_estoque.pop(e["local"], None)
    with db() as con:
        con.execute("""UPDATE entradas_avulsas SET status='aprovada', itens=?, motivo=?, linhas=?, decidido_por=?,
                       decidido_em=datetime('now','localtime') WHERE id=?""",
                    (json.dumps(itens, ensure_ascii=False), motivo, n, quem, eid))
    flash(f"Entrada EA-{eid} aprovada: {n} item(ns) lançado(s) na entrada da {nome_dest}.", "ok")
    return volta


_ASSINATURAS = ((b"\xff\xd8\xff", ".jpg"), (b"\x89PNG\r\n\x1a\n", ".png"))


def _tipo_imagem(dados):
    ext = next((e for sig, e in _ASSINATURAS if dados.startswith(sig)), None)
    if not ext and dados[:4] == b"RIFF" and dados[8:12] == b"WEBP":
        ext = ".webp"
    return ext


def _ler_imagem(f):
    """Arquivo enviado -> (extensão, bytes, erro). Confere o conteúdo, não o nome do arquivo."""
    dados = f.read(FOTO_MAX_MB * 1024 * 1024 + 1)
    if len(dados) > FOTO_MAX_MB * 1024 * 1024:
        return None, None, f"Foto muito grande (máximo {FOTO_MAX_MB} MB)."
    ext = _tipo_imagem(dados)
    if not ext:
        return None, None, "Envie a foto em JPG, PNG ou WEBP."
    return ext, dados, None


def _fotos_enviadas():
    """Lê as fotos do formulário. Retorna ([(extensão, bytes)], erro)."""
    fotos = []
    for f in request.files.getlist("fotos"):
        if not f or not f.filename:
            continue
        ext, dados, erro = _ler_imagem(f)
        if erro:
            return [], erro
        fotos.append((ext, dados))
    if len(fotos) > FOTOS_MAX:
        return [], "Envie só 1 foto: a da nota fiscal."
    return fotos, None


def _pasta_fotos(codigo):
    return os.path.join(PASTA_FOTOS, re.sub(r"[^A-Za-z0-9_-]", "_", codigo))


def _salvar_fotos(codigo, fotos):
    pasta = _pasta_fotos(codigo)
    os.makedirs(pasta, exist_ok=True)
    nomes = []
    for ext, dados in fotos:
        nome = f"{datetime.now():%Y%m%d_%H%M%S}_{secrets.token_hex(4)}{ext}"
        with open(os.path.join(pasta, nome), "wb") as fh:
            fh.write(dados)
        nomes.append(nome)
    return nomes


def _fotos_na_planilha(codigo, onde, fotos):
    """A foto da nota vai só na 1ª linha do recebimento."""
    for k, (ext, dados) in enumerate(fotos[:1]):
        cel = f"{onde['col_foto']}{onde['ini'] + k}"
        try:
            feishu.foto_na_celula(onde["planilha"], onde["sheet_id"], cel, dados, f"{codigo}_{k + 1}{ext}")
        except Exception as e:
            print(f"[{datetime.now():%H:%M}] foto do recebimento {codigo} não foi para a planilha ({cel}):", e)


@app.route("/recebimentos/<codigo>/foto/<nome>")
def foto_recebimento(codigo, nome):
    with db() as con:
        r = con.execute("SELECT * FROM recebimentos WHERE codigo = ?", (codigo,)).fetchone()
    if not _receb_permitido(r) or nome not in json.loads(r["fotos"] or "[]"):
        abort(404)
    return send_file(os.path.join(_pasta_fotos(codigo), nome), max_age=86400)


@app.post("/recebimentos/<codigo>/<acao>")
def decidir_recebimento(codigo, acao):
    if acao not in ("confirmar", "cancelar"):
        return redirect(url_for("recebimentos"))
    with db() as con:
        r = con.execute("SELECT * FROM recebimentos WHERE codigo = ?", (codigo,)).fetchone()
    if not _receb_permitido(r) or r["status"] != "pendente":
        flash("Recebimento não encontrado ou já conferido.", "erro")
        return redirect(url_for("recebimentos"))
    u = g.user
    quem = u["nome"] or u["usuario"]
    obs = (request.form.get("obs") or "").strip()[:500] or None
    itens = json.loads(r["itens"] or "[]")
    eh_nf = r["tipo"] == "nf"
    titulo = r["titulo"] or codigo
    nome_dest = "Matriz" if r["uf"] == "MATRIZ" else f"planilha {r['uf']}"
    fotos, erro_foto = _fotos_enviadas()
    if erro_foto:
        flash(erro_foto, "erro")
        return redirect(url_for("recebimentos"))
    if acao == "cancelar":
        if not obs:
            flash("Informe o motivo do cancelamento.", "erro")
            return redirect(url_for("recebimentos"))
        nomes = _salvar_fotos(codigo, fotos) if fotos else []
        with db() as con:
            con.execute("""UPDATE recebimentos SET status='cancelado', decidido_em=datetime('now','localtime'),
                           decidido_por=?, obs=?, fotos=? WHERE codigo=?""", (quem, obs, json.dumps(nomes), codigo))
            if eh_nf:
                con.execute("UPDATE notas_fiscais SET status='cancelada' WHERE chave=?", (r["nf_chave"],))
        flash(f"Recebimento {titulo} cancelado. Nada foi lançado na {nome_dest}.", "ok")
        return redirect(url_for("recebimentos"))
    # confirmar: precisa de foto (carga, NF ou nota que veio junto) como comprovante
    if not fotos:
        flash("Tire a foto da nota fiscal (ou do termo de recebimento) para confirmar o recebimento.", "erro")
        return redirect(url_for("recebimentos"))
    # quantidades possivelmente editadas + itens extras
    for i, it in enumerate(itens):
        q = _num(request.form.get(f"qtd_{i}"))
        it["qtd"] = q if q is not None and q >= 0 else 0
    for m, q in zip(request.form.getlist("extra_material"), request.form.getlist("extra_qtd")):
        m, q = m.strip(), _num(q)
        if m and q and q > 0:
            itens.append({"material": m.upper(), "zh": "", "enviada": None, "qtd": q})
    lancar = [it for it in itens if it["qtd"] and it["qtd"] > 0]
    onde = {}
    if not lancar:
        flash("Nenhum item com quantidade. Para recusar tudo, use Cancelar.", "erro")
        return redirect(url_for("recebimentos"))
    try:
        if eh_nf:
            planilha = feishu.destinos().get(r["uf"])
            if not planilha:
                raise RuntimeError(f"sem planilha configurada para {r['uf']}")
            base_st = f"Recebido – conferido por {quem} no painel ({titulo})"
            for it in lancar:
                it["status"] = base_st + (f" (nota {it['enviada']:g}, recebido {it['qtd']:g})"
                                          if it.get("enviada") is not None and it["qtd"] != it["enviada"] else "")
            n = feishu.lancar_entrada(planilha, titulo, lancar, feishu._data_br(date.today().isoformat()), nome_dest,
                                      info=onde)
        else:
            n = feishu.lancar_na_regional(codigo, r["uf"], lancar, r["chegada"], quem, info=onde)
    except Exception as e:
        flash(f"Não foi possível lançar na {nome_dest}: {e}", "erro")
        return redirect(url_for("recebimentos"))
    nomes = _salvar_fotos(codigo, fotos)
    if onde.get("col_foto"):  # foto na coluna "Foto Termo de Recebimento" da planilha (em segundo plano)
        threading.Thread(target=_fotos_na_planilha, args=(codigo, onde, fotos), daemon=True).start()
    with db() as con:
        con.execute("""UPDATE recebimentos SET status='confirmado', itens=?, decidido_em=datetime('now','localtime'),
                       decidido_por=?, obs=?, fotos=? WHERE codigo=?""",
                    (json.dumps(itens, ensure_ascii=False), quem, obs, json.dumps(nomes), codigo))
        if eh_nf:
            con.execute("UPDATE notas_fiscais SET status='lancada' WHERE chave=?", (r["nf_chave"],))
        else:
            con.execute("INSERT OR IGNORE INTO feishu_regional VALUES (?,?,?,datetime('now','localtime'))",
                        (codigo, r["uf"], n))
    flash(f"Recebimento {titulo} confirmado: {n} item(ns) lançado(s) na entrada da {nome_dest}.", "ok")
    return redirect(url_for("recebimentos"))


# ---------------- rotas: notas fiscais ----------------
# pendente (só admin vê) -> liberada para um destino ("a caminho") -> em_conferencia (chegou; vira Recebimento)
# -> lancada | cancelada.  Ou: pendente -> ignorada.
STATUS_NF = {"pendente": "Aguardando liberação 待放行", "liberada": "A caminho 在途", "em_conferencia": "Em conferência 核对中",
             "lancada": "Recebida e lançada 已收货入库", "cancelada": "Cancelada no recebimento 收货时取消",
             "ignorada": "Ignorada 已忽略"}


def _nota_visivel(n):
    escopo = ufs_permitidas()
    return n and (escopo is None or (n["destino"] in escopo and n["status"] not in ("pendente", "ignorada")))


@app.route("/notas")
def notas():
    escopo = ufs_permitidas()
    filtro, params = "", []
    if escopo is not None:
        filtro = f" AND destino IN ({','.join('?' * len(escopo)) or 'NULL'}) AND status NOT IN ('pendente','ignorada')"
        params = escopo
    with db() as con:
        abertas = con.execute("SELECT * FROM notas_fiscais WHERE status IN ('pendente','liberada')" + filtro +
                              " ORDER BY status DESC, emissao", params).fetchall()
        hist = con.execute("SELECT * FROM notas_fiscais WHERE status NOT IN ('pendente','liberada')" + filtro +
                           " ORDER BY COALESCE(decidido_em, criado_em) DESC LIMIT 50", params).fetchall()
    conv = lambda rows: [dict(r, itens=json.loads(r["itens"] or "[]")) for r in rows]  # noqa: E731
    return render_template("notas.html", abertas=conv(abertas), historico=conv(hist), pasta=PASTA_NFE,
                           status_nf=STATUS_NF)


@app.post("/notas/importar")
def notas_importar():
    arquivos = [f for f in request.files.getlist("xml") if f and f.filename]
    if not arquivos:
        flash("Escolha um ou mais arquivos XML de nota fiscal.", "erro")
        return redirect(url_for("notas"))
    novas, dup, ruins = [], [], []
    for f in arquivos:
        try:
            st, d = registrar_nota(f.read(), "manual", f.filename)
            (novas if st == "nova" else dup).append(d)
        except nfe.NotaInvalida as e:
            ruins.append(f"{f.filename}: {e}")
    if novas:
        flash(f"{len(novas)} nota(s) importada(s): " + ", ".join("NF " + d["numero"] for d in novas) + ".", "ok")
    for d in dup:
        flash(f"NF {d['numero']} ({d['emitente']}) já foi importada antes "
              f"({STATUS_NF.get(d['status'], d['status'])}). Não foi duplicada.", "erro")
    for r in ruins:
        flash(f"Arquivo ignorado - {r}", "erro")
    if len(novas) == 1 and not dup and not ruins:
        return redirect(url_for("nota", chave=novas[0]["chave"]))
    return redirect(url_for("notas"))


@app.route("/notas/<chave>")
def nota(chave):
    with db() as con:
        n = con.execute("SELECT * FROM notas_fiscais WHERE chave=?", (chave,)).fetchone()
        if not _nota_visivel(n):
            return redirect(url_for("notas"))
        mem = {r["cprod"]: r for r in con.execute("SELECT * FROM nf_nomes WHERE cnpj_emit=?", (n["cnpj_emit"],))}
    itens = json.loads(n["itens"] or "[]")
    for it in itens:
        m = mem.get(it["cprod"])
        it["sug_nome"] = it.get("nome") or (m["nome"] if m else None) or nfe.nome_curto(it["xprod"])
        it["sug_zh"] = it.get("zh") or (m["zh"] if m else "") or ""
        it["lembrado"] = bool(m) and not it.get("nome")
    return render_template("nota.html", n=n, itens=itens, destinos=list(feishu.destinos()) or ["MATRIZ"],
                           status_nf=STATUS_NF)


@app.post("/notas/<chave>/<acao>")
def decidir_nota(chave, acao):
    """Admin: liberar a nota para um destino (material a caminho) ou ignorar."""
    with db() as con:
        n = con.execute("SELECT * FROM notas_fiscais WHERE chave=?", (chave,)).fetchone()
    if not n or n["status"] != "pendente" or acao not in ("liberar", "ignorar"):
        flash("Nota não encontrada ou já decidida.", "erro")
        return redirect(url_for("notas"))
    quem = g.user["nome"] or g.user["usuario"]
    if acao == "ignorar":
        with db() as con:
            con.execute("""UPDATE notas_fiscais SET status='ignorada', decidido_em=datetime('now','localtime'),
                           decidido_por=? WHERE chave=?""", (quem, chave))
        flash(f"NF {n['numero']} marcada como ignorada. Nada será lançado.", "ok")
        return redirect(url_for("notas"))
    destino = (request.form.get("destino") or "").upper()
    if destino not in feishu.destinos():
        flash("Escolha para onde o material está indo.", "erro")
        return redirect(url_for("nota", chave=chave))
    itens = json.loads(n["itens"] or "[]")
    for i, it in enumerate(itens):
        it["nome"] = " ".join((request.form.get(f"nome_{i}") or "").split()).upper()
        it["zh"] = (request.form.get(f"zh_{i}") or "").strip()
        q = _num(request.form.get(f"qtd_{i}"))
        it["qtd_lancada"] = q if (q or 0) > 0 and request.form.get(f"usar_{i}") and it["nome"] else 0
    if not any(it["qtd_lancada"] for it in itens):
        flash("Nenhum item marcado com nome e quantidade.", "erro")
        return redirect(url_for("nota", chave=chave))
    with db() as con:
        for it in itens:
            if it["nome"]:
                con.execute("INSERT OR REPLACE INTO nf_nomes VALUES (?,?,?,?)",
                            (n["cnpj_emit"], it["cprod"], it["nome"], it["zh"]))
        con.execute("""UPDATE notas_fiscais SET status='liberada', destino=?, itens=?,
                       decidido_em=datetime('now','localtime'), decidido_por=? WHERE chave=?""",
                    (destino, json.dumps(itens, ensure_ascii=False), quem, chave))
    onde = "a Matriz" if destino == "MATRIZ" else f"a regional {destino}"
    flash(f"NF {n['numero']} liberada para {onde}. Quando o material chegar, é só clicar em “Chegou, conferir”.", "ok")
    if destino != "MATRIZ":
        notificar_windows("Nota liberada", f"NF {n['numero']} liberada para {destino}")
    return redirect(url_for("notas"))


@app.post("/notas/<chave>/chegou")
def nota_chegou(chave):
    """Quem recebe o material avisa que chegou: a nota vira um Recebimento para conferir item a item."""
    with db() as con:
        n = con.execute("SELECT * FROM notas_fiscais WHERE chave=?", (chave,)).fetchone()
    if not _nota_visivel(n) or n["status"] != "liberada":
        flash("Nota não encontrada ou já está em conferência.", "erro")
        return redirect(url_for("notas"))
    itens = [{"material": it["nome"], "zh": it.get("zh") or "", "enviada": it["qtd_lancada"],
              "qtd": it["qtd_lancada"], "valor": it.get("vun")}
             for it in json.loads(n["itens"] or "[]") if it.get("qtd_lancada")]
    titulo = f"NF {n['numero']}"
    with db() as con:
        con.execute("""INSERT OR REPLACE INTO recebimentos (codigo, uf, itens, status, chegada, criado_em, tipo, titulo,
                       nf_chave) VALUES (?,?,?,'pendente',?,datetime('now','localtime'),'nf',?,?)""",
                    ("NF-" + chave, n["destino"], json.dumps(itens, ensure_ascii=False),
                     datetime.now().isoformat(timespec="seconds"), titulo, chave))
        con.execute("UPDATE notas_fiscais SET status='em_conferencia' WHERE chave=?", (chave,))
    flash(f"{titulo} foi para Recebimentos. Confira os itens que chegaram.", "ok")
    return redirect(url_for("recebimentos"))


# ---------------- rotas: inventário (contagem física) ----------------
# ---------------- rotas: saídas das regionais (material que sai para lojas, tutores etc.) ----------------
SUGESTOES_SAIDA = ["Levado em mãos", "Correios", "Transportadora", "Retirado no local", "Motoboy", "Uber"]
RX_CORREIOS = re.compile(r"^[A-Z]{2}\d{9}[A-Z]{2}$")
STATUS_SAIDA = {"enviado": "A caminho 运送中", "entregue": "Entregue 已送达", "cancelada": "Cancelada 已取消"}
SAIDA_DIAS_ALERTA = 7


def _locais_saida():
    """Só regionais (a Matriz tem a aba Saída própria, alimentada pelos envios dos Correios)."""
    return [l for l in _locais_usuario() if l != "MATRIZ"]


def _saida(sid):
    with db() as con:
        r = con.execute("SELECT * FROM saidas WHERE id=?", (sid,)).fetchone()
    return r if r and r["local"] in _locais_saida() else None


def _status_planilha(s, entregue_em=None, recebido_por=None, retirado=False):
    if entregue_em and retirado:
        quem = f" por {recebido_por}" if recebido_por else ""
        return f"Retirado no local em {feishu._data_br(entregue_em)}{quem}"
    if entregue_em:
        quem = f" – recebido por {recebido_por}" if recebido_por else ""
        return f"{s['modalidade']} – entregue em {feishu._data_br(entregue_em)}{quem}"
    return f"{s['modalidade']}" + (f" – {s['responsavel']} levou" if s["responsavel"] else "") + " – a caminho"


@app.route("/saidas")
def saidas():
    locais = _locais_saida()
    local = request.args.get("local") or (locais[0] if len(locais) == 1 else "")
    estoque_saida, erro = {}, None
    for l in locais:
        try:
            c = estoque_de(l)
            estoque_saida[l] = [i for i in (c[1] if c else []) if (i["qtd"] or 0) > 0]
        except Exception as e:
            erro = f"{l}: {str(e)[:150]}"
    with db() as con:
        q = f"SELECT * FROM saidas WHERE local IN ({','.join('?' * len(locais)) or 'NULL'})"
        abertas = con.execute(q + " AND status='enviado' ORDER BY id DESC", locais).fetchall()
        hist = con.execute(q + " AND status<>'enviado' ORDER BY id DESC LIMIT 50", locais).fetchall()
    hoje = date.today()

    def conv(rows):
        out = []
        for r in rows:
            d = dict(r)
            d["itens"] = json.loads(r["itens"] or "[]")
            try:
                d["dias"] = (hoje - date.fromisoformat(r["data_envio"][:10])).days
            except (TypeError, ValueError):
                d["dias"] = None
            out.append(d)
        return out
    return render_template("saidas.html", locais=locais, local=local, estoque_saida=estoque_saida, saida_local=local, erro=erro,
                           abertas=conv(abertas), historico=conv(hist), sugestoes=SUGESTOES_SAIDA,
                           status_saida=STATUS_SAIDA, dias_alerta=SAIDA_DIAS_ALERTA, hoje=hoje.isoformat())


_trava_saida = threading.Lock()  # uma saída por vez: evita dois cliques lerem o mesmo estoque e deixarem negativo


def _ajustar_cache(local, itens, sinal):
    """Atualiza o estoque guardado em memória sem reler o Feishu (sinal -1 = saiu, +1 = voltou)."""
    c = _cache_estoque.get(local)
    if not c:
        return
    por = {feishu._chave(i["material"]): i["qtd"] for i in itens}
    for it in c[1]:
        if it["chave"] in por and it["qtd"] is not None:
            it["qtd"] = it["qtd"] + sinal * por[it["chave"]]


@app.post("/saidas/nova")
def saida_nova():
    with _trava_saida:
        return _saida_nova()


def _saida_nova():
    f = request.form
    local = f.get("local", "")
    if local not in _locais_saida():
        abort(403)
    destino_volta = f.get("voltar") or ""
    volta = redirect(destino_volta if destino_volta.startswith("/") and not destino_volta.startswith("//")
                     else url_for("saidas", local=local))
    mod = " ".join(f.get("modalidade", "").split())[:80]
    destino = " ".join(f.get("destino", "").split())[:120]
    resp = " ".join(f.get("responsavel", "").split())[:80]
    transp = ""
    rastreio = f.get("rastreio", "").strip().upper().replace(" ", "")[:40]
    data_envio = f.get("data_envio") or date.today().isoformat()
    obs = f.get("obs", "").strip()[:300]
    if len(mod) < 3:
        flash("Escreva como o material vai sair.", "erro"); return volta
    if not destino:
        flash("Informe para onde vai o material (loja, filial ou pessoa).", "erro"); return volta
    try:
        estoque = {i["chave"]: i for i in estoque_de(local, forcar=True)[1]}
    except Exception as e:
        flash(f"Não consegui ler o estoque agora: {str(e)[:150]}", "erro"); return volta
    pedido = {}
    for k, q in zip(f.getlist("item"), f.getlist("qtd")):
        qtd = _num(q)
        if qtd and qtd > 0 and k in estoque:
            pedido[k] = pedido.get(k, 0) + qtd  # mesmo material em duas linhas: soma
    itens, falta = [], []
    for k, qtd in pedido.items():
        it = estoque[k]
        if qtd > max(it["qtd"] or 0, 0):  # estoque nunca pode ficar negativo
            falta.append(f"{it['material']} (tem {max(it['qtd'] or 0, 0):g})")
        itens.append({"material": it["material"], "zh": it["zh"], "qtd": qtd})
    if not itens:
        flash("Escolha pelo menos um material e a quantidade.", "erro"); return volta
    if falta:
        flash("Quantidade maior que o estoque: " + "; ".join(falta), "erro"); return volta
    quem = g.user["nome"] or g.user["usuario"]
    agora = datetime.now().isoformat(timespec="seconds")
    # trava contra clique duplo / envio repetido: mesma saída nos últimos 2 minutos
    with db() as con:
        repetida = con.execute("""SELECT id FROM saidas WHERE local=? AND destino=? AND modalidade=? AND itens=?
                                  AND status<>'cancelada' AND criado_em >= ?""",
                               (local, destino, mod, json.dumps(itens, ensure_ascii=False),
                                (datetime.now() - timedelta(minutes=2)).isoformat(timespec="seconds"))).fetchone()
    if repetida:
        flash(f"Essa saída já foi registrada agora há pouco (SR-{repetida['id']}). Não lancei de novo.", "erro")
        return volta
    entregue = data_envio if f.get("ja_entregue") else None
    with db() as con:
        cur = con.execute("""INSERT INTO saidas (local, modalidade, destino, responsavel, transportadora, rastreio,
                             data_envio, itens, obs, status, recebido_por, entregue_em, criado_por, criado_em)
                             VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                          (local, mod, destino, resp, transp, rastreio, data_envio, json.dumps(itens, ensure_ascii=False),
                           obs, "entregue" if entregue else "enviado", (resp or destino) if entregue else None, entregue, quem, agora))
        sid = cur.lastrowid
        s = con.execute("SELECT * FROM saidas WHERE id=?", (sid,)).fetchone()
    ref = f"SR-{sid}"
    try:
        aba, ini, fim = feishu.lancar_saida(feishu.destinos()[local], ref, itens, feishu._data_br(data_envio),
                                            rastreio or None, destino,
                                            (_status_planilha(s, entregue, s["recebido_por"]) if entregue else _status_planilha(s))
                                            + (f" · {obs}" if obs else ""))
    except Exception as e:
        with db() as con:
            con.execute("DELETE FROM saidas WHERE id=?", (sid,))
        flash(f"Não foi possível lançar na planilha: {str(e)[:200]}", "erro"); return volta
    with db() as con:
        con.execute("UPDATE saidas SET aba=?, linha_ini=?, linha_fim=? WHERE id=?", (aba, ini, fim, sid))
    _ajustar_cache(local, itens, -1)
    flash(f"Saída {ref} registrada: {len(itens)} material(is) baixado(s) do estoque de {local}.", "ok")
    return volta


def _marcar_entregue(s, entregue_em, recebido_por, quem, retirado=False):
    feishu.status_saida(feishu.destinos()[s["local"]], s["aba"], s["linha_ini"], s["linha_fim"], f"SR-{s['id']}",
                        _status_planilha(s, entregue_em, recebido_por, retirado) + (f" · {s['obs']}" if s["obs"] else ""))
    if retirado:
        recebido_por = "Retirado no local" + (f" – {recebido_por}" if recebido_por else "")
    with db() as con:
        con.execute("""UPDATE saidas SET status='entregue', entregue_em=?, recebido_por=?, decidido_por=?, decidido_em=?
                       WHERE id=?""", (entregue_em, recebido_por, quem, datetime.now().isoformat(timespec="seconds"), s["id"]))


@app.post("/saidas/<int:sid>/<acao>")
def saida_acao(sid, acao):
    s = _saida(sid)
    if not s or s["status"] != "enviado":
        flash("Saída não encontrada ou já finalizada.", "erro")
        return redirect(url_for("saidas"))
    quem = g.user["nome"] or g.user["usuario"]
    volta = redirect(url_for("saidas", local=s["local"]))
    try:
        if acao == "entregue":
            receb = " ".join(request.form.get("recebido_por", "").split())[:80]
            if not receb:
                flash("Informe quem recebeu o material.", "erro"); return volta
            _marcar_entregue(s, request.form.get("entregue_em") or date.today().isoformat(), receb, quem)
            flash(f"Saída SR-{sid} marcada como entregue.", "ok")
        elif acao == "retirado":  # quem ia receber buscou o material no local; nome é opcional (usa quem levou)
            receb = " ".join(request.form.get("recebido_por", "").split())[:80]
            if receb.upper() in ("RETIRADO NO LOCAL", "RETIRADO"):
                receb = ""
            _marcar_entregue(s, request.form.get("entregue_em") or date.today().isoformat(),
                             receb or s["responsavel"] or "", quem, retirado=True)
            flash(f"Saída SR-{sid} marcada como retirada no local.", "ok")
        elif acao == "cancelar":
            antes = feishu.limpar_saida(feishu.destinos()[s["local"]], s["aba"], s["linha_ini"], s["linha_fim"], f"SR-{sid}")
            with db() as con:
                con.execute("""UPDATE saidas SET status='cancelada', decidido_por=?, decidido_em=?, backup=? WHERE id=?""",
                            (quem, datetime.now().isoformat(timespec="seconds"), json.dumps(antes, ensure_ascii=False), sid))
            _ajustar_cache(s["local"], json.loads(s["itens"] or "[]"), +1)
            flash(f"Saída SR-{sid} cancelada: o material voltou para o estoque de {s['local']}.", "ok")
        else:
            abort(404)
    except RuntimeError as e:
        flash(str(e), "erro")
    except Exception as e:
        flash(f"Não foi possível atualizar a planilha: {str(e)[:200]}", "erro")
    return volta


def rastrear_saidas(ids=None):
    """Saídas pelos Correios: acompanha o rastreio e marca como entregue sozinho."""
    with db() as con:
        sql = "SELECT * FROM saidas WHERE status='enviado' AND rastreio<>''"
        rows = con.execute(sql + (f" AND id IN ({','.join('?' * len(ids))})" if ids else ""), ids or []).fetchall()
    rows = [r for r in rows if RX_CORREIOS.match(r["rastreio"] or "")]
    if not rows:
        return 0
    dados = api.rastrear(list({r["rastreio"] for r in rows}))
    for r in rows:
        d = dados.get(r["rastreio"]) or {}
        if d.get("status"):
            with db() as con:
                con.execute("UPDATE saidas SET status_correios=? WHERE id=?", (d["status"], r["id"]))
        if d.get("entregue"):
            try:
                _marcar_entregue(r, (d.get("data") or date.today().isoformat())[:10], "Correios (rastreio)", "rastreio automático")
            except Exception as e:
                print(f"Saída SR-{r['id']}: não consegui marcar entregue na planilha:", e)
    return len(rows)


STATUS_INV = {"aberto": "Em contagem 盘点中", "enviado": "Aguardando aprovação 待审批",
              "aprovado": "Aprovado e ajustado 已审批并调整", "descartado": "Descartado 已作废"}


def _locais_usuario():
    escopo = ufs_permitidas()
    todos = list(feishu.destinos())
    return todos if escopo is None else [l for l in todos if l in escopo]


def _inv(inv_id):
    with db() as con:
        r = con.execute("SELECT * FROM inventarios WHERE id=?", (inv_id,)).fetchone()
    if not r or r["local"] not in _locais_usuario():
        return None
    d = dict(r)
    d["itens"] = json.loads(r["itens"] or "[]")
    return d


def _salvar_itens(inv_id, itens, **campos):
    sets = ", ".join(f"{k}=?" for k in campos)
    with db() as con:
        con.execute(f"UPDATE inventarios SET itens=?{', ' + sets if sets else ''} WHERE id=?",
                    (json.dumps(itens, ensure_ascii=False), *campos.values(), inv_id))


@app.route("/inventario")
def inventario():
    locais = _locais_usuario()
    with db() as con:
        q = f"SELECT * FROM inventarios WHERE local IN ({','.join('?' * len(locais)) or 'NULL'})"
        abertos = con.execute(q + " AND status IN ('aberto','enviado') ORDER BY id DESC", locais).fetchall()
        hist = con.execute(q + " AND status IN ('aprovado','descartado') ORDER BY id DESC LIMIT 30", locais).fetchall()
    conv = lambda rows: [dict(r, itens=json.loads(r["itens"] or "[]")) for r in rows]  # noqa: E731
    ocupados = {r["local"] for r in abertos}
    return render_template("inventario.html", locais=locais, abertos=conv(abertos), historico=conv(hist),
                           ocupados=ocupados, status_inv=STATUS_INV)


@app.post("/inventario/novo")
def inventario_novo():
    local = (request.form.get("local") or "").upper()
    if local not in _locais_usuario():
        flash("Escolha um local válido para contar.", "erro")
        return redirect(url_for("inventario"))
    with db() as con:
        ja = con.execute("SELECT id FROM inventarios WHERE local=? AND status IN ('aberto','enviado')", (local,)).fetchone()
    if ja:
        flash("Já existe uma contagem em andamento para esse local.", "erro")
        return redirect(url_for("inventario_ver", inv_id=ja["id"]))
    try:
        _, itens = estoque_de(local, forcar=True)
    except Exception as e:
        flash(f"Não consegui ler a planilha de estoque: {e}", "erro")
        return redirect(url_for("inventario"))
    lista = [{"material": it["material"], "zh": it["zh"], "categoria": it["categoria"], "contado": None}
             for it in itens]
    quem = g.user["nome"] or g.user["usuario"]
    with db() as con:
        cur = con.execute("""INSERT INTO inventarios (local, status, criado_em, criado_por, itens)
                             VALUES (?, 'aberto', datetime('now','localtime'), ?, ?)""",
                          (local, quem, json.dumps(lista, ensure_ascii=False)))
        inv_id = cur.lastrowid
    flash(f"Contagem iniciada: {len(lista)} materiais.", "ok")
    return redirect(url_for("inventario_ver", inv_id=inv_id))


@app.route("/inventario/<int:inv_id>")
def inventario_ver(inv_id):
    inv = _inv(inv_id)
    if not inv:
        return redirect(url_for("inventario"))
    contados = sum(1 for it in inv["itens"] if it.get("contado") is not None)
    difs = [it for it in inv["itens"] if it.get("dif")]
    return render_template("inventario_ver.html", inv=inv, contados=contados, difs=difs, status_inv=STATUS_INV)


@app.post("/inventario/<int:inv_id>/<acao>")
def inventario_acao(inv_id, acao):
    inv = _inv(inv_id)
    if not inv:
        return redirect(url_for("inventario"))
    quem = g.user["nome"] or g.user["usuario"]
    itens = inv["itens"]
    volta = redirect(url_for("inventario_ver", inv_id=inv_id))

    if acao in ("salvar", "enviar"):
        if inv["status"] != "aberto":
            flash("Esta contagem não está mais aberta.", "erro")
            return volta
        for i, it in enumerate(itens):
            v = request.form.get(f"c_{i}")
            if v is not None:
                q = _num(v)
                it["contado"] = q if q is not None and q >= 0 else None
            d = _num(request.form.get(f"d_{i}"))
            it["descarte"] = d if d and d > 0 else None
            it["motivo"] = " ".join((request.form.get(f"dm_{i}") or "").split())[:200] or None
            if it["descarte"] and it["contado"] is None:
                it["contado"] = 0  # descartou e não sobrou nada na prateleira
        for m, q in zip(request.form.getlist("extra_material"), request.form.getlist("extra_qtd")):
            m, q = " ".join(m.split()).upper(), _num(q)
            if m and q is not None and q >= 0:
                itens.append({"material": m, "zh": "", "categoria": "", "contado": q, "extra": True})
        sem_motivo = [it["material"] for it in itens if it.get("descarte") and not it.get("motivo")]
        if acao == "enviar" and sem_motivo:
            _salvar_itens(inv_id, itens)
            flash("Informe o motivo do descarte de: " + ", ".join(sem_motivo[:5]), "erro")
            return volta
        if acao == "salvar":
            _salvar_itens(inv_id, itens)
            flash("Contagem salva. Você pode continuar depois.", "ok")
            return volta
        # enviar: lê a planilha agora e calcula as diferenças
        try:
            _, atual = estoque_de(inv["local"], forcar=True)
        except Exception as e:
            _salvar_itens(inv_id, itens)
            flash(f"Não consegui ler a planilha de estoque: {e}", "erro")
            return volta
        saldo = {}
        for it in atual:
            saldo[it["chave"]] = (saldo.get(it["chave"]) or 0) + (it["qtd"] or 0)
        for it in itens:
            if it.get("contado") is None:
                it["planilha"], it["dif"] = None, None
                continue
            p = saldo.get(feishu._chave(it["material"]), 0)
            it["planilha"] = p
            it["dif"] = round(it["contado"] + (it.get("descarte") or 0) - p, 4) or None
        _salvar_itens(inv_id, itens, status="enviado", enviado_por=quem,
                      enviado_em=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        n = sum(1 for it in itens if it.get("dif"))
        nd = sum(1 for it in itens if it.get("descarte"))
        flash(f"Contagem enviada para aprovação: {n} diferença(s) encontrada(s)"
              + (f" e {nd} descarte(s)." if nd else "."), "ok")
        if n:
            notificar_windows("Inventário enviado", f"{inv['local']}: {n} diferença(s) para aprovar")
        return volta

    if not usuarios.eh_admin():
        flash("Só o administrador pode aprovar ou devolver a contagem.", "erro")
        return volta
    if inv["status"] != "enviado":
        flash("Esta contagem não está aguardando aprovação.", "erro")
        return volta
    obs = (request.form.get("obs") or "").strip()[:500] or None
    if acao == "devolver":
        _salvar_itens(inv_id, itens, status="aberto", obs=obs)
        flash("Contagem devolvida para recontagem.", "ok")
        return volta
    if acao == "descartar":
        _salvar_itens(inv_id, itens, status="descartado", decidido_por=quem, obs=obs,
                      decidido_em=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        flash("Contagem descartada. Nada foi ajustado na planilha.", "ok")
        return redirect(url_for("inventario"))
    if acao != "aprovar":
        return volta
    data = date.today().strftime("%d/%m/%Y")
    ajustes = []
    for i, it in enumerate(itens):
        it["ajustado"] = bool(it.get("dif") and request.form.get(f"aj_{i}"))
        if it["ajustado"]:
            ajustes.append({"material": it["material"], "zh": it.get("zh"), "qtd": it["dif"],
                            "status": f"Ajuste de inventário – contado {it['contado']:g}, planilha {it['planilha']:g} "
                                      f"(contagem de {inv['enviado_por']}, aprovado por {quem})"})
        it["descartado"] = bool(it.get("descarte") and request.form.get(f"ds_{i}"))
        if it["descartado"]:
            ajustes.append({"material": it["material"], "zh": it.get("zh"), "qtd": -it["descarte"],
                            "status": f"Descarte – {it.get('motivo') or 'sem motivo'} "
                                      f"(informado por {inv['enviado_por']}, aprovado por {quem})"})
    n = 0
    if ajustes:
        nome_dest = "Matriz" if inv["local"] == "MATRIZ" else f"planilha {inv['local']}"
        try:
            n = feishu.lancar_entrada(feishu.destinos()[inv["local"]], f"INVENTÁRIO #{inv_id}", ajustes, data, nome_dest)
        except Exception as e:
            flash(f"Não foi possível lançar os ajustes: {e}", "erro")
            return volta
        _cache_estoque.pop(inv["local"], None)
    _salvar_itens(inv_id, itens, status="aprovado", decidido_por=quem, obs=obs,
                  decidido_em=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    flash(f"Inventário aprovado: {n} ajuste(s) lançado(s) na planilha.", "ok")
    return volta


# ---------------- rotas: faturas ----------------
@app.route("/faturas")
def faturas():
    with db() as con:
        lista = con.execute("SELECT * FROM faturas WHERE fechamento >= ? ORDER BY fechamento DESC, fatura DESC",
                            (INICIO.isoformat(),)).fetchall()
        con.execute("UPDATE faturas SET vista = 1 WHERE vista = 0")  # abriu a página = viu
    ajustes = {f["chave"]: json.loads(f["ajustes"] or "{}") for f in lista}
    return render_template("faturas.html", faturas=lista, ajustes=ajustes, resumo=resumo_faturas(lista), ultima=cfg("ultima_sync_faturas"),
                           erro_sync=cfg("erro_sync_faturas"), sync_horas=SYNC_HORAS,
                           contrato_ok=bool(api.contrato and api.dr) or api.demo)


def resumo_faturas(lista):
    """Soma serviços, créditos e encargos de várias faturas (lidos do extrato)."""
    r = {"n": 0, "total": 0.0, "servicos": 0.0, "creditos": 0.0, "encargos": 0.0, "outros": 0.0, "itens": []}
    for f in lista:
        aj = json.loads(f["ajustes"] or "{}")
        t = aj.get("totais") or {}
        r["n"] += 1
        r["total"] += f["valor"] or 0
        r["servicos"] += t.get("Servicos do ciclo atual", 0) + t.get("Servicos de ciclos anteriores", 0)
        r["creditos"] += t.get("Creditos", 0) + t.get("Credito remanescente", 0) + t.get("Descontos", 0)
        r["encargos"] += t.get("Encargos", 0)
        r["outros"] += t.get("Debitos", 0) + t.get("Complementacao financeira (cota minima)", 0)             + t.get("Restituicao da complementacao financeira (cota minima)", 0)
        r["itens"] += [dict(i, fatura=f["fatura"], fechamento=f["fechamento"]) for i in aj.get("itens") or []]
    return r


@app.route("/faturas/<chave>/<tipo>.pdf")
def fatura_pdf(chave, tipo):
    if tipo not in ("boleto", "sintetico"):
        return redirect(url_for("faturas"))
    with db() as con:
        f = con.execute("SELECT * FROM faturas WHERE chave=?", (chave,)).fetchone()
    if not f:
        return redirect(url_for("faturas"))
    try:
        pdf = api.fatura_pdf(tipo, f["fatura"], f["tipo_documento"], f["dr"], f["item"])
    except CorreiosError as e:
        flash(str(e), "erro")
        return redirect(url_for("faturas"))
    return send_file(io.BytesIO(pdf), mimetype="application/pdf",
                     download_name=f"fatura_{f['fatura']}_{tipo}.pdf")


# ---------------- rotas: relatório ----------------
@app.route("/relatorio")
def relatorio():
    with db() as con:
        lojas = [r[0] for r in con.execute("SELECT DISTINCT loja FROM envios WHERE loja IS NOT NULL ORDER BY loja")]
        ufs = [r[0] for r in con.execute("SELECT DISTINCT uf_destino FROM envios WHERE uf_destino != '' ORDER BY 1")]
        if ufs_envios() is not None:
            ufs = [u for u in ufs if u in ufs_envios()]
    arquivos = sorted((f for f in os.listdir(PASTA_RELATORIOS) if f.endswith(".xlsx")), reverse=True)         if os.path.isdir(PASTA_RELATORIOS) else []
    ano, mes = mes_anterior()
    return render_template("relatorio.html", colunas=COLUNAS, padrao=COLUNAS_PADRAO, lojas=lojas, ufs=ufs,
                           a=request.args, arquivos=arquivos, pasta=PASTA_RELATORIOS,
                           mes_padrao=f"{ano}-{mes:02d}")


_RX_ITEM = re.compile(r"(\d+)\s*x\s*(.+?)\s*=\s*(\d[\d.]*,\d{0,2})")  # "= 500," (centavos cortados) também vale


def itens_do_envio(material, valor_declarado, resto=False):
    """'2 x café = 1500,00  3 x cadeira = 1200,00' -> [(2,'café',1500.0), (3,'cadeira',1200.0)].
    A API dos Correios corta o texto em 60 caracteres: o que faltar do valor declarado
    vira uma linha 'itens cortados'."""
    m = material or ""
    itens = [(int(q), d.strip(), float(v.replace(".", "").replace(",", ".").rstrip(".") or 0)) for q, d, v in _RX_ITEM.findall(m)]
    if not itens:
        return [(None, m.strip() or "—", _num(valor_declarado))]
    vd = _num(valor_declarado)
    falta = round(vd - sum(i[2] for i in itens), 2) if vd is not None else 0
    if resto and falta > 0.009:
        sobra = m[m.rfind("=") + 1:].split("  ", 1)[1].strip() if "  " in m[m.rfind("=") + 1:] else ""
        itens.append((None, f"Outros itens (nome cortado pelos Correios{': ' + sobra + '…' if sobra else ''})", falta))
    return itens


_LINHA_ENVIO = Border(bottom=Side(style="thin", color="9AA5B1"))


def mesclar_envio(ws, ini, fim, colunas, ultima_col):
    """Mescla na vertical as colunas do envio (rastreio, data, frete...) entre as linhas ini..fim
    e desenha uma linha em volta do bloco. Envio de 1 item só fica como linha normal."""
    if fim <= ini:
        return
    for c in colunas:
        ws.merge_cells(start_row=ini, start_column=c, end_row=fim, end_column=c)
        ws.cell(row=ini, column=c).alignment = Alignment(vertical="center", wrap_text=True)
    for c in range(1, ultima_col + 1):
        ws.cell(row=fim, column=c).border = _LINHA_ENVIO
        if ini > 2:
            ws.cell(row=ini - 1, column=c).border = _LINHA_ENVIO


def aba_itens(ws, linhas):
    _cab = ["Postado", "Rastreio", "Qtd", "Item", "Valor do item", "Destinatário", "Cidade", "UF", "Status", "Frete do envio"]
    ws.append(_cab)
    for cel in ws[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="007A52")
    for r in linhas:
        ini = ws.max_row + 1
        for n, (q, desc, val) in enumerate(itens_do_envio(r["material"], r["valor_declarado"])):
            ws.append([((r["postado_em"] or r["data_postagem"] or "")[:10]), r["codigo"], q, desc, val,
                       r["destinatario"], r["cidade_destino"], r["uf_destino"], r["status"],
                       r["valor_frete"] if n == 0 else None] if n == 0 else [None, None, q, desc, val])
        mesclar_envio(ws, ini, ws.max_row, (1, 2, 6, 7, 8, 9, 10), 10)
    for col in ("E", "J"):
        for cel in ws[col][1:]:
            cel.number_format = '"R$" #,##0.00'
    for col, w in zip("ABCDEFGHIJ", (12, 16, 6, 48, 14, 28, 18, 5, 28, 14)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


@app.route("/exportar")
def exportar():
    cols = [c for c in request.args.getlist("c") if c in COLUNAS] or list(COLUNAS)
    where, params = filtrar_envios(request.args)
    wb = Workbook()
    ws = wb.active
    ws.title = "Envios"
    ws.append([COLUNAS[c][0] for c in cols])
    for cel in ws[1]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="00416B")
    total_frete = 0
    with db() as con:
        linhas = con.execute(f"SELECT * FROM envios {where} ORDER BY COALESCE(postado_em, data_postagem, criado_em)", params).fetchall()
        for r in linhas:
            total_frete += r["valor_frete"] or 0
            ws.append([("Sim" if r[c] else "Não") if c in ("entregue", "frete_real") else r[c] for c in cols])
    tabela_por_estado(wb.create_sheet("Por estado"), linhas)
    aba_itens(wb.create_sheet("Itens", 1), linhas)
    for c in ("valor_frete", "valor_seguro"):
        if c in cols:
            letra = ws.cell(row=1, column=cols.index(c) + 1).column_letter
            for cel in ws[letra][1:]:
                cel.number_format = '"R$" #,##0.00'
    ws.append([])
    ws.append(["Total de envios", ws.max_row - 2, "Frete", total_frete])
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = COLUNAS[c][1]
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, download_name=f"relatorio_envios_{datetime.now():%Y-%m-%d}.xlsx", as_attachment=True)


# ---------------- relatório mensal automático ----------------
PASTA_RELATORIOS = os.getenv("PASTA_RELATORIOS") or os.path.join(
    DATA_DIR or os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "Relatorios mensais")
MESES = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro",
         "Outubro", "Novembro", "Dezembro"]


def _cabecalho(ws, titulos, larguras):
    ws.append(titulos)
    for i, cel in enumerate(ws[ws.max_row], 1):
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="00416B")
        ws.column_dimensions[cel.column_letter].width = larguras[i - 1]


def arquivo_mensal(ano, mes):
    return os.path.join(PASTA_RELATORIOS, f"Relatorio Correios {ano}-{mes:02d}.xlsx")


def gerar_relatorio_mensal(ano, mes):
    """Gera a planilha do mês (resumo + envios postados no mês)."""
    ini = f"{ano}-{mes:02d}-01"
    fim = f"{ano + (mes == 12)}-{(mes % 12) + 1:02d}-01"
    BRL = '"R$" #,##0.00'
    wb = Workbook()
    with db() as con:
        envios = con.execute("""SELECT * FROM envios WHERE COALESCE(postado_em, data_postagem, criado_em) >= ?
                                AND COALESCE(postado_em, data_postagem, criado_em) < ?
                                ORDER BY COALESCE(postado_em, data_postagem, criado_em)""", (ini, fim)).fetchall()

        # --- Resumo ---
        ws = wb.active
        ws.title = "Resumo"
        ws.append([f"Relatório Correios — {MESES[mes]} de {ano}"])
        ws["A1"].font = Font(bold=True, size=14, color="00416B")
        ws.append([f"Gerado em {datetime.now():%d/%m/%Y %H:%M}"])
        ws.append([])
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 28, 16
        tabela_por_estado(ws, envios)

        # --- Envios ---
        ws = wb.create_sheet("Envios")
        cols = ["codigo", "postado_em", "loja", "ITENS", "destinatario", "cidade_destino", "uf_destino",
                "servico", "valor_frete", "valor_seguro", "frete_real", "fatura", "valor_declarado", "status",
                "ultima_data", "entregue", "observacao"]
        i_it = cols.index("ITENS")
        titulos = [COLUNAS[c][0] for c in cols[:i_it]] + ["Qtd", "Item", "Valor do item"] + [COLUNAS[c][0] for c in cols[i_it + 1:]]
        larg = [COLUNAS[c][1] for c in cols[:i_it]] + [6, 40, 14] + [COLUNAS[c][1] for c in cols[i_it + 1:]]
        _cabecalho(ws, titulos, larg)
        pos = {c: (k + 1 if k < i_it else k + 3) for k, c in enumerate(cols) if c != "ITENS"}
        cols_envio = [k for k in range(1, len(cols) + 3) if k not in (i_it + 1, i_it + 2, i_it + 3)]
        for e in envios:
            # 1 linha por item; dados do envio (rastreio, frete...) mesclados nas linhas do envio
            ini = ws.max_row + 1
            for n, (q, d, v) in enumerate(itens_do_envio(e["material"], e["valor_declarado"])):
                base = [("Sim" if e[c] else "Não") if c in ("entregue", "frete_real") else e[c] for c in cols if c != "ITENS"]
                linha = base[:i_it] + [q, d, v] + base[i_it:]
                if n:
                    linha = [None] * i_it + [q, d, v] + [None] * (len(cols) - i_it - 1)
                ws.append(linha)
                ws.cell(row=ws.max_row, column=i_it + 3).number_format = BRL
                for c in ("valor_frete", "valor_seguro", "valor_declarado"):
                    ws.cell(row=ws.max_row, column=pos[c]).number_format = BRL
            mesclar_envio(ws, ini, ws.max_row, cols_envio, len(cols) + 2)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    os.makedirs(PASTA_RELATORIOS, exist_ok=True)
    caminho = arquivo_mensal(ano, mes)
    wb.save(caminho)
    return caminho


def _mes_envio(e):
    return (e["postado_em"] or e["data_postagem"] or e["criado_em"] or "")[:7]


def rateio_encargos(meses):
    """{uf: valor}: os encargos (multas e juros) da fatura de cada mês divididos em partes iguais
    entre os estados que receberam envios naquele mês. A fatura que fecha no mês X cobre o que foi postado em X."""
    rateio = {}
    with db() as con:
        for mes in sorted(m for m in meses if m):
            enc = 0.0
            for f in con.execute("SELECT ajustes FROM faturas WHERE substr(fechamento,1,7) = ?", (mes,)):
                enc += (json.loads(f["ajustes"] or "{}").get("totais") or {}).get("Encargos", 0) or 0
            if enc <= 0:
                continue
            ufs = [r[0] for r in con.execute(
                "SELECT DISTINCT uf_destino FROM envios WHERE uf_destino != '' AND uf_destino IS NOT NULL "
                "AND substr(COALESCE(postado_em, data_postagem, criado_em),1,7) = ? ORDER BY 1", (mes,))]
            if not ufs:
                continue
            parte = round(enc / len(ufs), 2)
            for i, uf in enumerate(ufs):  # o último fica com a sobra dos centavos
                v = parte if i < len(ufs) - 1 else round(enc - parte * (len(ufs) - 1), 2)
                rateio[uf] = round(rateio.get(uf, 0) + v, 2)
    return rateio


def tabela_por_estado(ws, envios, inicio_linha=None):
    """Tabela por UF: envios, frete, encargos rateados, total e % do total."""
    BRL_ = '"R$" #,##0.00'
    ws.append(["Estado", "Envios", "Frete", "Encargos (rateio)", "Total", "% do total", "Entregues"])
    for cel in ws[ws.max_row]:
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor="007A52")
    grupos = {}
    for e in envios:
        g = grupos.setdefault(e["uf_destino"] or "—", {"n": 0, "f": 0.0, "e": 0, "enc": 0.0})
        g["n"] += 1
        g["f"] += e["valor_frete"] or 0
        g["e"] += 1 if e["entregue"] else 0
    for uf, v in rateio_encargos({_mes_envio(e) for e in envios}).items():
        if uf in grupos:
            grupos[uf]["enc"] = v
    tt = sum(g["f"] + g["enc"] for g in grupos.values())
    for uf, g in sorted(grupos.items(), key=lambda x: -(x[1]["f"] + x[1]["enc"])):
        tot = g["f"] + g["enc"]
        ws.append([uf, g["n"], g["f"], g["enc"], tot, tot / tt if tt else 0, g["e"]])
        for c in (3, 4, 5):
            ws.cell(row=ws.max_row, column=c).number_format = BRL_
        ws.cell(row=ws.max_row, column=6).number_format = "0.0%"
    ws.append(["Total", sum(g["n"] for g in grupos.values()), sum(g["f"] for g in grupos.values()),
               sum(g["enc"] for g in grupos.values()), tt, 1 if tt else 0, sum(g["e"] for g in grupos.values())])
    for cel in ws[ws.max_row]:
        cel.font = Font(bold=True)
    for c in (3, 4, 5):
        ws.cell(row=ws.max_row, column=c).number_format = BRL_
    ws.cell(row=ws.max_row, column=6).number_format = "0.0%"
    for letra, w in zip("ABCDEFG", (28, 10, 16, 18, 16, 12, 11)):
        if (ws.column_dimensions[letra].width or 0) < w:
            ws.column_dimensions[letra].width = w


def mes_anterior():
    hoje = datetime.now()
    return (hoje.year - 1, 12) if hoje.month == 1 else (hoje.year, hoje.month - 1)


def relatorio_mensal_automatico():
    """Chamado pelo loop: no começo de cada mês gera a planilha do mês que terminou (uma vez só)."""
    ano, mes = mes_anterior()
    if not os.path.exists(arquivo_mensal(ano, mes)):
        caminho = gerar_relatorio_mensal(ano, mes)
        notificar_windows("Correios: relatório do mês", f"Relatório de {MESES[mes]} salvo em {caminho}")
        return caminho


@app.post("/relatorio/mensal")
def rota_relatorio_mensal():
    try:
        ano, mes = map(int, request.form.get("mes", "").split("-"))
        caminho = gerar_relatorio_mensal(ano, mes)
        flash(f"Relatório de {MESES[mes]}/{ano} salvo em: {caminho}", "ok")
    except (ValueError, IndexError):
        flash("Escolha um mês válido.", "erro")
    return redirect(url_for("relatorio"))


@app.route("/relatorio/arquivo/<nome>")
def baixar_relatorio_mensal(nome):
    caminho = os.path.join(PASTA_RELATORIOS, os.path.basename(nome))
    if not os.path.isfile(caminho):
        return redirect(url_for("relatorio"))
    return send_file(caminho, as_attachment=True)


# ---------------- rotas: cotação ----------------
_cache_estoque = {}  # local -> (quando, itens)
CACHE_ESTOQUE_MIN = 5


def estoque_de(local, forcar=False):
    """Itens do estoque de um local (MATRIZ ou UF), com cache de alguns minutos para não pesar no Feishu."""
    agora = time.time()
    c = _cache_estoque.get(local)
    if c and not forcar and agora - c[0] < CACHE_ESTOQUE_MIN * 60:
        return c
    planilha = feishu.destinos().get(local)
    if not planilha:
        return None
    _cache_estoque[local] = (agora, feishu.ler_estoque(planilha))
    return _cache_estoque[local]


# nomes sugeridos pelo planograma (OPPO BR - Planogramas Canais - Nov/2026): nome atual -> nome certo
_ARQ_PLANOGRAMA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "planograma_nomes.json")
_planograma = [0.0, {}]


def sugestao_planograma(nome):
    """Retorna {"certo", "conf", "pag", "obs", "ok", "no_plano"} (ok = o nome já está certo)."""
    try:
        mt = os.path.getmtime(_ARQ_PLANOGRAMA)
        if mt != _planograma[0]:
            with open(_ARQ_PLANOGRAMA, encoding="utf-8") as fh:
                _planograma[:] = [mt, json.load(fh)]
    except (OSError, ValueError):
        return None
    import unicodedata
    t = "".join(c for c in unicodedata.normalize("NFD", str(nome)) if unicodedata.category(c) != "Mn")
    return _planograma[1].get(" ".join(t.upper().replace("´", "'").split()))


@app.route("/estoque")
def estoque():
    escopo = ufs_permitidas()
    todos = list(feishu.destinos())
    locais = todos if escopo is None else [l for l in todos if l in escopo]
    if not locais:
        return render_template("estoque.html", locais=[], dados={}, local=None, geral=[], busca="", erros={})
    local = request.args.get("local") or ("geral" if escopo is None else locais[0])
    if local != "geral" and local not in locais:
        local = locais[0]
    if local == "geral" and escopo is not None:
        local = locais[0]
    busca = (request.args.get("q") or "").strip()
    forcar = request.args.get("atualizar") == "1"
    dados, erros = {}, {}
    from concurrent.futures import ThreadPoolExecutor
    alvo = locais if local == "geral" else [local]
    with ThreadPoolExecutor(max_workers=len(alvo)) as ex:  # lê as planilhas em paralelo
        futuros = {l: ex.submit(estoque_de, l, forcar) for l in alvo}
    for l, fu in futuros.items():
        try:
            if fu.result():
                dados[l] = fu.result()
        except Exception as e:
            erros[l] = str(e)[:200]
    chave_busca = feishu._chave(busca)
    cat = request.args.get("cat") or ""
    categorias = {}  # chave -> nome exibido (primeira grafia encontrada)
    for _, itens in dados.values():
        for it in itens:
            k = feishu._chave(it["categoria"])
            if k:
                categorias.setdefault(k, it["categoria"].upper())

    so_nomes = request.args.get("nomes") == "1"  # só os materiais com nome fora do planograma

    def bate(it):
        if so_nomes and (sugestao_planograma(it["material"]) or {"ok": True}).get("ok"):
            return False
        if cat == "_sem" and feishu._chave(it["categoria"]):
            return False
        if cat and cat != "_sem" and feishu._chave(it["categoria"]) != cat:
            return False
        return not busca or chave_busca in it["chave"] or busca.lower() in (it["zh"] or "").lower() \
            or chave_busca in feishu._chave(it["categoria"])

    geral = []
    if local == "geral":  # um material por linha, quantidade em cada local
        mapa = {}
        for l, (_, itens) in dados.items():
            for it in itens:
                if not bate(it):
                    continue
                g = mapa.setdefault(it["chave"], {"material": it["material"], "zh": it["zh"],
                                                  "categoria": it["categoria"], "por": {}})
                g["zh"] = g["zh"] or it["zh"]
                g["categoria"] = g["categoria"] or it["categoria"]
                g["por"][l] = (g["por"].get(l) or 0) + (it["qtd"] or 0)
        geral = sorted(mapa.values(), key=lambda g: g["material"])
        for g in geral:
            g["total"] = sum(g["por"].values())
            g["plano"] = sugestao_planograma(g["material"])
    lista = []
    if local != "geral" and local in dados:
        lista = [dict(it) for it in dados[local][1] if bate(it)]
        if local != "MATRIZ" and any(it.get("valor") is None for it in lista):
            try:  # regional sem valor na planilha: usa o valor unitário da Matriz para o mesmo material
                vm = {i["chave"]: i.get("valor") for i in (estoque_de("MATRIZ") or (0, []))[1]}
            except Exception:
                vm = {}
            for it in lista:
                if it.get("valor") is None and vm.get(it["chave"]) is not None:
                    it["valor"], it["valor_matriz"] = vm[it["chave"]], True
        for it in lista:
            it["plano"] = sugestao_planograma(it["material"])
    fora_planograma = len({it["chave"] for l in ([local] if local != "geral" else list(dados)) if l in dados
                           for it in dados[l][1] if not (sugestao_planograma(it["material"]) or {"ok": True}).get("ok")})
    quando = min((d[0] for d in dados.values()), default=None)
    with db() as con:
        locs = [l for l in locais if l != "MATRIZ"]
        a_caminho = con.execute(f"SELECT COUNT(*) FROM saidas WHERE status='enviado' AND local IN "
                                f"({','.join('?' * len(locs)) or 'NULL'})", locs).fetchone()[0]
    return render_template("estoque.html", locais=locais, local=local, lista=lista, geral=geral, busca=busca,
                           saida_local=local if local in locs else (locs[0] if len(locs) == 1 else ""), a_caminho=a_caminho,
                           estoque_saida={l: [it for it in dados[l][1] if (it["qtd"] or 0) > 0] for l in locs if l in dados},
                           sugestoes=SUGESTOES_SAIDA, hoje=date.today().isoformat(),
                           erros=erros, eh_geral=local == "geral", cat=cat, so_nomes=so_nomes, fora_planograma=fora_planograma,
                           categorias=sorted(categorias.items(), key=lambda x: x[1]),
                           atualizado=datetime.fromtimestamp(quando).strftime("%d/%m %H:%M") if quando else None,
                           totais={l: (len(d[1]), sum(1 for it in d[1] if (it["qtd"] or 0) > 0)) for l, d in dados.items()})


def _local_permitido(local):
    escopo = ufs_permitidas()
    return local in feishu.destinos() and (escopo is None or local in escopo)


_trava_nome = threading.Lock()
PASTA_RENOMEAR = os.path.join(DATA_DIR or os.path.dirname(os.path.abspath(__file__)), "backup_renomear")


@app.post("/estoque/renomear")
def renomear_material():
    """Troca o nome de um material na planilha do local (abas de entrada e saída), com backup,
    conferência da quantidade e das fotos. Só administrador."""
    if not usuarios.eh_admin():
        abort(403)
    local, chave = request.form.get("local", ""), feishu._chave(request.form.get("chave", ""))
    novo = " ".join(str(request.form.get("novo", "")).upper().split())
    if not _local_permitido(local):
        abort(403)
    if not (2 <= len(novo) <= 120):
        return {"ok": False, "erro": "Digite o nome novo (2 a 120 letras)."}, 400
    chave_nova = feishu._chave(novo)
    planilha, eh_matriz = feishu.destinos()[local], local == "MATRIZ"
    with _trava_nome:
        itens = estoque_de(local, forcar=True)[1]
        it = next((i for i in itens if i["chave"] == chave), None)
        if not it:
            return {"ok": False, "erro": "Material não encontrado no estoque. Clique em Atualizar."}, 404
        if it["material"] == novo:
            return {"ok": False, "erro": "O nome já está assim."}, 400
        destino = next((i for i in itens if i["chave"] == chave_nova and i["chave"] != chave), None)
        esperado = (it["qtd"] or 0) + ((destino or {}).get("qtd") or 0)
        try:
            _, linhas = feishu.fotos_estoque_raw(planilha)
            antes = {ch: cel for _, ch, cel in linhas if ch}
            ate = max([n for n, ch, _ in linhas if ch] or [0])
            trocas = feishu.renomear_material(planilha, eh_matriz, chave, novo)
        except Exception as e:
            print(f"[{datetime.now():%H:%M}] renomear {it['material']} ({local}) falhou:", e)
            return {"ok": False, "erro": "Não consegui falar com a planilha. Tente de novo."}, 502
        if not trocas:
            return {"ok": False, "erro": "Não achei esse nome nas abas de entrada/saída."}, 404
        os.makedirs(PASTA_RENOMEAR, exist_ok=True)
        with open(os.path.join(PASTA_RENOMEAR, f"{datetime.now():%Y%m%d_%H%M%S}_{local}.json"), "w", encoding="utf-8") as fh:
            json.dump({"local": local, "de": it["material"], "para": novo, "por": g.user["nome"],
                       "celulas": trocas, "fotos_antes": antes}, fh, ensure_ascii=False, default=str)
        depois = feishu.ler_estoque(planilha)
        novo_it = next((i for i in depois if i["chave"] == chave_nova), None)
        if not novo_it or abs((novo_it["qtd"] or 0) - esperado) > 0.001:
            feishu.desfazer_renomear(planilha, trocas)  # algo não bateu: volta como estava
            feishu.realinhar_fotos(planilha, antes, None, None, ate)
            estoque_de(local, forcar=True)
            print(f"[{datetime.now():%H:%M}] renomear {it['material']} -> {novo} ({local}) desfeito: "
                  f"esperado {esperado}, ficou {(novo_it or {}).get('qtd')}")
            return {"ok": False, "erro": f"A quantidade não bateu depois da troca (era {esperado:g}). "
                                         "Desfiz tudo e a planilha ficou como estava."}, 409
        try:
            fotos = feishu.realinhar_fotos(planilha, antes, chave, chave_nova, ate)
        except Exception as e:
            fotos = -1
            print(f"[{datetime.now():%H:%M}] realinhar fotos ({local}) falhou:", e)
        estoque_de(local, forcar=True)
    print(f"[{datetime.now():%H:%M}] {g.user['nome']} renomeou {it['material']} -> {novo} ({local}, {len(trocas)} células)")
    msg = (f"“{it['material']}” agora é “{novo}” em {len(trocas)} linha(s) da entrada e da saída. "
           f"Quantidade conferida: {esperado:g}.")
    if destino:
        msg += " Juntou com o material que já tinha esse nome."
    if fotos > 0:
        msg += f" {fotos} foto(s) voltaram para o lugar certo."
    elif fotos < 0:
        msg += " Confira as fotos da aba ESTOQUE: não consegui reposicionar."
    flash(msg + " 名称已更新。", "ok")
    return {"ok": True}


@app.post("/estoque/foto")
def foto_produto_enviar():
    """Foto do produto (opcional): vai para a coluna B da aba ESTOQUE da planilha daquele local."""
    local, chave = request.form.get("local", ""), feishu._chave(request.form.get("chave", ""))
    if not _local_permitido(local):
        abort(403)
    f = request.files.get("foto")
    if not f or not f.filename:
        return {"ok": False, "erro": "Escolha uma foto."}, 400
    ext, dados, erro = _ler_imagem(f)
    if erro:
        return {"ok": False, "erro": erro}, 400
    c = estoque_de(local)
    it = next((i for i in (c[1] if c else []) if i["chave"] == chave), None)
    if not it:
        return {"ok": False, "erro": "Material não encontrado no estoque."}, 404
    nome = re.sub(r"[^A-Za-z0-9_-]+", "_", it["material"])[:60] + ext
    try:
        feishu.foto_produto(feishu.destinos()[local], chave, dados, nome)
    except Exception as e:
        print(f"[{datetime.now():%H:%M}] foto do produto {it['material']} ({local}) não foi para a planilha:", e)
        return {"ok": False, "erro": "Não consegui colocar a foto na planilha. Tente de novo."}, 502
    print(f"[{datetime.now():%H:%M}] foto do produto {it['material']} ({local}) enviada por {g.user['nome']}")
    estoque_de(local, forcar=True)  # relê para pegar a foto nova
    return {"ok": True}


@app.route("/estoque/foto/<local>/<token>")
def foto_produto_ver(local, token):
    """Mostra a foto do produto: imagem colada na planilha (token) ou link do Google Drive (id).
    Só fotos que estão no estoque desse local."""
    if not _local_permitido(local) or not re.fullmatch(r"[A-Za-z0-9_-]{10,80}", token):
        abort(404)
    c = estoque_de(local)
    fotos = [i.get("foto") or {} for i in (c[1] if c else [])]
    eh_drive = any(f.get("drive") == token for f in fotos)
    if not eh_drive and not any(f.get("token") == token for f in fotos):
        abort(404)
    caminho = os.path.join(PASTA_FOTOS_PROD, ("d_" if eh_drive else "") + token)
    if not os.path.isfile(caminho):
        try:
            dados = feishu.baixar_drive(token) if eh_drive else feishu.baixar_midia(token)
        except Exception:
            abort(404)
        if not _tipo_imagem(dados):
            abort(404)
        os.makedirs(PASTA_FOTOS_PROD, exist_ok=True)
        with open(caminho + ".tmp", "wb") as fh:
            fh.write(dados)
        os.replace(caminho + ".tmp", caminho)
    if request.args.get("mini"):  # miniatura para a lista (a original pode ter vários MB)
        mini = caminho + "_mini.jpg"
        if not os.path.isfile(mini):
            try:
                from PIL import Image
                with Image.open(caminho) as im:
                    im.thumbnail((160, 160))
                    im.convert("RGB").save(mini + ".tmp", "JPEG", quality=80)
                os.replace(mini + ".tmp", mini)
            except Exception:
                mini = None
        if mini:
            return send_file(mini, mimetype="image/jpeg", max_age=7 * 86400)
    with open(caminho, "rb") as fh:
        tipo = {".jpg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}[_tipo_imagem(fh.read(16))]
    return send_file(caminho, mimetype=tipo, max_age=7 * 86400)


# ---------------- filtros de template ----------------
app.jinja_env.globals["itens_do_envio"] = lambda e: itens_do_envio(e["material"], e["valor_declarado"])


@app.template_filter("dt")
def fmt_data(v):
    try:
        d = datetime.fromisoformat(str(v))
        return d.strftime("%d/%m/%Y") if len(str(v)) <= 10 else d.strftime("%d/%m/%Y %H:%M")
    except Exception:
        return v or "—"


@app.template_filter("itens_curto")
def fmt_itens_curto(material):
    """'100 x Cabo = 200,00  80 x Suporte = 180,00' -> '100× Cabo · +1 item'."""
    itens = [(q, d) for q, d, _ in itens_do_envio(material, None) if q]
    if not itens:
        return (material or "")[:48]
    q, d = itens[0]
    resto = len(itens) - 1
    return f"{q}× {d}" + (f" · +{resto} {'item' if resto == 1 else 'itens'}" if resto else "")


@app.template_filter("brl")
def fmt_brl(v):
    v = _num(v)
    return "—" if v is None else f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


init_db()
usuarios.init(app, db)
i18n.registrar(app)

if __name__ == "__main__":
    threading.Thread(target=loop_automatico, daemon=True).start()
    print("Modo DEMO (sem credenciais no .env)" if api.demo else "Conectado à API dos Correios")
    host, port = os.getenv("HOST", "0.0.0.0" if os.getenv("PORT") else "127.0.0.1"), int(os.getenv("PORT", 5000))
    try:
        from waitress import serve  # servidor de produção (aguenta vários acessos ao mesmo tempo)
        print(f"Site no ar em http://localhost:{port}")
        serve(app, host=host, port=port, threads=8)
    except ImportError:
        app.run(debug=False, host=host, port=port)
