"""Termo de Recebimento de Material (PDF) para cada envio dos Correios.
Não é nota fiscal: é o comprovante que o destinatário confere, assina e devolve."""
import os
from datetime import datetime
from html import escape

import pymupdf as fitz

REMETENTE_NOME = os.getenv("TERMO_REMETENTE_NOME", "Gustavo Valle de Moraes")
REMETENTE_EMPRESA = os.getenv("TERMO_REMETENTE_EMPRESA", "")
REMETENTE_CIDADE = os.getenv("TERMO_REMETENTE_CIDADE", "São Paulo / SP")

AZUL = "#1F3A63"

CSS = f"""
* {{ font-family: sans-serif; }}
body {{ font-size: 9.5pt; color: #1d2733; }}
h1 {{ font-size: 16pt; color: {AZUL}; margin: 0; text-align: center; }}
.sub {{ text-align: center; color: #5b6673; font-size: 9pt; font-style: italic; margin: 2pt 0 0 0; }}
.num {{ text-align: center; font-size: 9pt; color: #5b6673; margin: 6pt 0 12pt 0; }}
h2 {{ font-size: 10.5pt; color: {AZUL}; margin: 12pt 0 4pt 0; padding-bottom: 2pt; border-bottom: 1.2pt solid {AZUL}; }}
table {{ width: 100%; border-collapse: collapse; }}
td, th {{ border: 0.6pt solid #b9c2cc; padding: 4pt 6pt; vertical-align: top; }}
th.k {{ background-color: #EEF2F8; color: #1d2733; }}
th {{ background-color: {AZUL}; color: #ffffff; text-align: left; font-weight: bold; }}
td.n {{ text-align: right; }}
tr.tot td {{ font-weight: bold; background-color: #EEF2F8; }}
.decl {{ margin: 4pt 0 6pt 0; text-align: justify; }}
.obs td {{ height: 46pt; }}
.ass td {{ border: none; padding: 0 10pt; text-align: center; vertical-align: bottom; font-weight: bold; }}
.linha {{ border-top: 0.8pt solid #1d2733; padding-top: 3pt; font-weight: bold; }}
.peq {{ font-size: 8pt; color: #5b6673; font-weight: normal; }}
.rod {{ font-size: 7.5pt; color: #7a8591; text-align: center; margin-top: 16pt; }}
"""


def _brl(v):
    if v is None:
        return ""
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _data(s):
    if not s:
        return ""
    try:
        return datetime.fromisoformat(str(s)[:19]).strftime("%d/%m/%Y")
    except ValueError:
        return str(s)[:10]


def _kv(pares):
    return "<table>" + "".join(f"<tr><th class='k' width='30%'>{escape(k)}</th><td width='70%'>{escape(str(v or '—'))}</td></tr>"
                               for k, v in pares) + "</table>"


def html_termo(e, itens):
    """e: linha do envio (sqlite Row ou dict); itens: [(qtd, descrição, valor_total)]."""
    linhas, total, tem_valor = [], 0.0, False
    for n, (q, d, v) in enumerate(itens, 1):
        if v is not None:
            total += v
            tem_valor = True
        linhas.append(f"<tr><td>{n}</td><td>{escape(d or '—')}</td><td class='n'>{q if q is not None else ''}</td>"
                      f"<td class='n'>{_brl(v)}</td></tr>")
    qtd_total = sum(q for q, _, _ in itens if q)
    linhas.append(f"<tr class='tot'><td></td><td>Total</td><td class='n'>{qtd_total or ''}</td>"
                  f"<td class='n'>{_brl(total) if tem_valor else ''}</td></tr>")

    remetente = [("Nome", REMETENTE_NOME)]
    if REMETENTE_EMPRESA:
        remetente.append(("Empresa", REMETENTE_EMPRESA))
    remetente.append(("Cidade / UF", REMETENTE_CIDADE))
    cidade = " / ".join(x for x in (e["cidade_destino"], e["uf_destino"]) if x)
    destinatario = [("Nome", e["destinatario"]), ("Cidade / UF", cidade)]
    if e["loja"]:
        destinatario.append(("Loja", e["loja"]))
    envio = [("Data de envio", _data(e["postado_em"] or e["data_postagem"] or e["criado_em"])),
             ("Transportadora", "Correios" + (f" — {e['servico']}" if e["servico"] else "")),
             ("Código de rastreio", e["codigo"])]

    return f"""<body>
<h1>TERMO DE RECEBIMENTO DE MATERIAL</h1>
<p class="sub">Documento para conferência e assinatura do destinatário</p>
<p class="num">Nº TR-{escape(e['codigo'])} &nbsp;·&nbsp; emitido em {datetime.now():%d/%m/%Y}</p>

<h2>1. Remetente</h2>{_kv(remetente)}
<h2>2. Destinatário</h2>{_kv(destinatario)}
<h2>3. Dados do envio</h2>{_kv(envio)}

<h2>4. Itens enviados</h2>
<table><tr><th width="7%">Item</th><th>Descrição do material</th><th width="14%">Quantidade</th><th width="17%">Valor total</th></tr>
{''.join(linhas)}</table>

<h2>5. Declaração de recebimento</h2>
<p class="decl">Declaro que recebi o material descrito acima, que o conferi e que ele chegou em conformidade
com o que está listado neste termo, salvo as observações registradas abaixo.</p>
<table><tr><th class="k" width="30%">Data do recebimento</th><td width="70%">____ / ____ / ________</td></tr></table>
<table class="obs" style="margin-top:6pt"><tr><td><b>Observações</b> <span class="peq">(avarias, faltas ou divergências)</span></td></tr></table>

<h2>6. Assinaturas</h2>
<table class="ass"><tr><td><br><br><br>______________________________________</td><td><br><br><br>______________________________________</td></tr>
<tr><td>Recebido por (destinatário)<br><span class="peq">Nome legível e documento (RG/CPF)</span></td>
<td>Entregue por (remetente)<br><span class="peq">{escape(REMETENTE_NOME)}</span></td></tr></table>

<p class="rod">Documento gerado pelo Painel de Envios em {datetime.now():%d/%m/%Y %H:%M}. Este termo não substitui a nota fiscal.</p>
</body>"""


def pdf_termo(e, itens):
    """Devolve os bytes do PDF (A4)."""
    story = fitz.Story(html=html_termo(e, itens), user_css=CSS)
    buf = fitz.open()
    pagina = fitz.paper_rect("a4")
    area = pagina + (42, 40, -42, -40)
    writer_buf = __import__("io").BytesIO()
    writer = fitz.DocumentWriter(writer_buf)
    mais = True
    while mais:
        dev = writer.begin_page(pagina)
        mais, _ = story.place(area)
        story.draw(dev)
        writer.end_page()
    writer.close()
    buf.close()
    return writer_buf.getvalue()
