"""Cliente da API oficial dos Correios (api.correios.com.br).

Autenticação: Basic (login idCorreios : código de acesso gerado no CWS)
-> token Bearer, que é guardado em memória até expirar.
Sem credenciais no .env, roda em MODO DEMO com dados de exemplo.

APIs usadas (documentação pública em https://api.correios.com.br/<api>/v3/api-docs):
  token        -> /token/v1/autentica[/cartaopostagem]
  rastro       -> /srorastro/v1/objetos
  preço/prazo  -> /preco/v1/nacional, /prazo/v1/nacional
  cep          -> /cep/v2/enderecos
  faturas      -> /faturas/v1/faturas (+ boleto/extrato em PDF)
  pré-postagem -> /prepostagem/v2/prepostagens
"""
import os
import random
import time
from datetime import date, datetime, timedelta

import re

import requests

BASE = "https://api.correios.com.br"

# Eventos do SRO que significam "entregue" (tipo 01): ao destinatário, na agência, na caixa postal etc.
EVENTOS_ENTREGA = {"BDE", "BDI", "BDR"}


class CorreiosError(Exception):
    pass


class Correios:
    def __init__(self):
        self.usuario = os.getenv("CORREIOS_USUARIO", "").strip()
        # chave/código do CARTÃO (pré-postagem) e do CONTRATO (rastro, preço, prazo, CEP, faturas).
        # Se só uma existir, ela é usada para tudo.
        self.codigo_acesso = os.getenv("CORREIOS_CODIGO_ACESSO", "").strip()
        self.codigo_contrato = os.getenv("CORREIOS_CODIGO_ACESSO_CONTRATO", "").strip()
        self.codigo_acesso = self.codigo_acesso or self.codigo_contrato
        self.codigo_contrato = self.codigo_contrato or self.codigo_acesso
        self.cartao = os.getenv("CORREIOS_CARTAO", "").strip()
        self.contrato = os.getenv("CORREIOS_CONTRATO", "").strip()
        self.dr = os.getenv("CORREIOS_DR", "").strip()
        self.cep_origem = os.getenv("CEP_ORIGEM", "").strip()
        self.demo = not self.codigo_acesso
        self._tokens = {}  # tipo -> (token, expira)

    # ---------------- autenticação ----------------
    def token(self, tipo="cartao"):
        """tipo 'cartao' (pré-postagem) ou 'contrato' (rastro, preço, prazo, CEP, faturas)."""
        chave = self.codigo_contrato if tipo == "contrato" else self.codigo_acesso
        if chave.startswith("cws-"):
            # "Chave de acesso" nova do CWS: vai direto como Bearer, sem gerar token
            return chave
        tok, exp = self._tokens.get(tipo, (None, 0))
        if tok and time.time() < exp - 60:
            return tok
        codigo = self.codigo_acesso
        if tipo == "contrato" and self.contrato:
            codigo = self.codigo_contrato
            body = {"numero": self.contrato}
            if self.dr.isdigit():
                body["dr"] = int(self.dr)
            url = f"{BASE}/token/v1/autentica/contrato"
        elif self.cartao:
            url, body = f"{BASE}/token/v1/autentica/cartaopostagem", {"numero": self.cartao}
        else:
            url, body = f"{BASE}/token/v1/autentica", None
        r = requests.post(url, json=body, auth=(self.usuario, codigo), timeout=30)
        if r.status_code >= 400:
            raise CorreiosError(f"Falha ao gerar token ({r.status_code}): {r.text[:300]}")
        data = r.json()
        try:
            exp = datetime.fromisoformat(data.get("expiraEm")).timestamp()
        except Exception:
            exp = time.time() + 3600
        self._tokens[tipo] = (data["token"], exp)
        # aproveita a resposta para descobrir contrato e DR quando não foram informados
        info = data.get("cartaoPostagem") or data.get("contrato") or {}
        if not self.contrato and info.get("contrato"):
            self.contrato = str(info["contrato"])
        if not self.dr and info.get("dr"):
            self.dr = str(info["dr"])
        return data["token"]

    def _req(self, path, params=None, accept="application/json"):
        # chave do cartão: só pré-postagem; chave do contrato: rastro, preço, prazo, CEP, faturas
        tipo = "cartao" if path.startswith("/prepostagem") else "contrato"
        for tentativa in range(4):  # 502/503/504 = instabilidade dos Correios: espera e tenta de novo
            try:
                r = requests.get(f"{BASE}{path}", params=params, timeout=60,
                                 headers={"Authorization": f"Bearer {self.token(tipo)}", "accept": accept})
            except requests.RequestException:
                if tentativa == 3:
                    raise CorreiosError(f"{path}: os Correios não responderam (sem conexão). Tento de novo na próxima sincronização.")
                time.sleep(5 * (tentativa + 1))
                continue
            if r.status_code not in (502, 503, 504) or tentativa == 3:
                break
            time.sleep(5 * (tentativa + 1))
        if r.status_code in (502, 503, 504):
            raise CorreiosError(f"O sistema dos Correios está instável agora ({r.status_code}). "
                                f"Tento de novo sozinho na próxima sincronização.")
        if r.status_code == 403:
            raise CorreiosError(f"{path} -> 403: acesso negado. Verifique no CWS se esta API está liberada "
                                f"para o seu login/cartão. Detalhe: {r.text[:200]}")
        if r.status_code >= 400:
            raise CorreiosError(f"{path} -> {r.status_code}: {r.text[:300]}")
        return r

    def _get(self, path, params=None):
        return self._req(path, params).json()

    # ---------------- rastreio ----------------
    def rastrear(self, codigos):
        """Recebe lista de códigos, devolve {codigo: {status, data, local, entregue, eventos}}."""
        codigos = [c.strip().upper() for c in codigos if c.strip()]
        if self.demo:
            return {c: _demo_rastreio(c) for c in codigos}
        resultado = {}
        for i in range(0, len(codigos), 50):  # lotes para não estourar a URL
            lote = codigos[i:i + 50]
            data = self._get("/srorastro/v1/objetos",
                             params=[("codigosObjetos", c) for c in lote] + [("resultado", "T")])
            for obj in data.get("objetos", []):
                resultado[obj.get("codObjeto")] = _resumo_objeto(obj)
        return resultado

    # ---------------- preço / prazo / CEP ----------------
    def preco(self, servico, cep_destino, peso_g, comp=20, larg=15, alt=10, cep_origem=None, valor_declarado=None):
        if self.demo:
            return {"pcFinal": f"{random.uniform(18, 75):.2f}".replace(".", ",")}
        params = {"cepOrigem": cep_origem or self.cep_origem, "cepDestino": cep_destino,
                  "psObjeto": peso_g, "tpObjeto": 2, "comprimento": comp, "largura": larg, "altura": alt}
        if valor_declarado:  # seguro (serviço adicional 019 - valor declarado)
            params.update({"servicosAdicionais": "019", "vlDeclarado": valor_declarado})
        return self._get(f"/preco/v1/nacional/{servico}", params)

    def prazo(self, servico, cep_destino, cep_origem=None):
        if self.demo:
            dias = random.randint(2, 9)
            return {"prazoEntrega": dias, "dataMaxima": (datetime.now() + timedelta(days=dias)).isoformat()}
        return self._get(f"/prazo/v1/nacional/{servico}", {
            "cepOrigem": cep_origem or self.cep_origem, "cepDestino": cep_destino,
        })

    def cep(self, cep):
        cep = "".join(ch for ch in cep if ch.isdigit())
        if self.demo:
            return {"cep": cep, "logradouro": "Rua Exemplo", "bairro": "Centro",
                    "localidade": "São Paulo", "uf": "SP"}
        return self._get(f"/cep/v2/enderecos/{cep}")

    # ---------------- faturas ----------------
    def _exige_contrato(self):
        if not (self.contrato and self.dr):
            raise CorreiosError("Preencha CORREIOS_CONTRATO e CORREIOS_DR no .env para consultar faturas.")

    def faturas(self, dias=90):
        """Faturas do contrato nos últimos `dias` dias."""
        if self.demo:
            return _demo_faturas()
        if not (self.contrato and self.dr):
            self.token("cartao")  # tenta descobrir contrato/DR pelo cartão
        self._exige_contrato()
        hoje = date.today()
        data = self._get("/faturas/v1/faturas", {
            "contrato": self.contrato, "dr": int(self.dr),
            "dataInicial": (hoje - timedelta(days=dias)).strftime("%d-%m-%Y"),
            "dataFinal": hoje.strftime("%d-%m-%Y"),
        })
        return data if isinstance(data, list) else data.get("itens", [])

    def fatura_pdf(self, tipo, fatura, tipo_documento, dr_fatura, item_fatura):
        """tipo: 'boleto' ou 'sintetico'. Devolve os bytes do PDF."""
        if self.demo:
            raise CorreiosError("PDF de fatura não existe no modo demonstração.")
        r = self._req(f"/faturas/v1/faturas/{fatura}/{tipo}/pdf", {
            "tipoDocumento": tipo_documento, "drFatura": dr_fatura, "itemFatura": item_fatura,
        }, accept="application/pdf")
        return r.content

    def fatura_analitico(self, fatura, tipo_documento, dr_fatura, item_fatura, espera=90):
        """Extrato analítico: valor exato cobrado por objeto. Devolve lista de dicts."""
        if self.demo:
            return []
        B = "/faturas/v1"
        h = {"Authorization": f"Bearer {self.token('contrato')}", "accept": "application/json"}
        r = requests.post(f"{BASE}{B}/faturas/{fatura}/analitico", headers=h, timeout=60, params={
            "tipoDocumento": tipo_documento, "drFatura": dr_fatura, "itemFatura": item_fatura})
        if r.status_code >= 400:
            raise CorreiosError(f"extrato analítico {fatura} -> {r.status_code}: {r.text[:200]}")
        pid = r.json().get("id") or r.json().get("idProcessamento")
        fim = time.time() + espera
        while True:
            st = self._get(f"{B}/processamentos/{pid}").get("status", "")
            if st == "SUCESSO":
                break
            if st in ("ERRO", "FALHA", "CANCELADO") or time.time() > fim:
                raise CorreiosError(f"extrato analítico {fatura}: processamento {st or 'demorou demais'}")
            time.sleep(4)
        texto = self._req(f"{B}/processamentos/{pid}/file", accept="text/csv").content.decode("latin-1")
        self.ultimo_ajustes = _parse_ajustes(texto)
        return _parse_analitico(texto)

    # ---------------- pré-postagem ----------------
    def prepostagens(self, dias=30, desde=None):
        """Objetos pré-postados/postados do cartão nos últimos `dias` dias, já resumidos."""
        if self.demo:
            return _demo_prepostagens()
        itens = []
        fim = date.today()
        inicio_total = desde or fim - timedelta(days=dias)
        while fim > inicio_total:  # a API só aceita janelas de até 30 dias
            ini = max(inicio_total, fim - timedelta(days=29))
            for status in ("POSTADO", "PREPOSTADO"):
                page = 0
                while True:
                    try:
                        data = self._get("/prepostagem/v2/prepostagens", {
                            "status": status,
                            "dataInicialCriacaoPrePostagem": ini.isoformat(),
                            "dataFinalCriacaoPrePostagem": fim.isoformat(),
                            "page": page, "size": 50,
                        })
                    except CorreiosError as e:
                        if "PPN-344" in str(e):  # "não existem pré-postagens" nesse período
                            break
                        raise
                    itens += data.get("itens") or []
                    if not (data.get("page") or {}).get("next") or page > 100:
                        break
                    page += 1
            fim = ini - timedelta(days=1)
        vistos = set()
        itens = [p for p in itens if p.get("codigoObjeto") and not (p["codigoObjeto"] in vistos
                                                                      or vistos.add(p["codigoObjeto"]))]
        return [_resumo_prepostagem(p) for p in itens if p.get("codigoObjeto")]


# ---------------- helpers ----------------
def _local(ev):
    end = (ev.get("unidade") or {}).get("endereco") or {}
    cidade, uf = end.get("cidade", ""), end.get("uf", "")
    return f"{cidade}/{uf}".strip("/")


def _resumo_objeto(obj):
    eventos = obj.get("eventos") or []
    if not eventos:
        return {"status": obj.get("mensagem", "Sem eventos ainda"), "data": None,
                "local": "", "entregue": False, "eventos": [], "previsto": obj.get("dtPrevista")}
    ult = eventos[0]  # a API devolve o mais recente primeiro
    return {
        "previsto": obj.get("dtPrevista"),  # data prevista de entrega informada pelos Correios
        "status": ult.get("descricao", ""),
        "data": ult.get("dtHrCriado"),
        "local": _local(ult),
        "uf_destino": (obj.get("enderecoDestinatario") or {}).get("uf", ""),
        "entregue": ult.get("codigo") in EVENTOS_ENTREGA and str(ult.get("tipo")).lstrip("0") == "1",
        "eventos": [{"data": e.get("dtHrCriado"), "descricao": e.get("descricao"),
                     "local": _local(e)} for e in eventos],
    }


def _br(v):
    v = (v or "").strip()
    if not v or v == "-":
        return None
    try:
        return float(v.replace(".", "").replace(",", ".")) if "," in v else float(v.replace(".", "")) \
            if v.count(".") and len(v.split(".")[-1]) == 3 else float(v)
    except ValueError:
        return None


def _parse_analitico(texto):
    """Lê o CSV do extrato analítico (seção de objetos: cabeçalho começa com 'CARTAO POSTAGEM')."""
    linhas = texto.splitlines()
    out, cab = [], None
    for l in linhas:
        cols = l.split(";")
        if cols and cols[0].strip().upper().startswith("CARTAO POSTAGEM"):
            cab = [c.strip().upper() for c in cols]
            continue
        if cab is None:
            continue
        if not l.strip():
            if out:
                break
            continue
        d = dict(zip(cab, cols))
        if not d.get("ETIQUETA"):
            continue
        out.append({
            "codigo": d["ETIQUETA"].strip().upper(),
            "postado_em": (d.get("DATA POSTAGEM") or "").strip() or None,
            "servico": (d.get("SERVICO") or "").strip() or None,
            "cep_destino": (d.get("CEP DESTINATARIO") or "").strip(),
            "peso_g": _br(d.get("PESO")),
            "valor": _br(d.get("VALOR LIQUIDO")),
            "valor_declarado": _br(d.get("VALOR DECLARADO")),
        })
    return out


def _parse_ajustes(texto):
    """Créditos, encargos, débitos e a totalização da fatura (o que faz a fatura diferir da soma dos fretes)."""
    try:
        texto = texto.encode("latin-1").decode("utf-8")  # o arquivo vem em UTF-8 apesar de declarar latin-1
    except Exception:
        pass
    linhas = [l for l in texto.splitlines() if l.strip()]
    itens, totais, secao = [], {}, None
    for l in linhas:
        c = [x.strip().strip('"').strip() for x in l.split(";")]
        cab = c[0].upper()
        if cab.startswith("DESCRICAO CREDITO"): secao = "Crédito"; continue
        if cab.startswith("DESCRICAO REMANESCENTE"): secao = "Crédito remanescente"; continue
        if cab.startswith("DESCRICAO DEBITO"): secao = "Débito"; continue
        if cab.startswith("DESCRICAO ENCARGO"): secao = "Encargo"; continue
        if cab.startswith("TOTALIZACAO FATURA"): secao = "totais"; continue
        if cab.startswith("TOTALIZACAO") or cab.startswith("CODIGO SERVICO") or cab.startswith("DESCRICAO;"):
            if secao != "totais": secao = None
            continue
        if secao == "totais" and len(c) >= 3:
            totais[c[0]] = _br(c[-1]) or 0
        elif secao and len(c) >= 2 and _br(c[-1]) is not None:
            itens.append({"tipo": secao, "descricao": c[0].rstrip(". "), "valor": _br(c[-1])})
    return {"itens": itens, "totais": totais}


def _item_declaracao(i):
    """Item da declaração de conteúdo -> '6 x Ollie = 420,00' (formato que o painel lê nos relatórios e termos).
    Se o texto já vier nesse formato (itens digitados juntos no campo conteúdo), fica como está."""
    texto = i.get("conteudo", "").strip()
    if re.search(r"\d+\s*x\s*.+?=", texto):
        return texto
    try:
        q = int(float(str(i.get("quantidade") or "").replace(",", ".")))
    except ValueError:
        q = None
    try:
        v = float(str(i.get("valor") or "").replace(",", "."))
    except ValueError:
        v = None
    if not q:
        return texto
    return f"{q} x {texto}" + (f" = {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") if v is not None else "")


def _resumo_prepostagem(p):
    dest = p.get("destinatario") or {}
    end = dest.get("endereco") or {}
    rem_end = (p.get("remetente") or {}).get("endereco") or {}
    conteudo = "  ".join(_item_declaracao(i) for i in p.get("itensDeclaracaoConteudo") or [] if i.get("conteudo"))

    def pre(campo):  # medida aferida na agência, senão a informada
        return p.get(f"{campo}PreAfericao") or p.get(f"{campo}Informad{'o' if campo in ('peso', 'comprimento') else 'a'}")

    return {
        "codigo": p.get("codigoObjeto"),
        "destinatario": dest.get("nome"),
        "uf_destino": end.get("uf") or "",
        "cidade_destino": end.get("cidade") or end.get("localidade"),
        "servico": p.get("servico") or p.get("codigoServico"),
        "valor_frete": p.get("precoPrePostagem") or p.get("precoServico"),
        "data_postagem": p.get("dataHora"),
        "material": conteudo or None,
        "_status": p.get("descStatusAtual") or "",
        "valor_declarado": next((_br(a.get("valorDeclarado").replace(".", ",")) for a in p.get("listaServicoAdicional") or []
                                 if a.get("codigoServicoAdicional") == "019" and a.get("valorDeclarado")), None),
        # usados só para calcular o frete pela API de Preço
        "_servico": p.get("codigoServico"),
        "_cep_origem": rem_end.get("cep"),
        "_cep_destino": end.get("cep") or p.get("cepDestinoPreAfericao"),
        "_peso": pre("peso"), "_comp": pre("comprimento"), "_larg": pre("largura"), "_alt": pre("altura"),
    }


_DEMO_STATUS = [
    ("Objeto postado", False), ("Objeto em transferência - por favor aguarde", False),
    ("Objeto saiu para entrega ao destinatário", False), ("Objeto entregue ao destinatário", True),
    ("Objeto aguardando retirada no endereço indicado", False),
]
_DEMO_LOCAIS = ["São Paulo/SP", "Campinas/SP", "Belo Horizonte/MG", "Curitiba/PR", "Rio de Janeiro/RJ"]


def _demo_rastreio(codigo):
    rnd = random.Random(codigo)
    st, entregue = rnd.choice(_DEMO_STATUS)
    data = (datetime.now() - timedelta(hours=rnd.randint(1, 240))).isoformat(timespec="seconds")
    local = rnd.choice(_DEMO_LOCAIS)
    return {"status": st, "data": data, "local": local, "entregue": entregue,
            "uf_destino": local[-2:], "eventos": [{"data": data, "descricao": st, "local": local}]}


def _demo_faturas():
    hoje = date.today()
    out = []
    for i in range(3):
        fech = (hoje.replace(day=1) - timedelta(days=30 * i))
        out.append({"fatura": str(880000 + i), "itemFatura": "001", "drFatura": "00072", "tipoDocumento": "RE",
                    "valor": round(1500 + 431.7 * (i + 1), 2), "valorEmAberto": "0" if i else "1931,70",
                    "status": "EM ABERTO" if i == 0 else "PAGA",
                    "dataFechamento": fech.isoformat(), "vencimento": (fech + timedelta(days=20)).isoformat(),
                    "dataPagamento": None if i == 0 else (fech + timedelta(days=18)).isoformat()})
    return out


def _demo_prepostagens():
    rnd = random.Random(date.today().isoformat())
    out = []
    for i in range(6):
        local = rnd.choice(_DEMO_LOCAIS)
        out.append({"codigo": f"QB{rnd.randint(10**8, 10**9 - 1)}BR", "destinatario": f"Loja {rnd.randint(100, 999)}",
                    "uf_destino": local[-2:], "cidade_destino": local[:-3], "servico": rnd.choice(["SEDEX", "PAC"]),
                    "valor_frete": round(rnd.uniform(18, 80), 2),
                    "data_postagem": (datetime.now() - timedelta(days=rnd.randint(0, 20))).isoformat(timespec="seconds"),
                    "material": rnd.choice(["Banner", "Display de balcão", "Folhetos", "Uniformes"])})
    return out
