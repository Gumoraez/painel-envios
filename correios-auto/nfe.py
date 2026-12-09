"""Leitura de XML de NF-e (nota fiscal eletrônica) para dar entrada de materiais no estoque."""
import re
import xml.etree.ElementTree as ET

NS = {"n": "http://www.portalfiscal.inf.br/nfe"}


class NotaInvalida(ValueError):
    pass


def _t(el, caminho):
    if el is None:
        return ""
    x = el.find(caminho, NS)
    return (x.text or "").strip() if x is not None and x.text else ""


def _f(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def nome_curto(xprod):
    """Sugestão de nome de planilha a partir da descrição longa do fornecedor."""
    s = " ".join(str(xprod or "").split())
    s = re.split(r"\s*[,-]\s*(?:para |utilizad|material\s*:|dimens)|\s+para (?:atividade|uso|exposi)|\s+utilizad",
                 s, maxsplit=1, flags=re.I)[0]
    s = s.strip(" ,.-")
    return (s or str(xprod or "")).upper()[:60].strip()


def ler(conteudo, ufs_regionais=()):
    """conteudo: bytes do XML. Retorna dict com cabeçalho e itens; NotaInvalida se não for NF-e."""
    try:
        raiz = ET.fromstring(conteudo)
    except ET.ParseError as e:
        raise NotaInvalida(f"XML inválido: {e}") from None
    inf = raiz.find(".//n:infNFe", NS)
    if inf is None:
        raise NotaInvalida("O arquivo não é uma NF-e (não tem infNFe).")
    chave = re.sub(r"\D", "", inf.get("Id") or "")
    if len(chave) != 44:
        raise NotaInvalida("NF-e sem chave de acesso válida.")
    ide, emit, dest = inf.find("n:ide", NS), inf.find("n:emit", NS), inf.find("n:dest", NS)
    obs = " ".join(_t(inf, "n:infAdic/n:infCpl").split())
    uf = None
    if ufs_regionais:
        achados = re.findall(r"\b(" + "|".join(map(re.escape, ufs_regionais)) + r")\b", re.sub(r"\S+@\S+", "", obs))
        uf = achados[-1] if achados else None
    itens = []
    for d in inf.findall("n:det", NS):
        p = d.find("n:prod", NS)
        itens.append({"n": int(d.get("nItem") or len(itens) + 1), "cprod": _t(p, "n:cProd"),
                      "xprod": " ".join(_t(p, "n:xProd").split()), "qtd": _f(_t(p, "n:qCom")),
                      "un": _t(p, "n:uCom"), "vun": _f(_t(p, "n:vUnCom")), "vtot": _f(_t(p, "n:vProd"))})
    if not itens:
        raise NotaInvalida("A NF-e não tem itens.")
    return {"chave": chave, "numero": _t(ide, "n:nNF"), "serie": _t(ide, "n:serie"),
            "emissao": _t(ide, "n:dhEmi") or _t(ide, "n:dEmi"), "natureza": _t(ide, "n:natOp"),
            "emitente": _t(emit, "n:xNome"), "cnpj_emit": _t(emit, "n:CNPJ") or _t(emit, "n:CPF"),
            "destinatario": _t(dest, "n:xNome"), "valor": _f(_t(inf, "n:total/n:ICMSTot/n:vNF")),
            "obs": obs, "uf_sugerida": uf, "itens": itens}
