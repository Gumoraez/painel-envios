"""Integração com a planilha do Feishu (Controle de estoque_Matriz).

atualizar_saida(con): para cada linha da aba de Saída com código de rastreio conhecido no painel,
grava o status dos Correios e a data de chegada; frete e data de envio só se estiverem vazios.
Só escreve o que mudou. Anotações manuais no STATUS (texto que não é dos Correios) são preservadas.
"""
import json
import time
import os
import re
import urllib.parse
import urllib.request

API = "https://open.feishu.cn/open-apis"
# colunas da aba Saída (A=0): G frete saída, H data envio, I data chegada, J rastreio, L status
COL_FRETE, COL_ENVIO, COL_CHEGADA, COL_CODIGO, COL_STATUS = 6, 7, 8, 9, 11


def configurado():
    return all(os.getenv(k) for k in ("FEISHU_APP_ID", "FEISHU_APP_SECRET", "FEISHU_LINK"))


def _req(method, url, body=None, token=None):
    h = {"Content-Type": "application/json; charset=utf-8"}
    if token:
        h["Authorization"] = "Bearer " + token
    dados = json.dumps(body).encode() if body is not None else None
    with urllib.request.urlopen(urllib.request.Request(url, data=dados, headers=h, method=method), timeout=60) as r:
        resp = json.loads(r.read())
    if resp.get("code"):
        raise RuntimeError(f"Feishu: {resp.get('code')} {resp.get('msg')}")
    return resp


_tok_cache = [None, 0.0]  # token do Feishu vale 2 h; reaproveita por até 90 min (cada pedido novo custa ~1 s)


def _token():
    if _tok_cache[0] and time.time() < _tok_cache[1]:
        return _tok_cache[0]
    r = _req("POST", API + "/auth/v3/tenant_access_token/internal",
             {"app_id": os.getenv("FEISHU_APP_ID"), "app_secret": os.getenv("FEISHU_APP_SECRET")})
    _tok_cache[:] = [r["tenant_access_token"], time.time() + min(int(r.get("expire", 7200)) - 600, 5400)]
    return _tok_cache[0]


def _planilha():
    m = re.search(r"/sheets/([A-Za-z0-9]+)", os.getenv("FEISHU_LINK", ""))
    if not m:
        raise RuntimeError("FEISHU_LINK não é um link de planilha (/sheets/...)")
    return m.group(1)


def _aba_saida(tok, planilha):
    abas = _req("GET", f"{API}/sheets/v3/spreadsheets/{planilha}/sheets/query", token=tok)["data"]["sheets"]
    for a in abas:
        if "saida" in a["title"].lower():
            return a["sheet_id"]
    raise RuntimeError("Aba de Saída não encontrada na planilha")


def _data_br(iso):
    return f"{iso[8:10]}/{iso[5:7]}/{iso[:4]}" if iso and len(iso) >= 10 else None


def atualizar_saida(con):
    """Retorna quantas células foram atualizadas."""
    if not configurado():
        return 0
    tok, planilha = _token(), _planilha()
    aba = _aba_saida(tok, planilha)
    q = urllib.parse.urlencode({"valueRenderOption": "FormattedValue", "dateTimeRenderOption": "FormattedString"})
    linhas = _req("GET", f"{API}/sheets/v2/spreadsheets/{planilha}/values/{aba}!A1:M5000?{q}",
                  token=tok)["data"]["valueRange"].get("values") or []
    envios = {r[0]: tuple(r) for r in con.execute(
        "SELECT codigo, eventos, ultima_data, entregue, valor_frete, postado_em FROM envios")}
    vazio = lambda v: v in (None, "")  # noqa: E731
    mudancas = []

    def gravar(n, col, valor):
        letra = chr(65 + col)
        mudancas.append({"range": f"{aba}!{letra}{n}:{letra}{n}", "values": [[valor]]})

    for n, r in enumerate(linhas, 1):
        r = list(r) + [None] * (13 - len(r))
        cod = str(r[COL_CODIGO] or "").strip().upper()
        e = envios.get(cod)
        if not e:
            continue
        _, eventos, ultima, entregue, frete, postado = e
        try:
            descricoes = [str(ev.get("descricao") or "").strip() for ev in json.loads(eventos or "[]")]
        except ValueError:
            descricoes = []
        status = descricoes[0] if descricoes else ""
        atual = str(r[COL_STATUS] or "").strip()
        # só troca status vazio ou um status anterior dos Correios deste mesmo objeto (preserva anotações)
        if status and atual != status and (not atual or atual in descricoes):
            gravar(n, COL_STATUS, status)
        if entregue and ultima and vazio(r[COL_CHEGADA]):
            gravar(n, COL_CHEGADA, _data_br(ultima))
        if vazio(r[COL_FRETE]) and frete:
            gravar(n, COL_FRETE, f"{frete:.2f}".replace(".", ","))
        if vazio(r[COL_ENVIO]) and postado:
            gravar(n, COL_ENVIO, _data_br(postado))

    for i in range(0, len(mudancas), 100):
        _req("POST", f"{API}/sheets/v2/spreadsheets/{planilha}/values_batch_update",
             {"valueRanges": mudancas[i:i + 100]}, token=tok)
    return len(mudancas)


# ---------------- entrada automática nas planilhas das regionais ----------------
# Quando um envio para uma regional é ENTREGUE, os itens dele (como estão na aba Saída da Matriz)
# são lançados na aba "entrada estoque" da planilha daquela regional. Cada envio é lançado uma vez só.
# Regionais: FEISHU_REGIONAIS="MT=<token>,DF=<token>,..."; só envios postados a partir de FEISHU_REGIONAIS_DESDE.
_ACENTOS = str.maketrans("ÁÀÂÃÉÊÍÓÔÕÚÇ", "AAAAEEIOOOUC")


def _chave(nome):
    return " ".join(str(nome or "").upper().split()).translate(_ACENTOS)


def regionais():
    out = {}
    for par in os.getenv("FEISHU_REGIONAIS", "").split(","):
        if "=" in par:
            uf, tok = par.split("=", 1)
            out[uf.strip().upper()] = tok.strip()
    return out


_abas_cache = {}  # planilha -> (horário, abas); a lista de abas quase nunca muda


def _abas(tok, planilha):
    c = _abas_cache.get(planilha)
    if c and time.time() - c[0] < 600:
        return c[1]
    abas = _req("GET", f"{API}/sheets/v3/spreadsheets/{planilha}/sheets/query", token=tok)["data"]["sheets"]
    _abas_cache[planilha] = (time.time(), abas)
    return abas


def _ler(tok, planilha, rng):
    q = urllib.parse.urlencode({"valueRenderOption": "FormattedValue", "dateTimeRenderOption": "FormattedString"})
    return _req("GET", f"{API}/sheets/v2/spreadsheets/{planilha}/values/{urllib.parse.quote(rng)}?{q}",
                token=tok)["data"]["valueRange"].get("values") or []


def _gravar(tok, planilha, ranges):
    _req("POST", f"{API}/sheets/v2/spreadsheets/{planilha}/values_batch_update",
         {"valueRanges": [{"range": r, "values": v} for r, v in ranges]}, token=tok)


def _itens_matriz(tok, matriz):
    """código de rastreio -> [(material, 物料, qtd)] conforme a aba Saída da Matriz."""
    itens = {}
    for r in _ler(tok, matriz, f"{_aba_saida(tok, matriz)}!A1:K5000"):
        r = list(r) + [None] * (11 - len(r))
        cod = str(r[COL_CODIGO] or "").strip().upper()
        if cod and r[2]:
            itens.setdefault(cod, []).append((str(r[2]).strip(), r[3], r[1]))
    return itens


def itens_saida_matriz():
    return _itens_matriz(_token(), _planilha()) if configurado() else {}


def _qtd(v):
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


def preparar_recebimentos(con):
    """Envios entregues para uma regional viram recebimentos PENDENTES de conferência no painel.
    Nada vai para a planilha da regional até alguém confirmar. Retorna [(codigo, uf, n_itens)] novos."""
    regs = regionais()
    if not configurado() or not regs:
        return []
    desde = os.getenv("FEISHU_REGIONAIS_DESDE", "2026-11-25")
    pendentes = con.execute(
        """SELECT codigo, uf_destino, ultima_data FROM envios
           WHERE entregue = 1 AND COALESCE(postado_em, data_postagem, criado_em) >= ?
             AND codigo NOT IN (SELECT codigo FROM recebimentos)
             AND codigo NOT IN (SELECT codigo FROM feishu_regional)""", (desde,)).fetchall()
    pendentes = [p for p in pendentes if (p[1] or "").upper() in regs]
    if not pendentes:
        return []
    tok = _token()
    itens = _itens_matriz(tok, _planilha())
    novos = []
    for codigo, uf, ultima in pendentes:
        lista = itens.get(codigo)
        if not lista:
            continue  # ainda não está na aba Saída da Matriz; tenta de novo na próxima rodada
        js = [{"material": m, "zh": zh or "", "enviada": _qtd(q), "qtd": _qtd(q)} for m, zh, q in lista]
        con.execute("""INSERT OR IGNORE INTO recebimentos (codigo, uf, itens, status, chegada, criado_em)
                       VALUES (?,?,?,'pendente',?,datetime('now','localtime'))""",
                    (codigo, uf.upper(), json.dumps(js, ensure_ascii=False), ultima))
        con.commit()
        novos.append((codigo, uf.upper(), len(js)))
    return novos


def lancar_na_regional(codigo, uf, itens, chegada, quem, info=None):
    """Grava os itens CONFIRMADOS de um recebimento na aba de entrada da planilha da regional."""
    planilha = regionais().get(uf.upper())
    if not planilha:
        raise RuntimeError(f"Regional {uf} sem planilha configurada")
    base = f"Recebido – conferido por {quem} no painel"
    for it in itens:
        it["status"] = base + (f" (enviado {it['enviada']:g}, recebido {it['qtd']:g})"
                               if it.get("enviada") is not None and it["qtd"] != it["enviada"] else "")
    return lancar_entrada(planilha, codigo, itens, _data_br(chegada), f"planilha {uf}", info=info)


def destinos():
    """Planilhas que podem receber entrada: {"MATRIZ": token, "MT": token, ...}."""
    out = {"MATRIZ": _planilha()} if configurado() else {}
    out.update(regionais())
    return out


def lancar_entrada(planilha, ref, itens, data_br, nome_destino="planilha", info=None):
    """Acrescenta itens no fim da aba de entrada. itens: [{"material", "zh", "qtd", "valor"?, "status"?}].
    ref vai na coluna NF/RASTREIO e impede lançar o mesmo documento duas vezes. Retorna nº de linhas."""
    tok = _token()
    aba = next(a for a in _abas(tok, planilha) if "entrada" in a["title"].lower())
    dados = _ler(tok, planilha, f"{aba['sheet_id']}!A1:K{aba['grid_properties']['row_count']}")
    if any(str(r[6] if len(r) > 6 else "").strip().upper() == ref.upper() or
           (len(ref) >= 13 and ref in str(r[6] if len(r) > 6 else "")) for r in dados):
        raise RuntimeError(f"{ref} já está lançado na entrada da {nome_destino}")
    nomes = {}
    for r in dados[1:]:
        if len(r) > 1 and r[1]:
            nomes.setdefault(_chave(r[1]), (str(r[1]).strip(), r[3] if len(r) > 3 else None))
    ult = max([i for i, r in enumerate(dados, 1) if len(r) > 1 and str(r[1] or "").strip()] or [1])
    # Nº: continua a sequência se a última linha estiver numerada; se a aba não numera, deixa em branco
    ult_a = str((dados[ult - 1][0] if dados[ult - 1] else "") or "").strip()
    prox = int(float(ult_a)) + 1 if re.fullmatch(r"\d+(\.0)?", ult_a) else None
    linhas = []
    for k, it in enumerate(itens):
        nome, categ = nomes.get(_chave(it["material"]), (it["material"], None))
        n = ult + 1 + k
        a_atual = dados[n - 1][0] if n <= len(dados) and dados[n - 1] else None
        qtd = it["qtd"]
        linhas.append([a_atual if a_atual not in (None, "") else (prox + k if prox else None), nome, it.get("zh") or None, categ,
                       int(qtd) if float(qtd).is_integer() else qtd, it.get("valor"), ref, data_br, None,
                       it.get("status")])
    if not linhas:
        return 0
    fim = ult + len(linhas)
    if fim > aba["grid_properties"]["row_count"]:
        _req("POST", f"{API}/sheets/v2/spreadsheets/{planilha}/dimension_range",
             {"dimension": {"sheetId": aba["sheet_id"], "majorDimension": "ROWS",
                            "length": fim - aba["grid_properties"]["row_count"] + 50}}, token=tok)
        _abas_cache.pop(planilha, None)
    _gravar(tok, planilha, [(f"{aba['sheet_id']}!A{ult + 1}:J{fim}", linhas)])
    if info is not None:  # onde foi gravado + coluna "Foto Termo de Recebimento" (se a aba tiver)
        cab = dados[0] if dados else []
        col = next((i for i, v in enumerate(cab) if "FOTO" in _chave(v)), None)
        info.update(planilha=planilha, sheet_id=aba["sheet_id"], ini=ult + 1, fim=fim,
                    col_foto=chr(65 + col) if col is not None and col >= 10 else None)
    return len(linhas)


def foto_na_celula(planilha, sheet_id, celula, dados, nome="foto.jpg"):
    """Coloca a imagem dentro da célula (igual a colar uma foto no Feishu)."""
    _req("POST", f"{API}/sheets/v2/spreadsheets/{planilha}/values_image",
         {"range": f"{sheet_id}!{celula}:{celula}", "image": list(dados), "name": nome}, token=_token())


def _foto_da_celula(v):
    """Coluna B (FOTO / IMAGEM/LINK): imagem colada -> {"token"}, link -> {"url"}, vazio -> None."""
    if isinstance(v, dict) and v.get("fileToken"):
        return {"token": v["fileToken"]}
    if isinstance(v, list):
        for seg in v:
            if isinstance(seg, dict) and seg.get("fileToken"):
                return {"token": seg["fileToken"]}
            if isinstance(seg, dict) and str(seg.get("link") or "").startswith("http"):
                return {"url": seg["link"]}
    if isinstance(v, str) and v.strip().startswith("http"):
        return {"url": v.strip()}
    return None


def _com_drive(foto):
    """Link do Google Drive -> guarda o id do arquivo para o painel mostrar a imagem."""
    if foto and foto.get("url"):
        m = re.search(r"drive\.google\.com/(?:file/d/|open\?id=|uc\?(?:[^#]*&)?id=)([A-Za-z0-9_-]{10,})", foto["url"])
        if m:
            foto["drive"] = m.group(1)
    return foto


def _valor(v):
    """'R$ 1.234,56' / '1,10' / 'R$2.25' / '4,000.00' -> float (ou None)."""
    t = re.sub(r"[^0-9,.]", "", str(v or ""))
    if not t or not re.search(r"\d", t):
        return None
    if "," in t and "." in t:
        dec = "," if t.rfind(",") > t.rfind(".") else "."
        t = t.replace("." if dec == "," else ",", "").replace(",", ".")
    elif "," in t:
        t = t.replace(".", "").replace(",", ".") if t.count(",") == 1 else t.replace(",", "")
    elif t.count(".") > 1 or re.fullmatch(r"\d{1,3}\.\d{3}", t):
        t = t.replace(".", "")
    try:
        x = float(t)
    except ValueError:
        return None
    return x if x > 0 else None


def valores_unitarios(planilha):
    """material -> último valor unitário preenchido na aba de entrada (coluna F)."""
    tok = _token()
    aba = next(a for a in _abas(tok, planilha) if "entrada" in a["title"].lower())
    out = {}
    for r in _ler(tok, planilha, f"{aba['sheet_id']}!B2:F{aba['grid_properties']['row_count']}"):
        if len(r) > 4 and r[0]:
            x = _valor(r[4])
            if x is not None:
                out[_chave(r[0])] = x
    return out


def _aba_estoque(tok, planilha):
    return next(a for a in _abas(tok, planilha) if a["title"].upper().startswith("ESTOQUE"))


def ler_estoque(planilha):
    """Lê a aba ESTOQUE (B foto, C material, D 物料, E categoria, G quantidade). Só linhas com material."""
    tok = _token()
    aba = _aba_estoque(tok, planilha)
    itens = []
    for n, r in enumerate(_ler(tok, planilha, f"{aba['sheet_id']}!B2:G{aba['grid_properties']['row_count']}"), 2):
        r = list(r) + [None] * (6 - len(r))
        nome = " ".join(str(r[1] or "").split())
        if not nome:
            continue
        try:
            qtd = float(str(r[5]).replace(",", "."))
        except (TypeError, ValueError):
            qtd = None
        itens.append({"material": nome, "zh": str(r[2] or "").strip(), "categoria": str(r[3] or "").strip(),
                      "qtd": qtd, "chave": _chave(nome), "foto": _com_drive(_foto_da_celula(r[0])), "linha": n})
    try:
        valores = valores_unitarios(planilha)
    except Exception as e:  # sem valor não impede de mostrar o estoque
        print("valor unitário não lido:", e)
        valores = {}
    for it in itens:
        it["valor"] = valores.get(it["chave"])
    return itens


def foto_produto(planilha, chave, dados, nome="foto.jpg"):
    """Põe a foto na coluna B da linha do material na aba ESTOQUE. Procura a linha de novo na hora
    (a lista de materiais é por fórmula e pode ter mudado). Retorna a linha usada."""
    tok = _token()
    aba = _aba_estoque(tok, planilha)
    for n, r in enumerate(_ler(tok, planilha, f"{aba['sheet_id']}!C2:C{aba['grid_properties']['row_count']}"), 2):
        if r and _chave(r[0]) == chave:
            foto_na_celula(planilha, aba["sheet_id"], f"B{n}", dados, nome)
            return n
    raise RuntimeError("Material não encontrado na aba de estoque")


def baixar_drive(file_id, tamanho=1600):
    """Imagem de um arquivo público do Google Drive (pela miniatura do próprio Drive)."""
    req = urllib.request.Request(f"https://drive.google.com/thumbnail?id={urllib.parse.quote(file_id)}&sz=w{tamanho}",
                                 headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def baixar_midia(file_token):
    """Bytes de uma imagem colada numa célula do Feishu."""
    req = urllib.request.Request(f"{API}/drive/v1/medias/{urllib.parse.quote(file_token)}/download",
                                 headers={"Authorization": "Bearer " + _token()})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


# ---------------- saída de material das regionais (para lojas, tutores etc.) ----------------
# Aba "Saida Estoque-出库" das regionais: A Nº, B MATERIAL, C 物料, D QUANTIDADE, E DATA ENVIO,
# F Código de rastreio, G FILIAL/LOJA, H STATUS. Cada saída do painel leva a marca [SR-n] no STATUS.
def _aba_saida_regional(tok, planilha):
    for a in _abas(tok, planilha):
        if "SAIDA" in _chave(a["title"]):
            return a
    raise RuntimeError("Aba de Saída não encontrada na planilha")


def lancar_saida(planilha, ref, itens, data_br, rastreio, destino, status):
    """Acrescenta os itens no fim da aba de saída. Retorna (sheet_id, primeira_linha, última_linha)."""
    tok = _token()
    aba = _aba_saida_regional(tok, planilha)
    dados = _ler(tok, planilha, f"{aba['sheet_id']}!A1:H{aba['grid_properties']['row_count']}")
    marca = f"[{ref}]"
    if any(marca in str(r[7] if len(r) > 7 else "") for r in dados):
        raise RuntimeError(f"{ref} já está lançado na saída")
    ult = max([i for i, r in enumerate(dados, 1) if len(r) > 1 and str(r[1] or "").strip()] or [1])
    ult_a = str((dados[ult - 1][0] if dados[ult - 1] else "") or "").strip()
    prox = int(float(ult_a)) + 1 if re.fullmatch(r"\d+(\.0)?", ult_a) else None
    linhas = []
    for k, it in enumerate(itens):
        q = it["qtd"]
        linhas.append([prox + k if prox else None, it["material"], it.get("zh") or None,
                       int(q) if float(q).is_integer() else q, data_br, rastreio or None, destino or None,
                       f"{status} {marca}"])
    fim = ult + len(linhas)
    if fim > aba["grid_properties"]["row_count"]:
        _req("POST", f"{API}/sheets/v2/spreadsheets/{planilha}/dimension_range",
             {"dimension": {"sheetId": aba["sheet_id"], "majorDimension": "ROWS",
                            "length": fim - aba["grid_properties"]["row_count"] + 50}}, token=tok)
        _abas_cache.pop(planilha, None)
    _gravar(tok, planilha, [(f"{aba['sheet_id']}!A{ult + 1}:H{fim}", linhas)])
    return aba["sheet_id"], ult + 1, fim


def _linhas_da_saida(tok, planilha, sheet_id, ini, fim, ref):
    """Confere que as linhas ainda são desta saída (alguém pode ter mexido na planilha)."""
    dados = _ler(tok, planilha, f"{sheet_id}!A{ini}:H{fim}")
    marca = f"[{ref}]"
    if len(dados) != fim - ini + 1 or not all(len(r) > 7 and marca in str(r[7] or "") for r in dados):
        raise RuntimeError(f"As linhas da {ref} foram mexidas na planilha. Ajuste direto no Feishu.")
    return dados


def status_saida(planilha, sheet_id, ini, fim, ref, status):
    tok = _token()
    _linhas_da_saida(tok, planilha, sheet_id, ini, fim, ref)
    _gravar(tok, planilha, [(f"{sheet_id}!H{ini}:H{fim}", [[f"{status} [{ref}]"]] * (fim - ini + 1))])


def limpar_saida(planilha, sheet_id, ini, fim, ref):
    """Cancela: apaga o conteúdo (B a H) das linhas desta saída. Retorna o que estava lá (backup)."""
    tok = _token()
    antes = _linhas_da_saida(tok, planilha, sheet_id, ini, fim, ref)
    _gravar(tok, planilha, [(f"{sheet_id}!B{ini}:H{fim}", [[None] * 7] * (fim - ini + 1))])
    return antes


# ---------------- renomear material (entrada + saída da mesma planilha) ----------------
def _abas_nome(tok, planilha, eh_matriz):
    """(aba de entrada, aba de saída, coluna do material na saída)."""
    abas = _abas(tok, planilha)
    ent = next(a for a in abas if "entrada" in a["title"].lower())
    if eh_matriz:
        sid = _aba_saida(tok, planilha)
        sai = next(a for a in abas if a["sheet_id"] == sid)
        return ent, sai, "C"
    return ent, _aba_saida_regional(tok, planilha), "B"


def fotos_estoque_raw(planilha):
    """[(linha, chave do material, célula de foto crua)] da aba ESTOQUE."""
    tok = _token()
    aba = _aba_estoque(tok, planilha)
    out = []
    for n, r in enumerate(_ler(tok, planilha, f"{aba['sheet_id']}!B2:C{aba['grid_properties']['row_count']}"), 2):
        r = list(r) + [None, None]
        out.append((n, _chave(r[1]) if r[1] else "", r[0]))
    return aba["sheet_id"], out


def renomear_material(planilha, eh_matriz, chave, novo):
    """Troca o nome do material em todas as linhas da entrada e da saída. Retorna [(range, valor_antigo)]."""
    tok = _token()
    ent, sai, col = _abas_nome(tok, planilha, eh_matriz)
    trocas = []
    for aba, c in ((ent, "B"), (sai, col)):
        for n, r in enumerate(_ler(tok, planilha, f"{aba['sheet_id']}!{c}1:{c}{aba['grid_properties']['row_count']}"), 1):
            if n > 1 and r and r[0] and _chave(r[0]) == chave:
                trocas.append((f"{aba['sheet_id']}!{c}{n}:{c}{n}", r[0]))
    for i in range(0, len(trocas), 100):
        _gravar(tok, planilha, [(rg, [[novo]]) for rg, _ in trocas[i:i + 100]])
    return trocas


def desfazer_renomear(planilha, trocas):
    tok = _token()
    for i in range(0, len(trocas), 100):
        _gravar(tok, planilha, [(rg, [[v]]) for rg, v in trocas[i:i + 100]])


def realinhar_fotos(planilha, antes, chave_velha, chave_nova, ate_linha=0):
    """A lista da aba ESTOQUE é por fórmula: se a ordem mudou, põe cada foto de volta ao lado do seu material.
    antes = {chave: célula de foto crua} tirado antes da troca. Retorna quantas células foram corrigidas."""
    esperado = dict(antes)
    velha = esperado.pop(chave_velha, None)
    if esperado.get(chave_nova) in (None, "") and velha not in (None, ""):
        esperado[chave_nova] = velha  # material novo herda a foto do antigo (se o destino não tinha)
    sid, linhas = fotos_estoque_raw(planilha)
    tok, corrigidas = _token(), 0
    for n, ch, atual in linhas:
        if not ch:  # linha que ficou vazia (dois nomes viraram um): tira a foto que sobrou
            if n <= ate_linha and atual not in (None, ""):
                _gravar(tok, planilha, [(f"{sid}!B{n}:B{n}", [[None]])])
                corrigidas += 1
            continue
        quer = esperado.get(ch)
        if json.dumps(atual, sort_keys=True, default=str) == json.dumps(quer, sort_keys=True, default=str):
            continue
        f = _foto_da_celula(quer)
        if f and f.get("token"):
            if (_foto_da_celula(atual) or {}).get("token") == f["token"]:
                continue
            foto_na_celula(planilha, sid, f"B{n}", baixar_midia(f["token"]), ch.replace(" ", "_")[:40] + ".jpg")
        else:
            _gravar(tok, planilha, [(f"{sid}!B{n}:B{n}", [[quer]])])
        corrigidas += 1
    return corrigidas
