"""Roda no PC: vigia a pasta Downloads e manda cada XML de NF-e novo para o painel na nuvem.

Configuração no .env deste PC:
  PAINEL_URL=https://seu-painel.up.railway.app
  CHAVE_NOTAS=<a mesma chave configurada no servidor>
  PASTA_NFE=C:\\Users\\voce\\Downloads   (opcional; padrão = Downloads)
"""
import json
import os
import time
import urllib.parse

import requests
from dotenv import load_dotenv

AQUI = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(AQUI, ".env"))
URL = (os.getenv("PAINEL_URL") or "").rstrip("/")
CHAVE = os.getenv("CHAVE_NOTAS") or ""
PASTA = os.getenv("PASTA_NFE") or os.path.join(os.path.expanduser("~"), "Downloads")
ESTADO = os.path.join(AQUI, "notas_enviadas.json")  # arquivo -> mtime já enviado


def carregar():
    try:
        return json.load(open(ESTADO, encoding="utf-8"))
    except (OSError, ValueError):
        return {"inicio": time.time() - 3 * 86400, "enviados": {}}


def main():
    if not URL or not CHAVE:
        print("Configure PAINEL_URL e CHAVE_NOTAS no arquivo .env")
        return
    est = carregar()
    print(f"Vigiando {PASTA} e enviando XML de NF-e para {URL}  (feche a janela para parar)")
    while True:
        for nome in os.listdir(PASTA) if os.path.isdir(PASTA) else []:
            if not nome.lower().endswith(".xml"):
                continue
            p = os.path.join(PASTA, nome)
            try:
                mt = os.path.getmtime(p)
                if mt < est["inicio"] or est["enviados"].get(p) == mt or os.path.getsize(p) > 5 * 1024 * 1024:
                    continue
                with open(p, "rb") as fh:
                    r = requests.post(URL + "/api/notas", data=fh.read(), timeout=30,
                                      headers={"X-Chave": CHAVE, "X-Arquivo": urllib.parse.quote(nome),
                                               "Content-Type": "application/xml"})
                if r.status_code == 401:
                    print("Chave recusada pelo painel. Confira CHAVE_NOTAS.")
                    time.sleep(60)
                    continue
                r.raise_for_status()
                res = r.json()
                est["enviados"][p] = mt
                json.dump(est, open(ESTADO, "w", encoding="utf-8"))
                if res.get("status") == "nova":
                    print(f"{time.strftime('%H:%M')}  NF {res.get('numero')} enviada ({nome})")
            except (OSError, requests.RequestException) as e:
                print(f"{time.strftime('%H:%M')}  não consegui enviar {nome}: {e} (tento de novo)")
        time.sleep(30)


if __name__ == "__main__":
    main()
