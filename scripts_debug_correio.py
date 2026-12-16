import json
import re

import requests

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; monitor-pessoal-livros/1.0)"}

resultado = {}
sessao = requests.Session()

# 1) A página do catálogo do leiloeiro diretamente - confirma que o lote existe
url_catalogo = "https://www.veranunesleiloes.com.br/catalogo.asp?Num=67449&Srt=2&pag=2"
try:
    r = sessao.get(url_catalogo, headers=HEADERS, timeout=30)
    r.raise_for_status()
    html = r.text
    resultado["catalogo_status"] = r.status_code
    resultado["catalogo_len"] = len(html)
    idx = html.lower().find("correio braziliense")
    resultado["achou_correio_braziliense"] = idx != -1
    if idx != -1:
        resultado["trecho_correio"] = html[max(0, idx - 800):idx + 400]
    # pega qualquer link peca.asp pra achar o ID do lote
    lotes = re.findall(r'peca\.asp\?ID=(\d+)', html)
    resultado["ids_lotes_na_pagina"] = lotes[:20]
except Exception as e:
    resultado["erro_catalogo"] = str(e)

# 2) Busca o mesmo termo direto no agregador leiloesbr.com.br, sem filtro de
# categoria especifico mas com a categoria "Livros" conhecida boa, e tambem
# tenta achar o link real do lote via busca textual
BASE = "https://www.leiloesbr.com.br"
CAT_LIVROS_HEX = "4C6976726F73"
url_busca = f"{BASE}/busca_andamento.asp?pesquisa=Correio+Braziliense&op=2&v=126&tp=|{CAT_LIVROS_HEX}|&b=0&pag=1"
try:
    r2 = sessao.get(url_busca, headers=HEADERS, timeout=30)
    r2.raise_for_status()
    resultado["busca_livros_status"] = r2.status_code
    resultado["busca_livros_len"] = len(r2.text)
    resultado["achou_na_busca_livros"] = "correio braziliense" in r2.text.lower()
except Exception as e:
    resultado["erro_busca_livros"] = str(e)

with open("debug_correio_output.json", "w", encoding="utf-8") as f:
    json.dump(resultado, f, ensure_ascii=False, indent=2)

print(json.dumps(resultado, ensure_ascii=False, indent=2)[:3000])
