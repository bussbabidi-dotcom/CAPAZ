# -*- coding: utf-8 -*-
"""
Miniaturas do Google Drive para o CAPAZ analisar TODAS as fotos do aluno sem baixar as fotos inteiras.

No G: (Google Drive para computador) ler qualquer pedaço de uma foto baixa o arquivo inteiro (6-8 MB, ~2-3 s).
O próprio Drive guarda uma miniatura de 1024 px de cada foto (~65 KB) e sabe a largura/altura original.
Aqui: lista a pasta do aluno pela API (com o login do Google já salvo pelo smart_album — nunca abre o
navegador), baixa as miniaturas em paralelo e grava cada uma como a "cópia leve" que o CAPAZ já usa
(`capaz_copias_leves`, apagada com 7 dias). A análise lê essas cópias; só as fotos escolhidas são baixadas
inteiras. Sem login, sem internet ou fora do G:, nada muda: o CAPAZ segue lendo as fotos como antes.
"""

import concurrent.futures
import io
import json
import os
import re
import sys
import threading
import urllib.parse
import urllib.request
from pathlib import Path

PASTA_SMART = Path(__file__).resolve().parent.parent / "smart_album"
URL_API = "https://www.googleapis.com/drive/v3/"
MIME_PASTA = "application/vnd.google-apps.folder"
TRABALHADORES = 16
LADO = 1024

_trava = threading.Lock()


def _token():
    """Token do login do Google salvo pelo smart_album (sem abrir navegador). None se não houver."""
    try:
        if str(PASTA_SMART) not in sys.path:
            sys.path.append(str(PASTA_SMART))
        import google_login
        if not google_login.disponivel():
            return None
        return google_login.token_acesso(interativo=False)
    except Exception:
        return None


def id_e_relativo(caminho):
    """G:\\.shortcut-targets-by-id\\<ID>\\<PASTA>\\a\\b -> (ID, ["a", "b"]); senão (None, None)."""
    partes = Path(str(caminho)).parts
    for i, p in enumerate(partes):
        if p.casefold() == ".shortcut-targets-by-id" and len(partes) > i + 2:
            return partes[i + 1], list(partes[i + 3:])
    return None, None


def disponivel_para(pasta):
    return id_e_relativo(pasta)[0] is not None


def _api(token, caminho, params):
    url = URL_API + caminho + "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(url, headers={"Authorization": "Bearer " + token})
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.load(r)


def _filhos(token, pasta_id):
    itens, pagina = [], None
    while True:
        params = {
            "q": f"'{pasta_id}' in parents and trashed = false",
            "fields": "nextPageToken,files(id,name,mimeType,size,thumbnailLink,imageMediaMetadata(width,height))",
            "pageSize": 1000, "supportsAllDrives": "true", "includeItemsFromAllDrives": "true",
        }
        if pagina:
            params["pageToken"] = pagina
        dados = _api(token, "files", params)
        itens += dados.get("files") or []
        pagina = dados.get("nextPageToken")
        if not pagina:
            return itens


def listar(pasta_local, token=None):
    """
    {caminho_local_normalizado: item da API} de todas as fotos da pasta (e subpastas) no Drive.
    Devolve {} se não der (sem login, fora do G:, sem internet).
    """
    raiz_id, rel = id_e_relativo(pasta_local)
    token = token or _token()
    if not raiz_id or not token:
        return {}
    try:
        pasta_id = raiz_id
        for nome in rel:  # desce até a subpasta pedida
            filho = next((f for f in _filhos(token, pasta_id)
                          if f["mimeType"] == MIME_PASTA and f["name"] == nome), None)
            if filho is None:
                return {}
            pasta_id = filho["id"]
        mapa = {}
        fila = [(pasta_id, Path(pasta_local))]
        while fila:
            pid, local = fila.pop()
            for f in _filhos(token, pid):
                if f["mimeType"] == MIME_PASTA:
                    fila.append((f["id"], local / f["name"]))
                elif f.get("thumbnailLink"):
                    mapa[os.path.normcase(os.path.abspath(str(local / f["name"])))] = f
        return mapa
    except Exception:
        return {}


def _baixar_miniatura(token, item):
    link = re.sub(r"=s\d+$", "", item["thumbnailLink"]) + f"=s{LADO}"
    req = urllib.request.Request(link, headers={"Authorization": "Bearer " + token})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def preparar(itens_stat, nome_proxy, aviso=None, token=None, pasta=None):
    """
    Para cada (arq, mtime_ns, fsize) sem cópia leve, baixa a miniatura do Drive e grava no caminho que
    `nome_proxy(arq, mtime_ns, fsize, W, H)` devolve. Devolve quantas fotos ficaram com cópia leve.
    `nome_proxy(...)` com W/H None só pergunta se já existe (devolve o caminho existente ou None).
    """
    from PIL import Image

    token = token or _token()
    if not token or not itens_stat:
        return 0
    mapa = listar(pasta or Path(str(itens_stat[0][0])).parent, token)
    if not mapa:
        return 0
    faltam, prontas = [], 0
    for arq, mtime_ns, fsize in itens_stat:
        if nome_proxy(arq, mtime_ns, fsize, None, None):
            prontas += 1
            continue
        item = mapa.get(os.path.normcase(os.path.abspath(str(arq))))
        if item:
            faltam.append((arq, mtime_ns, fsize, item))
    if not faltam:
        return prontas
    feitos = [0]

    def um(t):
        arq, mtime_ns, fsize, item = t
        try:
            dados = _baixar_miniatura(token, item)
            with Image.open(io.BytesIO(dados)) as im:
                tw, th = im.size
            meta = item.get("imageMediaMetadata") or {}
            a, b = int(meta.get("width") or 0), int(meta.get("height") or 0)
            if not a or not b:
                return False
            # A miniatura já vem "em pé"; a largura/altura do Drive são as do sensor: acerta pelo formato dela
            W, H = (max(a, b), min(a, b)) if tw >= th else (min(a, b), max(a, b))
            destino = Path(nome_proxy(arq, mtime_ns, fsize, W, H))
            destino.parent.mkdir(parents=True, exist_ok=True)
            temp = destino.with_name(destino.name + f".{os.getpid()}.{threading.get_ident()}.parcial")
            temp.write_bytes(dados)
            os.replace(temp, destino)
            return True
        except Exception:
            return False
        finally:
            with _trava:
                feitos[0] += 1
                if aviso and (feitos[0] % 25 == 0 or feitos[0] == len(faltam)):
                    aviso(feitos[0], len(faltam))

    with concurrent.futures.ThreadPoolExecutor(max_workers=TRABALHADORES) as ex:
        ok = sum(1 for r in ex.map(um, faltam) if r)
    return prontas + ok
