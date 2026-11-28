# -*- coding: utf-8 -*-
"""
"Jeito de capa": aprende com as capas prontas (pasta CAPAS) e com as escolhas feitas na tela das 7.

Cada foto vira uma "impressão" de 365 números do modelo de cena Places365 (o mesmo do smart_album),
calculada na foto em PRETO E BRANCO e já no recorte da capa — assim pesa o enquadramento, a pose e o
fundo, não a cor/edição. Comparando a impressão de uma candidata com as das capas prontas:
  - nota_capa: quanto ela se parece com as capas que já foram feitas (as 7 BOAS são as mais parecidas);
  - as 7 OUSADAS são as mais diferentes das boas, mas ainda perto de alguma capa já feita.
Toda troca de foto na tela das 7 é guardada (escolhas_capas.json: só números, nenhuma foto) e passa a
pesar na nota: a escolhida puxa para cima as parecidas, a que o CAPAZ tinha escolhido puxa para baixo.

Gerar/atualizar o perfil das capas (uma vez, ~4 min para 400 capas):
    python perfil_capas.py --gerar "D:\\ÁLBUNS COLAÇÃO 2025.2\\CAPAS"
"""

import argparse
import base64
import glob
import json
import os
import sys
import threading
import time
from pathlib import Path

import numpy as np
from PIL import Image, ImageOps

PASTA = Path(__file__).resolve().parent
MODELO = PASTA.parent / "smart_album" / "recursos" / "modelos_ia" / "places365_resnet18.onnx"
PERFIL_FILE = PASTA / "perfil_capas.npz"
ESCOLHAS_FILE = PASTA / "escolhas_capas.json"
CACHE_FILE = PASTA / "cache_cena_capas.json"
PASTA_CAPAS_PADRAO = r"D:\ÁLBUNS COLAÇÃO 2025.2\CAPAS"

LADO = 224
MEDIA = np.array([0.485, 0.456, 0.406], np.float32)
DESVIO = np.array([0.229, 0.224, 0.225], np.float32)
K_VIZINHOS = 7          # nota = média da semelhança com as 7 capas mais parecidas
REPETIDA = 0.97         # duas fotos com semelhança acima disto são a mesma pose (rajada)

_lock = threading.Lock()
_sessao = None
_perfil = None          # (matriz capas N x 365, mtime do arquivo)
_escolhas = None        # (pos, neg, mtime)
_cache = None
_cache_sujo = False


# ---------------------------------------------------------------- modelo
def disponivel():
    return MODELO.is_file()


def _modelo():
    global _sessao
    if _sessao is None:
        with _lock:
            if _sessao is None:
                import onnxruntime as ort
                opcoes = ort.SessionOptions()
                opcoes.intra_op_num_threads = 2
                _sessao = ort.InferenceSession(str(MODELO), opcoes, providers=["CPUExecutionProvider"])
    return _sessao


def impressao(img):
    """Foto (PIL) -> vetor 365 normalizado, em preto e branco (cor e edição não contam)."""
    cinza = img.convert("L").convert("RGB").resize((LADO, LADO), Image.BILINEAR)
    arr = (np.asarray(cinza, np.float32) / 255.0 - MEDIA) / DESVIO
    sess = _modelo()
    saida = sess.run(None, {sess.get_inputs()[0].name: arr.transpose(2, 0, 1)[None]})[0][0]
    v = saida - saida.mean()
    return (v / (np.linalg.norm(v) + 1e-9)).astype(np.float32)


def _codificar(v):
    return base64.b64encode(np.asarray(v, np.float16).tobytes()).decode("ascii")


def _decodificar(texto):
    v = np.frombuffer(base64.b64decode(texto), np.float16).astype(np.float32)
    return v / (np.linalg.norm(v) + 1e-9)


# ---------------------------------------------------------------- perfil das capas prontas
def _regiao_foto_da_capa(arq):
    img = Image.open(arq)
    img.draft("RGB", (1600, 1600))
    img = img.convert("RGB")
    W, H = img.size
    if W / float(H) > 1.5:  # capa aberta (verso + lombada + frente): a foto fica na metade da direita
        img = img.crop((int(W * 0.52), 0, W, H))
    return img


def gerar_perfil(pasta_capas=PASTA_CAPAS_PADRAO, aviso=print):
    arquivos = []
    for ext in ("jpg", "jpeg", "JPG", "JPEG"):
        arquivos += glob.glob(os.path.join(pasta_capas, "**", "*." + ext), recursive=True)
    arquivos = sorted({a for a in arquivos if not os.path.basename(a).startswith("#")})
    vetores, nomes = [], []
    for i, arq in enumerate(arquivos, 1):
        try:
            vetores.append(impressao(_regiao_foto_da_capa(arq)))
            nomes.append(os.path.relpath(arq, pasta_capas))
        except Exception as e:
            aviso(f"  pulei {os.path.basename(arq)}: {e}")
        if i % 50 == 0:
            aviso(f"  {i}/{len(arquivos)} capas lidas...")
    if not vetores:
        raise RuntimeError("Nenhuma capa JPG encontrada em " + str(pasta_capas))
    temp = PERFIL_FILE.with_name(PERFIL_FILE.stem + f".{os.getpid()}.tmp.npz")
    np.savez_compressed(temp, capas=np.array(vetores, np.float16), nomes=np.array(nomes),
                        pasta=np.array(str(pasta_capas)), quando=np.array(time.time()))
    os.replace(temp, PERFIL_FILE)
    aviso(f"PERFIL DAS CAPAS: {len(vetores)} capas de {pasta_capas} -> {PERFIL_FILE.name}")
    return len(vetores)


def _capas():
    global _perfil
    try:
        mt = PERFIL_FILE.stat().st_mtime_ns
    except OSError:
        return None
    if _perfil is None or _perfil[1] != mt:
        with np.load(PERFIL_FILE) as dados:
            m = dados["capas"].astype(np.float32)
        m /= np.linalg.norm(m, axis=1, keepdims=True) + 1e-9
        _perfil = (m, mt)
    return _perfil[0]


def tem_perfil():
    return disponivel() and PERFIL_FILE.is_file()


# ---------------------------------------------------------------- escolhas dela
def _ler_escolhas_brutas():
    try:
        dados = json.loads(ESCOLHAS_FILE.read_text(encoding="utf-8"))
        return dados if isinstance(dados, dict) else {}
    except Exception:
        return {}


def _escolhas_vetores():
    global _escolhas
    try:
        mt = ESCOLHAS_FILE.stat().st_mtime_ns
    except OSError:
        return None, None
    if _escolhas is None or _escolhas[2] != mt:
        pos, neg = [], []
        for reg in _ler_escolhas_brutas().values():
            try:
                pos.append(_decodificar(reg["pos"]))
                if reg.get("neg"):
                    neg.append(_decodificar(reg["neg"]))
            except Exception:
                pass
        _escolhas = (np.array(pos) if pos else None, np.array(neg) if neg else None, mt)
    return _escolhas[0], _escolhas[1]


def guardar_escolha(nome, tam, vetor_escolhida, vetor_rejeitada=None):
    """Guarda (só os números) a foto que ela escolheu e a que o CAPAZ tinha escolhido no lugar."""
    if vetor_escolhida is None:
        return
    with _lock:
        dados = _ler_escolhas_brutas()
        dados[f"{nome}|{tam}"] = {
            "pos": _codificar(vetor_escolhida),
            "neg": _codificar(vetor_rejeitada) if vetor_rejeitada is not None else None,
            "quando": time.strftime("%Y-%m-%d %H:%M"),
        }
        temp = ESCOLHAS_FILE.with_name(ESCOLHAS_FILE.name + f".{os.getpid()}.tmp")
        temp.write_text(json.dumps(dados, ensure_ascii=False), encoding="utf-8")
        os.replace(temp, ESCOLHAS_FILE)


def total_escolhas():
    return len(_ler_escolhas_brutas())


# ---------------------------------------------------------------- impressão das candidatas (com cache)
def _carregar_cache():
    global _cache
    if _cache is None:
        try:
            _cache = json.loads(CACHE_FILE.read_text(encoding="utf-8"))
            if not isinstance(_cache, dict):
                _cache = {}
        except Exception:
            _cache = {}
    return _cache


def salvar_cache():
    global _cache_sujo
    if not _cache_sujo or _cache is None:
        return
    with _lock:
        # Guarda só as 4000 mais recentes (cada uma ~1 KB)
        itens = list(_cache.items())[-4000:]
        temp = CACHE_FILE.with_name(CACHE_FILE.name + f".{os.getpid()}.tmp")
        temp.write_text(json.dumps(dict(itens), ensure_ascii=False), encoding="utf-8")
        os.replace(temp, CACHE_FILE)
        _cache_sujo = False


def chave_cena(caminho, caixa):
    try:
        st = os.stat(caminho)
        marca = f"{st.st_mtime_ns}|{st.st_size}"
    except OSError:
        marca = ""
    return f"{os.path.normcase(os.path.abspath(str(caminho)))}|{marca}|" + ",".join(str(int(c)) for c in caixa)


def impressao_cacheada(chave):
    texto = _carregar_cache().get(chave)
    return _decodificar(texto) if texto else None


def impressao_candidata(caminho, caixa, W, H, proxy=None, ler_original=None):
    """Impressão da foto já no recorte da capa (`caixa` em pixels da foto original W x H)."""
    global _cache_sujo
    chave = chave_cena(caminho, caixa)
    v = impressao_cacheada(chave)
    if v is not None:
        return v, chave
    fonte = proxy if proxy and os.path.isfile(proxy) else (ler_original(caminho) if ler_original else caminho)
    img = Image.open(fonte)
    img.draft("RGB", (1024, 1024))
    img = ImageOps.exif_transpose(img).convert("RGB")
    fx, fy = img.width / float(max(1, W)), img.height / float(max(1, H))
    l, t, r, b = caixa
    recorte = img.crop((max(0, int(l * fx)), max(0, int(t * fy)),
                        min(img.width, max(1, int(r * fx))), min(img.height, max(1, int(b * fy)))))
    v = impressao(recorte)
    with _lock:
        _carregar_cache()[chave] = _codificar(v)
        _cache_sujo = True
    return v, chave


# ---------------------------------------------------------------- notas
def notas(vetores):
    """Para cada impressão: (nota_capa, vizinha_mais_proxima) — semelhança média com as K capas mais
    parecidas (+ o gosto aprendido nas escolhas) e a semelhança com a capa mais parecida."""
    capas = _capas()
    if capas is None or not len(vetores):
        return [(0.0, 0.0)] * len(vetores)
    V = np.asarray(vetores, np.float32)
    S = V @ capas.T
    k = min(K_VIZINHOS, S.shape[1])
    topo = -np.sort(-S, axis=1)[:, :k]
    nota = topo.mean(axis=1)
    pos, neg = _escolhas_vetores()
    if pos is not None:
        peso = min(1.0, len(pos) / 30.0)  # vai valendo mais conforme ela escolhe
        kp = min(3, len(pos))
        gosto = -np.sort(-(V @ pos.T), axis=1)[:, :kp].mean(axis=1)
        if neg is not None:
            kn = min(3, len(neg))
            gosto = gosto - 0.5 * (-np.sort(-(V @ neg.T), axis=1)[:, :kn].mean(axis=1))
        nota = nota + 0.5 * peso * gosto
    return list(zip(nota.tolist(), topo[:, 0].tolist()))


def separar_boas_e_ousadas(avaliacoes, vetores, qtd=7):
    """
    `avaliacoes` (já na ordem técnica do CAPAZ) e as impressões delas (None = sem impressão).
    Devolve (boas, ousadas):
      - boas: aptas (1 pessoa, rosto, sem tremido) mais parecidas com as capas, pulando rajadas iguais;
      - ousadas: aptas fora das boas, perto de alguma capa já feita mas as mais DIFERENTES das boas.
    """
    idx_com = [i for i, v in enumerate(vetores) if v is not None]
    if not idx_com or _capas() is None:
        return list(avaliacoes[:qtd]), []

    def apta(a, exigente=True):
        ok = a.get("valida") and a.get("qtd_pessoas") == 1
        if exigente:
            ok = ok and not a.get("embacada") and a.get("orientacao_ideal")
        return bool(ok)

    aptas = [i for i in idx_com if apta(avaliacoes[i])]
    if len(aptas) < qtd * 2:
        aptas = [i for i in idx_com if apta(avaliacoes[i], exigente=False)]
    if not aptas:
        return list(avaliacoes[:qtd]), []

    V = np.array([vetores[i] for i in aptas], np.float32)
    nt = notas(V)
    nota_capa = np.array([n for n, _ in nt])
    vizinha = np.array([v for _, v in nt])
    # Mistura: 65% "parece capa" (posição entre as fotos deste aluno) + 35% nota técnica de hoje
    ordem_capa = nota_capa.argsort().argsort() / max(1, len(aptas) - 1)
    tecnica = np.array([float(avaliacoes[i].get("nota", 0)) / 100.0 for i in aptas])
    # Orientação preferida do tamanho (ex.: 20X20 = horizontal; vertical é aceita mas fica atrás)
    preferida = np.array([1.0 if avaliacoes[i].get("orientacao_preferida", avaliacoes[i].get("orientacao_ideal")) else 0.0
                          for i in aptas])
    pontos = 0.65 * ordem_capa + 0.35 * tecnica + 0.30 * preferida
    for pos_a, i in enumerate(aptas):
        pct = int(round(ordem_capa[pos_a] * 100))
        avaliacoes[i]["parece_capa"] = pct
        resumo = str(avaliacoes[i].get("resumo") or "").split(" · Jeito de capa")[0]
        avaliacoes[i]["resumo"] = f"{resumo} · Jeito de capa {pct}%"

    escolhidas_v, boas = [], []
    for j in np.argsort(-pontos):
        if len(boas) >= qtd:
            break
        if any(float(V[j] @ e) > REPETIDA for e in escolhidas_v):
            continue  # mesma pose da rajada
        boas.append(int(j))
        escolhidas_v.append(V[j])

    # Ousadas: das que sobraram, só as que estão perto de alguma capa (fora o quarto mais longe)
    resto = [j for j in range(len(aptas)) if j not in boas]
    if resto:
        corte = np.percentile(vizinha[resto], 25)
        resto = [j for j in resto if vizinha[j] >= corte] or resto
    ousadas = []
    while resto and len(ousadas) < qtd:
        base = np.array(escolhidas_v)
        dist = [1.0 - float(np.max(base @ V[j])) for j in resto]
        dmax = max(dist) or 1.0
        pont = [0.7 * (d / dmax) + 0.3 * ordem_capa[j] for d, j in zip(dist, resto)]
        melhor = resto[int(np.argmax(pont))]
        if max(float(e @ V[melhor]) for e in escolhidas_v) > REPETIDA:
            resto.remove(melhor)
            continue
        ousadas.append(melhor)
        escolhidas_v.append(V[melhor])
        resto.remove(melhor)

    lista_boas = [avaliacoes[aptas[j]] for j in boas]
    # Completa as boas com a ordem técnica se faltar (pastas pequenas)
    usados = {id(a) for a in lista_boas} | {id(avaliacoes[aptas[j]]) for j in ousadas}
    for a in avaliacoes:
        if len(lista_boas) >= qtd:
            break
        if id(a) not in usados:
            lista_boas.append(a)
            usados.add(id(a))
    for a in (avaliacoes[aptas[j]] for j in ousadas):
        a["ousada"] = True
    return lista_boas, [avaliacoes[aptas[j]] for j in ousadas]


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Gera o perfil das capas prontas para o CAPAZ.")
    ap.add_argument("--gerar", nargs="?", const=PASTA_CAPAS_PADRAO, help="pasta com as capas prontas (JPG)")
    args = ap.parse_args()
    if args.gerar:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        gerar_perfil(args.gerar)
    else:
        ap.print_help()
