# -*- coding: utf-8 -*-
"""
Repertório de Edição por IA (CAPAZ):
  - Lê fotos exemplo em `CAPAZ/repertorio_edicao/`:
      * `boas/` (ou raiz): fotos já editadas/bonitas de referência.
      * `antes/` + `depois/` (mesmo nome): pares antes/depois para aprender 3D LUT 17x17x17.
  - Extrai APENAS informações numéricas (vetores de cena 365-D, fotometria, luz do rosto e 3D LUTs).
  - Criptografa e autentica tudo em memória (PBKDF2-HMAC-SHA256 + CTR + HMAC-SHA256)
    gravando apenas `CAPAZ/repertorio_edicao.enc` (zero imagens, zero nomes).
  - Permite limpar as fotos exemplo após gerar o `.enc`.
"""

import argparse
import base64
import hashlib
import hmac
import io
import os
import secrets
import sys
import zlib
from pathlib import Path

import numpy as np
from PIL import Image, ImageOps

PASTA = Path(__file__).resolve().parent
SMART_ALBUM = PASTA.parent / "smart_album"
PASTA_REPERTORIO = PASTA / "repertorio_edicao"
ARQUIVO_ENC = PASTA / "repertorio_edicao.enc"

MAGIC = b"CPZREP01"
CHAVE_MESTRA = b"CAPAZ-REPERTORIO-IA-2026-CHAVE-INTERNA-V1"
EXTENSOES = {".jpg", ".jpeg", ".png", ".tif", ".tiff"}
DIM_LUT = 17

_CACHE_MEM = None
_CACHE_MTIME = None


def _garantir_paths():
    for p in (PASTA, SMART_ALBUM):
        s = str(p)
        if s not in sys.path:
            sys.path.append(s)


def preparar_pasta_repertorio(pasta=PASTA_REPERTORIO):
    """Cria a estrutura de pastas do repertório e o LEIA-ME.txt."""
    pasta = Path(pasta)
    (pasta / "boas").mkdir(parents=True, exist_ok=True)
    (pasta / "antes").mkdir(parents=True, exist_ok=True)
    (pasta / "depois").mkdir(parents=True, exist_ok=True)
    leia = pasta / "LEIA-ME.txt"
    if not leia.is_file():
        leia.write_text(
            "REPERTÓRIO DE EDIÇÃO POR IA (CAPAZ)\n"
            "===================================\n\n"
            "1. Coloque fotos já editadas e bonitas (referência de cor/luz) na pasta:\n"
            "   boas\\\n\n"
            "2. (Opcional) Se quiser ensinar exatamente como transformar uma foto ruim em boa,\n"
            "   coloque a foto original em `antes\\` e a versão editada com o MESMO NOME em `depois\\`.\n\n"
            "3. No CAPAZ (aba Revisão e Recorte -> botão 'Auto IA' -> 'Treinar e Criptografar Repertório'),\n"
            "   o robô extrai apenas os números/LUTs para o arquivo `repertorio_edicao.enc`\n"
            "   e pode apagar as fotos daqui com segurança.\n",
            encoding="utf-8",
        )
    return pasta


def existe(arquivo_enc=ARQUIVO_ENC):
    return Path(arquivo_enc).is_file()


def _ctr_keystream(enc_key, nonce, length):
    out = bytearray()
    counter = 0
    while len(out) < length:
        blk = hashlib.sha256(enc_key + nonce + counter.to_bytes(4, "big")).digest()
        out.extend(blk)
        counter += 1
    return bytes(out[:length])


def _cifrar_dados(plaintext_bytes):
    salt = secrets.token_bytes(16)
    nonce = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", CHAVE_MESTRA, salt, 100_000, dklen=64)
    enc_key, mac_key = dk[:32], dk[32:]
    ks = _ctr_keystream(enc_key, nonce, len(plaintext_bytes))
    ct = bytes(a ^ b for a, b in zip(plaintext_bytes, ks))
    tag = hmac.new(mac_key, MAGIC + salt + nonce + ct, "sha256").digest()
    return MAGIC + salt + nonce + tag + ct


def _decifrar_dados(blob):
    min_len = len(MAGIC) + 16 + 16 + 32
    if len(blob) < min_len or blob[:len(MAGIC)] != MAGIC:
        raise ValueError("Arquivo de repertório inválido ou cabeçalho incorreto.")
    pos = len(MAGIC)
    salt = blob[pos:pos + 16]; pos += 16
    nonce = blob[pos:pos + 16]; pos += 16
    tag = blob[pos:pos + 32]; pos += 32
    ct = blob[pos:]
    dk = hashlib.pbkdf2_hmac("sha256", CHAVE_MESTRA, salt, 100_000, dklen=64)
    enc_key, mac_key = dk[:32], dk[32:]
    tag_esperada = hmac.new(mac_key, MAGIC + salt + nonce + ct, "sha256").digest()
    if not hmac.compare_digest(tag, tag_esperada):
        raise ValueError("Falha de autenticação HMAC: repertório corrompido ou adulterado.")
    ks = _ctr_keystream(enc_key, nonce, len(ct))
    return bytes(a ^ b for a, b in zip(ct, ks))


def _lut_identidade(dim=DIM_LUT):
    g = np.linspace(0.0, 255.0, dim, dtype=np.float32)
    b, gr, r = np.meshgrid(g, g, g, indexing="ij")
    return np.stack([r, gr, b], axis=-1)  # (dim, dim, dim, 3)


def _extrair_lut17_par(im_antes, im_depois, dim=DIM_LUT):
    """Aprende uma 3D LUT 17x17x17 (uint8) mapeando cores de `im_antes` -> `im_depois`."""
    a_small = im_antes.convert("RGB").resize((256, 256), Image.BILINEAR)
    d_small = im_depois.convert("RGB").resize((256, 256), Image.BILINEAR)
    arr_a = np.asarray(a_small, dtype=np.float32).reshape(-1, 3)
    arr_d = np.asarray(d_small, dtype=np.float32).reshape(-1, 3)

    passo = 255.0 / (dim - 1)
    idx = np.clip(np.round(arr_a / passo).astype(np.int32), 0, dim - 1)
    flat_idx = (idx[:, 2] * dim + idx[:, 1]) * dim + idx[:, 0]

    soma = np.zeros((dim ** 3, 3), dtype=np.float32)
    cont = np.zeros((dim ** 3,), dtype=np.float32)
    np.add.at(soma, flat_idx, arr_d)
    np.add.at(cont, flat_idx, 1.0)

    lut_id = _lut_identidade(dim).reshape(-1, 3)
    lut = lut_id.copy()
    mask = cont > 0
    # Mistura suave com identidade onde há poucos pixels
    peso = np.clip(cont[mask] / 6.0, 0.25, 1.0)[:, None]
    media = soma[mask] / cont[mask, None]
    lut[mask] = media * peso + lut_id[mask] * (1.0 - peso)
    lut = lut.reshape(dim, dim, dim, 3)

    # Difusão suave para preencher células vazias sem banding
    try:
        from scipy.ndimage import gaussian_filter
        delta = lut - lut_id.reshape(dim, dim, dim, 3)
        for c in range(3):
            delta[:, :, :, c] = gaussian_filter(delta[:, :, :, c], sigma=0.85, mode="nearest")
        lut = lut_id.reshape(dim, dim, dim, 3) + delta
    except Exception:
        pass
    return np.clip(np.round(lut), 0, 255).astype(np.uint8)


def _extrair_assinatura_foto(im_pil):
    """Retorna (vetor_cena_365, fotometria_9, luz_rosto)."""
    _garantir_paths()
    import ia_cena  # noqa: E402
    import ia_edicao  # noqa: E402
    import recorte as sa_recorte  # noqa: E402
    import recortar_fotos as rf  # noqa: E402

    mini = im_pil.convert("RGB")
    if max(mini.size) > 480:
        mini = mini.copy()
        mini.thumbnail((480, 480), Image.BILINEAR)

    probs = ia_cena.probabilidades(mini)
    if probs is None:
        v_cena = np.ones(365, dtype=np.float32) / np.sqrt(365.0)
    else:
        v = np.asarray(probs, dtype=np.float32)
        v_cena = v / (np.linalg.norm(v) + 1e-9)

    st = sa_recorte.analisar_fotometria_rapida(mini)
    foto_vec = np.array([
        st["lum_mediana"], st["lum_media"], st["lum_p10"], st["lum_p90"],
        st["alcance"], st["dp_lum"], st["desvio_quente"], st["desvio_matiz"], st["sat_media"],
    ], dtype=np.float32)

    rosto = rf.detectar_rosto(mini)
    luz_rosto = -1.0
    if isinstance(rosto, dict):
        w_m, h_m = mini.size
        r_norm = {
            "cx": float(rosto.get("cx", 0)) / max(1, w_m),
            "cy": (float(rosto.get("y", 0)) + float(rosto.get("h", 0)) / 2.0) / max(1, h_m),
            "w": float(rosto.get("w", 0)) / max(1, w_m),
            "h": float(rosto.get("h", 0)) / max(1, h_m),
        }
        lr = ia_edicao.luminancia_rostos(mini, {"rostos": [r_norm]})
        if lr is not None:
            luz_rosto = float(lr)
    return v_cena, foto_vec, luz_rosto


def _listar_imagens(pasta):
    if not pasta.is_dir():
        return []
    return sorted(
        f for f in pasta.iterdir()
        if f.is_file() and not f.name.startswith("._") and f.suffix.lower() in EXTENSOES
    )


def compilar_e_criptografar(pasta=PASTA_REPERTORIO, destino_enc=ARQUIVO_ENC, aviso=print, fontes_extras=None):
    """Extrai métricas numéricas das fotos exemplo e grava `repertorio_edicao.enc` autenticado."""
    pasta = Path(pasta)
    destino_enc = Path(destino_enc)

    arqs_boas = _listar_imagens(pasta / "boas") + _listar_imagens(pasta) + [Path(f) for f in (fontes_extras or [])]
    arqs_antes = _listar_imagens(pasta / "antes")
    mapa_depois = {f.stem.casefold(): f for f in _listar_imagens(pasta / "depois")}
    pares_arqs = [(a, mapa_depois[a.stem.casefold()]) for a in arqs_antes if a.stem.casefold() in mapa_depois]

    if not arqs_boas and not pares_arqs:
        raise RuntimeError(f"Nenhuma foto encontrada em {pasta}\\boas ou pares antes/depois.")

    boas_cenas, boas_fotos, boas_rostos = [], [], []
    for i, arq in enumerate(arqs_boas, 1):
        with Image.open(arq) as raw:
            im = ImageOps.exif_transpose(raw).convert("RGB")
            if im.width / float(max(1, im.height)) > 1.5:
                im = im.crop((int(im.width * 0.52), 0, im.width, im.height))
        vc, fv, lr = _extrair_assinatura_foto(im)
        boas_cenas.append(vc)
        boas_fotos.append(fv)
        boas_rostos.append(lr)
        if i % 10 == 0 or i == len(arqs_boas):
            aviso(f"  Boas: {i}/{len(arqs_boas)}")

    pares_cenas, pares_antes, pares_depois, pares_luts = [], [], [], []
    for i, (arq_a, arq_d) in enumerate(pares_arqs, 1):
        with Image.open(arq_a) as ra, Image.open(arq_d) as rd:
            im_a = ImageOps.exif_transpose(ra).convert("RGB")
            im_d = ImageOps.exif_transpose(rd).convert("RGB")
        vc_a, fv_a, _ = _extrair_assinatura_foto(im_a)
        _, fv_d, _ = _extrair_assinatura_foto(im_d)
        lut17 = _extrair_lut17_par(im_a, im_d)
        pares_cenas.append(vc_a)
        pares_antes.append(fv_a)
        pares_depois.append(fv_d)
        pares_luts.append(lut17)
        aviso(f"  Pares antes/depois: {i}/{len(pares_arqs)}")

    buf = io.BytesIO()
    np.savez(
        buf,
        boas_cenas=np.array(boas_cenas, np.float32) if boas_cenas else np.zeros((0, 365), np.float32),
        boas_fotos=np.array(boas_fotos, np.float32) if boas_fotos else np.zeros((0, 9), np.float32),
        boas_rostos=np.array(boas_rostos, np.float32) if boas_rostos else np.zeros((0,), np.float32),
        pares_cenas=np.array(pares_cenas, np.float32) if pares_cenas else np.zeros((0, 365), np.float32),
        pares_antes=np.array(pares_antes, np.float32) if pares_antes else np.zeros((0, 9), np.float32),
        pares_depois=np.array(pares_depois, np.float32) if pares_depois else np.zeros((0, 9), np.float32),
        pares_luts=np.array(pares_luts, np.uint8) if pares_luts else np.zeros((0, DIM_LUT, DIM_LUT, DIM_LUT, 3), np.uint8),
    )
    comprimido = zlib.compress(buf.getvalue(), level=9)
    blob = _cifrar_dados(comprimido)

    destino_enc.parent.mkdir(parents=True, exist_ok=True)
    temp = destino_enc.with_name(destino_enc.name + f".{os.getpid()}.tmp")
    temp.write_bytes(blob)
    os.replace(temp, destino_enc)

    return {
        "boas": len(boas_cenas),
        "pares": len(pares_cenas),
        "tamanho_kb": round(len(blob) / 1024.0, 1),
        "arquivo": str(destino_enc),
    }


def limpar_fotos_repertorio(pasta=PASTA_REPERTORIO):
    """Apaga apenas as imagens dentro de `repertorio_edicao/` (boas, antes, depois, raiz)."""
    pasta = Path(pasta)
    apagadas = 0
    for sub in (pasta, pasta / "boas", pasta / "antes", pasta / "depois"):
        for arq in _listar_imagens(sub):
            try:
                arq.unlink()
                apagadas += 1
            except OSError:
                pass
    return apagadas


def carregar_repertorio(arquivo_enc=ARQUIVO_ENC):
    """Carrega e autentica o repertório criptografado (com cache em RAM por mtime)."""
    global _CACHE_MEM, _CACHE_MTIME
    arq = Path(arquivo_enc)
    if not arq.is_file():
        return None
    mt = (str(arq), arq.stat().st_mtime_ns)
    if _CACHE_MEM is not None and _CACHE_MTIME == mt:
        return _CACHE_MEM

    plano = zlib.decompress(_decifrar_dados(arq.read_bytes()))
    with np.load(io.BytesIO(plano)) as d:
        dados = {k: d[k] for k in d.files}
    if arq == ARQUIVO_ENC:
        _CACHE_MEM = dados
        _CACHE_MTIME = mt
    return dados


def resumo_repertorio(arquivo_enc=ARQUIVO_ENC):
    arq = Path(arquivo_enc)
    if not arq.is_file():
        return {"ativo": False, "boas": 0, "pares": 0, "tamanho_kb": 0.0}
    try:
        d = carregar_repertorio(arq)
        return {
            "ativo": True,
            "boas": int(len(d["boas_cenas"])),
            "pares": int(len(d["pares_cenas"])),
            "tamanho_kb": round(arq.stat().st_size / 1024.0, 1),
        }
    except Exception:
        return {"ativo": False, "boas": 0, "pares": 0, "tamanho_kb": 0.0}


def aplicar_lut17(img_pil, lut17, forca=70.0):
    """Aplica 3D LUT 17x17x17 (uint8) por interpolação trilinear vetorizada."""
    forca_f = max(0.0, min(1.0, float(forca) / 100.0))
    if forca_f <= 0.0:
        return img_pil
    rgb = np.asarray(img_pil.convert("RGB"), dtype=np.float32)
    dim = lut17.shape[0]
    escala = (dim - 1) / 255.0
    coords = rgb * escala
    i0 = np.clip(np.floor(coords).astype(np.int32), 0, dim - 2)
    f = coords - i0
    r0, g0, b0 = i0[..., 0], i0[..., 1], i0[..., 2]
    fr, fg, fb = f[..., 0:1], f[..., 1:2], f[..., 2:3]

    lut_f = lut17.astype(np.float32)
    c000 = lut_f[b0, g0, r0]
    c100 = lut_f[b0, g0, r0 + 1]
    c010 = lut_f[b0, g0 + 1, r0]
    c110 = lut_f[b0, g0 + 1, r0 + 1]
    c001 = lut_f[b0 + 1, g0, r0]
    c101 = lut_f[b0 + 1, g0, r0 + 1]
    c011 = lut_f[b0 + 1, g0 + 1, r0]
    c111 = lut_f[b0 + 1, g0 + 1, r0 + 1]

    c00 = c000 * (1.0 - fr) + c100 * fr
    c10 = c010 * (1.0 - fr) + c110 * fr
    c01 = c001 * (1.0 - fr) + c101 * fr
    c11 = c011 * (1.0 - fr) + c111 * fr
    c0 = c00 * (1.0 - fg) + c10 * fg
    c1 = c01 * (1.0 - fg) + c11 * fg
    res = c0 * (1.0 - fb) + c1 * fb

    if forca_f < 1.0:
        res = res * forca_f + rgb * (1.0 - forca_f)
    return Image.fromarray(np.clip(np.round(res), 0, 255).astype(np.uint8), "RGB")


def codificar_lut17_b64(lut17):
    return base64.b64encode(zlib.compress(np.asarray(lut17, np.uint8).tobytes(), level=6)).decode("ascii")


def decodificar_lut17_b64(texto):
    raw = zlib.decompress(base64.b64decode(texto))
    return np.frombuffer(raw, dtype=np.uint8).reshape(DIM_LUT, DIM_LUT, DIM_LUT, 3)


def calcular_guia_repertorio(img_pil, nivel="medio", rosto_norm=None, arquivo_enc=ARQUIVO_ENC):
    """Compara `img_pil` com o repertório criptografado e devolve deltas + LUT opcional."""
    dados = carregar_repertorio(arquivo_enc)
    if not dados:
        return None
    _garantir_paths()
    import ia_cena  # noqa: E402
    import ia_edicao  # noqa: E402
    import recorte as sa_recorte  # noqa: E402

    mini = img_pil.convert("RGB")
    if max(mini.size) > 480:
        mini = mini.copy()
        mini.thumbnail((480, 480), Image.BILINEAR)

    probs = ia_cena.probabilidades(mini)
    v_cena = np.asarray(probs, dtype=np.float32) if probs is not None else np.ones(365, dtype=np.float32)
    v_cena = v_cena / (np.linalg.norm(v_cena) + 1e-9)
    st = sa_recorte.analisar_fotometria_rapida(mini)

    fator_n = {"leve": 0.45, "medio": 0.75, "pesado": 1.0}.get(str(nivel).lower(), 0.75)
    guia = {"deltas": {}, "lut17_b64": "", "lut_forca": 0.0}

    if len(dados["boas_cenas"]) > 0:
        sims = dados["boas_cenas"] @ v_cena
        k = min(5, len(sims))
        top_idx = np.argsort(-sims)[:k]
        w = np.maximum(0.05, sims[top_idx])
        w = w / w.sum()
        alvo_foto = (dados["boas_fotos"][top_idx] * w[:, None]).sum(axis=0)
        # alvo_foto: [lum_med, lum_avg, p10, p90, alcance, dp, quente, matiz, sat]
        erro_temp = float(alvo_foto[6]) - float(st["desvio_quente"])
        erro_matiz = float(alvo_foto[7]) - float(st["desvio_matiz"])
        erro_sat = float(alvo_foto[8]) - float(st["sat_media"])

        luz_rosto_atual = ia_edicao.luminancia_rostos(mini, rosto_norm) if rosto_norm else None
        rostos_ref = dados["boas_rostos"][top_idx]
        validos = rostos_ref > 0
        if luz_rosto_atual is not None and np.any(validos):
            alvo_rosto = float((rostos_ref[validos] * w[validos]).sum() / w[validos].sum())
            exp_d = max(-10.0, min(12.0, (alvo_rosto - luz_rosto_atual) * 0.35)) * fator_n
            if luz_rosto_atual >= 140.0:
                exp_d = min(exp_d, 0.0)
        else:
            erro_lum = float(alvo_foto[0]) - float(st["lum_mediana"])
            exp_d = max(-10.0, min(12.0, erro_lum * 0.25)) * fator_n
        if float(st["frac_estouradas"]) > 0.03:
            exp_d = min(exp_d, 4.0)
        guia["deltas"] = {
            "exposicao": round(exp_d, 1),
            "temperatura": round(max(-16.0, min(18.0, erro_temp * 0.45)) * fator_n, 1),
            "matiz": round(max(-12.0, min(12.0, erro_matiz * 0.35)) * fator_n, 1),
            "vibracao": round(max(-10.0, min(22.0, erro_sat * 65.0)) * fator_n, 1),
        }

    if len(dados["pares_cenas"]) > 0:
        sims_p = dados["pares_cenas"] @ v_cena
        k_p = min(3, len(sims_p))
        top_p = np.argsort(-sims_p)[:k_p]
        wp = np.maximum(0.05, sims_p[top_p])
        wp = wp / wp.sum()
        lut_comb = np.zeros((DIM_LUT, DIM_LUT, DIM_LUT, 3), dtype=np.float32)
        for peso, idx_p in zip(wp, top_p):
            lut_comb += dados["pares_luts"][idx_p].astype(np.float32) * float(peso)
        lut_u8 = np.clip(np.round(lut_comb), 0, 255).astype(np.uint8)
        guia["lut17_b64"] = codificar_lut17_b64(lut_u8)
        guia["lut_forca"] = round(55.0 * fator_n, 1)

    return guia


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Repertório de edição por IA criptografado (CAPAZ)")
    ap.add_argument("--preparar", action="store_true", help="Cria a pasta repertorio_edicao/")
    ap.add_argument("--compilar", action="store_true", help="Extrai números e gera repertorio_edicao.enc")
    ap.add_argument("--limpar", action="store_true", help="Apaga as fotos exemplo após compilar")
    args = ap.parse_args()
    if args.preparar:
        p = preparar_pasta_repertorio()
        print("Pasta pronta:", p)
    elif args.compilar:
        res = compilar_e_criptografar()
        print("Repertório criptografado:", res)
        if args.limpar:
            apag = limpar_fotos_repertorio()
            print("Fotos removidas:", apag)
    else:
        ap.print_help()
