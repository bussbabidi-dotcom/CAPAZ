# -*- coding: utf-8 -*-
"""
Ponte entre o CAPAZ e o motor de edição automática por IA do smart_album
(3D LUT adaptativa + reconhecimento de cena Places365 + fotometria dos rostos).
"""

import sys
from pathlib import Path

from PIL import Image

PASTA = Path(__file__).resolve().parent
SMART_ALBUM = PASTA.parent / "smart_album"


def _garantir_smart_album_no_path():
    sa_str = str(SMART_ALBUM)
    if sa_str not in sys.path:
        sys.path.append(sa_str)


def disponivel():
    """True quando os módulos e modelos de IA do smart_album estão acessíveis."""
    try:
        _garantir_smart_album_no_path()
        import ia_edicao  # noqa: E402
        import ia_modelos  # noqa: E402
        return ia_modelos.disponivel("edicao") and ia_edicao.luts_base() is not None
    except Exception:
        return False


def tem_edicao_ia_ativa(ed_ia):
    """True se houver LUT de IA, repertório ou ajuste de luz/cor ativo em `ed_ia`."""
    if not isinstance(ed_ia, dict):
        return False
    if float(ed_ia.get("ia_lut_forca") or 0) > 0 and ed_ia.get("ia_lut"):
        return True
    if float(ed_ia.get("rep_lut_forca") or 0) > 0 and ed_ia.get("rep_lut17_b64"):
        return True
    try:
        _garantir_smart_album_no_path()
        import recorte as sa_recorte  # noqa: E402
        return bool(sa_recorte.tem_ajuste_luz_cor(ed_ia))
    except Exception:
        return False


def _converter_rosto_capaz(rosto_capaz, img_size):
    """Converte o dict de rosto do CAPAZ (px) para o formato normalizado 0..1 do smart_album."""
    if not isinstance(rosto_capaz, dict):
        return None
    w_img, h_img = max(1, int(img_size[0])), max(1, int(img_size[1]))
    try:
        rx = float(rosto_capaz.get("x", 0))
        ry = float(rosto_capaz.get("y", 0))
        rw = float(rosto_capaz.get("w", 0))
        rh = float(rosto_capaz.get("h", 0))
        cx = float(rosto_capaz.get("cx", rx + rw / 2.0))
        cy = ry + rh / 2.0
        if rw <= 0 or rh <= 0:
            return None
        r_norm = {
            "cx": max(0.0, min(1.0, cx / w_img)),
            "cy": max(0.0, min(1.0, cy / h_img)),
            "w": max(0.01, min(1.0, rw / w_img)),
            "h": max(0.01, min(1.0, rh / h_img)),
        }
        return {"qtd": 1, "cx": r_norm["cx"], "cy": r_norm["cy"], "h": r_norm["h"], "rostos": [r_norm]}
    except Exception:
        return None


def calcular_auto_ia(img_pil, nivel="medio", rosto_capaz=None):
    """
    Calcula a edição automática por IA (3D LUT + cena + luz do rosto) para uma foto.
    Retorna {"edicao", "cena_texto", "nivel", "resumo"}.
    """
    _garantir_smart_album_no_path()
    import ia_cena  # noqa: E402
    import ia_edicao  # noqa: E402
    import recorte as sa_recorte  # noqa: E402

    miniatura = img_pil.convert("RGB")
    if max(miniatura.size) > 480:
        miniatura = miniatura.copy()
        miniatura.thumbnail((480, 480), Image.BILINEAR)

    rosto_norm = _converter_rosto_capaz(rosto_capaz, img_pil.size)
    pesos = ia_edicao.pesos_lut(miniatura)
    cena = ia_cena.reconhecer(miniatura, rosto_norm)
    ia_arg = {"pesos": pesos, "cena": cena, "rosto": rosto_norm} if pesos else None

    ed_smart = sa_recorte.calcular_ajuste_inteligente(
        miniatura, nivel=nivel, base_edicao={}, ia=ia_arg
    )
    luz_rosto_orig = ia_edicao.luminancia_rostos(miniatura, rosto_norm) if rosto_norm else None
    usou_repertorio = False
    try:
        import repertorio_edicao as rep  # noqa: E402
        if rep.existe():
            guia = rep.calcular_guia_repertorio(miniatura, nivel=nivel, rosto_norm=rosto_norm)
            if guia:
                for ch, delta in (guia.get("deltas") or {}).items():
                    atual = float(ed_smart.get(ch) or 0)
                    ed_smart[ch] = int(round(max(-100, min(100, atual + float(delta) * 0.5))))
                if guia.get("lut17_b64") and float(guia.get("lut_forca") or 0) > 0:
                    ed_smart["rep_lut17_b64"] = guia["lut17_b64"]
                    ed_smart["rep_lut_forca"] = guia["lut_forca"]
                usou_repertorio = True
    except Exception:
        pass

    # Trava rígida anti-excesso de exposição baseada na luminância real do rosto original
    if luz_rosto_orig is not None:
        niv_k = str(nivel or "medio").lower()
        if luz_rosto_orig >= 135.0:
            teto_lut = {"leve": 22, "medio": 38, "pesado": 58}.get(niv_k, 38)
            ed_smart["ia_lut_forca"] = min(int(ed_smart.get("ia_lut_forca") or 0), teto_lut)
            ed_smart["exposicao"] = min(int(ed_smart.get("exposicao") or 0), 0)
            ed_smart["brilho"] = min(int(ed_smart.get("brilho") or 0), 0)
            ed_smart["sombras"] = min(int(ed_smart.get("sombras") or 0), 10)
            ed_smart["realces"] = min(int(ed_smart.get("realces") or 0), -10)
        elif luz_rosto_orig >= 115.0:
            teto_lut = {"leve": 28, "medio": 48, "pesado": 70}.get(niv_k, 48)
            teto_exp = {"leve": 2, "medio": 4, "pesado": 7}.get(niv_k, 4)
            ed_smart["ia_lut_forca"] = min(int(ed_smart.get("ia_lut_forca") or 0), teto_lut)
            ed_smart["exposicao"] = min(int(ed_smart.get("exposicao") or 0), teto_exp)
            ed_smart["brilho"] = min(int(ed_smart.get("brilho") or 0), 2)
            ed_smart["sombras"] = min(int(ed_smart.get("sombras") or 0), 14)
            ed_smart["realces"] = min(int(ed_smart.get("realces") or 0), -10)
        else:
            teto_exp = min(16, int(round((136.0 - luz_rosto_orig) * 0.35)))
            ed_smart["exposicao"] = min(int(ed_smart.get("exposicao") or 0), teto_exp)
            ed_smart["realces"] = min(int(ed_smart.get("realces") or 0), -10)
        ed_smart["temperatura"] = max(-8, min(8, int(ed_smart.get("temperatura") or 0)))
        ed_smart["matiz"] = max(-6, min(6, int(ed_smart.get("matiz") or 0)))
        ed_smart["saturacao"] = max(-6, min(10, int(ed_smart.get("saturacao") or 0)))

    cena_texto = ia_cena.texto_curto(cena) or "Cena geral"
    forca = int(round(float(ed_smart.get("ia_lut_forca") or 0)))
    exp = int(round(float(ed_smart.get("exposicao") or 0)))
    somb = int(round(float(ed_smart.get("sombras") or 0)))
    realc = int(round(float(ed_smart.get("realces") or 0)))
    resumo = f"{cena_texto} · IA {forca}% · Exp {exp:+d} · Somb {somb:+d} · Realc {realc:+d}"
    if luz_rosto_orig is not None:
        resumo += f" · Rosto {int(round(luz_rosto_orig))}"
    if usou_repertorio:
        resumo += " · Repertório"
    return {
        "edicao": ed_smart,
        "cena_texto": cena_texto,
        "nivel": str(nivel),
        "resumo": resumo,
    }


def proteger_cor_pele(img_orig, img_editada, forca_cor=0.78, forca_luz_alta=0.65):
    """Preserva o tom natural da pele (A/B em LAB) e evita clareamento excessivo da pele já bem exposta."""
    import cv2
    import numpy as np

    orig_u8 = np.asarray(img_orig.convert("RGB"), dtype=np.uint8)
    edit_u8 = np.asarray(img_editada.convert("RGB"), dtype=np.uint8)
    h, w = orig_u8.shape[:2]

    ycrcb = cv2.cvtColor(orig_u8, cv2.COLOR_RGB2YCrCb).astype(np.float32)
    peso_cr = np.clip(1.0 - np.abs(ycrcb[:, :, 1] - 152.0) / 30.0, 0.0, 1.0)
    peso_cb = np.clip(1.0 - np.abs(ycrcb[:, :, 2] - 106.0) / 30.0, 0.0, 1.0)
    mask = np.clip(peso_cr * peso_cb * 1.35, 0.0, 1.0)
    k = max(9, (min(h, w) // 60) | 1)
    mask = cv2.GaussianBlur(mask, (k, k), 0)

    lab_o = cv2.cvtColor(orig_u8.astype(np.float32) / 255.0, cv2.COLOR_RGB2LAB)
    lab_e = cv2.cvtColor(edit_u8.astype(np.float32) / 255.0, cv2.COLOR_RGB2LAB)

    m_cor = mask * float(forca_cor)
    lab_e[:, :, 1] = lab_e[:, :, 1] * (1.0 - m_cor) + lab_o[:, :, 1] * m_cor
    lab_e[:, :, 2] = lab_e[:, :, 2] * (1.0 - m_cor) + lab_o[:, :, 2] * m_cor

    # Impede clareamento excessivo onde a pele original já está bem exposta (L >= 50)
    l_orig = lab_o[:, :, 0]
    l_edit = lab_e[:, :, 0]
    ganho_l = np.maximum(0.0, l_edit - l_orig)
    m_luz = mask * np.clip((l_orig - 48.0) / 22.0, 0.0, 1.0) * float(forca_luz_alta)
    lab_e[:, :, 0] = np.clip(l_edit - ganho_l * m_luz, 0.0, 100.0)

    rgb_out = cv2.cvtColor(lab_e, cv2.COLOR_LAB2RGB)
    return Image.fromarray(np.clip(np.round(rgb_out * 255.0), 0, 255).astype(np.uint8), "RGB")


def aplicar_edicao_ia(img_pil, ed_ia):
    """Aplica a edição de IA (`ia_lut` + repertório + ajustes) com proteção da cor natural da pele."""
    if not tem_edicao_ia_ativa(ed_ia):
        return img_pil
    _garantir_smart_album_no_path()
    import recorte as sa_recorte  # noqa: E402

    rgb = img_pil.convert("RGB") if img_pil.mode != "RGB" else img_pil
    out = sa_recorte.aplicar_ajustes(rgb, ed_ia)
    if float(ed_ia.get("rep_lut_forca") or 0) > 0 and ed_ia.get("rep_lut17_b64"):
        try:
            import repertorio_edicao as rep  # noqa: E402
            lut17 = rep.decodificar_lut17_b64(ed_ia["rep_lut17_b64"])
            out = rep.aplicar_lut17(out, lut17, forca=float(ed_ia["rep_lut_forca"]))
        except Exception:
            pass
    return proteger_cor_pele(rgb, out)
