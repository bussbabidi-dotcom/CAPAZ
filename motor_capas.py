# -*- coding: utf-8 -*-
"""
Motor de capas pelo PhotoCraft (principal) — o Photoshop fica de reserva ("rodízio").

Este módulo faz o mesmo que o JSX do AUTOMAÇAO-PASTA.py, passo a passo, mas pelo
photocraft.Sessao (um "photocraft-cli serve" aberto). Cada função tem o nome da função
do JSX em português (processar_prime_book, alterar_nome_principal, ativar_brasao...).

O que o PhotoCraft ainda não faz igual ao Photoshop levanta NaoSuportado(motivo):
quem chamou então refaz a capa no Photoshop.

    gerar_capa(job, sessao, documento)      uma capa já num molde aberto
    GERENCIADOR.executar(job)               abre (ou reaproveita) o molde, faz a capa, volta o molde ao início
    encerrar_tudo()                         fecha o PhotoCraft e apaga o temporário (também roda no atexit)

Os arquivos do job (molde, fotos, saídas) precisam estar em pastas que a sessão pode ler/gravar:
o AUTOMAÇAO-PASTA.py copia fotos e saídas para a pasta de trabalho do GERENCIADOR.
"""

import atexit
import os
import re
import shutil
import sys
import tempfile
import threading
import unicodedata
from contextlib import contextmanager
from pathlib import Path

_PASTA_SMART = Path(__file__).resolve().parent.parent / "smart_album"
if str(_PASTA_SMART) not in sys.path:
    sys.path.append(str(_PASTA_SMART))

import photocraft  # noqa: E402
from photocraft import ErroPhotoCraft, PhotoCraftAusente  # noqa: E402,F401


class NaoSuportado(Exception):
    """O PhotoCraft (ou este porte) não faz isso igual ao Photoshop: usar o Photoshop."""


GRUPOS_BRASAO = ("ABC", "DEF", "GHJ", "MNOP", "RST")

MODELOS_PRIME_BOOK = ("PRIME BOOK 30X20", "STUDIO DAY MOSCOU 30X20", "MOSCOU 30X20")
MODELOS_BERLIM_24 = ("STUDIO DAY BERLIM 24X34", "PACOTE BERLIM 24X34", "DIAMOND BOOK 24X34")

# Cores de reserva por curso (a mesma tabela do JSX, usada só se o job não trouxer o RGB).
PRESETS_COR = {
    "ARQ": (58, 32, 75), "DIREITO": (105, 0, 0), "ADM": (180, 130, 20), "ADS": (30, 60, 120),
    "ENF": (0, 110, 70), "PSI": (90, 40, 120), "MEDICINA": (0, 100, 40), "PED": (180, 100, 20),
    "ODONTO": (0, 120, 130), "NUTRI": (40, 130, 40), "FISIO": (0, 120, 140), "FARM": (0, 100, 80),
    "BIOMED": (0, 90, 90), "ENG CIV": (180, 90, 20), "ENG MEC": (70, 70, 70),
    "ENG ELET": (200, 160, 0), "ENG PROD": (40, 80, 120), "ENG AMB": (40, 120, 40),
    "CIEN COMP": (20, 50, 120), "TI": (20, 50, 110), "SI": (30, 70, 120), "RH": (140, 80, 20),
    "PUBLI": (160, 30, 90), "ED FIS": (0, 100, 60), "MED VET": (0, 90, 50), "SS": (140, 60, 20),
    "CCONT": (80, 80, 80),
}

# O PhotoCraft guarda 50 passos de histórico; passou disso, o "voltar ao início" não vale.
LIMITE_HISTORICO = 50


# ---------------------------------------------------------------- árvore de camadas

def _nome(texto):
    return unicodedata.normalize("NFC", str(texto if texto is not None else "")).strip()


def percorrer(filhos):
    """Camadas em profundidade, de cima para baixo (a mesma ordem do JSX)."""
    for c in filhos or []:
        yield c
        yield from percorrer(c.get("children"))


def buscar_recursivo(filhos, nome):
    alvo = _nome(nome)
    return [c for c in percorrer(filhos) if _nome(c.get("name")) == alvo]


def _pais(arvore):
    """{id da camada: nó do pai (None = raiz)}"""
    mapa = {}

    def andar(lista, pai):
        for c in lista or []:
            mapa[c["id"]] = pai
            andar(c.get("children"), c)

    andar(arvore, None)
    return mapa


def _filhos(no, arvore):
    return arvore if no is None else (no.get("children") or [])


def encontrar_caminho(arvore, caminho):
    """encontrarCaminho do JSX: cada nome é procurado (em profundidade) dentro do anterior."""
    atual = None
    for nome in caminho:
        achados = buscar_recursivo(_filhos(atual, arvore), nome)
        if not achados:
            raise NaoSuportado("camada/grupo não encontrado no molde: " + " > ".join(caminho))
        atual = achados[0]
    return atual


def limpar_tamanho_do_nome(texto):
    """limparTamanhoDoNomeJSX: tira '30X20', '24X34'... do fim/meio do nome."""
    if not texto:
        return ""
    limpo = re.sub(r"(?i)\.(?:jpe?g|png|tiff?|psd)$", "", str(texto))
    limpo = re.sub(
        r"(?i)[\(\[\{\s_\-\.]*(?:20\s*[x×\*]\s*20|24\s*[x×\*]\s*34|34\s*[x×\*]\s*24|30\s*[x×\*]\s*20"
        r"|20\s*[x×\*]\s*30|30\s*[x×\*]\s*22)(?:\s*cm)?(?:\s*\(\d+\))?[\)\]\}\s_\-\.]*", " ", limpo)
    return " ".join(limpo.split())


def _hex(rgb):
    return "#%02x%02x%02x" % tuple(int(v) for v in rgb)


# ---------------------------------------------------------------- documento aberto

class Doc:
    """Um documento da sessão (molde ou o conteúdo de um smart object) com atalhos."""

    def __init__(self, sessao, doc):
        self.s = sessao
        self.doc = doc

    def exec(self, comando, params=None):
        return self.s.executar(self.doc, comando, params)

    def info(self):
        return self.s.inspecionar(self.doc)

    def arvore(self):
        return self.info().get("layers") or []

    def caminho(self, caminho):
        return encontrar_caminho(self.arvore(), caminho)

    def visivel(self, ids, visivel):
        ids = [i for i in ids]
        if ids:
            self.exec("layer.setProps", {"layers": ids, "visible": bool(visivel)})


@contextmanager
def smart_object(d, camada_id):
    """abrirSmartObject + fecharSmartObjectSalvando: edita o conteúdo e atualiza o molde ao sair."""
    r = d.exec("layer.smartObjects.editContents", {"layer": camada_id})
    filho = Doc(d.s, r["document"])
    try:
        yield filho
        salvo = filho.exec("layer.smartObjects.saveContents", {})
        if isinstance(salvo, dict) and salvo.get("updated") is False:
            raise ErroPhotoCraft("O PhotoCraft não atualizou o smart object.")
    finally:
        try:
            d.s.fechar(filho.doc)
        except ErroPhotoCraft:
            pass


def _exigir_smart_object(camada, descricao):
    if _nome(camada.get("kind")).lower() != "smart object":
        raise NaoSuportado("%s não é smart object: %s" % (descricao, camada.get("name")))


# ---------------------------------------------------------------- foto

def _tamanho_da_imagem(caminho):
    from PIL import Image
    with Image.open(caminho) as im:
        w, h = im.size
        try:
            orientacao = im.getexif().get(0x0112, 1)
        except Exception:
            orientacao = 1
    if orientacao in (5, 6, 7, 8):
        w, h = h, w
    return w, h


# Cor da foto: o Photoshop converte a foto para o perfil do molde (sRGB) ao trocar o conteúdo do smart
# object; foto SEM perfil ele trata como o RGB de trabalho dele (neste PC, Adobe RGB 1998), e o PhotoCraft
# trata como se já fosse do molde. Resultado sem este passo: foto sem perfil sai 4 a 6 níveis mais clara
# (e mais "lavada") no PhotoCraft. Por isso a foto é convertida aqui, do mesmo jeito, antes de entrar.
PERFIL_RGB_DE_TRABALHO_PHOTOSHOP = "adobe-rgb-1998"
_SUFIXO_FOTO_CONVERTIDA = ".perfil_tmp.jpg"


def _icc_adobe_rgb_1998():
    """Perfil ICC v2 do Adobe RGB (1998) montado aqui (matriz + curva 2,2), sem depender de arquivo do Adobe."""
    import struct

    def f(v):  # s15Fixed16
        return struct.pack(">i", int(round(v * 65536)))

    def xyz(x, y, z):
        return b"XYZ \0\0\0\0" + f(x) + f(y) + f(z)

    def texto(t):
        return b"text\0\0\0\0" + t.encode("ascii") + b"\0"

    nome_perfil = b"Adobe RGB (1998)\0"
    desc = (b"desc\0\0\0\0" + struct.pack(">I", len(nome_perfil)) + nome_perfil
            + b"\0" * (4 + 4 + 2 + 1 + 67))  # unicode (vazio) + scriptcode (vazio)
    curva = b"curv\0\0\0\0" + struct.pack(">I", 1) + struct.pack(">H", 563) + b"\0\0"  # gamma 563/256 = 2,19921875
    marcas = [
        (b"desc", desc), (b"cprt", texto("Adobe RGB (1998) equivalente")),
        (b"wtpt", xyz(0.96420, 1.0, 0.82491)),
        (b"rXYZ", xyz(0.60974, 0.31111, 0.01947)), (b"gXYZ", xyz(0.20528, 0.62567, 0.06087)),
        (b"bXYZ", xyz(0.14919, 0.06322, 0.74457)),
        (b"rTRC", curva), (b"gTRC", curva), (b"bTRC", curva),
    ]
    corpo, tabela, pos = b"", b"", 128 + 4 + 12 * len(marcas)
    for nome, dados in marcas:
        dados += b"\0" * (-len(dados) % 4)
        tabela += nome + struct.pack(">II", pos + len(corpo), len(dados))
        corpo += dados
    total = pos + len(corpo)
    cab = (struct.pack(">I", total) + b"\0\0\0\0" + struct.pack(">I", 0x02200000) + b"mntrRGB XYZ "
           + struct.pack(">6H", 2000, 1, 1, 0, 0, 0) + b"acsp" + b"\0" * 4 + b"\0" * 4 + b"\0" * 4 + b"\0" * 4
           + b"\0" * 8 + struct.pack(">I", 0) + f(0.9642) + f(1.0) + f(0.8249) + b"\0" * 4 + b"\0" * 16 + b"\0" * 28)
    cab = cab[:128].ljust(128, b"\0")
    return cab + struct.pack(">I", len(marcas)) + tabela + corpo


def _perfil_do_documento_e_srgb(d):
    try:
        perfil = (d.exec("edit.profileInfo") or {}).get("profile") or {}
    except ErroPhotoCraft as e:
        raise NaoSuportado("não consegui ler o perfil de cor do molde: %s" % e)
    return "srgb" in _nome(perfil.get("description")).lower()


def preparar_foto_com_perfil(d, arquivo):
    """
    Devolve (caminho a colocar, temporário a apagar | None). Foto sRGB: entra como está. Foto sem perfil
    (assume o RGB de trabalho do Photoshop) ou com outro perfil: convertida para sRGB, como o Photoshop faz.
    """
    import io
    from PIL import Image, ImageCms

    if not _perfil_do_documento_e_srgb(d):
        raise NaoSuportado("o molde não está em sRGB: a conversão de cor da foto só foi calibrada para sRGB")
    with Image.open(arquivo) as im:
        icc = im.info.get("icc_profile")
        modo = im.mode
        exif = im.info.get("exif")
        if modo != "RGB":
            raise NaoSuportado("foto em %s (não RGB): o Photoshop converte a cor dela de outro jeito" % modo)
        origem = None
        if icc:
            try:
                origem = ImageCms.ImageCmsProfile(io.BytesIO(icc))
                if "srgb" in (ImageCms.getProfileDescription(origem) or "").lower():
                    return arquivo, None
            except (ImageCms.PyCMSError, OSError, ValueError):
                origem = None
        if origem is None:
            origem = ImageCms.ImageCmsProfile(io.BytesIO(_icc_adobe_rgb_1998()))
        destino = ImageCms.createProfile("sRGB")
        im.load()
        convertida = ImageCms.profileToProfile(
            im, origem, destino, renderingIntent=ImageCms.Intent.RELATIVE_COLORIMETRIC,
            outputMode="RGB", flags=ImageCms.Flags.BLACKPOINTCOMPENSATION)
        saida = arquivo.with_name(arquivo.stem + _SUFIXO_FOTO_CONVERTIDA)
        opcoes = {"quality": 98, "subsampling": 0, "dpi": im.info.get("dpi") or (300, 300),
                  "icc_profile": ImageCms.ImageCmsProfile(destino).tobytes()}
        if exif:
            opcoes["exif"] = exif
        convertida.save(saida, "JPEG", **opcoes)
    return saida, saida


def substituir_foto(d, caminho_foto, caminho_camada):
    """
    substituirFoto / substituirFotoBerlim24 / substituirConteudo: a foto entra no smart object cobrindo
    toda a área dele, centralizada (o mesmo que o JSX faz com ajustarFotoAoAlvo).
    """
    arquivo = Path(str(caminho_foto))
    if not arquivo.is_file():
        raise NaoSuportado("foto não encontrada: %s" % arquivo)
    original = arquivo
    arquivo, temporario = preparar_foto_com_perfil(d, original)
    try:
        _substituir_foto_arquivo(d, arquivo, caminho_camada)
    finally:
        if temporario is not None:
            try:
                temporario.unlink()
            except OSError:
                pass


def _substituir_foto_arquivo(d, arquivo, caminho_camada):
    camada = d.caminho(caminho_camada) if caminho_camada else _primeiro_smart_object(d.arvore())
    if camada is None:
        raise NaoSuportado("o molde não tem smart object para a foto")
    _exigir_smart_object(camada, "A camada da foto")
    iw, ih = _tamanho_da_imagem(arquivo)
    with smart_object(d, camada["id"]) as filho:
        info = filho.info()
        largura, altura = info["width"], info["height"]
        antigas = [c["id"] for c in (info.get("layers") or [])]
        escala = max(largura / iw, altura / ih) * 100.0
        filho.s.colocar(filho.doc, arquivo, escala=escala, centro=(largura / 2.0, altura / 2.0))
        novas = [c for c in filho.arvore() if c["id"] not in antigas]
        if len(novas) != 1:
            raise ErroPhotoCraft("A foto não entrou no smart object (camadas novas: %d)." % len(novas))
        b = novas[0].get("bounds")
        if b and (abs(b[2] - iw * escala / 100.0) > 3 or abs(b[3] - ih * escala / 100.0) > 3):
            raise NaoSuportado("a foto entrou com tamanho diferente do esperado (%s)" % (b,))
        for lid in antigas:
            filho.exec("layer.delete", {"layer": lid})


def _primeiro_smart_object(arvore):
    for c in percorrer(arvore):
        if _nome(c.get("kind")).lower() == "smart object":
            return c
    return None


# ---------------------------------------------------------------- brasão

def desativar_brasoes(filho):
    """desativarBrasoes: apaga todos os símbolos dos grupos ABC/DEF/GHJ/MNOP/RST (nomes do PSD: 'A B C'...)."""
    alvo = {g for g in GRUPOS_BRASAO}
    ids = []
    for c in percorrer(filho.arvore()):
        if _nome(c.get("kind")).lower() == "group" and "".join(_nome(c.get("name")).split()) in alvo:
            ids += [f["id"] for f in (c.get("children") or [])]
    filho.visivel(ids, False)


def ativar_brasao(filho, nome_curso):
    """ativarBrasao: some com todos e liga o único símbolo com o nome do curso."""
    if not nome_curso:
        return
    desativar_brasoes(filho)
    achados = buscar_recursivo(filho.arvore(), nome_curso)
    if not achados:
        raise NaoSuportado("brasão não encontrado: %s" % nome_curso)
    if len(achados) > 1:
        raise NaoSuportado("brasão duplicado: %s" % nome_curso)
    filho.visivel([achados[0]["id"]], True)


def trocar_brasao(d, caminho, simbolo):
    camada = d.caminho(caminho)
    _exigir_smart_object(camada, "O brasão")
    with smart_object(d, camada["id"]) as filho:
        ativar_brasao(filho, simbolo)


# ---------------------------------------------------------------- texto

def _tipo_texto(c):
    return _nome(c.get("kind")).lower() == "type"


def editar_texto(d, camada_id, texto):
    """Troca o texto mantendo o estilo; devolve os limites [l, t, r, b]."""
    return d.exec("type.edit", {"layer": camada_id, "text": texto}).get("bounds")


def alterar_texto(d, camada, texto, descricao):
    if not _tipo_texto(camada):
        raise NaoSuportado("%s não é texto: %s" % (descricao, camada.get("name")))
    editar_texto(d, camada["id"], limpar_tamanho_do_nome(texto))


def escalar_texto_na_ancora(d, camada_id, escala):
    """
    escalarTextoNaAncora: aumenta/diminui o texto em % mantendo o ponto de âncora (no texto à direita,
    o fim da linha). Mudar o tamanho da fonte no PhotoCraft também prende a âncora.
    """
    if escala is None or abs(float(escala) - 100.0) < 0.5:
        return
    fator = float(escala) / 100.0
    info = d.exec("type.info", {"layer": camada_id})
    if not (info.get("text") or ""):
        return
    corridas = info.get("runs") or []
    tamanhos = {round(float(c["style"]["size_pt"]), 4) for c in corridas}
    if len(tamanhos) == 1:
        d.exec("type.setStyle", {"layer": camada_id, "size": next(iter(tamanhos)) * fator})
    else:
        for c in corridas:
            if c["end"] > c["start"]:
                d.exec("type.setStyle", {"layer": camada_id, "range": [c["start"], c["end"]],
                                         "size": float(c["style"]["size_pt"]) * fator})


def alterar_nome_principal(d, grupo, nome_completo, layout):
    """alterarNomePrincipal: duas linhas nos 2 primeiros textos do grupo NOME, com a escala do layout."""
    textos = [c for c in percorrer(grupo.get("children") if grupo else d.arvore()) if _tipo_texto(c)]
    if len(textos) < 2:
        raise NaoSuportado("o grupo NOME precisa ter pelo menos 2 textos (achei %d)" % len(textos))
    if not layout or layout.get("linha1") is None:
        raise NaoSuportado("sem layout do nome (o Photoshop divide o nome sozinho)")
    linhas = (layout["linha1"], layout.get("linha2") or "")
    escalas = (layout.get("escala1"), layout.get("escala2"))
    for camada, linha in zip(textos[:2], linhas):
        editar_texto(d, camada["id"], linha)
        d.exec("layer.setProps", {"layer": camada["id"], "visible": True, "opacity": 1.0})
    for camada, escala in zip(textos[:2], escalas):
        escalar_texto_na_ancora(d, camada["id"], escala)


def alterar_nome_lateral(d, container_filhos, nomes, nome_completo, layout, descricao="NOME DA LATERAL"):
    """buscarUnico + alterarTexto + escala da lombada."""
    achados = []
    for nome in ([nomes] if isinstance(nomes, str) else nomes):
        achados += buscar_recursivo(container_filhos, nome)
    if not achados:
        raise NaoSuportado("%s não encontrado: %s" % (descricao, nomes))
    camada = achados[0]
    alterar_texto(d, camada, nome_completo, descricao)
    if layout:
        escalar_texto_na_ancora(d, camada["id"], layout.get("escala_lombada"))
    return camada


def achar_texto_na_raiz(d, nome):
    for c in d.arvore():
        if _nome(c.get("name")) == _nome(nome) and _tipo_texto(c):
            return c
    raise NaoSuportado("texto não encontrado na raiz do PSD: %s" % nome)


def centralizar_textos_na_faixa(d, grupo, x_min, x_max):
    """
    centralizarTextosNaFaixa (frente 30X22 variante): cada linha do nome fica centralizada entre as guias;
    se for mais larga que a faixa, diminui até caber (em torno do centro, como o Photoshop).
    """
    largura = x_max - x_min
    for c in [t for t in percorrer(grupo.get("children")) if _tipo_texto(t)]:
        if not c.get("visible") or not ((c.get("text") or {}).get("text")):
            continue
        l, t, r, b = d.exec("type.info", {"layer": c["id"]})["bounds"]
        w = r - l
        centro_y = (t + b) / 2.0
        if w > largura:
            escalar_texto_na_ancora(d, c["id"], largura / w * 100.0)
            l, t, r, b = d.exec("type.info", {"layer": c["id"]})["bounds"]
            dy = centro_y - (t + b) / 2.0
        else:
            dy = 0.0
        dx = (x_min + x_max) / 2.0 - (l + r) / 2.0
        if abs(dx) > 0.01 or abs(dy) > 0.01:
            d.exec("type.edit", {"layer": c["id"], "move": [dx, dy]})


# ---------------------------------------------------------------- cor do background

def cor_do_curso(job):
    rgb = job.get("cor_background")
    if rgb and len(rgb) == 3:
        return tuple(int(v) for v in rgb)
    return PRESETS_COR.get(" ".join(str(job.get("curso_simbolo") or "").split()).upper())


def _eh_preenchimento(c):
    return _nome(c.get("kind")).lower() in ("fill", "shape")


def pintar_preenchimento(d, camada, cor):
    d.exec("layer.fill.solidColor.set", {"layer": camada["id"], "color": _hex(cor)})


def acha_textura(filhos, ignorar_id):
    for c in percorrer(filhos):
        if c["id"] != ignorar_id and "TEXTURA" in " ".join(_nome(c.get("name")).split()).upper():
            return c
    return None


def mover_fill_abaixo_da_textura(d, background_id, fill_id):
    """moverFillAbaixoDaTextura (só no 20X20): o preenchimento de cor desce para baixo da textura."""
    arvore = d.arvore()
    pais = _pais(arvore)
    fundo = next((c for c in percorrer(arvore) if c["id"] == background_id), None)
    fill = next((c for c in percorrer(arvore) if c["id"] == fill_id), None)
    if fundo is None or fill is None:
        return
    textura = acha_textura(fundo.get("children"), fill_id)
    if textura is None:
        irmaos = _filhos(pais.get(fill_id), arvore)
        indice = next(i for i, c in enumerate(irmaos) if c["id"] == fill_id)
        if indice + 1 >= len(irmaos):
            return
        textura = irmaos[indice + 1]
    if pais.get(textura["id"]) is pais.get(fill_id) or (
            (pais.get(textura["id"]) or {}).get("id") == (pais.get(fill_id) or {}).get("id")):
        irmaos = _filhos(pais.get(fill_id), arvore)
        ids = [c["id"] for c in irmaos]
        if ids.index(fill_id) > ids.index(textura["id"]):
            return
    d.exec("layer.moveTo", {"layer": fill_id, "target": textura["id"], "position": "below"})


def alterar_cor_background(d, caminho_background, nome_brasao, rgb, cor_abaixo_da_textura=False):
    """alterarCorBackground: modo A (liga a cor do curso), modo B (pinta os preenchimentos de cor)."""
    if not caminho_background:
        return
    arvore = d.arvore()
    try:
        fundo = encontrar_caminho(arvore, caminho_background)
    except NaoSuportado:
        return  # sem grupo BACKGROUND neste PSD: o JSX também ignora
    if _nome(fundo.get("kind")).lower() != "group":
        raise NaoSuportado("BACKGROUND deveria ser um grupo")

    # Modo A: camada/grupo com o nome do curso dentro do BACKGROUND
    if nome_brasao:
        achados = buscar_recursivo(fundo.get("children"), nome_brasao)
        if achados:
            alvo = achados[0]
            pai = _pais(arvore).get(alvo["id"])
            irmaos = _filhos(pai, arvore) if pai is not None else (fundo.get("children") or [])
            d.visivel([c["id"] for c in irmaos], False)
            d.visivel([alvo["id"]], True)
            return

    # Modo B: pintar os preenchimentos de cor com o RGB do curso
    if rgb and len(rgb) == 3:
        cor = tuple(int(v) for v in rgb)
    else:
        cor = PRESETS_COR.get(" ".join(str(nome_brasao or "").split()).upper())
    if not cor:
        return  # sem cor mapeada: mantém a do PSD
    pintaveis = [c for c in percorrer(fundo.get("children"))
                 if not _tipo_texto(c) and _nome(c.get("kind")).lower() != "group" and c.get("visible")]
    pintados = []
    for c in pintaveis:
        if _eh_preenchimento(c):
            pintar_preenchimento(d, c, cor)
            pintados.append(c)
    if not pintados:
        # o JSX pintaria os pixels das camadas visíveis (selection.fill): não portado
        raise NaoSuportado("o BACKGROUND não tem camada de preenchimento de cor (pintar pixels não é feito no PhotoCraft)")
    if cor_abaixo_da_textura:
        for c in pintados:
            mover_fill_abaixo_da_textura(d, fundo["id"], c["id"])


def pintar_fill_por_caminho(d, caminho, job):
    cor = cor_do_curso(job)
    if not cor:
        return
    camada = d.caminho(caminho)
    if not _eh_preenchimento(camada):
        raise NaoSuportado("não consegui pintar o preenchimento: " + " > ".join(caminho))
    pintar_preenchimento(d, camada, cor)


# ---------------------------------------------------------------- produtos

def processar_prime_book(d, job):
    """processarPrimeBook (30X20): foto, nome em 2 linhas, cor, brasão, nome da lateral."""
    config = job["config"]
    substituir_foto(d, job["fotos"]["foto"], config["foto"])
    grupo_nome = d.caminho(config["nome_principal"])
    alterar_nome_principal(d, grupo_nome, job["nome"], job.get("nome_layout"))
    alterar_cor_background(d, config.get("background"), job.get("curso_simbolo"), job.get("cor_background"))
    trocar_brasao(d, config["frente"], job.get("curso_simbolo"))
    lateral = d.caminho(config["lateral"])
    alterar_nome_lateral(d, lateral.get("children"), config["nome_lateral"], job["nome"], job.get("nome_layout"))


def processar_essencial20(d, job):
    """processarEssencial20 (20X20): foto, brasão, nome, cor (abaixo da textura), lateral."""
    config = job["config"]
    substituir_foto(d, job["fotos"]["foto"], config["foto"])
    trocar_brasao(d, config["frente"], job.get("curso_simbolo"))
    alterar_nome_principal(d, d.caminho(config["nome_principal"]), job["nome"], job.get("nome_layout"))
    alterar_cor_background(d, config.get("background"), job.get("curso_simbolo"),
                           job.get("cor_background"), cor_abaixo_da_textura=True)
    lateral = d.caminho(config["lateral"])
    alterar_nome_lateral(d, lateral.get("children"), config["nome_lateral"], job["nome"], job.get("nome_layout"))


def processar_berlim24(d, job):
    """processarBerlim24 (24X34): foto, brasão e o nome dentro do smart object 'NOME copiar'."""
    config = job["config"]
    substituir_foto(d, job["fotos"]["foto34"], config["foto34"])
    trocar_brasao(d, config["frente_24"], job.get("curso_simbolo"))
    camada_nome = d.caminho(config["nome_24"])
    _exigir_smart_object(camada_nome, "O nome 24X34")
    with smart_object(d, camada_nome["id"]) as filho:
        alterar_nome_principal(filho, None, job["nome"], job.get("nome_layout"))


def igualar_estilo_segunda_linha(d, grupo):
    """Copia o Layer Style (sombra/efeitos) da 1ª linha de texto do grupo NOME para a 2ª linha (FARM variante)."""
    textos = [
        c for c in percorrer(grupo.get("children"))
        if _tipo_texto(c) and c.get("visible") and ((c.get("text") or {}).get("text"))
    ]
    if len(textos) < 2:
        return
    textos.sort(key=lambda c: (d.exec("type.info", {"layer": c["id"]}).get("bounds") or [0, 0, 0, 0])[1])
    d.exec("layer.layerStyle.copyLayerStyle", {"layer": textos[0]["id"]})
    d.exec("layer.layerStyle.pasteLayerStyle", {"layer": textos[1]["id"]})


def processar_frente30x22(d, job):
    """processarFrente30x22: foto, nome, nome da lombada (texto na raiz), cor e brasão."""
    config = job["config"]
    substituir_foto(d, job["fotos"]["foto"], config["foto"])
    grupo_nome = d.caminho(config["nome_principal"])
    alterar_nome_principal(d, grupo_nome, job["nome"], job.get("nome_layout"))
    if config.get("faixa_nome"):
        centralizar_textos_na_faixa(d, d.caminho(config["nome_principal"]),
                                    config["faixa_nome"][0], config["faixa_nome"][1])
    if job.get("variante") and job.get("curso_simbolo") == "FARM":
        igualar_estilo_segunda_linha(d, d.caminho(config["nome_principal"]))
    lombada = achar_texto_na_raiz(d, config["nome_lateral"])
    alterar_texto(d, lombada, job["nome"], "NOME DA LOMBADA")
    if job.get("nome_layout"):
        escalar_texto_na_ancora(d, lombada["id"], job["nome_layout"].get("escala_lombada"))
    grupo_fundo = None
    if config.get("background"):
        try:
            grupo_fundo = encontrar_caminho(d.arvore(), config["background"])
        except NaoSuportado:
            grupo_fundo = None
    if grupo_fundo is not None and _nome(grupo_fundo.get("kind")).lower() == "group":
        alterar_cor_background(d, config["background"], job.get("curso_simbolo"), job.get("cor_background"))
    else:
        pintar_fill_por_caminho(d, config["cor"], job)
    trocar_brasao(d, config["brasao"], job.get("curso_simbolo"))


def processar_verso30x22(d, job):
    """processarVerso30x22: cor do BACKGROUND e brasão."""
    config = job["config"]
    alterar_cor_background(d, config.get("background"), job.get("curso_simbolo"), job.get("cor_background"))
    trocar_brasao(d, config["brasao"], job.get("curso_simbolo"))


def processar_estojo(d, job):
    """processarEstojo: a capa pronta (JPG) entra no smart object do molde do estojo."""
    caminho = (job.get("config") or {}).get("camada") or []
    substituir_foto(d, job["fotos"]["capa"], caminho)


def processar(d, job):
    modelo = job["modelo"]
    if modelo in MODELOS_PRIME_BOOK:
        processar_prime_book(d, job)
    elif modelo in MODELOS_BERLIM_24:
        processar_berlim24(d, job)
    elif modelo == "ESSENCIAL BOOK 20X20":
        processar_essencial20(d, job)
    elif modelo == "PRIME BOOK 30X22 FRENTE":
        processar_frente30x22(d, job)
    elif modelo == "PRIME BOOK 30X22 VERSO":
        processar_verso30x22(d, job)
    elif modelo == "ESTOJO 30X20 VERSO":
        pass  # verso fixo: só exporta o molde
    elif modelo.startswith("ESTOJO "):
        processar_estojo(d, job)
    else:
        raise NaoSuportado("modelo não configurado: %s" % modelo)


# ---------------------------------------------------------------- exportação

def exportar_jpg(d, caminho):
    """JPG qualidade máxima com o perfil de cor do documento (como o Salvar para Web do JSX)."""
    d.s.salvar(d.doc, caminho, qualidade=100)


def exportar_psd(d, caminho):
    """PSD com camadas."""
    d.s.salvar(d.doc, caminho)


def gerar_capa(job, sessao, documento, aviso=print):
    """
    Faz a capa do job no molde 'documento' (já aberto na sessão) e grava saida_jpg / saida_psd.
    Devolve a lista dos arquivos gravados. NaoSuportado = refazer no Photoshop.
    """
    d = Doc(sessao, documento)
    processar(d, job)
    gravados = []
    if job.get("saida_jpg"):
        exportar_jpg(d, job["saida_jpg"])
        gravados.append(job["saida_jpg"])
    if job.get("saida_psd") and job.get("exportar_psd"):
        exportar_psd(d, job["saida_psd"])
        gravados.append(job["saida_psd"])
    return gravados


# ---------------------------------------------------------------- sessão compartilhada entre os jobs

class GerenciadorSessoes:
    """
    Uma só sessão do PhotoCraft para todos os jobs de um lote, com os moldes mais usados abertos
    (cada capa volta o molde ao início em vez de reabrir arquivos de centenas de MB).
    """

    def __init__(self, max_abertos=3):
        self.max_abertos = max_abertos
        self._sessao = None
        self._raizes = []
        self._docs = {}      # (caminho, mtime_ns, tamanho) -> id do documento, do mais antigo ao mais novo
        self._pasta = None
        self._trava = threading.RLock()
        self.desligado = None  # motivo, se o PhotoCraft não pode ser usado nesta execução
        atexit.register(self.encerrar)

    # -- pastas
    def pasta_trabalho(self):
        """Pasta temporária (%TEMP%) onde ficam as fotos e as saídas locais; apagada em encerrar()."""
        with self._trava:
            if self._pasta is None or not self._pasta.is_dir():
                self._pasta = Path(tempfile.mkdtemp(prefix="capaz_photocraft_"))
            return self._pasta

    def nova_subpasta(self):
        return Path(tempfile.mkdtemp(prefix="job_", dir=str(self.pasta_trabalho())))

    # -- sessão
    def sessao(self, pastas_leitura=()):
        with self._trava:
            novas = {os.path.normcase(os.path.abspath(str(p))): str(p) for p in pastas_leitura if p}
            conhecidas = {os.path.normcase(os.path.abspath(p)) for p in self._raizes}
            if self._sessao is not None and self._sessao.ativa and set(novas) <= conhecidas:
                return self._sessao
            if self._sessao is not None:
                self._fechar_sessao()
            trabalho = str(self.pasta_trabalho())
            self._raizes = sorted({*self._raizes, *novas.values(), trabalho})
            self._sessao = photocraft.Sessao(leitura=self._raizes, escrita=[trabalho]).iniciar()
            return self._sessao

    def _fechar_sessao(self):
        if self._sessao is not None:
            self._sessao.encerrar()
        self._sessao = None
        self._docs = {}

    # -- moldes abertos
    @staticmethod
    def _chave(template):
        p = Path(template)
        st = p.stat()
        return (os.path.normcase(str(p.resolve())), st.st_mtime_ns, st.st_size)

    def documento(self, template):
        """Molde aberto (corrigido como o Photoshop) e no estado inicial; reaproveita se já estiver aberto."""
        with self._trava:
            sessao = self.sessao([Path(template).parent])
            chave = self._chave(template)
            for velha in [k for k in self._docs if k[0] == chave[0] and k != chave]:
                self._soltar(velha)  # o molde mudou no disco
            if chave in self._docs:
                doc = self._docs.pop(chave)
                self._docs[chave] = doc
                return doc
            while len(self._docs) >= self.max_abertos:
                self._soltar(next(iter(self._docs)))
            doc = sessao.abrir(template)
            self._docs[chave] = doc
            return doc

    def _soltar(self, chave):
        doc = self._docs.pop(chave, None)
        if doc is not None and self._sessao is not None and self._sessao.ativa:
            try:
                self._sessao.fechar(doc)
            except ErroPhotoCraft:
                pass

    def _devolver_ao_inicio(self, template, doc):
        """Volta o molde ao estado inicial; se não der (histórico cheio, erro), fecha para reabrir depois."""
        chave = self._chave(template)
        try:
            historico = self._sessao.inspecionar(doc).get("history") or []
            if len(historico) > LIMITE_HISTORICO:
                raise ErroPhotoCraft("histórico cheio")
            self._sessao.voltar_ao_inicio(doc)
        except Exception:
            self._soltar(chave)

    def executar(self, job, aviso=print):
        """Faz a capa do job (molde, fotos e saídas já em pastas lidas/gravadas pela sessão)."""
        if self.desligado:
            raise PhotoCraftAusente(self.desligado)
        with self._trava:
            template = job["template"]
            try:
                doc = self.documento(template)
            except PhotoCraftAusente as e:
                self.desligado = str(e)
                raise
            try:
                return gerar_capa(job, self._sessao, doc, aviso)
            except (ErroPhotoCraft, NaoSuportado, OSError, KeyError, ValueError):
                self._limpar_apos_erro(template, doc)
                raise
            finally:
                if self._sessao is not None and self._sessao.ativa and doc in self._docs.values():
                    self._devolver_ao_inicio(template, doc)

    def _limpar_apos_erro(self, template, doc):
        sessao = self._sessao
        if sessao is None or not sessao.ativa:
            self._docs = {}
            return
        # documentos filhos (smart objects) que ficaram abertos: o mais seguro é recomeçar a sessão
        try:
            abertos = sessao.chamar("session.list") or []
        except ErroPhotoCraft:
            abertos = None
        total = len(abertos) if isinstance(abertos, (list, tuple)) else (
            len(abertos.get("documents", [])) if isinstance(abertos, dict) else None)
        if total is None or total > len(self._docs):
            self._fechar_sessao()

    # -- fim
    def encerrar(self):
        with self._trava:
            self._fechar_sessao()
            pasta, self._pasta = self._pasta, None
            if pasta is not None:
                shutil.rmtree(pasta, ignore_errors=True)
            self._raizes = []


GERENCIADOR = GerenciadorSessoes()


def encerrar_tudo():
    """Fecha o PhotoCraft e apaga a pasta temporária (chamado no fim do lote e no atexit)."""
    GERENCIADOR.encerrar()
