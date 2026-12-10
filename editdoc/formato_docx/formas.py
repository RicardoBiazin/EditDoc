"""Formas e caixas de texto: criar e formatar (0.1.45). Sem Qt.

Antes da 0.1.45 a forma e a caixa de texto so' eram preservadas (e, desde a 0.1.5, o texto da caixa
editado). Aqui o EditDoc as CRIA e as FORMATA, sempre como objeto opaco (`opacos.py`): o XML do
objeto e' o que o Word grava, e o resto do EditDoc (mover, redimensionar, quebra de texto, pintura,
gravacao e conferencia) o trata como trata o que veio de um arquivo.

Criar (`criar`): um `w:r` com `mc:AlternateContent` > `mc:Choice Requires="wps"` > `w:drawing` >
`wp:anchor` (ou `wp:inline`) > `wps:wsp`, como o Word 2010+ grava. Nao tem o `mc:Fallback` de VML:
o Word 2010 em diante le' so' o Choice, e o leitor do EditDoc tambem. O contorno e o
preenchimento vao explicitos no `wps:spPr` (nada de `wps:style`, que depende do tema do arquivo).
A caixa de texto leva `wps:cNvSpPr txBox="1"` e um `wps:txbx` com um paragrafo vazio; a forma
nasce sem texto (`com_texto` poe o `wps:txbx` quando o usuario escreve nela). A linha e a seta de
linha sao conectores (`wps:cNvCnPr`), de altura zero, como no Word.

Formatar (`formato_de`, `aplicar`): preenchimento (cor, sem preenchimento, transparencia pelo
`a:alpha`), contorno (cor, espessura, tracejado, pontas de seta), texto alternativo (`descr` do
`wp:docPr`), rotacao e espelho (atributos do `a:xfrm`, com o `wp:effectExtent` refeito para o giro) e
a ordem de empilhamento (`relativeHeight`). So' o que o usuario muda e' regravado: o resto do XML
volta igual (c14n). Vale para o `wps:wsp` de primeiro nivel do Choice; grupo, tela de desenho e
objeto so' em VML ficam de fora (`FormaRecusada`). O `mc:Fallback` de VML de um objeto do Word NAO
e' atualizado (so' o `z-index`): o Word 2010 em diante mostra o Choice.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, replace

from lxml import etree

from editdoc.formato_docx import flutuantes as fx
from editdoc.formato_docx import opacos, posicao
from editdoc.formato_docx.nomes import A_NS, MC_NS, W, WP_NS, WPS_NS, q
from editdoc.modelo import flutuantes as mf
from editdoc.modelo.documento import ObjetoOpaco

_A = "{%s}%%s" % A_NS
_WP = "{%s}%%s" % WP_NS
_WPS = "{%s}%%s" % WPS_NS
_MC = "{%s}%%s" % MC_NS
NSMAP = {"w": W, "mc": MC_NS, "wp": WP_NS, "a": A_NS, "wps": WPS_NS}
URI_FORMA = WPS_NS
_COR = re.compile(r"^[0-9A-Fa-f]{6}$")
#: Elementos de preenchimento do spPr e do a:ln (a ordem do esquema: fill vem antes do resto).
_PREENCHIMENTOS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
#: Ordem dos filhos do a:ln (CT_LineProperties).
_ORDEM_DO_LN = ("noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round",
                "bevel", "miter", "headEnd", "tailEnd", "extLst")
#: Filhos do wps:spPr que vem ANTES do a:ln (CT_ShapeProperties): onde o a:ln entra.
_ANTES_DO_LN = ("xfrm", "custGeom", "prstGeom", *_PREENCHIMENTOS)
ESTILOS_DE_LINHA = (("solid", "Contínuo"), ("dash", "Tracejado"), ("sysDash", "Tracejado curto"),
                    ("sysDot", "Pontilhado"), ("dashDot", "Traço e ponto"),
                    ("lgDash", "Tracejado longo"))
PONTAS = (("none", "Nenhuma"), ("triangle", "Triângulo"), ("stealth", "Seta"),
          ("arrow", "Seta aberta"), ("oval", "Oval"), ("diamond", "Losango"))
_PONTAS_VALIDAS = {v for v, _ in PONTAS}
_ESTILOS_VALIDOS = {v for v, _ in ESTILOS_DE_LINHA}
#: Cores de partida (a paleta do Office, em tons que deixam o texto preto legivel).
COR_PREENCHIMENTO = "BDD7EE"
COR_CONTORNO = "2F5597"
ESPESSURA_PADRAO_EMU = 12700
ESPESSURA_MAXIMA_EMU = 1584 * 12700  # 1584 pt, o maximo do Word
ROTACAO_PASSO = 60000


class FormaRecusada(ValueError):
    """A forma nao pode ser criada ou formatada assim. A mensagem e' para o usuario."""


@dataclass(frozen=True)
class TipoDeForma:
    """Uma forma do menu Inserir > Formas."""
    chave: str
    rotulo: str
    prst: str
    largura_emu: int
    altura_emu: int
    #: geometria de linha: conector (`wps:cNvCnPr`), sem preenchimento, altura zero
    linha: bool = False
    seta_ini: str | None = None
    seta_fim: str | None = None
    preencher: bool = True
    #: caixa de texto: `txBox`, branca, com texto
    caixa: bool = False
    quebra: str = "frente"
    descricao: str = ""


_CM = 360000
TIPOS = (
    TipoDeForma("caixa_de_texto", "Caixa de Texto", "rect", 7 * _CM, 2 * _CM + _CM // 2,
                caixa=True, quebra="quadrado"),
    TipoDeForma("retangulo", "Retângulo", "rect", 4 * _CM, 5 * _CM // 2),
    TipoDeForma("retangulo_arredondado", "Retângulo Arredondado", "roundRect", 4 * _CM,
                5 * _CM // 2),
    TipoDeForma("elipse", "Elipse", "ellipse", 4 * _CM, 5 * _CM // 2),
    TipoDeForma("triangulo", "Triângulo", "triangle", 4 * _CM, 7 * _CM // 2),
    TipoDeForma("triangulo_retangulo", "Triângulo Retângulo", "rtTriangle", 4 * _CM, 7 * _CM // 2),
    TipoDeForma("losango", "Losango", "diamond", 4 * _CM, 3 * _CM),
    TipoDeForma("pentagono", "Pentágono", "pentagon", 7 * _CM // 2, 7 * _CM // 2),
    TipoDeForma("hexagono", "Hexágono", "hexagon", 4 * _CM, 7 * _CM // 2),
    TipoDeForma("seta_direita", "Seta para a Direita", "rightArrow", 5 * _CM, 5 * _CM // 2),
    TipoDeForma("seta_esquerda", "Seta para a Esquerda", "leftArrow", 5 * _CM, 5 * _CM // 2),
    TipoDeForma("seta_cima", "Seta para Cima", "upArrow", 5 * _CM // 2, 5 * _CM),
    TipoDeForma("seta_baixo", "Seta para Baixo", "downArrow", 5 * _CM // 2, 5 * _CM),
    TipoDeForma("estrela_5", "Estrela de 5 Pontas", "star5", 7 * _CM // 2, 7 * _CM // 2),
    TipoDeForma("chave_esquerda", "Chave Esquerda", "leftBrace", _CM, 4 * _CM, preencher=False),
    TipoDeForma("chave_direita", "Chave Direita", "rightBrace", _CM, 4 * _CM, preencher=False),
    TipoDeForma("linha", "Linha", "line", 6 * _CM, 0, linha=True, preencher=False),
    TipoDeForma("seta_linha", "Seta de Linha", "straightConnector1", 6 * _CM, 0, linha=True,
                seta_fim="triangle", preencher=False),
    TipoDeForma("seta_dupla", "Seta de Linha Dupla", "straightConnector1", 6 * _CM, 0, linha=True,
                seta_ini="triangle", seta_fim="triangle", preencher=False),
)
POR_CHAVE = {t.chave: t for t in TIPOS}
#: O que o menu Formas lista (a caixa de texto tem o botao dela).
FORMAS_DO_MENU = tuple(t for t in TIPOS if not t.caixa)
#: Geometrias que nao levam texto (conectores).
SEM_TEXTO = {"line", "straightConnector1", "bentConnector3", "curvedConnector3", "leftBrace",
             "rightBrace"}


def _cor_valida(cor: str) -> str:
    if not isinstance(cor, str) or not _COR.match(cor):
        raise FormaRecusada("A cor tem de ser RRGGBB.")
    return cor.upper()


# -- criar ----------------------------------------------------------------------------------

def efeito_do_giro(cx: int, cy: int, graus: float, largura_linha: int) -> tuple[int, int, int, int]:
    """wp:effectExtent (l, t, r, b) em EMU: o que o giro e a meia espessura do contorno passam do
    retangulo (o texto contorna o objeto girado por ele)."""
    a = math.radians(graus)
    c, s = abs(math.cos(a)), abs(math.sin(a))
    meio = largura_linha / 2.0
    dx = max(0.0, (cx * c + cy * s - cx) / 2.0) + meio
    dy = max(0.0, (cx * s + cy * c - cy) / 2.0) + meio
    return math.ceil(dx), math.ceil(dy), math.ceil(dx), math.ceil(dy)


def _objeto(xml: bytes, **extra) -> ObjetoOpaco:
    """O `ObjetoOpaco` que o leitor faria do `w:r` (tipo, resumo e medidas pelas mesmas funcoes)."""
    raiz = etree.fromstring(xml, opacos.parser_seguro())
    item = next((f for f in raiz if isinstance(f.tag, str) and f.tag != q("rPr")), raiz)
    largura, altura, flutuante = opacos.medidas(item)
    return ObjetoOpaco(xml=xml, tipo=opacos.classificar(item), resumo=opacos.resumo(item),
                       flutuante=flutuante, largura_emu=largura, altura_emu=altura, **extra)


def _novo_fill(cor: str | None, alfa: int | None = None):
    """`a:noFill` (cor None) ou `a:solidFill` com `a:srgbClr` (e `a:alpha`, de 0 a 100000)."""
    if cor is None:
        return etree.Element(_A % "noFill")
    sol = etree.Element(_A % "solidFill")
    srgb = etree.SubElement(sol, _A % "srgbClr", val=cor)
    if alfa is not None and alfa < 100000:
        etree.SubElement(srgb, _A % "alpha", val=str(max(0, int(alfa))))
    return sol


def _fill(pai, cor: str | None, alfa: int | None = None):
    novo = _novo_fill(cor, alfa)
    pai.append(novo)
    return novo


def criar(chave: str, *, ident: int = 1, h: tuple = ("column", 0), v: tuple = ("paragraph", 0),
          z: int = posicao.Z_INICIAL, quebra: str | None = None, largura: int | None = None,
          altura: int | None = None, texto: bool | None = None) -> ObjetoOpaco:
    """O objeto novo de `TIPOS` (`chave`). `h` e `v`: (relativeFrom, deslocamento em EMU).
    `quebra`: uma de `posicao.QUEBRAS` (a do tipo, se None; "linha" faz um `wp:inline`).
    `texto`: poe o `wps:txbx` (a caixa de texto sempre o tem). Medidas em EMU."""
    tipo = POR_CHAVE.get(chave)
    if tipo is None:
        raise FormaRecusada(f"Forma desconhecida: {chave!r}.")
    quebra = quebra or tipo.quebra
    if quebra not in posicao.QUEBRAS:
        raise ValueError(f"quebra desconhecida: {quebra!r}")
    cx = mf.limitar_tamanho(largura if largura is not None else tipo.largura_emu,
                            zero=(largura if largura is not None else tipo.largura_emu) == 0)
    cy_pedido = altura if altura is not None else tipo.altura_emu
    cy = mf.limitar_tamanho(cy_pedido, zero=cy_pedido == 0)
    com_texto = tipo.caixa if texto is None else bool(texto)
    if com_texto and tipo.prst in SEM_TEXTO:
        raise FormaRecusada("Esta forma não aceita texto.")
    espessura = (6350 if tipo.caixa else 19050 if tipo.linha else ESPESSURA_PADRAO_EMU)
    r = etree.Element(q("r"), nsmap=NSMAP)
    ac = etree.SubElement(r, _MC % "AlternateContent")
    escolha = etree.SubElement(ac, _MC % "Choice", Requires="wps")
    desenho = etree.SubElement(escolha, q("drawing"))
    if quebra == "linha":
        quadro = etree.SubElement(desenho, _WP % "inline", distT="0", distB="0", distL="0",
                                  distR="0")
    else:
        quadro = etree.SubElement(
            desenho, _WP % "anchor", distT="0", distB="0", distL="114300", distR="114300",
            simplePos="0", relativeHeight=str(min(max(int(z), 0), 2 ** 32 - 1)),
            behindDoc="1" if quebra == "atras" else "0", locked="0", layoutInCell="1",
            allowOverlap="1")
        etree.SubElement(quadro, _WP % "simplePos", x="0", y="0")
        for tag, (rel, emu) in (("positionH", h), ("positionV", v)):
            pos = etree.SubElement(quadro, _WP % tag, relativeFrom=rel)
            etree.SubElement(pos, _WP % "posOffset").text = str(mf.limitar_posicao(emu))
    etree.SubElement(quadro, _WP % "extent", cx=str(cx), cy=str(cy))
    l, t, rr, b = efeito_do_giro(cx, cy, 0.0, espessura)
    etree.SubElement(quadro, _WP % "effectExtent", l=str(l), t=str(t), r=str(rr), b=str(b))
    if quebra != "linha":
        wrap = {"quadrado": "wrapSquare", "comprimido": "wrapTight", "atraves": "wrapThrough",
                "superior_inferior": "wrapTopAndBottom", "atras": "wrapNone",
                "frente": "wrapNone"}[quebra]
        el = etree.SubElement(quadro, _WP % wrap)
        if wrap in ("wrapSquare", "wrapTight", "wrapThrough"):
            el.set("wrapText", "bothSides")
        if wrap in ("wrapTight", "wrapThrough"):
            poligono = etree.SubElement(el, _WP % "wrapPolygon", edited="0")
            for i, (x, y) in enumerate(((0, 0), (0, 21600), (21600, 21600), (21600, 0), (0, 0))):
                etree.SubElement(poligono, _WP % ("start" if i == 0 else "lineTo"), x=str(x),
                                 y=str(y))
    nome = f"{tipo.rotulo} {ident}"
    etree.SubElement(quadro, _WP % "docPr", id=str(max(1, int(ident))), name=nome)
    etree.SubElement(quadro, _WP % "cNvGraphicFramePr")
    grafico = etree.SubElement(quadro, _A % "graphic")
    dados = etree.SubElement(grafico, _A % "graphicData", uri=URI_FORMA)
    wsp = etree.SubElement(dados, _WPS % "wsp")
    if tipo.linha:
        etree.SubElement(wsp, _WPS % "cNvCnPr")
    elif tipo.caixa:
        etree.SubElement(wsp, _WPS % "cNvSpPr", txBox="1")
    else:
        etree.SubElement(wsp, _WPS % "cNvSpPr")
    sppr = etree.SubElement(wsp, _WPS % "spPr")
    xfrm = etree.SubElement(sppr, _A % "xfrm")
    etree.SubElement(xfrm, _A % "off", x="0", y="0")
    etree.SubElement(xfrm, _A % "ext", cx=str(cx), cy=str(cy))
    etree.SubElement(etree.SubElement(sppr, _A % "prstGeom", prst=tipo.prst), _A % "avLst")
    if not tipo.linha:
        _fill(sppr, ("FFFFFF" if tipo.caixa else COR_PREENCHIMENTO) if tipo.preencher else None)
    ln = etree.SubElement(sppr, _A % "ln", w=str(espessura))
    _fill(ln, "000000" if tipo.caixa else COR_CONTORNO)
    if tipo.seta_ini:
        etree.SubElement(ln, _A % "headEnd", type=tipo.seta_ini)
    if tipo.seta_fim:
        etree.SubElement(ln, _A % "tailEnd", type=tipo.seta_fim)
    if com_texto:
        _por_texto(wsp, centralizado=not tipo.caixa)
    corpo = etree.SubElement(wsp, _WPS % "bodyPr", rot="0", vert="horz", wrap="square",
                             lIns="91440", tIns="45720", rIns="91440", bIns="45720",
                             anchor="t" if tipo.caixa or not com_texto else "ctr")
    etree.SubElement(corpo, _A % "noAutofit")
    return _objeto(etree.tostring(r))


def _por_texto(wsp, centralizado: bool) -> None:
    """O `wps:txbx` com um paragrafo vazio, antes do `wps:bodyPr` (CT_WPSShape: txbx, bodyPr)."""
    txbx = etree.Element(_WPS % "txbx")
    conteudo = etree.SubElement(txbx, q("txbxContent"))
    p = etree.SubElement(conteudo, q("p"))
    if centralizado:
        etree.SubElement(etree.SubElement(p, q("pPr")), q("jc")).set(q("val"), "center")
    corpo = wsp.find(_WPS % "bodyPr")
    if corpo is not None:
        corpo.addprevious(txbx)
    else:
        wsp.append(txbx)


# -- achar a forma ----------------------------------------------------------------------------

def _parse(xml: bytes):
    return etree.fromstring(xml, opacos.parser_seguro())


def _wsp_de(raiz):
    """O `wps:wsp` de primeiro nivel do Choice (filho direto do a:graphicData), ou None."""
    ramo = fx._ramo(raiz)
    for x in fx._sem_fallback(ramo):
        if x.tag == _WPS % "wsp":
            pai = x.getparent()
            if pai is not None and pai.tag == _A % "graphicData":
                return x
    return None


def _quadro_de(raiz):
    return posicao._quadro(raiz)


def formatavel(obj: ObjetoOpaco | None) -> bool:
    """O objeto e' uma forma ou caixa de texto DrawingML que o Formato da Forma entende."""
    if obj is None or obj.tipo not in ("forma", "caixa_de_texto"):
        return False
    try:
        raiz = _parse(obj.xml)
    except (etree.LxmlError, ValueError):
        return False
    return _wsp_de(raiz) is not None and _quadro_de(raiz) is not None


def aceita_texto(obj: ObjetoOpaco | None) -> bool:
    """Forma sem texto que pode ganhar texto (nao e' linha, conector nem chave)."""
    if not formatavel(obj) or obj.tipo != "forma":
        return False
    wsp = _wsp_de(_parse(obj.xml))
    geometria = wsp.find("%s/%s" % (_WPS % "spPr", _A % "prstGeom"))
    return geometria is not None and (geometria.get("prst") or "rect") not in SEM_TEXTO \
        and wsp.find(_WPS % "cNvCnPr") is None


def com_texto(obj: ObjetoOpaco) -> ObjetoOpaco:
    """A forma com um `wps:txbx` de paragrafo vazio (vira `caixa_de_texto` para o EditDoc). A que
    ja' tem texto volta igual. FormaRecusada se a forma nao aceita texto."""
    if obj.tipo == "caixa_de_texto":
        return obj
    if not aceita_texto(obj):
        raise FormaRecusada("Esta forma não aceita texto.")
    raiz = _parse(obj.xml)
    wsp = _wsp_de(raiz)
    _por_texto(wsp, centralizado=True)
    corpo = wsp.find(_WPS % "bodyPr")
    if corpo is not None and corpo.get("anchor") is None:
        corpo.set("anchor", "ctr")
    novo = _objeto(etree.tostring(raiz))
    return replace(obj, xml=novo.xml, tipo=novo.tipo, resumo=novo.resumo)


# -- ler o formato ----------------------------------------------------------------------------

@dataclass(frozen=True)
class Formato:
    """O que o dialogo Formato da Forma mostra. Cores em RRGGBB (a de tema ja' resolvida)."""
    geometria: str = "rect"
    eh_linha: bool = False
    com_texto: bool = False
    #: None = sem preenchimento
    preenchimento: str | None = None
    transparencia: int = 0
    #: None = sem contorno
    contorno: str | None = None
    espessura_emu: int = ESPESSURA_PADRAO_EMU
    estilo: str = "solid"
    seta_ini: str = "none"
    seta_fim: str = "none"
    descr: str = ""
    rotacao: float = 0.0
    espelho_h: bool = False
    espelho_v: bool = False
    z: int | None = None


def _hex(rgba) -> str:
    return "%02X%02X%02X" % rgba[:3]


def formato_de(obj: ObjetoOpaco | None) -> Formato | None:
    """O formato atual da forma, ou None se o objeto nao e' formatavel."""
    if not formatavel(obj):
        return None
    raiz = _parse(obj.xml)
    wsp = _wsp_de(raiz)
    quadro = _quadro_de(raiz)
    ext = quadro.find(_WP % "extent")
    cx = fx._int(ext.get("cx")) if ext is not None else 0
    cy = fx._int(ext.get("cy")) if ext is not None else 0
    fig = fx._figura_drawingml(quadro, cx, cy)
    pre = fx.resolver(fig.preenchimento)
    lin = fx.resolver(fig.linha)
    doc_pr = quadro.find(_WP % "docPr")
    return Formato(
        geometria=fig.geometria,
        eh_linha=fig.geometria in ("line", "straightConnector1", "bentConnector3",
                                   "curvedConnector3"),
        com_texto=fig.texto,
        preenchimento=_hex(pre) if pre is not None else None,
        transparencia=round((255 - pre[3]) * 100 / 255) if pre is not None else 0,
        contorno=_hex(lin) if lin is not None else None,
        espessura_emu=fig.linha_larg,
        estilo=fig.linha_tracejada or "solid",
        seta_ini=fig.seta_ini or "none", seta_fim=fig.seta_fim or "none",
        descr=(doc_pr.get("descr") or "") if doc_pr is not None else "",
        rotacao=(fig.rot / ROTACAO_PASSO) % 360.0, espelho_h=fig.flip_h, espelho_v=fig.flip_v,
        z=posicao.z_de(obj.xml) if quadro.tag == _WP % "anchor" else None)


# -- formatar ---------------------------------------------------------------------------------

def _tirar(pai, *locais: str) -> None:
    for f in list(pai):
        if isinstance(f.tag, str) and etree.QName(f).namespace == A_NS and \
                etree.QName(f).localname in locais:
            pai.remove(f)


def _inserir_apos_ultimo(pai, novo, antes: tuple) -> None:
    """Poe `novo` depois do ultimo filho de `pai` cujo nome esta' em `antes` (ou no comeco)."""
    ultimo = None
    for f in pai:
        if isinstance(f.tag, str) and etree.QName(f).namespace == A_NS and \
                etree.QName(f).localname in antes:
            ultimo = f
    if ultimo is None:
        pai.insert(0, novo)
    else:
        ultimo.addnext(novo)


def _alfa_de(fill) -> int | None:
    if fill is None or fill.tag != _A % "solidFill" or not len(fill):
        return None
    a = fill[0].find(_A % "alpha")
    return fx._int(a.get("val"), 100000) if a is not None else None


def _preenchimento(sppr, escolha: dict, atual: Formato) -> None:
    cor = escolha.get("preenchimento")
    existente = next((f for f in sppr if f.tag in [_A % n for n in _PREENCHIMENTOS]), None)
    alfa_antes = _alfa_de(existente)
    if "transparencia" in escolha:
        t = escolha["transparencia"]
        if not isinstance(t, (int, float)) or not 0 <= t <= 100:
            raise FormaRecusada("A transparência vai de 0 a 100%.")
        alfa = round((100 - t) * 1000)
    else:
        alfa = alfa_antes
    if cor == "nenhum":
        novo = etree.Element(_A % "noFill")
    elif cor is None and existente is not None and existente.tag == _A % "solidFill" \
            and len(existente):
        # So' a transparencia: o mesmo elemento de cor (de tema, com os modificadores), com o alfa.
        elemento = existente[0]
        _tirar(elemento, "alpha")
        if alfa is not None and alfa < 100000:
            etree.SubElement(elemento, _A % "alpha", val=str(alfa))
        return
    else:
        base = _cor_valida(cor) if cor is not None else (atual.preenchimento or "FFFFFF")
        novo = _novo_fill(base, alfa)
    if existente is not None:
        existente.addprevious(novo)
        sppr.remove(existente)
    else:
        _inserir_apos_ultimo(sppr, novo, ("xfrm", "custGeom", "prstGeom"))


def _linha(sppr, escolha: dict, atual: Formato) -> None:
    ln = sppr.find(_A % "ln")
    if ln is None:
        ln = etree.Element(_A % "ln")
        _inserir_apos_ultimo(sppr, ln, _ANTES_DO_LN)
    if "espessura" in escolha:
        e = escolha["espessura"]
        if not isinstance(e, (int, float)) or not 0 <= e <= ESPESSURA_MAXIMA_EMU:
            raise FormaRecusada("A espessura do contorno vai de 0 a 1584 pt.")
        ln.set("w", str(int(round(e))))
    tem_fill = any(f.tag in (_A % "noFill", _A % "solidFill", _A % "gradFill", _A % "pattFill")
                   for f in ln)
    if "contorno" in escolha:
        _tirar(ln, "noFill", "solidFill", "gradFill", "pattFill")
        cor = escolha["contorno"]
        _fill(ln, None if cor == "nenhum" else _cor_valida(cor))
    elif not tem_fill and atual.contorno is not None:
        # O contorno vinha do wps:style: ao mudar a espessura ou o estilo, fica explicito.
        _fill(ln, atual.contorno)
    if "estilo" in escolha:
        estilo = escolha["estilo"]
        if estilo not in _ESTILOS_VALIDOS:
            raise FormaRecusada("Estilo de contorno desconhecido.")
        _tirar(ln, "prstDash", "custDash")
        if estilo != "solid":  # sem a:prstDash o contorno e' continuo
            etree.SubElement(ln, _A % "prstDash", val=estilo)
    for chave, tag in (("seta_ini", "headEnd"), ("seta_fim", "tailEnd")):
        if chave in escolha:
            ponta = escolha[chave]
            if ponta not in _PONTAS_VALIDAS:
                raise FormaRecusada("Ponta de linha desconhecida.")
            _tirar(ln, tag)
            if ponta != "none":
                etree.SubElement(ln, _A % tag, type=ponta)
    filhos = sorted((f for f in ln if isinstance(f.tag, str)),
                    key=lambda f: (_ORDEM_DO_LN.index(etree.QName(f).localname)
                                   if etree.QName(f).localname in _ORDEM_DO_LN else 99))
    for f in filhos:
        ln.remove(f)
    for f in filhos:
        ln.append(f)


def _giro(sppr, quadro, escolha: dict, espessura: int) -> None:
    xfrm = sppr.find(_A % "xfrm")
    if xfrm is None:
        xfrm = etree.Element(_A % "xfrm")
        sppr.insert(0, xfrm)
        ext = quadro.find(_WP % "extent")
        etree.SubElement(xfrm, _A % "off", x="0", y="0")
        etree.SubElement(xfrm, _A % "ext", cx=ext.get("cx") or "0", cy=ext.get("cy") or "0")
    if "rotacao" in escolha:
        graus = float(escolha["rotacao"]) % 360.0
        rot = round(graus * ROTACAO_PASSO) % 21600000
        if rot:
            xfrm.set("rot", str(rot))
        elif "rot" in xfrm.attrib:
            del xfrm.attrib["rot"]
    for chave, atributo in (("espelho_h", "flipH"), ("espelho_v", "flipV")):
        if chave in escolha:
            if escolha[chave]:
                xfrm.set(atributo, "1")
            elif atributo in xfrm.attrib:
                del xfrm.attrib[atributo]
    if "rotacao" in escolha:
        ext = quadro.find(_WP % "extent")
        graus = float(escolha["rotacao"]) % 360.0
        efeito = quadro.find(_WP % "effectExtent")
        if ext is not None and efeito is not None:
            l, t, r, b = efeito_do_giro(fx._int(ext.get("cx")), fx._int(ext.get("cy")), graus,
                                        espessura)
            for k, valor in zip("ltrb", (l, t, r, b)):
                efeito.set(k, str(valor))


def _z(quadro, raiz, z: int) -> None:
    z = min(max(int(z), 0), 2 ** 32 - 1)
    if quadro.tag == _WP % "anchor":
        quadro.set("relativeHeight", str(z))
    for forma in posicao._formas_vml(raiz):
        itens = posicao._itens_do_estilo(forma.get("style") or "")
        existente = posicao._achar(itens, "z-index")
        if existente is None:
            continue
        negativo = fx._int(existente[1]) < 0
        posicao._definir(itens, "z-index", str(-z if negativo else z))
        forma.set("style", posicao._juntar(itens))


def aplicar(xml: bytes, escolha: dict) -> bytes:
    """O XML do objeto com o que `escolha` pede (chaves: preenchimento, transparencia, contorno,
    espessura, estilo, seta_ini, seta_fim, descr, rotacao, espelho_h, espelho_v, z). O resto fica
    igual. FormaRecusada se o objeto nao e' formatavel ou o valor nao serve."""
    raiz = _parse(xml)
    wsp = _wsp_de(raiz)
    quadro = _quadro_de(raiz)
    if wsp is None or quadro is None:
        raise FormaRecusada("Só formas e caixas de texto do Word 2010 em diante podem ser "
                            "formatadas.")
    sppr = wsp.find(_WPS % "spPr")
    if sppr is None:
        raise FormaRecusada("A forma não tem propriedades de forma (wps:spPr).")
    ext = quadro.find(_WP % "extent")
    fig_atual = fx._figura_drawingml(quadro, fx._int(ext.get("cx")) if ext is not None else 0,
                                     fx._int(ext.get("cy")) if ext is not None else 0)
    pre = fx.resolver(fig_atual.preenchimento)
    lin = fx.resolver(fig_atual.linha)
    atual = Formato(preenchimento=_hex(pre) if pre is not None else None,
                    contorno=_hex(lin) if lin is not None else None,
                    espessura_emu=fig_atual.linha_larg)
    if "preenchimento" in escolha or "transparencia" in escolha:
        _preenchimento(sppr, escolha, atual)
    if any(k in escolha for k in ("contorno", "espessura", "estilo", "seta_ini", "seta_fim")):
        _linha(sppr, escolha, atual)
    if any(k in escolha for k in ("rotacao", "espelho_h", "espelho_v")):
        ln = sppr.find(_A % "ln")
        espessura = 0
        if lin is not None:
            espessura = fx._int(ln.get("w"), fig_atual.linha_larg) if ln is not None \
                else fig_atual.linha_larg
        _giro(sppr, quadro, escolha, espessura)
    if "descr" in escolha:
        doc_pr = quadro.find(_WP % "docPr")
        if doc_pr is not None:
            texto = str(escolha["descr"]).strip()
            if texto:
                doc_pr.set("descr", texto)
            elif "descr" in doc_pr.attrib:
                del doc_pr.attrib["descr"]
    if "z" in escolha and escolha["z"] is not None:
        _z(quadro, raiz, escolha["z"])
    return etree.tostring(raiz)


def objeto_com(obj: ObjetoOpaco, escolha: dict) -> ObjetoOpaco:
    """O objeto com o formato novo (mesmas relacoes e partes; tipo e medidas relidos)."""
    xml = aplicar(obj.xml, escolha)
    novo = _objeto(xml)
    return replace(obj, xml=xml, tipo=novo.tipo, resumo=novo.resumo, flutuante=novo.flutuante,
                   largura_emu=novo.largura_emu, altura_emu=novo.altura_emu)


__all__ = ["TipoDeForma", "TIPOS", "POR_CHAVE", "FORMAS_DO_MENU", "Formato", "FormaRecusada",
           "criar", "formatavel", "aceita_texto", "com_texto", "formato_de", "aplicar",
           "objeto_com", "efeito_do_giro", "ESTILOS_DE_LINHA", "PONTAS"]
