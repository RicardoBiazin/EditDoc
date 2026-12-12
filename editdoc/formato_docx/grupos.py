"""Agrupar e desagrupar objetos flutuantes DrawingML (Formas 2), sem Qt.

Um grupo do Word 2010 em diante e' um `wp:anchor` cujo `a:graphicData` (uri wordprocessingGroup)
tem um `wpg:wgp`: `wpg:cNvGrpSpPr`, `wpg:grpSpPr` (com o `a:xfrm`: `off`, `ext`, `chOff`, `chExt`) e os
filhos, na coordenada do filho (`chOff`/`chExt`): `wps:wsp`, `pic:pic` e, dentro de um grupo, outro
grupo (`wpg:grpSp`). O que se agrupa aqui: forma, caixa de texto, imagem flutuante e outro grupo,
todos com `wp:anchor` no ramo do Word 2010 (o Choice) e na mesma folha.

- `agrupar`: o grupo nasce com a coordenada de filho igual a' da folha (`chOff` = `off` do grupo,
  `chExt` = `ext`; escala 1). Cada filho vira filho do grupo com o `a:xfrm` na posicao relativa ao
  canto do grupo, e o `wp:docPr` do filho vira o `cNvPr` dele. As relacoes dos filhos (imagens) vao
  para o grupo, com os rIds trocados para nao repetir. O `mc:Fallback` de cada filho nao vai junto
  (o grupo tem so' o Choice, como as formas que o EditDoc cria).
- `desagrupar`: cada filho volta a ser um objeto com `wp:anchor` na folha (posicao relativa a' pagina,
  contas pelo retangulo do grupo e pela escala `ext`/`chExt`). Grupo dentro de grupo vira um grupo
  solto (`wpg:grpSp` -> `wpg:wgp`).

Limites: `MAXIMO_DE_MEMBROS` filhos por vez e profundidade `MAXIMA_PROFUNDIDADE`; mais que isso, ou um
filho que o EditDoc nao entende (objeto OLE, grafico, SmartArt, VML), recusa com `GrupoRecusado` (a
mensagem e' para o usuario) e o documento nao muda. Nada aqui levanta outra excecao.
"""

from __future__ import annotations

import copy
import math
from dataclasses import replace

from lxml import etree

from editdoc.formato_docx import flutuantes as fx
from editdoc.formato_docx import formas, opacos, posicao
from editdoc.formato_docx.nomes import (A_NS, MC_NS, PIC_NS, R_NS, W, WP_NS, WPG_NS, WPS_NS, q)
from editdoc.modelo import flutuantes as mf
from editdoc.modelo.documento import ObjetoOpaco, ParteOpaca

_A = "{%s}%%s" % A_NS
_WP = "{%s}%%s" % WP_NS
_WPS = "{%s}%%s" % WPS_NS
_WPG = "{%s}%%s" % WPG_NS
_PIC = "{%s}%%s" % PIC_NS
_MC = "{%s}%%s" % MC_NS
NSMAP = {"w": W, "mc": MC_NS, "wp": WP_NS, "a": A_NS, "wps": WPS_NS, "wpg": WPG_NS, "pic": PIC_NS,
         "r": R_NS}

MAXIMO_DE_MEMBROS = 500
MAXIMA_PROFUNDIDADE = 10
#: Os 8 tipos de filho de um grupo que se separam (o resto recusa).
_FILHOS = {"wsp", "pic", "grpSp"}


class GrupoRecusado(ValueError):
    """Nao da' para agrupar ou desagrupar sem perda. A mensagem e' para o usuario."""


# -- achar as partes do objeto ------------------------------------------------------------------

def _parse(xml: bytes):
    try:
        return etree.fromstring(xml, opacos.parser_seguro())
    except (etree.LxmlError, ValueError) as erro:
        raise GrupoRecusado("O objeto não pôde ser lido.") from erro


def _interno(raiz):
    """(wp:anchor, a:graphicData, filho do graphicData) do ramo que o Word mostra, ou None."""
    quadro = posicao._quadro(raiz)
    if quadro is None or quadro.tag != _WP % "anchor":
        return None
    dados = quadro.find("%s/%s" % (_A % "graphic", _A % "graphicData"))
    if dados is None:
        return None
    filhos = [f for f in dados if isinstance(f.tag, str)]
    if len(filhos) != 1:
        return None
    return quadro, dados, filhos[0]


def _tipo_do_filho(el) -> str | None:
    ns = etree.QName(el).namespace
    loc = etree.QName(el).localname
    if (loc, ns) == ("wsp", WPS_NS):
        return "wsp"
    if (loc, ns) == ("pic", PIC_NS):
        return "pic"
    if (loc, ns) == ("wgp", WPG_NS):
        return "wgp"
    return None


def _profundidade(el) -> int:
    """Quantos grupos (`wpg:wgp` ou `wpg:grpSp`) ha' um dentro do outro dentro de `el`, sem contar o
    proprio `el`. Iterativo (o arquivo hostil nao estoura a pilha) e para um pouco depois do limite."""
    maior = 0
    pilha = [(el, 0)]
    while pilha:
        atual, n = pilha.pop()
        for f in atual:
            if not isinstance(f.tag, str):
                continue
            nivel = n + 1 if etree.QName(f).localname in ("wgp", "grpSp") else n
            if nivel > maior:
                maior = nivel
                if maior > MAXIMA_PROFUNDIDADE + 2:
                    return maior
            pilha.append((f, nivel))
    return maior


def eh_grupo(obj: ObjetoOpaco | None) -> bool:
    """O objeto e' um grupo flutuante do Word 2010 em diante que `desagrupar` entende."""
    if obj is None:
        return False
    try:
        achado = _interno(_parse(obj.xml))
    except GrupoRecusado:
        return False
    return achado is not None and _tipo_do_filho(achado[2]) == "wgp"


def pode_agrupar(obj: ObjetoOpaco | None) -> str | None:
    """None se o objeto entra num grupo; senao, o motivo (para o usuario)."""
    if obj is None or obj.tipo in ("equacao", "grafico", "smartart", "objeto", "tinta", "desenho",
                                    "marca_dagua"):
        return "Só formas, caixas de texto, imagens e grupos flutuantes se agrupam."
    try:
        achado = _interno(_parse(obj.xml))
    except GrupoRecusado:
        return "Um dos objetos não pôde ser lido."
    if achado is None or _tipo_do_filho(achado[2]) is None:
        return ("Só objetos flutuantes do Word 2010 em diante se agrupam (este está na linha, "
                "tem o desenho antigo ou é de outro tipo).")
    if _profundidade(achado[2]) >= MAXIMA_PROFUNDIDADE:
        return "Há grupos demais dentro de grupos."
    return None


# -- relacoes ------------------------------------------------------------------------------------

def _rids_usados(el) -> set:
    saida = set()
    for x in el.iter():
        if not isinstance(x.tag, str):
            continue
        for nome, valor in x.attrib.items():
            if nome.startswith("{%s}" % R_NS):
                saida.add(valor)
    return saida


def _trocar_rids(el, trocas: dict) -> None:
    for x in el.iter():
        if not isinstance(x.tag, str):
            continue
        for nome, valor in list(x.attrib.items()):
            if nome.startswith("{%s}" % R_NS) and valor in trocas:
                x.set(nome, trocas[valor])


def _fecho(partes: tuple, relacoes: tuple) -> tuple:
    """As partes citadas pelas relacoes e, de parte em parte, pelas relacoes delas."""
    por_nome = {p.nome: p for p in partes}
    saida: list[ParteOpaca] = []
    visto: set = set()
    pilha = [alvo for _rid, _tipo, alvo, ext in relacoes if not ext]
    while pilha:
        nome = pilha.pop()
        if nome in visto or nome not in por_nome:
            continue
        visto.add(nome)
        parte = por_nome[nome]
        saida.append(parte)
        pilha.extend(alvo for _rid, _tipo, alvo, ext in parte.relacoes if not ext)
    return tuple(saida)


# -- agrupar -------------------------------------------------------------------------------------

def _xfrm_do(el, tipo: str):
    """O `a:xfrm` do filho (criado, se faltar) e o pai dele."""
    if tipo == "wsp":
        sppr = el.find(_WPS % "spPr")
    elif tipo == "pic":
        sppr = el.find(_PIC % "spPr")
    else:
        sppr = el.find(_WPG % "grpSpPr")
    if sppr is None:
        raise GrupoRecusado("Um dos objetos não tem propriedades de forma.")
    xfrm = sppr.find(_A % "xfrm")
    if xfrm is None:
        xfrm = etree.Element(_A % "xfrm")
        sppr.insert(0, xfrm)
    return xfrm


def _definir_xfrm(xfrm, x: int, y: int, cx: int, cy: int, conservar_filhos: bool) -> None:
    """`off` e `ext` do `a:xfrm`. Num grupo, o que o grupo desenha dentro (`chOff`/`chExt`) fica
    como estava; se faltava, vira o `off`/`ext` de antes (a escala nao muda)."""
    off, ext = xfrm.find(_A % "off"), xfrm.find(_A % "ext")
    if conservar_filhos and xfrm.find(_A % "chOff") is None:
        ch = etree.Element(_A % "chOff", x=(off.get("x") if off is not None else "0") or "0",
                           y=(off.get("y") if off is not None else "0") or "0")
        che = etree.Element(_A % "chExt", cx=(ext.get("cx") if ext is not None else "0") or "0",
                            cy=(ext.get("cy") if ext is not None else "0") or "0")
        xfrm.append(ch)
        xfrm.append(che)
    if off is None:
        off = etree.Element(_A % "off")
        xfrm.insert(0, off)
    if ext is None:
        ext = etree.Element(_A % "ext")
        off.addnext(ext)
    off.set("x", str(x))
    off.set("y", str(y))
    ext.set("cx", str(cx))
    ext.set("cy", str(cy))


def _cnvpr(tag: str, doc_pr) -> etree._Element:
    novo = etree.Element(tag, id=doc_pr.get("id") or "1", name=doc_pr.get("name") or "Objeto")
    for atributo in ("descr", "title", "hidden"):
        if doc_pr.get(atributo) is not None:
            novo.set(atributo, doc_pr.get(atributo))
    return novo


def _filho_para_grupo(obj: ObjetoOpaco, caixa: tuple, origem: tuple, trocas: dict):
    """O elemento do filho, pronto para entrar no grupo: xfrm relativo ao canto `origem` e
    cNvPr vindo do wp:docPr. `caixa` = (x, y, w, h) na folha, em EMU."""
    raiz = _parse(obj.xml)
    achado = _interno(raiz)
    if achado is None:
        raise GrupoRecusado(pode_agrupar(obj) or "Objeto que não se agrupa.")
    quadro, _dados, filho = achado
    tipo = _tipo_do_filho(filho)
    if tipo is None:
        raise GrupoRecusado("Objeto que não se agrupa.")
    doc_pr = quadro.find(_WP % "docPr")
    filho = copy.deepcopy(filho)
    x, y, w, h = caixa
    if tipo == "wgp":
        filho.tag = _WPG % "grpSp"
        xfrm = _xfrm_do(filho, "wgp")
        _definir_xfrm(xfrm, x - origem[0], y - origem[1], w, h, conservar_filhos=True)
    else:
        xfrm = _xfrm_do(filho, tipo)
        _definir_xfrm(xfrm, x - origem[0], y - origem[1], w, h, conservar_filhos=False)
    if doc_pr is not None:
        if tipo == "wsp":
            for velho in filho.findall(_WPS % "cNvPr"):
                filho.remove(velho)
            filho.insert(0, _cnvpr(_WPS % "cNvPr", doc_pr))
        elif tipo == "wgp":
            for velho in filho.findall(_WPG % "cNvPr"):
                filho.remove(velho)
            filho.insert(0, _cnvpr(_WPG % "cNvPr", doc_pr))
        else:
            c = filho.find("%s/%s" % (_PIC % "nvPicPr", _PIC % "cNvPr"))
            if c is not None:
                for atributo in ("id", "name", "descr", "title"):
                    if doc_pr.get(atributo) is not None:
                        c.set(atributo, doc_pr.get(atributo))
    _trocar_rids(filho, trocas)
    return filho


def agrupar(itens, ident: int = 1, rotulo: str | None = None) -> ObjetoOpaco:
    """O grupo dos objetos de `itens`: [(ObjetoOpaco, (x, y, largura, altura)), ...], com o
    retangulo na folha em EMU (onde o objeto esta' desenhado). Na ordem de baixo para cima (a ordem
    de pintura dentro do grupo). `ident`: o `wp:docPr id` do grupo. GrupoRecusado se algum objeto
    nao serve, ha' menos de dois ou mais de `MAXIMO_DE_MEMBROS`."""
    itens = list(itens)
    if len(itens) < 2:
        raise GrupoRecusado("Escolha dois objetos ou mais para agrupar.")
    if len(itens) > MAXIMO_DE_MEMBROS:
        raise GrupoRecusado(f"Há objetos demais para agrupar de uma vez (o máximo é {MAXIMO_DE_MEMBROS}).")
    for obj, caixa in itens:
        motivo = pode_agrupar(obj)
        if motivo:
            raise GrupoRecusado(motivo)
        if len(caixa) != 4 or not all(isinstance(v, (int, float)) and math.isfinite(v) for v in caixa):
            raise GrupoRecusado("Um dos objetos está fora da página.")
    caixas = [(mf.limitar_posicao(c[0]), mf.limitar_posicao(c[1]), max(0, int(round(c[2]))),
               max(0, int(round(c[3])))) for _o, c in itens]
    x0 = min(c[0] for c in caixas)
    y0 = min(c[1] for c in caixas)
    x1 = max(c[0] + c[2] for c in caixas)
    y1 = max(c[1] + c[3] for c in caixas)
    cx = mf.limitar_tamanho(x1 - x0, zero=x1 - x0 <= 0)
    cy = mf.limitar_tamanho(y1 - y0, zero=y1 - y0 <= 0)

    relacoes: list = []
    partes: list = []
    nomes_de_partes: set = set()
    previa = None
    z_maximo = 0
    quebras = set()
    prof = 0
    filhos = []
    for n, (obj, _c) in enumerate(itens):
        trocas = {}
        usados = _rids_usados(_parse(obj.xml))
        for rid, tipo, alvo, externo in obj.relacoes:
            if rid not in usados:
                continue
            novo = f"rIdG{len(relacoes) + 1}"
            trocas[rid] = novo
            relacoes.append((novo, tipo, alvo, externo))
        for parte in _fecho(obj.partes, obj.relacoes):
            if parte.nome not in nomes_de_partes:
                nomes_de_partes.add(parte.nome)
                partes.append(parte)
        if previa is None and obj.previa:
            previa = obj.previa
        z = posicao.z_de(obj.xml)
        if z is not None:
            z_maximo = max(z_maximo, z)
        est = posicao.estado(obj.xml)
        if est is not None:
            quebras.add(est.quebra)
        filho = _filho_para_grupo(obj, caixas[n], (x0, y0), trocas)
        prof = max(prof, 1 + (1 if etree.QName(filho).localname == "grpSp" else 0) + _profundidade(filho))
        filhos.append(filho)
    if prof > MAXIMA_PROFUNDIDADE:
        raise GrupoRecusado("Há grupos demais dentro de grupos.")

    primeiro = _parse(itens[0][0].xml)
    quadro_1 = _interno(primeiro)[0]
    r = etree.Element(q("r"), nsmap=NSMAP)
    rpr = primeiro.find(q("rPr")) if primeiro.tag == q("r") else None
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    ac = etree.SubElement(r, _MC % "AlternateContent")
    escolha = etree.SubElement(ac, _MC % "Choice", Requires="wpg")
    desenho = etree.SubElement(escolha, q("drawing"))
    anc = etree.SubElement(desenho, _WP % "anchor")
    for atributo, valor in quadro_1.attrib.items():
        if etree.QName(atributo).namespace is None:
            anc.set(atributo, valor)
    anc.set("simplePos", "0")
    anc.set("relativeHeight", str(min(max(z_maximo, 0), 2 ** 32 - 1)))
    anc.set("behindDoc", "0")
    etree.SubElement(anc, _WP % "simplePos", x="0", y="0")
    for tag, deslocamento in (("positionH", x0), ("positionV", y0)):
        pos = etree.SubElement(anc, _WP % tag, relativeFrom="page")
        etree.SubElement(pos, _WP % "posOffset").text = str(deslocamento)
    etree.SubElement(anc, _WP % "extent", cx=str(cx), cy=str(cy))
    etree.SubElement(anc, _WP % "effectExtent", l="0", t="0", r="0", b="0")
    etree.SubElement(anc, _WP % "wrapNone")
    etree.SubElement(anc, _WP % "docPr", id=str(max(1, int(ident))), name=rotulo or f"Grupo {ident}")
    etree.SubElement(anc, _WP % "cNvGraphicFramePr")
    grafico = etree.SubElement(anc, _A % "graphic")
    dados = etree.SubElement(grafico, _A % "graphicData", uri=WPG_NS)
    wgp = etree.SubElement(dados, _WPG % "wgp")
    etree.SubElement(wgp, _WPG % "cNvGrpSpPr")
    gpr = etree.SubElement(wgp, _WPG % "grpSpPr")
    xfrm = etree.SubElement(gpr, _A % "xfrm")
    etree.SubElement(xfrm, _A % "off", x="0", y="0")
    etree.SubElement(xfrm, _A % "ext", cx=str(cx), cy=str(cy))
    etree.SubElement(xfrm, _A % "chOff", x="0", y="0")
    etree.SubElement(xfrm, _A % "chExt", cx=str(cx), cy=str(cy))
    for f in filhos:
        # No espaco do filho a origem e' o canto do grupo (0, 0): o xfrm ja' vem relativo.
        wgp.append(f)
    quebra = next(iter(quebras)) if len(quebras) == 1 else "frente"
    xml = etree.tostring(r)
    novo = formas._objeto(xml, relacoes=tuple(relacoes), partes=tuple(partes), previa=previa,
                          ignoraveis=itens[0][0].ignoraveis)
    if quebra not in ("frente",):
        quebra = "quadrado" if quebra in ("comprimido", "atraves") else quebra
        try:
            novo = replace(novo, xml=posicao.aplicar(novo.xml, posicao.Mudanca(quebra=quebra)))
        except posicao.PosicaoRecusada:
            pass
    return novo


# -- desagrupar ----------------------------------------------------------------------------------

def _escala(xfrm, cx: int, cy: int) -> tuple:
    """(chOff x, chOff y, fator x, fator y) do grupo: filho (coordenada do filho) -> folha (EMU,
    relativo ao canto do grupo). Sem `chOff`/`chExt`, a coordenada do filho e' a do proprio grupo."""
    off = xfrm.find(_A % "off") if xfrm is not None else None
    ch_off = xfrm.find(_A % "chOff") if xfrm is not None else None
    ch_ext = xfrm.find(_A % "chExt") if xfrm is not None else None
    base = ch_off if ch_off is not None else off
    ox = fx._int(base.get("x")) if base is not None else 0
    oy = fx._int(base.get("y")) if base is not None else 0
    ew = fx._int(ch_ext.get("cx")) if ch_ext is not None else cx
    eh = fx._int(ch_ext.get("cy")) if ch_ext is not None else cy
    return ox, oy, (cx / ew if ew else 1.0), (cy / eh if eh else 1.0)


def _tem_filho_estranho(wgp) -> bool:
    return any(isinstance(f.tag, str) and etree.QName(f).localname not in _FILHOS | {
        "cNvGrpSpPr", "grpSpPr", "cNvPr", "extLst"} for f in wgp)


def pode_desagrupar(obj: ObjetoOpaco | None) -> str | None:
    """None se o grupo se desagrupa; senao, o motivo."""
    if not eh_grupo(obj):
        return "Selecione um grupo de objetos."
    wgp = _interno(_parse(obj.xml))[2]
    filhos = [f for f in wgp if isinstance(f.tag, str) and etree.QName(f).localname in _FILHOS]
    if not filhos:
        return "O grupo está vazio."
    if len(filhos) > MAXIMO_DE_MEMBROS:
        return f"O grupo tem objetos demais para desagrupar (o máximo é {MAXIMO_DE_MEMBROS})."
    if _tem_filho_estranho(wgp):
        return "O grupo tem elementos que o EditDoc não separa (gráfico, objeto ou outro)."
    return None


def desagrupar(obj: ObjetoOpaco, retangulo: tuple, ident: int = 1) -> list[ObjetoOpaco]:
    """Os objetos do grupo, soltos, na ordem de baixo para cima. `retangulo`: (x, y, largura,
    altura) do grupo na folha, em EMU. Cada um ganha `wp:anchor` relativo a' pagina, o
    `relativeHeight` do grupo (mais a posicao na ordem, para a pintura manter a ordem) e o id
    `ident`, `ident + 1`... GrupoRecusado se o grupo nao se separa sem perda."""
    motivo = pode_desagrupar(obj)
    if motivo:
        raise GrupoRecusado(motivo)
    raiz = _parse(obj.xml)
    quadro, _dados, wgp = _interno(raiz)
    gx, gy, gw, gh = (mf.limitar_posicao(retangulo[0]), mf.limitar_posicao(retangulo[1]),
                      max(0, int(round(retangulo[2]))), max(0, int(round(retangulo[3]))))
    gpr = wgp.find(_WPG % "grpSpPr")
    xfrm = gpr.find(_A % "xfrm") if gpr is not None else None
    if xfrm is not None and (xfrm.get("rot") or xfrm.get("flipH") or xfrm.get("flipV")) and \
            (fx._int(xfrm.get("rot")) or fx._sim(xfrm.get("flipH")) or fx._sim(xfrm.get("flipV"))):
        raise GrupoRecusado("O grupo está girado ou espelhado: desfaça o giro antes de desagrupar.")
    ox, oy, ex, ey = _escala(xfrm, gw, gh)
    z0 = posicao.z_de(obj.xml) or 0
    filhos = [f for f in wgp if isinstance(f.tag, str) and etree.QName(f).localname in _FILHOS]
    saida = []
    for n, filho in enumerate(filhos):
        tipo = {"wsp": "wsp", "pic": "pic", "grpSp": "wgp"}[etree.QName(filho).localname]
        copia = copy.deepcopy(filho)
        xf = _xfrm_do(copia, tipo)
        off, ext = xf.find(_A % "off"), xf.find(_A % "ext")
        fx0 = fx._int(off.get("x")) if off is not None else 0
        fy0 = fx._int(off.get("y")) if off is not None else 0
        fw = max(0, fx._int(ext.get("cx"))) if ext is not None else 0
        fh = max(0, fx._int(ext.get("cy"))) if ext is not None else 0
        x = gx + round((fx0 - ox) * ex)
        y = gy + round((fy0 - oy) * ey)
        w = mf.limitar_tamanho(fw * ex, zero=fw == 0)
        h = mf.limitar_tamanho(fh * ey, zero=fh == 0)
        nome_obj = None
        if tipo == "wgp":
            copia.tag = _WPG % "wgp"
            _definir_xfrm(xf, 0, 0, w, h, conservar_filhos=True)
            nome_obj = copia.find(_WPG % "cNvPr")
            uri = WPG_NS
        elif tipo == "wsp":
            _definir_xfrm(xf, 0, 0, w, h, conservar_filhos=False)
            nome_obj = copia.find(_WPS % "cNvPr")
            uri = WPS_NS
        else:
            _definir_xfrm(xf, 0, 0, w, h, conservar_filhos=False)
            nome_obj = copia.find("%s/%s" % (_PIC % "nvPicPr", _PIC % "cNvPr"))
            uri = PIC_NS
        rot = fx._int(xf.get("rot"))
        rids = _rids_usados(copia)
        relacoes = tuple(r for r in obj.relacoes if r[0] in rids)
        partes = _fecho(obj.partes, relacoes)
        r_el = etree.Element(q("r"), nsmap=NSMAP)
        rpr_g = _parse(obj.xml).find(q("rPr"))
        if rpr_g is not None:
            r_el.append(copy.deepcopy(rpr_g))
        if tipo == "pic":
            desenho = etree.SubElement(r_el, q("drawing"))
        else:
            ac = etree.SubElement(r_el, _MC % "AlternateContent")
            escolha = etree.SubElement(ac, _MC % "Choice", Requires="wpg" if tipo == "wgp" else "wps")
            desenho = etree.SubElement(escolha, q("drawing"))
        anc = etree.SubElement(desenho, _WP % "anchor")
        for atributo, valor in quadro.attrib.items():
            if etree.QName(atributo).namespace is None:
                anc.set(atributo, valor)
        anc.set("simplePos", "0")
        anc.set("relativeHeight", str(min(max(z0 - (len(filhos) - 1 - n), 0), 2 ** 32 - 1)))
        etree.SubElement(anc, _WP % "simplePos", x="0", y="0")
        for tag, deslocamento in (("positionH", x), ("positionV", y)):
            pos = etree.SubElement(anc, _WP % tag, relativeFrom="page")
            etree.SubElement(pos, _WP % "posOffset").text = str(mf.limitar_posicao(deslocamento))
        etree.SubElement(anc, _WP % "extent", cx=str(w), cy=str(h))
        if rot:
            l, t, rr, b = formas.efeito_do_giro(w, h, (rot / 60000.0) % 360.0, 0)
        else:
            l = t = rr = b = 0
        etree.SubElement(anc, _WP % "effectExtent", l=str(l), t=str(t), r=str(rr), b=str(b))
        envolvimento = next((f for f in quadro if isinstance(f.tag, str)
                             and etree.QName(f).localname in ("wrapNone", "wrapSquare",
                                                              "wrapTopAndBottom")), None)
        anc.append(copy.deepcopy(envolvimento) if envolvimento is not None
                   else etree.Element(_WP % "wrapNone"))
        nome = (nome_obj.get("name") if nome_obj is not None else None) or f"Objeto {ident + n}"
        doc_pr = etree.SubElement(anc, _WP % "docPr", id=str(max(1, int(ident) + n)), name=nome)
        if nome_obj is not None:
            for atributo in ("descr", "title"):
                if nome_obj.get(atributo) is not None:
                    doc_pr.set(atributo, nome_obj.get(atributo))
            if tipo != "pic":
                copia.remove(nome_obj)
        etree.SubElement(anc, _WP % "cNvGraphicFramePr")
        grafico = etree.SubElement(anc, _A % "graphic")
        dados = etree.SubElement(grafico, _A % "graphicData", uri=uri)
        dados.append(copia)
        novo = formas._objeto(etree.tostring(r_el), relacoes=relacoes, partes=partes,
                              previa=obj.previa, ignoraveis=obj.ignoraveis)
        saida.append(novo)
    return saida


__all__ = ["GrupoRecusado", "MAXIMO_DE_MEMBROS", "MAXIMA_PROFUNDIDADE", "agrupar", "desagrupar",
           "eh_grupo", "pode_agrupar", "pode_desagrupar"]
