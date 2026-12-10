"""Pintura das bordas de pagina e dos numeros de linha, e o plano das linhas numeradas.

So' pintura: o que vale vem do `w:sectPr` (`formato_docx/pagina_visual.py`) e a conta de onde cada
coisa cai, de `modelo/pagina_visual.py`. A funcao que une isto a' folha e' `interface/decoracoes.py`
(pintada por cima do corpo, na tela, no PDF e na impressao; a marca d'agua e' um objeto do
cabecalho e passa por `ponte_qt/flutuantes.py`).

- `desenhar_bordas`: cada lado com o estilo do arquivo (simples, dupla, tripla, pontilhada,
  tracejada, ondulada, relevo...). O estilo que o EditDoc nao conhece (as bordas de arte do Word)
  sai como linha simples. A sombra de um lado e' uma barra cinza deslocada para fora.
- `plano_de_linhas`: percorre o documento UMA vez por mudanca e guarda, por pagina do Qt, a linha de
  base e o numero de cada linha numerada. Fica de fora o paragrafo em tabela, o paragrafo com
  `w:suppressLineNumbers` e a secao sem `w:lnNumType`.
- `desenhar_numeros`: os numeros alinhados a' direita, na margem de dentro da coluna.
"""

from __future__ import annotations

import math
from dataclasses import dataclass

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetricsF, QPainter, QPainterPath, QPen, QTextCursor

from editdoc.formato_docx import pagina_visual as fx
from editdoc.modelo import pagina_visual as mod
from editdoc.modelo.pagina_visual import Borda, BordasPagina
from editdoc.ponte_qt import propriedades as pq_props
from editdoc.ponte_qt import secoes as pq_secoes

#: Mais linhas que isto num documento: os numeros de linha nao sao pintados (o plano ficaria caro).
LINHAS_MAXIMAS = 300_000
TWIPS_POR_PONTO = 20.0
_CINZA_SOMBRA = QColor(0x80, 0x80, 0x80)


def cor_da_borda(borda: Borda) -> QColor:
    """A cor da borda: "auto" e' preto, como no Word."""
    if borda.cor and borda.cor.lower() != "auto":
        cor = QColor("#" + borda.cor)
        if cor.isValid():
            return cor
    return QColor(0, 0, 0)


def _clara(cor: QColor) -> QColor:
    return QColor(round(cor.red() + (255 - cor.red()) * 0.65),
                  round(cor.green() + (255 - cor.green()) * 0.65),
                  round(cor.blue() + (255 - cor.blue()) * 0.65))


def _caneta(cor: QColor, largura: float, tracejado: Qt.PenStyle = Qt.PenStyle.SolidLine,
            quadrada: bool = True) -> QPen:
    c = QPen(cor)
    c.setWidthF(max(largura, 1.0))
    c.setStyle(tracejado)
    c.setCapStyle(Qt.PenCapStyle.SquareCap if quadrada else Qt.PenCapStyle.FlatCap)
    c.setJoinStyle(Qt.PenJoinStyle.MiterJoin)
    return c


def _paralela(x1: float, y1: float, x2: float, y2: float, deslocamento: float):
    """A reta (x1, y1)-(x2, y2) deslocada `deslocamento` para o lado "de dentro" (perpendicular)."""
    if y1 == y2:
        return x1, y1 + deslocamento, x2, y2 + deslocamento
    return x1 + deslocamento, y1, x2 + deslocamento, y2


def _onda(painter: QPainter, x1, y1, x2, y2, largura: float, cor: QColor, deslocamento=0.0) -> None:
    """Linha ondulada: amplitude de uma espessura, comprimento de onda de seis."""
    horizontal = y1 == y2
    comprimento = math.hypot(x2 - x1, y2 - y1)
    passo = max(largura * 6.0, 60.0)
    n = max(2, int(comprimento / (passo / 8.0)))
    caminho = QPainterPath()
    for i in range(n + 1):
        t = i / n
        s = math.sin(t * comprimento / passo * 2 * math.pi) * largura
        if horizontal:
            p = QPointF(x1 + (x2 - x1) * t, y1 + s + deslocamento)
        else:
            p = QPointF(x1 + s + deslocamento, y1 + (y2 - y1) * t)
        caminho.moveTo(p) if i == 0 else caminho.lineTo(p)
    painter.setPen(_caneta(cor, largura * 0.6, quadrada=False))
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.drawPath(caminho)


def _reta(painter: QPainter, x1, y1, x2, y2, pen: QPen) -> None:
    painter.setPen(pen)
    painter.drawLine(QPointF(x1, y1), QPointF(x2, y2))


def desenhar_lado(painter: QPainter, lado: str, reta: tuple, borda: Borda) -> None:
    """Pinta um lado da borda (`reta`: x1, y1, x2, y2 em twips, o centro da linha)."""
    x1, y1, x2, y2 = reta
    w = max(borda.espessura_pt() * TWIPS_POR_PONTO, 6.0)  # nunca abaixo de 0,3 pt na tela
    cor = cor_da_borda(borda)
    estilo = borda.estilo
    if estilo in ("dotted", "dashed", "dotDash", "dotDotDash"):
        tracos = {"dotted": Qt.PenStyle.DotLine, "dashed": Qt.PenStyle.DashLine,
                  "dotDash": Qt.PenStyle.DashDotLine, "dotDotDash": Qt.PenStyle.DashDotDotLine}
        _reta(painter, x1, y1, x2, y2, _caneta(cor, w, tracos[estilo], quadrada=False))
    elif estilo == "double":
        for d in (-w / 3.0, w / 3.0):
            _reta(painter, *_paralela(x1, y1, x2, y2, d), _caneta(cor, w / 3.0))
    elif estilo == "triple":
        for d in (-2 * w / 5.0, 0.0, 2 * w / 5.0):
            _reta(painter, *_paralela(x1, y1, x2, y2, d), _caneta(cor, w / 5.0))
    elif estilo in ("thinThickSmallGap", "thickThinSmallGap", "thinThickThinSmallGap"):
        if estilo == "thinThickThinSmallGap":
            partes = ((-0.4, 0.2), (0.0, 0.4), (0.4, 0.2))
        elif estilo == "thinThickSmallGap":
            partes = ((-0.375, 0.25), (0.25, 0.5))
        else:
            partes = ((-0.25, 0.5), (0.375, 0.25))
        for d, f in partes:
            _reta(painter, *_paralela(x1, y1, x2, y2, d * w), _caneta(cor, w * f))
    elif estilo in ("wave", "doubleWave"):
        if estilo == "doubleWave":
            _onda(painter, x1, y1, x2, y2, w * 0.5, cor, -w)
            _onda(painter, x1, y1, x2, y2, w * 0.5, cor, w)
        else:
            _onda(painter, x1, y1, x2, y2, w, cor)
    elif estilo in ("outset", "inset", "threeDEmboss", "threeDEngrave"):
        saliente = estilo in ("outset", "threeDEmboss")
        claro = lado in ("superior", "esquerda")
        painter_cor = _clara(cor) if claro == saliente else cor
        _reta(painter, x1, y1, x2, y2, _caneta(painter_cor, w))
    else:  # single, thick e o que for de arte
        _reta(painter, x1, y1, x2, y2, _caneta(cor, w))


def desenhar_bordas(painter: QPainter, bordas: BordasPagina, largura_tw: float, altura_tw: float,
                    margem_sup_tw: float, margem_inf_tw: float, margem_esq_tw: float,
                    margem_dir_tw: float) -> None:
    """As bordas da folha. `painter` ja' em twips da folha (origem no canto de cima, a esquerda)."""
    retas = mod.retangulos_das_bordas(bordas, largura_tw, altura_tw, margem_sup_tw, margem_inf_tw,
                                      margem_esq_tw, margem_dir_tw)
    if not retas:
        return
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    for nome, borda in bordas.lados():
        reta = retas.get(nome)
        if reta is None:
            continue
        borda = borda.limitada()
        if borda.sombra and nome in ("inferior", "direita"):
            w = max(borda.espessura_pt() * TWIPS_POR_PONTO, 6.0)
            x1, y1, x2, y2 = reta
            desl = w * 1.6
            sombra = (x1 + desl, y1 + desl, x2 + desl, y2 + desl)
            _reta(painter, *sombra, _caneta(_CINZA_SOMBRA, w))
        desenhar_lado(painter, nome, reta, borda)
    painter.restore()


# -- numeros de linha ---------------------------------------------------------------------------

@dataclass(frozen=True)
class LinhaNumerada:
    """Uma linha numerada: a linha de base (twips do documento), o numero e a fonte."""
    base_y: float
    numero: int
    pontos: float
    familia: str
    distancia_tw: int


#: (chave, plano) do ultimo `plano_de_linhas` por documento.
_PLANOS: dict[int, tuple[tuple, dict]] = {}


def _tem_numeracao(secoes) -> list:
    return [fx.linhas_de(s.original or s.extras) for s in secoes]


def plano_de_linhas(layout) -> dict[int, list[LinhaNumerada]]:
    """pagina do Qt -> as linhas numeradas dela (so' as que mostram numero), em cache enquanto o
    texto, as secoes e a geometria nao mudam. {} quando nenhuma secao numera as linhas."""
    doc = layout.doc
    secoes = layout.secoes.secoes_atuais()
    configs = _tem_numeracao(secoes)
    if not any(c is not None for c in configs):
        return {}
    chave = (doc.revision(), layout.geracao_das_secoes(), doc.pageCount(), round(layout.hb, 3),
             tuple(configs), len(secoes))
    atual = _PLANOS.get(id(doc))
    if atual is not None and atual[0] == chave:
        return atual[1]
    plano = _montar_plano(layout, configs)
    if len(_PLANOS) > 8:
        _PLANOS.clear()
    _PLANOS[id(doc)] = (chave, plano)
    return plano


def _montar_plano(layout, configs: list) -> dict[int, list[LinhaNumerada]]:
    doc = layout.doc
    mapa = layout.mapa
    limites = [pos for pos, _ident in pq_secoes.quebras_de_secao(doc)]
    dl = doc.documentLayout()
    base_fonte = doc.defaultFont()
    linhas: list[tuple[int, int]] = []
    #: (pagina do Qt, linha de base, pontos, familia, secao) de cada linha de `linhas`
    posicoes: list[tuple[int, float, float, str, int]] = []
    bloco = doc.begin()
    secao = 0
    while bloco.isValid() and len(linhas) < LINHAS_MAXIMAS:
        while secao < len(limites) and bloco.position() > limites[secao]:
            secao += 1
        if (configs[min(secao, len(configs) - 1)] is None or not bloco.isVisible()
                or QTextCursor(bloco).currentTable() is not None
                or fx.ppr_suprime_linhas(pq_props.extras_de_ppr(bloco.blockFormat()))):
            bloco = bloco.next()
            continue
        topo = dl.blockBoundingRect(bloco)
        lay = bloco.layout()
        pontos, familia = _fonte_do_bloco(bloco, base_fonte)
        total = lay.lineCount() if lay is not None else 0
        if total == 0:
            p = layout.pagina_qt_de_y(topo.top() + 1.0)
            linhas.append((mapa.folha_da_pagina(p), secao))
            posicoes.append((p, topo.top() + pontos * TWIPS_POR_PONTO, pontos, familia, secao))
        for k in range(total):
            linha = lay.lineAt(k)
            y = topo.top() + linha.y()
            p = layout.pagina_qt_de_y(y + linha.height() / 2.0)
            linhas.append((mapa.folha_da_pagina(p), secao))
            posicoes.append((p, y + linha.ascent(), pontos, familia, secao))
        bloco = bloco.next()
    numeros = mod.numerar_linhas(linhas, configs)
    plano: dict[int, list[LinhaNumerada]] = {}
    for (p, base_y, pontos, familia, sec), numero in zip(posicoes, numeros):
        if numero is not None:
            plano.setdefault(p, []).append(LinhaNumerada(
                base_y, numero, pontos, familia, configs[sec].distancia_efetiva_tw()))
    return plano


def _fonte_do_bloco(bloco, padrao: QFont) -> tuple[float, str]:
    """(pontos, familia) do primeiro trecho do bloco (o numero usa a fonte da linha)."""
    it = bloco.begin()
    while not it.atEnd():
        frag = it.fragment()
        if frag.isValid():
            cf = frag.charFormat()
            pontos = cf.fontPointSize()
            familias = cf.fontFamilies() or []
            familia = familias[0] if familias else padrao.family()
            return (pontos if pontos > 0 else (padrao.pointSizeF() or 11.0)), str(familia)
        it += 1
    return (padrao.pointSizeF() if padrao.pointSizeF() > 0 else 11.0), padrao.family()


def desenhar_numeros(painter: QPainter, layout, n: int, cfg) -> None:
    """Os numeros de linha da folha `n`. `painter` em twips da folha, sem a translacao do corpo;
    `cfg`: a pagina efetiva da folha (margens)."""
    plano = plano_de_linhas(layout)
    if not plano:
        return
    mapa = layout.mapa
    painter.save()
    painter.setPen(QColor(0, 0, 0))
    fontes: dict[tuple, QFont] = {}
    for p in mapa.paginas_da_folha(n):
        itens = plano.get(p)
        if not itens:
            continue
        topo = mapa.topo(p)
        x_dir = cfg.margem_esq_tw + mapa.deslocamento(p)
        for item in itens:
            y = cfg.margem_sup_tw + (item.base_y - topo)
            if y < 0 or y > cfg.altura_tw:
                continue
            chave = (item.familia, round(item.pontos * 2))
            fonte = fontes.get(chave)
            if fonte is None:
                fonte = QFont(item.familia)
                fonte.setPixelSize(max(1, round(item.pontos * TWIPS_POR_PONTO)))
                fontes[chave] = fonte
            painter.setFont(fonte)
            texto = str(item.numero)
            largura = QFontMetricsF(fonte).horizontalAdvance(texto)
            painter.drawText(QPointF(x_dir - item.distancia_tw - largura, y), texto)
    painter.restore()


__all__ = ["desenhar_bordas", "desenhar_lado", "desenhar_numeros", "plano_de_linhas",
           "cor_da_borda", "LinhaNumerada"]
