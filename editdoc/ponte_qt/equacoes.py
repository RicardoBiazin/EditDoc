"""Equacoes na tela, no PDF e na impressao (0.1.49): caixas de matematica pintadas com o QPainter.

A arvore de `modelo/equacao.py` (lida do OMML por `formato_docx/omml.py`) vira uma arvore de caixas
(`Cx`: largura, altura acima e abaixo da linha de base) como na composicao do TeX: fracao com barra,
raiz, indices, operadores grandes com limites, delimitadores que crescem com o conteudo, matriz,
acento e barra. Tudo e' vetorial (texto e `QPainterPath`), entao serve igual a tela, o PDF e a
impressora. A fonte e' a Cambria Math do Windows; sem ela, a primeira que existir da lista, e por
fim a do documento (o offscreen dos testes nao tem fonte nenhuma: as caixas saem do mesmo jeito).

Na linha de texto a equacao e' um objeto do Qt: `AlignNormal` (a base do objeto na linha de base
do texto) quando ela pouco desce, e `AlignMiddle` quando desce (fracao, matriz). No AlignMiddle o
centro do objeto fica um quarto da altura do x da fonte do texto acima da linha de base, e o Qt o
pinta centrado na caixa da linha: a caixa e' feita simetrica em volta desse ponto e alta o
bastante para mandar na linha (`_altura_do_objeto`, `_topo_da_linha`), de modo que a linha de
base da equacao cai na do texto. `x^2` simples nao cresce a linha.

Limites: a arvore ja' vem limitada (`omml.ler`); aqui a profundidade e' conferida de novo e uma
equacao mais larga que a linha e' reduzida (ate' 40%) em vez de sair da folha.
"""

from __future__ import annotations

import math

from PySide6.QtCore import QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import (QColor, QFont, QFontDatabase, QFontMetrics, QFontMetricsF, QImage,
                           QPainter, QPainterPath, QPen)

from editdoc import log_interno
from editdoc.formato_docx import omml
from editdoc.modelo import equacao as eq

log = log_interno.obter(__name__)

#: Fontes de matematica, na ordem de preferencia.
FAMILIAS = ("Cambria Math", "STIX Two Math", "Segoe UI Symbol", "Times New Roman")
_TWIPS_POR_PONTO = 20.0
#: Escala minima de uma equacao mais larga que a linha.
ESCALA_MINIMA = 0.4
#: Cinza nao: a equacao e' texto, usa a cor do texto.
_COR_PADRAO = QColor(0, 0, 0)

_FAMILIA: list = []  # [familia] depois da primeira consulta
_FONTES: dict = {}
_METRICAS: dict = {}
_SUPORTE: dict = {}


def esquecer_fontes() -> None:
    """Zera os caches de fonte (os testes carregam fontes depois do primeiro uso)."""
    _FAMILIA.clear()
    _FONTES.clear()
    _METRICAS.clear()
    _SUPORTE.clear()
    _CAIXAS.clear()


def familia() -> str:
    """A primeira fonte da lista que o Qt conhece; "" se nenhuma (usa a fonte padrao)."""
    if not _FAMILIA:
        try:
            conhecidas = {f.lower(): f for f in QFontDatabase.families()}
        except Exception:  # noqa: BLE001 - sem banco de fontes (offscreen)
            conhecidas = {}
        achada = ""
        for f in FAMILIAS:
            if f.lower() in conhecidas:
                achada = conhecidas[f.lower()]
                break
        _FAMILIA.append(achada)
    return _FAMILIA[0]


def _fonte(px: float, negrito: bool = False, italico: bool = False) -> QFont:
    chave = (max(1, round(px)), negrito, italico, familia())
    f = _FONTES.get(chave)
    if f is None:
        f = QFont(chave[3]) if chave[3] else QFont()
        f.setPixelSize(chave[0])
        f.setBold(negrito)
        f.setItalic(italico)
        f.setStyleStrategy(QFont.StyleStrategy.PreferOutline)
        f.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
        _FONTES[chave] = f
    return f


def _metrica(fonte: QFont) -> QFontMetricsF:
    chave = (fonte.pixelSize(), fonte.bold(), fonte.italic(), fonte.family())
    m = _METRICAS.get(chave)
    if m is None:
        m = QFontMetricsF(fonte)
        _METRICAS[chave] = m
    return m


def _suporta(fonte: QFont, cp: int) -> bool:
    chave = (fonte.family(), cp)
    v = _SUPORTE.get(chave)
    if v is None:
        v = bool(QFontMetricsF(fonte).inFontUcs4(cp))
        _SUPORTE[chave] = v
    return v


# -- alfabeto matematico -----------------------------------------------------------------------

def _italico(c: str) -> str:
    o = ord(c)
    if "A" <= c <= "Z":
        return chr(0x1D434 + o - 65)
    if "a" <= c <= "z":
        return "ℎ" if c == "h" else chr(0x1D44E + o - 97)
    if 0x3B1 <= o <= 0x3C9:
        return chr(0x1D6FC + o - 0x3B1)
    if c == "ϑ":
        return "\U0001D717"
    if c == "ϕ":
        return "\U0001D719"
    if c == "ϵ":
        return "\U0001D716"
    return c


def _negrito(c: str, italico: bool) -> str:
    o = ord(c)
    if "A" <= c <= "Z":
        return chr((0x1D468 if italico else 0x1D400) + o - 65)
    if "a" <= c <= "z":
        return chr((0x1D482 if italico else 0x1D41A) + o - 97)
    if "0" <= c <= "9":
        return chr(0x1D7CE + o - 48)
    return c


def _mapear(texto: str, sty: str | None, px: float) -> tuple[str, bool, bool]:
    """(texto a pintar, italico por fonte, negrito por fonte). Com a fonte matematica o italico e o
    negrito saem dos caracteres do bloco "alfanumerico matematico"; sem ela, do estilo da fonte."""
    if sty in ("p", "nor"):
        return texto, False, False
    f = _fonte(px)
    alfa = _suporta(f, 0x1D44E) and _suporta(f, 0x1D434) and _suporta(f, 0x1D41A)
    if sty is None or sty == "i":
        if alfa:
            return "".join(_italico(c) for c in texto), False, False
        tem_letra = any(c.isalpha() and (c.isascii() or 0x3B1 <= ord(c) <= 0x3C9) for c in texto)
        return texto, tem_letra, False
    if alfa:
        return "".join(_negrito(c, sty == "bi") for c in texto), False, False
    return texto, sty == "bi", True


# -- caixas ------------------------------------------------------------------------------------

class Cx:
    """Uma caixa: `l` largura, `a` altura acima da linha de base, `d` abaixo (unidades de layout)."""
    __slots__ = ("l", "a", "d")

    def __init__(self, l: float = 0.0, a: float = 0.0, d: float = 0.0) -> None:
        self.l, self.a, self.d = l, a, d

    def pintar(self, p: QPainter, x: float, y: float, cor: QColor) -> None:
        return None


class CTexto(Cx):
    __slots__ = ("s", "fonte")

    def __init__(self, s: str, fonte: QFont, l: float, a: float, d: float) -> None:
        super().__init__(l, a, d)
        self.s = s
        self.fonte = fonte

    def pintar(self, p, x, y, cor) -> None:
        if self.s:
            p.setFont(self.fonte)
            p.setPen(cor)
            p.drawText(QPointF(x, y), self.s)


class CGrupo(Cx):
    __slots__ = ("filhos",)

    def __init__(self, l: float, a: float, d: float, filhos: list) -> None:
        super().__init__(l, a, d)
        self.filhos = filhos  # [(Cx, dx, dy)]

    def pintar(self, p, x, y, cor) -> None:
        for c, dx, dy in self.filhos:
            c.pintar(p, x + dx, y + dy, cor)


class CLinha(Cx):
    """Um traco horizontal (barra de fracao, barra da raiz, sobrelinha) de espessura `e`."""
    __slots__ = ("e",)

    def __init__(self, l: float, e: float) -> None:
        super().__init__(l, e / 2.0, e / 2.0)
        self.e = e

    def pintar(self, p, x, y, cor) -> None:
        p.fillRect(QRectF(x, y - self.e / 2.0, self.l, self.e), cor)


class CForma(Cx):
    """Um caminho pintado com o traco (`preencher` False) ou preenchido, com origem em (x, y)."""
    __slots__ = ("caminho", "espessura", "preencher")

    def __init__(self, caminho: QPainterPath, espessura: float, l: float, a: float, d: float,
                 preencher: bool = False) -> None:
        super().__init__(l, a, d)
        self.caminho = caminho
        self.espessura = espessura
        self.preencher = preencher

    def pintar(self, p, x, y, cor) -> None:
        p.save()
        p.translate(x, y)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if self.preencher:
            p.fillPath(self.caminho, cor)
        else:
            caneta = QPen(cor, self.espessura)
            caneta.setCapStyle(Qt.PenCapStyle.FlatCap)
            caneta.setJoinStyle(Qt.PenJoinStyle.MiterJoin)
            p.setPen(caneta)
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawPath(self.caminho)
        p.restore()


# -- estilo ------------------------------------------------------------------------------------

#: Fatores de tamanho por nivel: 0 display, 1 texto, 2 indice, 3 indice do indice.
_FATOR = (1.0, 1.0, 0.7, 0.5)


class Est:
    __slots__ = ("nivel", "px", "base")

    def __init__(self, nivel: int, base: float) -> None:
        self.nivel = nivel
        self.base = base
        self.px = base * _FATOR[nivel]

    def indice(self) -> "Est":
        return Est(2 if self.nivel < 2 else 3, self.base)

    def parte(self) -> "Est":
        """Numerador, denominador (D -> T, T -> S, S -> SS)."""
        return Est(min(self.nivel + 1, 3), self.base)

    def espessura(self) -> float:
        return max(self.px * 0.045, 4.0)

    def eixo(self) -> float:
        return self.px * 0.25


class _Excedeu(Exception):
    pass


class _Montador:
    def __init__(self) -> None:
        self.n = 0

    # -- primitivas
    def texto(self, s: str, est: Est, sty: str | None = None) -> Cx:
        if not s:
            return Cx()
        if sty != "nor":
            s = s.replace("-", "−").replace("*", "∗")  # o Word mostra o sinal de menos
        pintar, ital, neg = _mapear(s, sty, est.px)
        f = _fonte(est.px, neg, ital)
        m = _metrica(f)
        # Espaco que e' so' espaco: a largura do avanco, sem altura.
        if pintar.strip() == "":
            return CTexto(pintar, f, m.horizontalAdvance(pintar), 0.0, 0.0)
        r = m.tightBoundingRect(pintar)
        asc = max(-r.top(), est.px * 0.43)
        desc = max(r.bottom(), 0.0)
        return CTexto(pintar, f, m.horizontalAdvance(pintar), asc, desc)

    def glifo(self, s: str, px: float) -> CTexto:
        f = _fonte(px)
        m = _metrica(f)
        r = m.tightBoundingRect(s)
        return CTexto(s, f, m.horizontalAdvance(s), max(-r.top(), 0.0), max(r.bottom(), 0.0))

    # -- arvore
    def cx(self, no, est: Est, prof: int = 0) -> Cx:
        self.n += 1
        if prof > eq.PROFUNDIDADE_MAXIMA + 8 or self.n > eq.NOS_MAXIMOS * 2:
            raise _Excedeu()
        if isinstance(no, eq.Txt):
            if no.sty != "nor" and len(no.texto) > 1:
                return self.sequencia((no,), est, prof)  # o espaco de cada operador e relacao
            return self.texto(no.texto, est, no.sty)
        if isinstance(no, eq.Seq):
            return self.sequencia(no.itens, est, prof)
        if isinstance(no, eq.Frac):
            return self.fracao(no, est, prof)
        if isinstance(no, eq.Rad):
            return self.raiz(no, est, prof)
        if isinstance(no, (eq.Sup, eq.Sub, eq.SubSup)):
            return self.indices(no, est, prof)
        if isinstance(no, eq.SPre):
            return self.antes(no, est, prof)
        if isinstance(no, eq.Nary):
            return self.nario(no, est, prof)
        if isinstance(no, eq.Delim):
            return self.delimitadores(no, est, prof)
        if isinstance(no, eq.Mat):
            return self.matriz(no, est, prof)
        if isinstance(no, eq.Func):
            return self.funcao(no, est, prof)
        if isinstance(no, eq.Limite):
            return self.limite(no, est, prof)
        if isinstance(no, eq.Acc):
            return self.acento(no, est, prof)
        if isinstance(no, eq.Barra):
            return self.barra(no, est, prof)
        if isinstance(no, eq.Moldura):
            return self.moldura(no, est, prof)
        return Cx()

    def sequencia(self, itens, est: Est, prof: int) -> Cx:
        pecas: list[tuple[Cx, str]] = []
        for it in itens:
            if isinstance(it, eq.Txt) and it.sty != "nor":
                for trecho, classe in _partes_do_texto(it.texto):
                    pecas.append((self.texto(trecho, est, it.sty), classe))
            else:
                classe = "ord"
                if isinstance(it, (eq.Func, eq.Nary)):
                    classe = "op"
                pecas.append((self.cx(it, est, prof + 1), classe))
        if not pecas:
            return Cx()
        if len(pecas) == 1:
            return pecas[0][0]
        classes = [c for _x, c in pecas]
        for i, c in enumerate(classes):
            if c == "bin" and (i == 0 or i == len(classes) - 1
                               or classes[i - 1] in ("bin", "rel", "punct")):
                classes[i] = "ord"  # operador unario: sem espaco
        filhos = []
        x = 0.0
        a = d = 0.0
        compacto = est.nivel >= 2
        for i, (c, _k) in enumerate(pecas):
            if i:
                x += _espaco(classes[i - 1], classes[i], est.px, compacto)
            filhos.append((c, x, 0.0))
            x += c.l
            a = max(a, c.a)
            d = max(d, c.d)
        return CGrupo(x, a, d, filhos)

    def fracao(self, no: eq.Frac, est: Est, prof: int) -> Cx:
        if no.tipo in ("lin", "skw"):
            n = self.cx(no.num, est.parte(), prof + 1)
            dn = self.cx(no.den, est.parte(), prof + 1)
            barra = self.texto("/", est)
            filhos, x, a, d = [], 0.0, 0.0, 0.0
            for c in (n, barra, dn):
                filhos.append((c, x, 0.0))
                x += c.l
                a, d = max(a, c.a), max(d, c.d)
            return CGrupo(x, a, d, filhos)
        parte = est.parte()
        n = self.cx(no.num, parte, prof + 1)
        dn = self.cx(no.den, parte, prof + 1)
        px = est.px
        t = est.espessura() if no.tipo == "bar" else 0.0
        eixo = est.eixo()
        display = est.nivel == 0
        folga = (3.0 if display else 1.0) * est.espessura() if no.tipo == "bar" else \
            (7.0 if display else 3.0) * est.espessura()
        u = max((0.677 if display else 0.394) * px, eixo + t / 2.0 + folga + n.d)
        v = max((0.686 if display else 0.345) * px, folga + t / 2.0 - eixo + dn.a)
        larg = max(n.l, dn.l) + 0.12 * px
        filhos = [(n, (larg - n.l) / 2.0, -u), (dn, (larg - dn.l) / 2.0, v)]
        if t > 0:
            filhos.insert(0, (CLinha(larg, t), 0.0, -eixo))
        return CGrupo(larg, u + n.a, v + dn.d, filhos)

    def raiz(self, no: eq.Rad, est: Est, prof: int) -> Cx:
        corpo = self.cx(no.corpo, est, prof + 1)
        px = est.px
        t = est.espessura()
        folga = t + (0.14 if est.nivel == 0 else 0.08) * px
        a_c = max(corpo.a, 0.6 * px)
        topo = a_c + folga          # altura da linha de cima, acima da linha de base
        fundo = corpo.d
        h = topo + fundo
        sw = 0.5 * px + 0.04 * h    # largura do sinal
        grau = self.cx(no.grau, Est(3, est.base), prof + 1) if no.grau is not None else None
        desloc = 0.0
        if grau is not None:
            desloc = max(0.0, grau.l - 0.45 * sw)
        c = QPainterPath()
        # a perninha, o "V" e a barra (coordenadas em relacao a' linha de base e ao canto esquerdo)
        x0 = desloc
        c.moveTo(x0 + 0.0 * sw, -(topo - 0.58 * h))
        c.lineTo(x0 + 0.16 * sw, -(topo - 0.52 * h))
        c.lineTo(x0 + 0.46 * sw, fundo)
        c.lineTo(x0 + sw, -topo)
        c.lineTo(x0 + sw + corpo.l + 0.12 * px, -topo)
        filhos = [(CForma(c, t * 1.2, 0, topo, fundo), 0.0, 0.0),
                  (corpo, x0 + sw + 0.06 * px, 0.0)]
        asc = topo + t
        if grau is not None:
            y_g = fundo - 0.5 * h * 0.62 - 0.1 * px
            y_g = -(topo - 0.62 * h) if False else -(0.5 * h - fundo) + 0.0
            filhos.append((grau, x0 + 0.04 * sw - grau.l + 0.45 * sw if False else 0.0, y_g))
            asc = max(asc, -y_g + grau.a)
        return CGrupo(x0 + sw + corpo.l + 0.12 * px, asc, fundo, filhos)

    def _escalas(self, base: Cx, est: Est, sub: Cx | None, sup: Cx | None, simples: bool):
        """(u, v): quanto sobe o indice superior e desce o inferior (TeX, regra 18)."""
        px = est.px
        ie = est.indice()
        t = est.espessura()
        xh = 0.43 * px
        u = v = 0.0
        if sup is not None:
            u0 = (0.413 if est.nivel == 0 else 0.363) * px
            queda = 0.0 if simples else base.a - 0.386 * ie.px
            u = max(u0, queda, sup.d + 0.25 * xh)
        if sub is not None:
            v0 = (0.247 if sup is not None else 0.15) * px
            queda = 0.0 if simples else base.d + 0.05 * ie.px
            v = max(v0, queda, sub.a - 0.8 * xh)
        if sup is not None and sub is not None:
            folga = (u - sup.d) - (sub.a - v)
            if folga < 4.0 * t:
                v += 4.0 * t - folga
                psi = 0.8 * xh - (u - sup.d)
                if psi > 0:
                    u += psi
                    v -= psi
        return u, v

    def indices(self, no, est: Est, prof: int) -> Cx:
        base = self.cx(no.base, est, prof + 1)
        ie = est.indice()
        sup = self.cx(no.sup, ie, prof + 1) if isinstance(no, (eq.Sup, eq.SubSup)) else None
        sub = self.cx(no.sub, ie, prof + 1) if isinstance(no, (eq.Sub, eq.SubSup)) else None
        simples = isinstance(base, CTexto) or base.a + base.d <= est.px * 1.1
        u, v = self._escalas(base, est, sub, sup, simples)
        filhos = [(base, 0.0, 0.0)]
        larg_i = 0.0
        asc, desc = base.a, base.d
        if sup is not None:
            filhos.append((sup, base.l, -u))
            larg_i = max(larg_i, sup.l)
            asc = max(asc, u + sup.a)
        if sub is not None:
            filhos.append((sub, base.l, v))
            larg_i = max(larg_i, sub.l)
            desc = max(desc, v + sub.d)
        return CGrupo(base.l + larg_i + 0.03 * est.px, asc, desc, filhos)

    def antes(self, no: eq.SPre, est: Est, prof: int) -> Cx:
        base = self.cx(no.base, est, prof + 1)
        ie = est.indice()
        sup = self.cx(no.sup, ie, prof + 1)
        sub = self.cx(no.sub, ie, prof + 1)
        u, v = self._escalas(base, est, sub, sup, isinstance(base, CTexto))
        larg = max(sup.l, sub.l)
        return CGrupo(larg + base.l, max(base.a, u + sup.a), max(base.d, v + sub.d),
                      [(sup, larg - sup.l, -u), (sub, larg - sub.l, v), (base, larg, 0.0)])

    def nario(self, no: eq.Nary, est: Est, prof: int) -> Cx:
        px = est.px
        integral = no.chr in "∫∬∭∮∯"
        if est.nivel == 0:
            esc = 1.9 if integral else 1.45
        else:
            esc = 1.25 if integral else 1.0
        sim = self.glifo(no.chr, px * esc)
        eixo = est.eixo()
        altura = sim.a + sim.d
        # o simbolo fica centrado no eixo
        desloc = altura / 2.0 - sim.d - eixo   # quanto o simbolo desce (positivo) em relacao a' linha
        desloc = (sim.a - sim.d) / 2.0 - eixo
        topo_sim = eixo + altura / 2.0
        fundo_sim = altura / 2.0 - eixo
        ie = est.indice()
        sup = self.cx(no.sup, ie, prof + 1) if no.sup is not None else None
        sub = self.cx(no.sub, ie, prof + 1) if no.sub is not None else None
        filhos: list = []
        gap = 0.12 * px
        if no.embaixo and est.nivel == 0:
            larg = max(sim.l, sup.l if sup else 0.0, sub.l if sub else 0.0)
            filhos.append((sim, (larg - sim.l) / 2.0, desloc))
            asc = topo_sim
            desc = fundo_sim
            if sup is not None:
                y = -(topo_sim + gap + sup.d)
                filhos.append((sup, (larg - sup.l) / 2.0, y))
                asc = -y + sup.a
            if sub is not None:
                y = fundo_sim + gap + sub.a
                filhos.append((sub, (larg - sub.l) / 2.0, y))
                desc = y + sub.d
        else:
            larg_i = max(sup.l if sup else 0.0, sub.l if sub else 0.0)
            filhos.append((sim, 0.0, desloc))
            asc, desc = topo_sim, fundo_sim
            x = sim.l + (0.03 * px if integral else 0.0)
            if sup is not None:
                y = -(topo_sim - 0.35 * sup.a)
                filhos.append((sup, x, y))
                asc = max(asc, -y + sup.a)
            if sub is not None:
                y = fundo_sim + 0.1 * sub.a
                filhos.append((sub, x - (0.18 * px if integral else 0.0), y))
                desc = max(desc, y + sub.d)
            larg = x + larg_i
        corpo = self.cx(no.corpo, est, prof + 1)
        x = larg + (0.14 * px)
        filhos.append((corpo, x, 0.0))
        return CGrupo(x + corpo.l, max(asc, corpo.a), max(desc, corpo.d), filhos)

    # -- delimitadores
    def delimitador(self, c: str, alvo: float, est: Est, esquerdo: bool) -> Cx:
        """O delimitador `c` com altura `alvo` (centrado no eixo)."""
        px = est.px
        if not c:
            return Cx()
        eixo = est.eixo()
        t = est.espessura()
        if alvo <= 1.25 * px and c not in ("‖",):
            g = self.glifo(c, px)
            return g
        w = {"(": 0.30, ")": 0.30, "[": 0.34, "]": 0.34, "{": 0.44, "}": 0.44, "|": 0.22,
             "⟨": 0.36, "⟩": 0.36, "⌊": 0.34, "⌋": 0.34, "⌈": 0.34, "⌉": 0.34,
             "‖": 0.34}.get(c)
        if w is None:
            g = self.glifo(c, px * max(1.0, alvo / px * 0.9))
            return g
        w = w * px + 0.03 * (alvo - px)
        h = alvo
        p = QPainterPath()
        if c in "()":
            lado = c == "("
            x_ext, x_int = (w * 0.85, w * 0.15) if lado else (w * 0.15, w * 0.85)
            p.moveTo(x_ext, 0)
            p.cubicTo(x_int, h * 0.28, x_int, h * 0.72, x_ext, h)
            fino = w * 0.22
            xi2 = x_int + (fino if lado else -fino)
            p.cubicTo(xi2, h * 0.72, xi2, h * 0.28, x_ext, 0)
            forma = CForma(p, 0, w, 0, 0, True)
        else:
            if c == "[":
                p.moveTo(w * 0.85, 0); p.lineTo(w * 0.2, 0); p.lineTo(w * 0.2, h); p.lineTo(w * 0.85, h)
            elif c == "]":
                p.moveTo(w * 0.15, 0); p.lineTo(w * 0.8, 0); p.lineTo(w * 0.8, h); p.lineTo(w * 0.15, h)
            elif c in "{}":
                k = w * 0.5
                if c == "{":
                    p.moveTo(w * 0.95, 0)
                    p.quadTo(w * 0.5, 0, w * 0.5, k)
                    p.lineTo(w * 0.5, h / 2 - k)
                    p.quadTo(w * 0.5, h / 2, w * 0.05, h / 2)
                    p.quadTo(w * 0.5, h / 2, w * 0.5, h / 2 + k)
                    p.lineTo(w * 0.5, h - k)
                    p.quadTo(w * 0.5, h, w * 0.95, h)
                else:
                    p.moveTo(w * 0.05, 0)
                    p.quadTo(w * 0.5, 0, w * 0.5, k)
                    p.lineTo(w * 0.5, h / 2 - k)
                    p.quadTo(w * 0.5, h / 2, w * 0.95, h / 2)
                    p.quadTo(w * 0.5, h / 2, w * 0.5, h / 2 + k)
                    p.lineTo(w * 0.5, h - k)
                    p.quadTo(w * 0.5, h, w * 0.05, h)
            elif c == "|":
                p.moveTo(w / 2, 0); p.lineTo(w / 2, h)
            elif c == "‖":
                p.moveTo(w * 0.3, 0); p.lineTo(w * 0.3, h)
                p.moveTo(w * 0.7, 0); p.lineTo(w * 0.7, h)
            elif c == "⟨":
                p.moveTo(w * 0.8, 0); p.lineTo(w * 0.2, h / 2); p.lineTo(w * 0.8, h)
            elif c == "⟩":
                p.moveTo(w * 0.2, 0); p.lineTo(w * 0.8, h / 2); p.lineTo(w * 0.2, h)
            elif c == "⌊":
                p.moveTo(w * 0.2, 0); p.lineTo(w * 0.2, h); p.lineTo(w * 0.85, h)
            elif c == "⌋":
                p.moveTo(w * 0.15, h); p.lineTo(w * 0.8, h); p.lineTo(w * 0.8, 0)
            elif c == "⌈":
                p.moveTo(w * 0.85, 0); p.lineTo(w * 0.2, 0); p.lineTo(w * 0.2, h)
            else:  # ⌉
                p.moveTo(w * 0.15, 0); p.lineTo(w * 0.8, 0); p.lineTo(w * 0.8, h)
            forma = CForma(p, t * 1.1, w, 0, 0)
        asc = eixo + h / 2.0
        desc = h / 2.0 - eixo
        forma.l, forma.a, forma.d = w, asc, desc
        # o caminho tem a origem no canto de cima: sobe `asc` da linha de base
        return CGrupo(w, asc, desc, [(forma, 0.0, -asc)])

    def delimitadores(self, no: eq.Delim, est: Est, prof: int) -> Cx:
        px = est.px
        itens = [self.cx(i, est, prof + 1) for i in no.itens]
        partes = []
        for k, it in enumerate(itens):
            if k and no.sep:
                partes.append(self.texto(no.sep, est))
            partes.append(it)
        x = 0.0
        a = d = 0.0
        filhos = []
        for c in partes:
            filhos.append((c, x, 0.0))
            x += c.l
            a, d = max(a, c.a), max(d, c.d)
        eixo = est.eixo()
        alvo = max(2.0 * max(a - eixo, d + eixo) * 0.95, px)
        esq = self.delimitador(no.abre, alvo, est, True)
        dir_ = self.delimitador(no.fecha, alvo, est, False)
        pad = 0.04 * px
        conteudo = CGrupo(x, a, d, filhos)
        return CGrupo(esq.l + pad + x + pad + dir_.l, max(a, esq.a, dir_.a), max(d, esq.d, dir_.d),
                      [(esq, 0.0, 0.0), (conteudo, esq.l + pad, 0.0),
                       (dir_, esq.l + pad + x + pad, 0.0)])

    def matriz(self, no: eq.Mat, est: Est, prof: int) -> Cx:
        px = est.px
        cel = [[self.cx(c, est, prof + 1) for c in linha] for linha in no.linhas]
        if not cel or not cel[0]:
            return Cx()
        cols = len(cel[0])
        larg = [max(cel[r][c].l for r in range(len(cel))) for c in range(cols)]
        alt = [(max(0.7 * px, max(c.a for c in linha)), max(0.3 * px, max(c.d for c in linha)))
               for linha in cel]
        sep_l = 0.2 * px
        sep_c = 1.0 * px
        total = sum(a + d for a, d in alt) + sep_l * (len(cel) - 1)
        eixo = est.eixo()
        topo = total / 2.0 + eixo          # acima da linha de base
        y = -topo
        filhos = []
        for r, linha in enumerate(cel):
            a, d = alt[r]
            base_y = y + a
            x = 0.0
            for c, cx in enumerate(linha):
                filhos.append((cx, x + (larg[c] - cx.l) / 2.0, base_y))
                x += larg[c] + sep_c
            y += a + d + sep_l
        return CGrupo(sum(larg) + sep_c * (cols - 1), topo, total / 2.0 - eixo, filhos)

    def funcao(self, no: eq.Func, est: Est, prof: int) -> Cx:
        nome = self.cx(no.nome, est, prof + 1)
        arg = self.cx(no.arg, est, prof + 1)
        gap = 0.167 * est.px if arg.l > 0 else 0.0
        return CGrupo(nome.l + gap + arg.l, max(nome.a, arg.a), max(nome.d, arg.d),
                      [(nome, 0.0, 0.0), (arg, nome.l + gap, 0.0)])

    def limite(self, no: eq.Limite, est: Est, prof: int) -> Cx:
        base = self.cx(no.base, est, prof + 1)
        lim = self.cx(no.lim, est.indice(), prof + 1)
        larg = max(base.l, lim.l)
        gap = 0.1 * est.px
        if no.acima:
            y = -(base.a + gap + lim.d)
            return CGrupo(larg, -y + lim.a, base.d, [(base, (larg - base.l) / 2.0, 0.0),
                                                      (lim, (larg - lim.l) / 2.0, y)])
        y = base.d + gap + lim.a
        return CGrupo(larg, base.a, y + lim.d, [(base, (larg - base.l) / 2.0, 0.0),
                                                 (lim, (larg - lim.l) / 2.0, y)])

    def acento(self, no: eq.Acc, est: Est, prof: int) -> Cx:
        base = self.cx(no.base, est, prof + 1)
        px = est.px
        t = est.espessura()
        topo = max(base.a, 0.43 * px)
        marca = _ACENTO_VISIVEL.get(no.chr)
        larg = max(base.l, 0.3 * px)
        dx = (larg - base.l) / 2.0
        if no.chr in ("̄", "̅"):
            y = -(topo + 0.12 * px)
            return CGrupo(larg, topo + 0.12 * px + t, base.d,
                          [(base, dx, 0.0), (CLinha(base.l * 0.9, t), dx + base.l * 0.05, y)])
        if no.chr == "⃗":
            y = -(topo + 0.14 * px)
            c = QPainterPath()
            w = max(base.l, 0.3 * px)
            c.moveTo(0, 0)
            c.lineTo(w, 0)
            c.moveTo(w - 0.1 * px, -0.06 * px)
            c.lineTo(w, 0)
            c.lineTo(w - 0.1 * px, 0.06 * px)
            return CGrupo(larg, topo + 0.14 * px + 0.08 * px, base.d,
                          [(base, dx, 0.0), (CForma(c, t, w, 0, 0), dx, y)])
        g = self.glifo(marca or no.chr, px)
        # a base do sinal fica logo acima da letra
        baixo_do_sinal = g.d - g.a   # de baixo do glifo, relativo a' linha de base dele: -(g.d)... (g.a, g.d)
        y_base = -(topo + 0.04 * px) + g.d
        centro = dx + (base.l - g.l) / 2.0
        return CGrupo(larg, -y_base + g.a, base.d, [(base, dx, 0.0), (g, centro, y_base)]) \
            if baixo_do_sinal is not None else base

    def barra(self, no: eq.Barra, est: Est, prof: int) -> Cx:
        base = self.cx(no.base, est, prof + 1)
        t = est.espessura()
        gap = 0.1 * est.px
        if no.topo:
            y = -(base.a + gap)
            return CGrupo(base.l, base.a + gap + t, base.d,
                          [(base, 0.0, 0.0), (CLinha(base.l, t), 0.0, y)])
        y = base.d + gap
        return CGrupo(base.l, base.a, base.d + gap + t,
                      [(base, 0.0, 0.0), (CLinha(base.l, t), 0.0, y)])

    def moldura(self, no: eq.Moldura, est: Est, prof: int) -> Cx:
        base = self.cx(no.base, est, prof + 1)
        pad = 0.15 * est.px
        t = est.espessura()
        c = QPainterPath()
        c.addRect(QRectF(0, -(base.a + pad), base.l + 2 * pad, base.a + base.d + 2 * pad))
        return CGrupo(base.l + 2 * pad, base.a + pad, base.d + pad,
                      [(CForma(c, t, 0, 0, 0), 0.0, 0.0), (base, pad, 0.0)])


#: Acento combinante -> caractere que se ve sozinho.
_ACENTO_VISIVEL = {"̂": "ˆ", "̃": "˜", "̇": "˙", "̈": "¨", "́": "´",
                   "̀": "`", "̌": "ˇ", "̆": "˘"}


def _partes_do_texto(texto: str) -> list[tuple[str, str]]:
    """O texto em pedacos de uma classe so': corridas de ordinarios, e um pedaco por operador,
    relacao ou pontuacao (cada um leva o espaco que a classe pede)."""
    saida: list[tuple[str, str]] = []
    for c in texto:
        k = eq.classe_do_char(c)
        if k == "ord" and saida and saida[-1][1] == "ord":
            saida[-1] = (saida[-1][0] + c, "ord")
        else:
            saida.append((c, k))
    return saida


def _espaco(a: str, b: str, px: float, compacto: bool) -> float:
    if a == "rel" or b == "rel":
        return 0.0 if compacto else 0.278 * px
    if a == "bin" or b == "bin":
        return 0.0 if compacto else 0.222 * px
    if a == "punct":
        return 0.167 * px
    if (a == "op" and b != "op") or (b == "op" and a == "ord"):
        return 0.167 * px
    return 0.0


# -- a equacao pronta ----------------------------------------------------------------------------

class Pronta:
    """A equacao composta: a caixa, se e' em bloco e o alinhamento."""
    __slots__ = ("cx", "bloco", "jc")

    def __init__(self, cx: Cx, bloco: bool, jc: str) -> None:
        self.cx, self.bloco, self.jc = cx, bloco, jc


_CAIXAS: dict = {}


def compor(equacao: eq.Equacao, px: float) -> Pronta | None:
    """A equacao composta com o corpo da fonte de `px` unidades de layout; None se ela passar dos
    limites (nunca levanta)."""
    try:
        est = Est(0 if equacao.bloco else 1, px)
        cx = _Montador().cx(equacao.corpo, est)
        if not (math.isfinite(cx.l) and math.isfinite(cx.a) and math.isfinite(cx.d)):
            return None
        return Pronta(cx, equacao.bloco, equacao.jc)
    except (_Excedeu, RecursionError):
        return None
    except Exception:  # noqa: BLE001 - nunca derruba a pintura
        log.exception("composicao da equacao")
        return None


def pronta_de(obj, chave, px: float) -> Pronta | None:
    """A equacao do objeto opaco composta (em cache por objeto e tamanho)."""
    k = (chave, round(px), familia())
    if k in _CAIXAS:
        return _CAIXAS[k]
    if len(_CAIXAS) > 96:
        _CAIXAS.clear()
    a = omml.da_tela(obj)
    resultado = compor(a, px) if a is not None else None
    _CAIXAS[k] = resultado
    return resultado


#: Altura de referencia (unidades de layout) em que se decide o alinhamento: so' a razao importa.
_PX_DE_REFERENCIA = 220.0
#: A equacao que desce menos que isto (em corpos da fonte) fica com a base no texto (AlignNormal).
DESCIDA_MAXIMA_EM = 0.27


def alinha_no_meio(obj, chave) -> bool:
    """O objeto da equacao usa AlignMiddle (simetrico em volta da linha de base) quando desce
    mais que o texto (fracao, somatorio com limites, matriz); senao usa AlignNormal, com a base
    do objeto na linha de base e o pouco que desce pintado na folga de baixo da linha.

    O Qt so' sabe duas coisas (medido, ver docs/SPIKES.md): AlignNormal poe a altura toda
    acima da linha de base, e AlignMiddle a divide em duas metades iguais em volta dela. Com a
    simetrica sempre, `x^2` (sobe 0,7 em e nao desce) deixaria 0,7 em de vazio embaixo e a
    linha cresceria sem motivo."""
    pr = pronta_de(obj, chave, _PX_DE_REFERENCIA)
    return pr is not None and pr.cx.d > DESCIDA_MAXIMA_EM * _PX_DE_REFERENCIA


def _meio_x(fonte: QFont) -> float:
    """O deslocamento do centro do objeto AlignMiddle em relacao a linha de base, na conta do
    Qt: um quarto da altura do x (a medida INTEIRA, no dispositivo de tela) da fonte do formato
    resolvida contra a padrao do documento. Medido no Qt 6.12 nas plataformas windows e
    offscreen (Calibri 11 pt: 7 -> 1,75; Calibri 20 pt: 13 -> 3,25; Arial 11 pt: 8 -> 2,0)."""
    return QFontMetrics(fonte).xHeight() / 4.0


_DISPOSITIVO_DO_LAYOUT: list = []


def _topo_da_linha(fonte_texto: QFont) -> float:
    """Subida mais o espaco entre linhas do texto, no dispositivo de 1440 dpi do layout
    (unidades de layout). O objeto AlignMiddle que sobe menos que isto desloca a caixa na hora de
    pintar (o Qt centra o objeto na caixa da linha, folga entre linhas inclusa): sobe-se o
    objeto ate' aqui para ele mandar na linha."""
    if not _DISPOSITIVO_DO_LAYOUT:
        img = QImage(1, 1, QImage.Format.Format_ARGB32_Premultiplied)
        dpm = round(1440 / 0.0254)
        img.setDotsPerMeterX(dpm)
        img.setDotsPerMeterY(dpm)
        _DISPOSITIVO_DO_LAYOUT.append(img)
    m = QFontMetricsF(QFont(fonte_texto, _DISPOSITIVO_DO_LAYOUT[0]))
    return m.ascent() + max(m.leading(), 0.0)


def descida_do_meio(altura: float, fonte_texto: QFont) -> float:
    """Quanto do objeto AlignMiddle fica abaixo da linha de base (formula do Qt)."""
    return max(altura / 2.0 - _meio_x(fonte_texto), 0.0)


def linha_de_base(rect: QRectF, fonte_texto: QFont, meio: bool) -> float:
    """A linha de base do texto, na coordenada em que o Qt pinta o objeto de retangulo `rect`."""
    return rect.bottom() - (descida_do_meio(rect.height(), fonte_texto) if meio else 0.0)


def _altura_do_objeto(cx: Cx, meio_x: float, escala: float, meio: bool,
                      topo_da_linha: float = 0.0) -> float:
    """Altura do objeto do Qt que deixa a caixa dentro dele: so' a parte acima da base
    (AlignNormal) ou, no AlignMiddle, o dobro da maior das metades em volta da base, e nunca
    menos que o preciso para o objeto subir acima da linha do texto (`_topo_da_linha`)."""
    a, d = cx.a * escala, cx.d * escala
    if not meio:
        return max(a, 1.0)
    h = 2.0 * max(a - meio_x, d + meio_x, topo_da_linha - meio_x)
    return max(h, 2.0 * meio_x + 2.0, 1.0)


def tamanho(obj, chave, fonte_texto: QFont, pt: float, disponivel: float,
            meio: bool = False) -> QSizeF | None:
    """Tamanho do objeto na linha (unidades de layout), ou None se a equacao nao pode ser
    composta (o chamador volta para a etiqueta). `meio`: o objeto e' AlignMiddle."""
    pr = pronta_de(obj, chave, pt * _TWIPS_POR_PONTO)
    if pr is None:
        return None
    escala = _escala(pr, disponivel)
    h = _altura_do_objeto(pr.cx, _meio_x(fonte_texto), escala, meio,
                          _topo_da_linha(fonte_texto) + 1.0 if meio else 0.0)
    largura = disponivel if pr.bloco else max(pr.cx.l * escala, 1.0)
    return QSizeF(largura, h)


def _escala(pr: Pronta, disponivel: float) -> float:
    if pr.cx.l <= disponivel or pr.cx.l <= 0 or disponivel <= 0:
        return 1.0
    return max(ESCALA_MINIMA, disponivel / pr.cx.l)


def desenhar(painter: QPainter, rect: QRectF, obj, chave, fonte_texto: QFont, pt: float,
             cor: QColor | None = None, meio: bool = False) -> bool:
    """Pinta a equacao dentro de `rect` (o retangulo que o Qt deu ao objeto). False se nao deu
    para compor."""
    pr = pronta_de(obj, chave, pt * _TWIPS_POR_PONTO)
    if pr is None:
        return False
    escala = _escala(pr, rect.width())
    y_base = linha_de_base(rect, fonte_texto, meio)
    larg = pr.cx.l * escala
    if pr.bloco:
        if pr.jc == "left":
            x = rect.left()
        elif pr.jc == "right":
            x = rect.right() - larg
        else:
            x = rect.left() + (rect.width() - larg) / 2.0
    else:
        x = rect.left()
    painter.save()
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        if escala != 1.0:
            painter.translate(x, y_base)
            painter.scale(escala, escala)
            pr.cx.pintar(painter, 0.0, 0.0, cor or _COR_PADRAO)
        else:
            pr.cx.pintar(painter, x, y_base, cor or _COR_PADRAO)
    finally:
        painter.restore()
    return True
