"""Geometrias predefinidas do DrawingML (`a:prstGeom`) como caminhos neutros. Sem Qt (Formas 2).

`caminhos(prst, w, h, ajustes)` devolve a lista de `Caminho` da forma no retangulo (0, 0, w, h): cada
caminho e' uma lista de comandos absolutos (`("M", x, y)`, `("L", x, y)`, `("C", x1, y1, x2, y2, x, y)`,
`("Z",)`) com o modo de preenchimento (`None` sem preenchimento, `"norm"`, `"darken"`,
`"darkenLess"`, `"lighten"`, `"lightenLess"`) e se o contorno passa por ele. E' a mesma
estrutura de `a:pathLst` do Office, que desenha cubo, lata, bisel e dobra com tons diferentes. Quem
pinta (`ponte_qt/flutuantes._caminho`) so' converte para `QPainterPath`.

Os ajustes (`a:avLst/a:gd name="adj" fmla="val N"`) sao lidos do arquivo e limitados ao que a
forma aceita (o valor hostil nunca estoura): `ajustes` e' `{nome: inteiro}` e o que falta usa o
padrao do Office (`AJUSTES`). Forma desconhecida: `caminhos` devolve None e quem pinta usa o
retangulo. Nunca levanta: erro de conta vira None.

As contas seguem `presetShapeDefinitions.xml` onde ha' formula simples; as formas de muitos arcos
(nuvem, fitas, pergaminhos, setas curvas) sao aproximacoes visuais, medidas contra a figura do Office
(docs/SPIKES.md, "Formas 2").
"""

from __future__ import annotations

import math
from dataclasses import dataclass

#: Maximo de comandos de uma forma (nada hostil passa disso: as maiores tem 130).
MAXIMO_DE_COMANDOS = 4000
#: Teto do valor absoluto de um ajuste lido do arquivo.
_AJUSTE_MAXIMO = 2 ** 31


@dataclass(frozen=True)
class Caminho:
    """Um caminho da forma. `preenche`: None (sem preenchimento), "norm", "darken", "darkenLess",
    "lighten" ou "lightenLess". `traca`: o contorno passa por ele."""
    comandos: tuple
    preenche: str | None = "norm"
    traca: bool = True


def _pin(lo: float, v: float, hi: float) -> float:
    if hi < lo:
        return lo
    return lo if v < lo else hi if v > hi else v


class _B:
    """Construtor de caminho. Angulos em graus, no sentido da tela (90 = para baixo), como o
    `arcTo` do Office (o angulo e' o visual, nao o parametrico, quando a elipse nao e' circulo)."""

    def __init__(self) -> None:
        self.c: list = []
        self.x = 0.0
        self.y = 0.0
        self._ini = (0.0, 0.0)

    def m(self, x: float, y: float) -> "_B":
        self.c.append(("M", x, y))
        self.x, self.y = x, y
        self._ini = (x, y)
        return self

    def l(self, x: float, y: float) -> "_B":
        self.c.append(("L", x, y))
        self.x, self.y = x, y
        return self

    def cu(self, x1, y1, x2, y2, x, y) -> "_B":
        self.c.append(("C", x1, y1, x2, y2, x, y))
        self.x, self.y = x, y
        return self

    def q(self, x1, y1, x, y) -> "_B":
        """Quadratica, gravada como cubica."""
        x0, y0 = self.x, self.y
        return self.cu(x0 + 2 / 3 * (x1 - x0), y0 + 2 / 3 * (y1 - y0),
                       x + 2 / 3 * (x1 - x), y + 2 / 3 * (y1 - y), x, y)

    def arco(self, rx: float, ry: float, ini: float, varre: float) -> "_B":
        """`arcTo` do Office: parte do ponto atual, que esta' no angulo `ini` da elipse (rx, ry), e
        varre `varre` graus."""
        if rx <= 1e-9 or ry <= 1e-9 or abs(varre) < 1e-9:
            return self
        varre = max(-360.0, min(360.0, varre))
        t0 = _parametrico(rx, ry, ini)
        corr0 = _enrolar(t0 - math.radians(ini))
        corr1 = _enrolar(_parametrico(rx, ry, ini + varre) - math.radians(ini + varre))
        total = math.radians(varre) + corr1 - corr0
        cx = self.x - rx * math.cos(t0)
        cy = self.y - ry * math.sin(t0)
        n = max(1, math.ceil(abs(total) / (math.pi / 2) - 1e-9))
        d = total / n
        k = 4.0 / 3.0 * math.tan(d / 4.0)
        a = t0
        for _ in range(n):
            b = a + d
            ca, sa, cb, sb = math.cos(a), math.sin(a), math.cos(b), math.sin(b)
            self.cu(cx + rx * (ca - k * sa), cy + ry * (sa + k * ca),
                    cx + rx * (cb + k * sb), cy + ry * (sb - k * cb),
                    cx + rx * cb, cy + ry * sb)
            a = b
        return self

    def poli(self, pontos) -> "_B":
        for i, (x, y) in enumerate(pontos):
            self.m(x, y) if i == 0 else self.l(x, y)
        return self

    def elipse(self, cx, cy, rx, ry, sentido: int = 1) -> "_B":
        """Elipse inteira, de um ponto da direita. `sentido` -1 inverte (furo)."""
        self.m(cx + rx, cy)
        self.arco(rx, ry, 0.0, 360.0 * sentido)
        return self

    def fim(self, preenche: str | None = "norm", traca: bool = True,
            fechar: bool = True) -> Caminho:
        cmds = list(self.c)
        if fechar:
            cmds.append(("Z",))
        return Caminho(tuple(cmds), preenche, traca)


def _parametrico(rx: float, ry: float, graus: float) -> float:
    a = math.radians(graus)
    return math.atan2(rx * math.sin(a), ry * math.cos(a))


def _enrolar(a: float) -> float:
    return (a + math.pi) % (2 * math.pi) - math.pi


def _poli(pontos, preenche: str | None = "norm", traca: bool = True) -> Caminho:
    return _B().poli(pontos).fim(preenche, traca)


# -- registro -----------------------------------------------------------------------------------

#: prst -> [(nome do ajuste, padrao), ...]
AJUSTES: dict[str, list] = {}
_FORMAS: dict = {}


def _forma(prst: str, *ajustes):
    """Registra a funcao `f(k) -> list[Caminho]` da geometria `prst` com os ajustes padrao."""
    def deco(f):
        _FORMAS[prst] = f
        AJUSTES[prst] = list(ajustes)
        return f
    return deco


class _K:
    """Medidas e ajustes de uma forma."""

    def __init__(self, w: float, h: float, ajustes: dict, padroes: list) -> None:
        self.w, self.h = w, h
        self.r, self.b = w, h
        self.hc, self.vc = w / 2.0, h / 2.0
        self.ss, self.ls = min(w, h), max(w, h)
        self._aj = ajustes
        self._pad = dict(padroes)

    def a(self, nome: str, lo: float | None = None, hi: float | None = None) -> float:
        v = self._aj.get(nome, self._pad.get(nome, 0))
        try:
            v = float(v)
        except (TypeError, ValueError):
            v = float(self._pad.get(nome, 0))
        if v != v:  # NaN
            v = float(self._pad.get(nome, 0))
        v = _pin(-_AJUSTE_MAXIMO, v, _AJUSTE_MAXIMO)
        if lo is not None:
            v = _pin(lo, v, hi if hi is not None else v)
        return v


def conhecida(prst: str) -> bool:
    return prst in _FORMAS


def conhecidas() -> frozenset:
    return frozenset(_FORMAS)


def ajustes_padrao(prst: str) -> list:
    """[(nome, padrao)] dos ajustes da geometria (vazio se nao tem ou nao e' conhecida)."""
    return list(AJUSTES.get(prst, ()))


def caminhos(prst: str, w: float, h: float, ajustes: dict | None = None) -> list[Caminho] | None:
    """Os caminhos da geometria `prst` no retangulo (0, 0, w, h); None se nao e' conhecida ou se
    algo falha (quem chama usa o retangulo). Nunca levanta."""
    f = _FORMAS.get(prst)
    if f is None:
        return None
    try:
        w, h = float(w), float(h)
        if not (math.isfinite(w) and math.isfinite(h)) or w < 0 or h < 0:
            return None
        k = _K(w, h, ajustes or {}, AJUSTES[prst])
        saida = f(k)
        total = sum(len(c.comandos) for c in saida)
        if not saida or total > MAXIMO_DE_COMANDOS:
            return None
        for c in saida:
            for cmd in c.comandos:
                if not all(math.isfinite(v) for v in cmd[1:]):
                    return None
        return saida
    except (ArithmeticError, ValueError, TypeError, KeyError, IndexError):
        return None


def limites(caminhos_: list[Caminho]) -> tuple[float, float, float, float]:
    """(x0, y0, x1, y1) dos pontos de controle dos caminhos."""
    xs, ys = [], []
    for c in caminhos_:
        for cmd in c.comandos:
            v = cmd[1:]
            xs.extend(v[0::2])
            ys.extend(v[1::2])
    if not xs:
        return 0.0, 0.0, 0.0, 0.0
    return min(xs), min(ys), max(xs), max(ys)


#: Geometrias cuja tinta pode passar do retangulo (a ponta do balao, o conector com ajuste fora, a
#: gota esticada): so' elas pagam a conta do excesso na pintura.
PASSAM_DA_CAIXA = frozenset({"wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout",
                             "cloudCallout", "borderCallout1", "teardrop", "bentConnector3",
                             "curvedConnector3"})


def excesso(prst: str, w: float, h: float, ajustes: dict | None = None) -> tuple:
    """(esquerda, cima, direita, baixo): quanto a tinta passa do retangulo (balao com a ponta
    fora). Limitado a 4 vezes o tamanho. Zeros se a forma nao passa."""
    cs = caminhos(prst, w, h, ajustes)
    if not cs:
        return 0.0, 0.0, 0.0, 0.0
    x0, y0, x1, y1 = limites(cs)
    mx, my = 4 * max(w, 1.0), 4 * max(h, 1.0)
    return (min(max(0.0, -x0), mx), min(max(0.0, -y0), my), min(max(0.0, x1 - w), mx),
            min(max(0.0, y1 - h), my))


# -- transformacoes -------------------------------------------------------------------------

def transformar(cs: list[Caminho], f) -> list[Caminho]:
    """Os caminhos com cada ponto trocado por `f(x, y) -> (x, y)`."""
    saida = []
    for c in cs:
        novos = []
        for cmd in c.comandos:
            if cmd[0] == "Z":
                novos.append(cmd)
                continue
            v = cmd[1:]
            pts = [f(v[i], v[i + 1]) for i in range(0, len(v), 2)]
            novos.append((cmd[0], *[n for p in pts for n in p]))
        saida.append(Caminho(tuple(novos), c.preenche, c.traca))
    return saida


# -- retangulos -----------------------------------------------------------------------------

@_forma("rect")
def _rect(k):
    return [_poli([(0, 0), (k.w, 0), (k.w, k.h), (0, k.h)])]


def _retangulo_com_cantos(k, tl, tr, br, bl, tipo_tl="r", tipo_tr="r", tipo_br="r", tipo_bl="r"):
    """Retangulo com um raio por canto e o tipo ("r" redondo, "s" cortado, "p" concavo)."""
    w, h = k.w, k.h
    b = _B()
    b.m(0, tl if tl > 0 else 0)
    if tl > 0:
        if tipo_tl == "r":
            b.arco(tl, tl, 180, 90)
        elif tipo_tl == "s":
            b.l(tl, 0)
        else:  # concavo (plaque): o arco curva para dentro
            b.arco(tl, tl, 90, -90)
    b.l(w - tr, 0)
    if tr > 0:
        if tipo_tr == "r":
            b.arco(tr, tr, 270, 90)
        elif tipo_tr == "s":
            b.l(w, tr)
        else:
            b.arco(tr, tr, 180, -90)
    b.l(w, h - br)
    if br > 0:
        if tipo_br == "r":
            b.arco(br, br, 0, 90)
        elif tipo_br == "s":
            b.l(w - br, h)
        else:
            b.arco(br, br, 270, -90)
    b.l(bl, h)
    if bl > 0:
        if tipo_bl == "r":
            b.arco(bl, bl, 90, 90)
        elif tipo_bl == "s":
            b.l(0, h - bl)
        else:
            b.arco(bl, bl, 0, -90)
    return [b.fim()]


@_forma("roundRect", ("adj", 16667))
def _round_rect(k):
    x = k.ss * k.a("adj", 0, 50000) / 100000
    return _retangulo_com_cantos(k, x, x, x, x)


@_forma("snip1Rect", ("adj", 16667))
def _snip1(k):
    d = k.ss * k.a("adj", 0, 50000) / 100000
    return [_poli([(0, 0), (k.w - d, 0), (k.w, d), (k.w, k.h), (0, k.h)])]


@_forma("snip2SameRect", ("adj1", 16667), ("adj2", 0))
def _snip2_same(k):
    a = k.ss * k.a("adj1", 0, 50000) / 100000
    c = k.ss * k.a("adj2", 0, 50000) / 100000
    return _retangulo_com_cantos(k, a, a, c, c, "s", "s", "s", "s")


@_forma("snip2DiagRect", ("adj1", 0), ("adj2", 16667))
def _snip2_diag(k):
    a = k.ss * k.a("adj1", 0, 50000) / 100000
    c = k.ss * k.a("adj2", 0, 50000) / 100000
    return _retangulo_com_cantos(k, a, c, a, c, "s", "s", "s", "s")


@_forma("snipRoundRect", ("adj1", 16667), ("adj2", 16667))
def _snip_round(k):
    a = k.ss * k.a("adj1", 0, 50000) / 100000
    c = k.ss * k.a("adj2", 0, 50000) / 100000
    return _retangulo_com_cantos(k, a, c, 0, 0, "r", "s")


@_forma("round1Rect", ("adj", 16667))
def _round1(k):
    d = k.ss * k.a("adj", 0, 50000) / 100000
    return _retangulo_com_cantos(k, 0, d, 0, 0)


@_forma("round2SameRect", ("adj1", 16667), ("adj2", 0))
def _round2_same(k):
    a = k.ss * k.a("adj1", 0, 50000) / 100000
    c = k.ss * k.a("adj2", 0, 50000) / 100000
    return _retangulo_com_cantos(k, a, a, c, c)


@_forma("round2DiagRect", ("adj1", 16667), ("adj2", 0))
def _round2_diag(k):
    a = k.ss * k.a("adj1", 0, 50000) / 100000
    c = k.ss * k.a("adj2", 0, 50000) / 100000
    return _retangulo_com_cantos(k, a, c, a, c)


@_forma("plaque", ("adj", 16667))
def _plaque(k):
    d = k.ss * k.a("adj", 0, 50000) / 100000
    return _retangulo_com_cantos(k, d, d, d, d, "p", "p", "p", "p")


# -- formas basicas ---------------------------------------------------------------------------

@_forma("ellipse")
def _ellipse(k):
    return [_B().elipse(k.hc, k.vc, k.hc, k.vc).fim()]


@_forma("triangle", ("adj", 50000))
def _triangle(k):
    x = k.w * k.a("adj", 0, 100000) / 100000
    return [_poli([(x, 0), (k.w, k.h), (0, k.h)])]


@_forma("rtTriangle")
def _rt_triangle(k):
    return [_poli([(0, 0), (k.w, k.h), (0, k.h)])]


@_forma("parallelogram", ("adj", 25000))
def _parallelogram(k):
    maximo = 100000 * k.w / max(k.ss, 1e-9)
    d = k.ss * k.a("adj", 0, maximo) / 100000
    return [_poli([(0, k.h), (d, 0), (k.w, 0), (k.w - d, k.h)])]


@_forma("trapezoid", ("adj", 25000))
def _trapezoid(k):
    maximo = 50000 * k.w / max(k.ss, 1e-9)
    d = k.ss * k.a("adj", 0, maximo) / 100000
    return [_poli([(0, k.h), (d, 0), (k.w - d, 0), (k.w, k.h)])]


@_forma("diamond")
def _diamond(k):
    return [_poli([(k.hc, 0), (k.w, k.vc), (k.hc, k.h), (0, k.vc)])]


def _ajustar_ao_retangulo(pts, ref, w, h):
    """Escala os pontos `pts` para que os de `ref` (os de fora) caibam em (0, 0, w, h)."""
    xs = [p[0] for p in ref]
    ys = [p[1] for p in ref]
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    sx = w / (x1 - x0) if x1 > x0 else 1.0
    sy = h / (y1 - y0) if y1 > y0 else 1.0
    return [((x - x0) * sx, (y - y0) * sy) for x, y in pts]


def _regular(n: int, w: float, h: float, fase: float = -90.0):
    pts = [(math.cos(math.radians(fase + 360.0 * i / n)),
            math.sin(math.radians(fase + 360.0 * i / n))) for i in range(n)]
    return _ajustar_ao_retangulo(pts, pts, w, h)


@_forma("pentagon")
def _pentagon(k):
    return [_poli(_regular(5, k.w, k.h))]


@_forma("heptagon")
def _heptagon(k):
    return [_poli(_regular(7, k.w, k.h))]


@_forma("decagon")
def _decagon(k):
    return [_poli(_regular(10, k.w, k.h, 0.0))]


@_forma("dodecagon")
def _dodecagon(k):
    f = [2894, 7906, 13694, 18706]
    x = [k.w * v / 21600 for v in f]
    y = [k.h * v / 21600 for v in f]
    return [_poli([(0, y[1]), (x[0], y[0]), (x[1], 0), (x[2], 0), (x[3], y[0]), (k.w, y[1]),
                   (k.w, y[2]), (x[3], y[3]), (x[2], k.h), (x[1], k.h), (x[0], y[3]),
                   (0, y[2])])]


@_forma("hexagon", ("adj", 25000), ("vf", 115470))
def _hexagon(k):
    maximo = 50000 * k.w / max(k.ss, 1e-9)
    x1 = k.ss * k.a("adj", 0, maximo) / 100000
    return [_poli([(0, k.vc), (x1, 0), (k.w - x1, 0), (k.w, k.vc), (k.w - x1, k.h), (x1, k.h)])]


@_forma("octagon", ("adj", 29289))
def _octagon(k):
    x1 = k.ss * k.a("adj", 0, 50000) / 100000
    w, h = k.w, k.h
    return [_poli([(0, x1), (x1, 0), (w - x1, 0), (w, x1), (w, h - x1), (w - x1, h), (x1, h),
                   (0, h - x1)])]


@_forma("frame", ("adj1", 12500))
def _frame(k):
    x1 = k.ss * k.a("adj1", 0, 50000) / 100000
    b = _B().poli([(0, 0), (k.w, 0), (k.w, k.h), (0, k.h)])
    b.c.append(("Z",))
    b.poli([(x1, x1), (x1, k.h - x1), (k.w - x1, k.h - x1), (k.w - x1, x1)])
    return [b.fim()]


@_forma("halfFrame", ("adj1", 33333), ("adj2", 33333))
def _half_frame(k):
    ay = k.ss * k.a("adj1", 0, 100000 * k.h / max(k.ss, 1e-9)) / 100000
    ax = k.ss * k.a("adj2", 0, 100000 * k.w / max(k.ss, 1e-9)) / 100000
    ay = min(ay, k.h * 0.95)
    ax = min(ax, k.w * 0.95)
    x2 = max(k.w - ay * k.w / max(k.h, 1e-9), ax)
    y2 = max(k.h - ax * k.h / max(k.w, 1e-9), ay)
    return [_poli([(0, 0), (k.w, 0), (x2, ay), (ax, ay), (ax, y2), (0, k.h)])]


@_forma("corner", ("adj1", 50000), ("adj2", 50000))
def _corner(k):
    ay = k.ss * k.a("adj1", 0, 100000 * k.h / max(k.ss, 1e-9)) / 100000
    ax = k.ss * k.a("adj2", 0, 100000 * k.w / max(k.ss, 1e-9)) / 100000
    return [_poli([(0, 0), (ax, 0), (ax, k.h - ay), (k.w, k.h - ay), (k.w, k.h), (0, k.h)])]


@_forma("diagStripe", ("adj", 50000))
def _diag_stripe(k):
    a = k.a("adj", 0, 100000) / 100000
    return [_poli([(0, k.h * a), (k.w * a, 0), (k.w, 0), (0, k.h)])]


@_forma("plus", ("adj", 25000))
def _plus(k):
    x1 = k.ss * k.a("adj", 0, 50000) / 100000
    w, h = k.w, k.h
    return [_poli([(0, x1), (x1, x1), (x1, 0), (w - x1, 0), (w - x1, x1), (w, x1), (w, h - x1),
                   (w - x1, h - x1), (w - x1, h), (x1, h), (x1, h - x1), (0, h - x1)])]


@_forma("can", ("adj", 25000))
def _can(k):
    y1 = k.ss * k.a("adj", 0, 50000 * k.h / max(k.ss, 1e-9)) / 200000
    return _cilindro(k.w, k.h, y1)


def _cilindro(w: float, h: float, y1: float):
    hc = w / 2.0
    corpo = _B().m(0, y1).arco(hc, y1, 180, 180).l(w, h - y1).arco(hc, y1, 0, 180).fim("norm", False)
    topo = _B().m(w, y1).arco(hc, y1, 0, 180).arco(hc, y1, 180, 180).fim("lighten", False)
    contorno = _B().m(0, y1).arco(hc, y1, 180, 180).l(w, h - y1).arco(hc, y1, 0, 180).l(0, y1)
    c1 = contorno.fim(None, True, fechar=False)
    topo_c = _B().m(w, y1).arco(hc, y1, 0, 180).fim(None, True, fechar=False)
    return [corpo, topo, c1, topo_c]


@_forma("cube", ("adj", 25000))
def _cube(k):
    y1 = k.ss * k.a("adj", 0, 100000) / 100000
    y1 = min(y1, k.h, k.w)
    x4, y4 = k.w - y1, k.h - y1
    frente = _poli([(0, y1), (x4, y1), (x4, k.h), (0, k.h)], "norm", True)
    lado = _poli([(x4, y1), (k.w, 0), (k.w, y4), (x4, k.h)], "darkenLess", True)
    topo = _poli([(0, y1), (y1, 0), (k.w, 0), (x4, y1)], "lightenLess", True)
    return [frente, lado, topo]


@_forma("bevel", ("adj", 12500))
def _bevel(k):
    x1 = k.ss * k.a("adj", 0, 50000) / 100000
    w, h = k.w, k.h
    x2, y2 = w - x1, h - x1
    return [
        _poli([(0, 0), (w, 0), (w, h), (0, h)], "norm", True),
        _poli([(x1, x1), (x2, x1), (x2, y2), (x1, y2)], "lightenLess", True),
        _poli([(0, 0), (w, 0), (x2, x1), (x1, x1)], "lighten", True),
        _poli([(w, 0), (w, h), (x2, y2), (x2, x1)], "darkenLess", True),
        _poli([(0, h), (x1, y2), (x2, y2), (w, h)], "darken", True),
        _poli([(0, 0), (x1, x1), (x1, y2), (0, h)], "lightenLess", True)]


@_forma("donut", ("adj", 25000))
def _donut(k):
    dr = k.ss * k.a("adj", 0, 50000) / 100000
    b = _B().elipse(k.hc, k.vc, k.hc, k.vc)
    b.c.append(("Z",))
    b.elipse(k.hc, k.vc, max(k.hc - dr, 0.0), max(k.vc - dr, 0.0), -1)
    return [b.fim()]


def _recortar_convexo(sujeito, recorte):
    """Sutherland-Hodgman: o poligono `sujeito` dentro do poligono convexo `recorte` (horario)."""
    saida = list(sujeito)
    n = len(recorte)
    for i in range(n):
        if not saida:
            break
        a, b = recorte[i], recorte[(i + 1) % n]
        entrada, saida = saida, []

        def dentro(p):
            return (b[0] - a[0]) * (p[1] - a[1]) - (b[1] - a[1]) * (p[0] - a[0]) >= 0

        def cruza(p, q):
            x1, y1, x2, y2 = p[0], p[1], q[0], q[1]
            x3, y3, x4, y4 = a[0], a[1], b[0], b[1]
            den = (x1 - x2) * (y3 - y4) - (y1 - y2) * (x3 - x4)
            if abs(den) < 1e-12:
                return q
            t = ((x1 - x3) * (y3 - y4) - (y1 - y3) * (x3 - x4)) / den
            return (x1 + t * (x2 - x1), y1 + t * (y2 - y1))

        for j, p in enumerate(entrada):
            q = entrada[(j + 1) % len(entrada)]
            if dentro(q):
                if not dentro(p):
                    saida.append(cruza(p, q))
                saida.append(q)
            elif dentro(p):
                saida.append(cruza(p, q))
    return saida


@_forma("noSmoking", ("adj", 18750))
def _no_smoking(k):
    dr = k.ss * k.a("adj", 0, 50000) / 100000
    rx, ry = max(k.hc - dr, 0.0), max(k.vc - dr, 0.0)
    anel = _B().elipse(k.hc, k.vc, k.hc, k.vc)
    anel.c.append(("Z",))
    anel.elipse(k.hc, k.vc, rx, ry, -1)
    # a barra: faixa diagonal (de cima a esquerda para baixo a direita) recortada pela elipse de dentro
    ang = math.atan2(k.h, k.w)
    ux, uy = math.cos(ang), math.sin(ang)
    nx, ny = -uy, ux
    meia = dr / 2.0
    longe = k.w + k.h
    faixa = [(k.hc - ux * longe + nx * meia, k.vc - uy * longe + ny * meia),
             (k.hc + ux * longe + nx * meia, k.vc + uy * longe + ny * meia),
             (k.hc + ux * longe - nx * meia, k.vc + uy * longe - ny * meia),
             (k.hc - ux * longe - nx * meia, k.vc - uy * longe - ny * meia)]
    amostras = [(k.hc + rx * math.cos(2 * math.pi * i / 64), k.vc + ry * math.sin(2 * math.pi * i / 64))
                for i in range(64)]
    barra = _recortar_convexo(faixa, amostras)
    saida = [anel.fim()]
    if len(barra) >= 3:
        saida.append(_poli(barra))
    return saida


def _angulo_de(v: float) -> float:
    return v / 60000.0


@_forma("blockArc", ("adj1", 10800000), ("adj2", 0), ("adj3", 25000))
def _block_arc(k):
    ini = k.a("adj1", 0, 21599999) / 60000.0
    fim = k.a("adj2", 0, 21599999) / 60000.0
    dr = k.ss * k.a("adj3", 0, 50000) / 100000
    sw = (fim - ini) % 360.0
    if sw == 0.0:
        sw = 360.0
    rx, ry = k.hc, k.vc
    irx, iry = max(rx - dr, 0.0), max(ry - dr, 0.0)
    pi = _ponto_da_elipse(k.hc, k.vc, rx, ry, ini)
    pf = _ponto_da_elipse(k.hc, k.vc, irx, iry, ini + sw)
    b = _B().m(*pi).arco(rx, ry, ini, sw).l(*pf).arco(irx, iry, ini + sw, -sw)
    return [b.fim()]


def _ponto_da_elipse(cx, cy, rx, ry, graus):
    t = _parametrico(rx, ry, graus)
    return cx + rx * math.cos(t), cy + ry * math.sin(t)


@_forma("pie", ("adj1", 0), ("adj2", 16200000))
def _pie(k):
    ini = k.a("adj1", 0, 21599999) / 60000.0
    fim = k.a("adj2", 0, 21599999) / 60000.0
    sw = (fim - ini) % 360.0
    if sw == 0.0:
        sw = 360.0
    b = _B().m(k.hc, k.vc).l(*_ponto_da_elipse(k.hc, k.vc, k.hc, k.vc, ini)).arco(k.hc, k.vc, ini, sw)
    return [b.fim()]


@_forma("chord", ("adj1", 2700000), ("adj2", 16200000))
def _chord(k):
    ini = k.a("adj1", 0, 21599999) / 60000.0
    fim = k.a("adj2", 0, 21599999) / 60000.0
    sw = (fim - ini) % 360.0
    if sw == 0.0:
        sw = 360.0
    b = _B().m(*_ponto_da_elipse(k.hc, k.vc, k.hc, k.vc, ini)).arco(k.hc, k.vc, ini, sw)
    return [b.fim()]


@_forma("arc", ("adj1", 16200000), ("adj2", 0))
def _arc(k):
    ini = k.a("adj1", 0, 21599999) / 60000.0
    fim = k.a("adj2", 0, 21599999) / 60000.0
    sw = (fim - ini) % 360.0
    if sw == 0.0:
        sw = 360.0
    p0 = _ponto_da_elipse(k.hc, k.vc, k.hc, k.vc, ini)
    preench = _B().m(k.hc, k.vc).l(*p0).arco(k.hc, k.vc, ini, sw).fim("norm", False)
    linha = _B().m(*p0).arco(k.hc, k.vc, ini, sw).fim(None, True, fechar=False)
    return [preench, linha]


@_forma("teardrop", ("adj", 100000))
def _teardrop(k):
    a = k.a("adj", 0, 200000) / 100000
    px, py = k.hc + k.hc * a, k.vc - k.vc * a
    b = _B().m(0, k.vc).arco(k.hc, k.vc, 180, 90)
    b.cu(k.hc + (px - k.hc) * 0.55, 0, px, py * 0.55, px, py)
    b.cu(px + (k.w - px) * 0.45, py, k.w, py + (k.vc - py) * 0.45, k.w, k.vc)
    b.arco(k.hc, k.vc, 0, 90).arco(k.hc, k.vc, 90, 90)
    return [b.fim()]


@_forma("foldedCorner", ("adj", 16667))
def _folded_corner(k):
    d = k.ss * k.a("adj", 0, 50000) / 100000
    w, h = k.w, k.h
    x1, y2 = w - d, h - d
    corpo = _poli([(0, 0), (w, 0), (w, y2), (x1, h), (0, h)], "norm", True)
    dobra = _poli([(x1, h), (w, y2), (x1, y2)], "darkenLess", True)
    return [corpo, dobra]


@_forma("smileyFace", ("adj", 4653))
def _smiley(k):
    a = k.a("adj", -4653, 4653)
    w, h = k.w, k.h
    rosto = _B().elipse(k.hc, k.vc, k.hc, k.vc).fim("norm", True)
    rx, ry = w * 1125 / 21600, h * 1125 / 21600
    olho1 = _B().elipse(w * 7325 / 21600, h * 9150 / 21600, rx, ry).fim("darkenLess", False)
    olho2 = _B().elipse(w * 14275 / 21600, h * 9150 / 21600, rx, ry).fim("darkenLess", False)
    y0 = h * 0.62
    yc = y0 + h * 0.36 * a / 4653.0
    boca = _B().m(w * 4653 / 21600 + w * 0.05, y0).q(k.hc, yc, w - w * 4653 / 21600 - w * 0.05, y0)
    return [rosto, olho1, olho2, boca.fim(None, True, fechar=False)]


@_forma("heart")
def _heart(k):
    w, h = k.w, k.h
    b = _B().m(k.hc, h)
    b.cu(w * 0.06, h * 0.72, 0, h * 0.42, 0, h * 0.28)
    b.cu(0, h * 0.10, w * 0.14, 0, w * 0.27, 0)
    b.cu(w * 0.40, 0, w * 0.48, h * 0.10, k.hc, h * 0.26)
    b.cu(w * 0.52, h * 0.10, w * 0.60, 0, w * 0.73, 0)
    b.cu(w * 0.86, 0, w, h * 0.10, w, h * 0.28)
    b.cu(w, h * 0.42, w * 0.94, h * 0.72, k.hc, h)
    return [b.fim()]


@_forma("lightningBolt")
def _lightning(k):
    pts = [(8472, 0), (12860, 6080), (11050, 6797), (16577, 12007), (14767, 12877), (21600, 21600),
           (10012, 14915), (12222, 13987), (5022, 9705), (7602, 8382), (0, 3890)]
    return [_poli([(x * k.w / 21600, y * k.h / 21600) for x, y in pts])]


@_forma("irregularSeal1")
def _seal1(k):
    pts = [(10800, 5800), (14522, 0), (14155, 5325), (18380, 4457), (16702, 7315), (21097, 8137),
           (17607, 10475), (21600, 13290), (16837, 12942), (18145, 18095), (14020, 14457),
           (13247, 19737), (10532, 14935), (8485, 21600), (7715, 15627), (4762, 17617),
           (5667, 13937), (135, 14587), (3722, 11775), (0, 8615), (4627, 7617), (370, 2295),
           (7312, 6320), (8352, 2295)]
    return [_poli([(x * k.w / 21600, y * k.h / 21600) for x, y in pts])]


@_forma("sun", ("adj", 25000))
def _sun(k):
    a = k.a("adj", 12500, 46875) / 100000
    rx, ry = k.w * a, k.h * a
    saida = []
    base_x, base_y = rx * 1.22, ry * 1.22
    for i in range(8):
        ang = math.radians(45 * i)
        cardeal = i % 2 == 0
        pontax = k.hc + k.hc * math.cos(ang)
        pontay = k.vc + k.vc * math.sin(ang)
        meio = math.radians(17)
        b1 = (k.hc + base_x * math.cos(ang - meio), k.vc + base_y * math.sin(ang - meio))
        b2 = (k.hc + base_x * math.cos(ang + meio), k.vc + base_y * math.sin(ang + meio))
        saida.append(_poli([b1, (pontax, pontay), b2]))
    saida.append(_B().elipse(k.hc, k.vc, rx, ry).fim())
    return saida


@_forma("moon", ("adj", 50000))
def _moon(k):
    a = k.a("adj", 0, 87500) / 100000
    ex = k.w * a
    b = _B().m(k.w, k.h).arco(k.w, k.vc, 90, 90).arco(k.w, k.vc, 180, 90)
    b.arco(ex, k.vc, 270, -90).arco(ex, k.vc, 180, -90)
    return [b.fim()]


_NUVEM = [(6753, 9190, -11429249, 7426832), (5333, 7267, -8646143, 5396714),
          (4365, 5945, -8748475, 5983381), (4857, 6595, -7859164, 7034504),
          (5333, 7273, -4722533, 6541615), (6775, 9220, -2776035, 7816140),
          (5785, 7867, 37501, 6842000), (6752, 9215, 1347096, 6910353),
          (7720, 10543, 3974558, 4542661), (4360, 5918, -16496525, 8804134),
          (4345, 5945, -14809710, 9151131)]


def _nuvem(w: float, h: float) -> Caminho:
    """A nuvem do Office: arcos no espaco 43200 x 43200 (a definicao do `cloud`)."""
    b = _B().m(3900, 14370)
    for rx, ry, ini, sw in _NUVEM:
        b.arco(rx, ry, ini / 60000.0, sw / 60000.0)
    c = b.fim()
    return Caminho(tuple((cmd[0], *[v * (w if i % 2 == 0 else h) / 43200.0
                                    for i, v in enumerate(cmd[1:])]) for cmd in c.comandos),
                   c.preenche, c.traca)


@_forma("cloud")
def _cloud(k):
    return [_nuvem(k.w, k.h)]


# -- chaves e colchetes -------------------------------------------------------------------------

def _chave(k, esquerda: bool):
    w, h = k.w, k.h
    y1 = k.ss * k.a("adj1", 0, 100000) / 100000
    y1 = min(y1, h / 4.0)
    yt = _pin(2 * y1, h * k.a("adj2", 0, 100000) / 100000, h - 2 * y1)
    hc = k.hc
    b = _B().m(w, h).arco(k.hc, y1, 90, 90).l(hc, yt + y1).arco(k.hc, y1, 0, -90)
    b.arco(k.hc, y1, 90, -90).l(hc, y1).arco(k.hc, y1, 180, 90)
    cs = [b.fim("norm", False), _remontar(b.c)]
    if not esquerda:
        cs = transformar(cs, lambda x, y: (w - x, y))
    return cs


def _remontar(cmds) -> Caminho:
    return Caminho(tuple(cmds), None, True)


@_forma("leftBrace", ("adj1", 8333), ("adj2", 50000))
def _left_brace(k):
    return _chave(k, True)


@_forma("rightBrace", ("adj1", 8333), ("adj2", 50000))
def _right_brace(k):
    return _chave(k, False)


def _colchete(k, esquerdo: bool):
    w, h = k.w, k.h
    y1 = k.ss * k.a("adj", 0, 50000 * h / max(k.ss, 1e-9)) / 100000
    y1 = min(y1, h / 2.0, w)
    b = _B().m(w, h).arco(w, y1, 90, 90).l(0, y1).arco(w, y1, 180, 90)
    cs = [b.fim("norm", False), _remontar(b.c)]
    if not esquerdo:
        cs = transformar(cs, lambda x, y: (w - x, y))
    return cs


@_forma("leftBracket", ("adj", 8333))
def _left_bracket(k):
    return _colchete(k, True)


@_forma("rightBracket", ("adj", 8333))
def _right_bracket(k):
    return _colchete(k, False)


@_forma("bracketPair", ("adj", 16667))
def _bracket_pair(k):
    x1 = k.ss * k.a("adj", 0, 50000) / 100000
    w, h = k.w, k.h
    fundo = _B().m(0, x1).arco(x1, x1, 180, 90).l(w - x1, 0).arco(x1, x1, 270, 90).l(w, h - x1) \
        .arco(x1, x1, 0, 90).l(x1, h).arco(x1, x1, 90, 90).fim("norm", False)
    esq = _B().m(x1, h).arco(x1, x1, 90, 90).l(0, x1).arco(x1, x1, 180, 90).fim(None, True, False)
    dire = _B().m(w - x1, 0).arco(x1, x1, 270, 90).l(w, h - x1).arco(x1, x1, 0, 90) \
        .fim(None, True, False)
    return [fundo, esq, dire]


# -- setas ---------------------------------------------------------------------------------------

def _seta_direita(W: float, H: float, a1: float, a2: float):
    """Pontos da seta para a direita (a1: grossura do corpo, % de H; a2: comprimento da ponta, % da
    menor medida). Base das quatro direcoes."""
    ss = min(W, H)
    dx1 = ss * _pin(0, a2, 100000 * W / max(ss, 1e-9)) / 100000
    x1 = W - dx1
    dy = H * _pin(0, a1, 100000) / 200000
    vc = H / 2.0
    return [(0, vc - dy), (x1, vc - dy), (x1, 0), (W, vc), (x1, H), (x1, vc + dy), (0, vc + dy)]


def _orientar(pts, w: float, h: float, direcao: str):
    """Leva pontos calculados para uma seta "para a direita" (num retangulo W x H, com W e H
    trocados nas verticais) para a direcao pedida."""
    if direcao == "r":
        return pts
    if direcao == "l":
        return [(w - x, y) for x, y in pts]
    if direcao == "u":
        return [(y, h - x) for x, y in pts]
    return [(y, x) for x, y in pts]  # "d"


def _dims(k, direcao: str):
    return (k.w, k.h) if direcao in "lr" else (k.h, k.w)


def _seta_simples(k, direcao: str):
    W, H = _dims(k, direcao)
    pts = _seta_direita(W, H, k.a("adj1"), k.a("adj2"))
    return [_poli(_orientar(pts, k.w, k.h, direcao))]


@_forma("rightArrow", ("adj1", 50000), ("adj2", 50000))
def _right_arrow(k):
    return _seta_simples(k, "r")


@_forma("leftArrow", ("adj1", 50000), ("adj2", 50000))
def _left_arrow(k):
    return _seta_simples(k, "l")


@_forma("upArrow", ("adj1", 50000), ("adj2", 50000))
def _up_arrow(k):
    return _seta_simples(k, "u")


@_forma("downArrow", ("adj1", 50000), ("adj2", 50000))
def _down_arrow(k):
    return _seta_simples(k, "d")


def _seta_dupla(k, vertical: bool):
    W, H = (k.h, k.w) if vertical else (k.w, k.h)
    ss = min(W, H)
    dx2 = ss * k.a("adj2", 0, 50000 * W / max(ss, 1e-9)) / 100000
    dy = H * k.a("adj1", 0, 100000) / 200000
    vc = H / 2.0
    pts = [(0, vc), (dx2, 0), (dx2, vc - dy), (W - dx2, vc - dy), (W - dx2, 0), (W, vc),
           (W - dx2, H), (W - dx2, vc + dy), (dx2, vc + dy), (dx2, H)]
    if vertical:
        pts = [(y, x) for x, y in pts]
    return [_poli(pts)]


@_forma("leftRightArrow", ("adj1", 50000), ("adj2", 50000))
def _left_right_arrow(k):
    return _seta_dupla(k, False)


@_forma("upDownArrow", ("adj1", 50000), ("adj2", 50000))
def _up_down_arrow(k):
    return _seta_dupla(k, True)


@_forma("quadArrow", ("adj1", 22500), ("adj2", 22500), ("adj3", 22500))
def _quad_arrow(k):
    ss = k.ss
    maxa = 50000.0
    a2 = k.a("adj2", 0, maxa)
    a1 = k.a("adj1", 0, 2 * a2)
    a3 = k.a("adj3", 0, maxa - a2)
    dx1 = ss * a2 / 100000      # meia largura da ponta
    dx2 = ss * a1 / 200000      # meia largura do corpo
    ah = ss * a3 / 100000       # comprimento da ponta
    w, h = k.w, k.h
    hc, vc = k.hc, k.vc
    pts = [(hc - dx2, ah), (hc - dx2, vc - dx2), (ah, vc - dx2), (ah, vc - dx1), (0, vc),
           (ah, vc + dx1), (ah, vc + dx2), (hc - dx2, vc + dx2), (hc - dx2, h - ah),
           (hc - dx1, h - ah), (hc, h), (hc + dx1, h - ah), (hc + dx2, h - ah),
           (hc + dx2, vc + dx2), (w - ah, vc + dx2), (w - ah, vc + dx1), (w, vc),
           (w - ah, vc - dx1), (w - ah, vc - dx2), (hc + dx2, vc - dx2), (hc + dx2, ah),
           (hc + dx1, ah), (hc, 0), (hc - dx1, ah)]
    return [_poli(pts)]


@_forma("bentUpArrow", ("adj1", 25000), ("adj2", 25000), ("adj3", 25000))
def _bent_up_arrow(k):
    ss = k.ss
    a2 = k.a("adj2", 0, 50000)
    a1 = k.a("adj1", 0, 2 * a2)
    a3 = k.a("adj3", 0, 50000)
    th = ss * a1 / 100000
    aw2 = ss * a2 / 100000
    ah = min(ss * a3 / 100000, k.h)
    w, h = k.w, k.h
    xs1, xs2 = w - aw2 - th / 2, w - aw2 + th / 2
    return [_poli([(0, h - th), (xs1, h - th), (xs1, ah), (w - 2 * aw2, ah), (w - aw2, 0),
                   (w, ah), (xs2, ah), (xs2, h), (0, h)])]


@_forma("bentArrow", ("adj1", 25000), ("adj2", 25000), ("adj3", 25000), ("adj4", 43750))
def _bent_arrow(k):
    ss = k.ss
    a2 = k.a("adj2", 0, 50000)
    a1 = k.a("adj1", 0, 2 * a2)
    a3 = k.a("adj3", 0, 50000)
    th = ss * a1 / 100000
    aw2 = ss * a2 / 100000
    ah = min(ss * a3 / 100000, k.w)
    w, h = k.w, k.h
    yt = aw2 - th / 2
    bs = min(w - ah, h - aw2 - th / 2)
    bd = ss * k.a("adj4", 0, 100000 * max(bs, 0) / max(ss, 1e-9)) / 100000
    bdi = max(bd - th, 0.0)
    b = _B().m(0, h).l(0, yt + bd).arco(bd, bd, 180, 90).l(w - ah, yt).l(w - ah, 0).l(w, aw2) \
        .l(w - ah, 2 * aw2).l(w - ah, yt + th).l(th + bdi, yt + th)
    b.arco(bdi, bdi, 270, -90).l(th, h)
    return [b.fim()]


@_forma("uturnArrow", ("adj1", 25000), ("adj2", 25000), ("adj3", 25000), ("adj4", 43750),
        ("adj5", 75000))
def _uturn_arrow(k):
    ss = k.ss
    a2 = k.a("adj2", 0, 25000)
    a1 = k.a("adj1", 0, 2 * a2)
    a3 = k.a("adj3", 0, 25000)
    w, h = k.w, k.h
    th = ss * a1 / 100000
    aw2 = ss * a2 / 100000
    ah = ss * a3 / 100000
    ponta = _pin(ah + th, h * k.a("adj5", 0, 100000) / 100000, h)
    xr2 = w - aw2 + th / 2
    xr1 = w - aw2 - th / 2
    bd = ss * k.a("adj4", 0, 100000) / 100000
    bd = _pin(th, bd, max(th, (xr2) / 2.0))
    bd = min(bd, ponta - ah)
    bdi = max(bd - th, 0.0)
    yb = ponta - ah
    b = _B().m(0, h).l(0, bd).arco(bd, bd, 180, 90).l(xr2 - bd, 0).arco(bd, bd, 270, 90)
    b.l(xr2, yb).l(w, yb).l(w - aw2, ponta).l(w - 2 * aw2, yb).l(xr1, yb).l(xr1, th + bdi)
    b.arco(bdi, bdi, 0, -90).l(th + bdi, th).arco(bdi, bdi, 270, -90).l(th, h)
    return [b.fim()]


def _curva_direita(W: float, H: float, th: float, aw2: float, ah: float):
    """"Seta curva para a direita" no retangulo W x H: uma faixa em C aberta para a direita, com a
    ponta embaixo apontando para a direita. Devolve o caminho (coordenadas desse retangulo)."""
    xe = max(W - ah, 1e-6)
    aw2 = min(aw2, H / 2.0)
    th = min(th, 2 * aw2, xe)
    yc_fim = H - aw2
    ry_o = (yc_fim + th / 2.0) / 2.0
    ry_i = max(ry_o - th, 0.0)
    rx_o = xe
    rx_i = max(xe - th, 0.0)
    b = _B().m(xe, 0).arco(rx_o, ry_o, 270, -180)
    b.l(xe, H).l(W, yc_fim).l(xe, H - 2 * aw2).l(xe, yc_fim - th / 2.0)
    b.arco(rx_i, ry_i, 90, 180)
    return b.fim()


def _seta_curva(k, direcao: str):
    W, H = _dims(k, direcao)
    ss = min(W, H)
    a2 = k.a("adj2", 0, 50000)
    a1 = k.a("adj1", 0, a2)
    a3 = k.a("adj3", 0, 100000 * W / max(ss, 1e-9) / 2)
    aw2 = min(ss * a2 / 100000, H * 0.32)
    th = min(ss * a1 / 100000, aw2)
    ah = ss * a3 / 100000
    c = _curva_direita(W, H, th, aw2, ah)
    if direcao == "r":
        return [c]
    if direcao == "l":
        return transformar([c], lambda x, y: (k.w - x, y))
    if direcao == "u":
        return transformar([c], lambda x, y: (y, k.h - x))
    return transformar([c], lambda x, y: (y, x))


@_forma("curvedRightArrow", ("adj1", 25000), ("adj2", 50000), ("adj3", 25000))
def _curved_right(k):
    return _seta_curva(k, "r")


@_forma("curvedLeftArrow", ("adj1", 25000), ("adj2", 50000), ("adj3", 25000))
def _curved_left(k):
    return _seta_curva(k, "l")


@_forma("curvedUpArrow", ("adj1", 25000), ("adj2", 50000), ("adj3", 25000))
def _curved_up(k):
    return _seta_curva(k, "u")


@_forma("curvedDownArrow", ("adj1", 25000), ("adj2", 50000), ("adj3", 25000))
def _curved_down(k):
    return _seta_curva(k, "d")


@_forma("notchedRightArrow", ("adj1", 50000), ("adj2", 50000))
def _notched_right(k):
    pts = _seta_direita(k.w, k.h, k.a("adj1"), k.a("adj2"))
    entalhe = max((pts[-1][1] - pts[0][1]) / 2.0, 0.0) * min(1.0, k.w / max(k.h, 1e-9))
    pts.append((entalhe, k.vc))
    return [_poli(pts)]


@_forma("stripedRightArrow", ("adj1", 50000), ("adj2", 50000))
def _striped_right(k):
    pts = _seta_direita(k.w, k.h, k.a("adj1"), k.a("adj2"))
    y1, y2 = pts[0][1], pts[-1][1]
    w = k.w
    pts = [(max(x, w * 5 / 32), y) for x, y in pts]
    pts[0] = (w * 5 / 32, y1)
    pts[-1] = (w * 5 / 32, y2)
    return [_poli([(0, y1), (w / 32, y1), (w / 32, y2), (0, y2)]),
            _poli([(w / 16, y1), (w / 8, y1), (w / 8, y2), (w / 16, y2)]), _poli(pts)]


@_forma("homePlate", ("adj", 50000))
def _home_plate(k):
    d = k.ss * k.a("adj", 0, 100000 * k.w / max(k.ss, 1e-9)) / 100000
    return [_poli([(0, 0), (k.w - d, 0), (k.w, k.vc), (k.w - d, k.h), (0, k.h)])]


@_forma("chevron", ("adj", 50000))
def _chevron(k):
    d = k.ss * k.a("adj", 0, 100000 * k.w / max(k.ss, 1e-9)) / 100000
    return [_poli([(0, 0), (k.w - d, 0), (k.w, k.vc), (k.w - d, k.h), (0, k.h), (d, k.vc)])]


def _seta_com_chamada(k, direcao: str):
    W, H = _dims(k, direcao)
    ss = min(W, H)
    a2 = k.a("adj2", 0, 50000 * H / max(ss, 1e-9))
    a1 = k.a("adj1", 0, 2 * a2)
    a3 = k.a("adj3", 0, 100000 * W / max(ss, 1e-9))
    a4 = k.a("adj4", 100000 * ss * a3 / 100000 / max(W, 1e-9), 100000)
    hs = ss * a1 / 200000
    hh = ss * a2 / 100000
    hl = ss * a3 / 100000
    bx = W * a4 / 100000
    vc = H / 2.0
    pts = [(0, 0), (bx, 0), (bx, vc - hs), (W - hl, vc - hs), (W - hl, vc - hh), (W, vc),
           (W - hl, vc + hh), (W - hl, vc + hs), (bx, vc + hs), (bx, H), (0, H)]
    return [_poli(_orientar(pts, k.w, k.h, direcao))]


for _nome, _dir in (("rightArrowCallout", "r"), ("leftArrowCallout", "l"),
                    ("upArrowCallout", "u"), ("downArrowCallout", "d")):
    _forma(_nome, ("adj1", 25000), ("adj2", 25000), ("adj3", 25000), ("adj4", 64977))(
        lambda k, d=_dir: _seta_com_chamada(k, d))


# -- equacoes -----------------------------------------------------------------------------------

@_forma("mathPlus", ("adj1", 23520))
def _math_plus(k):
    a = k.a("adj1", 0, 73490)
    dx1, dy1 = k.w * 73490 / 200000, k.h * 73490 / 200000
    dx2 = k.ss * a / 200000
    hc, vc = k.hc, k.vc
    x1, x2, x3, x4 = hc - dx1, hc - dx2, hc + dx2, hc + dx1
    y1, y2, y3, y4 = vc - dy1, vc - dx2, vc + dx2, vc + dy1
    return [_poli([(x1, y2), (x2, y2), (x2, y1), (x3, y1), (x3, y2), (x4, y2), (x4, y3), (x3, y3),
                   (x3, y4), (x2, y4), (x2, y3), (x1, y3)])]


@_forma("mathMinus", ("adj1", 23520))
def _math_minus(k):
    dy1 = k.h * k.a("adj1", 0, 100000) / 200000
    dx1 = k.w * 73490 / 200000
    return [_poli([(k.hc - dx1, k.vc - dy1), (k.hc + dx1, k.vc - dy1), (k.hc + dx1, k.vc + dy1),
                   (k.hc - dx1, k.vc + dy1)])]


@_forma("mathMultiply", ("adj1", 23520))
def _math_multiply(k):
    d = k.a("adj1", 0, 51965) / 100000 / 0.7349
    d = min(d, 0.9)
    base = [(-1, -d), (-d, -d), (-d, -1), (d, -1), (d, -d), (1, -d), (1, d), (d, d), (d, 1),
            (-d, 1), (-d, d), (-1, d)]
    c, s = math.cos(math.pi / 4), math.sin(math.pi / 4)
    giradas = [(x * c - y * s, x * s + y * c) for x, y in base]
    dx1, dy1 = k.w * 73490 / 200000, k.h * 73490 / 200000
    ex = max(abs(p[0]) for p in giradas) or 1.0
    ey = max(abs(p[1]) for p in giradas) or 1.0
    return [_poli([(k.hc + x / ex * dx1, k.vc + y / ey * dy1) for x, y in giradas])]


@_forma("mathDivide", ("adj1", 23520), ("adj2", 5880), ("adj3", 11760))
def _math_divide(k):
    a1 = k.a("adj1", 1000, 36745)
    a3 = k.a("adj3", 1000, 98000)
    dy1 = k.h * a1 / 200000
    dx1 = k.w * 73490 / 200000
    raio = k.ss * a3 / 100000
    folga = k.h * k.a("adj2", 0, 100000) / 100000
    dist = min(dy1 + folga + raio, k.vc - raio)
    barra = _poli([(k.hc - dx1, k.vc - dy1), (k.hc + dx1, k.vc - dy1), (k.hc + dx1, k.vc + dy1),
                   (k.hc - dx1, k.vc + dy1)])
    return [barra, _B().elipse(k.hc, k.vc - dist, raio, raio).fim(),
            _B().elipse(k.hc, k.vc + dist, raio, raio).fim()]


@_forma("mathEqual", ("adj1", 23520), ("adj2", 11760))
def _math_equal(k):
    a1 = k.a("adj1", 0, 36745)
    dy1 = k.h * a1 / 100000
    dy2 = k.h * k.a("adj2", 0, 100000 - 2 * a1) / 200000
    dx1 = k.w * 73490 / 200000
    y2, y3 = k.vc - dy2, k.vc + dy2
    return [_poli([(k.hc - dx1, y2 - dy1), (k.hc + dx1, y2 - dy1), (k.hc + dx1, y2),
                   (k.hc - dx1, y2)]),
            _poli([(k.hc - dx1, y3), (k.hc + dx1, y3), (k.hc + dx1, y3 + dy1),
                   (k.hc - dx1, y3 + dy1)])]


@_forma("mathNotEqual", ("adj1", 23520), ("adj2", 6600000), ("adj3", 11760))
def _math_not_equal(k):
    a1 = k.a("adj1", 0, 50000)
    dy1 = k.h * a1 / 100000
    dy2 = k.h * k.a("adj3", 0, 100000 - 2 * a1) / 200000
    dx1 = k.w * 73490 / 200000
    y2, y3 = k.vc - dy2, k.vc + dy2
    ang = math.radians(_pin(70.0, k.a("adj2", 4200000, 6600000) / 60000.0, 110.0))
    meia = dy1 * 0.6
    ux, uy = math.cos(ang), -math.sin(ang)
    nx = meia
    topo = (k.hc + ux * k.vc * 1.0 / abs(uy) if uy else k.hc, k.vc + uy * k.vc * 1.0 / abs(uy))
    # a barra inclinada nao pode passar das laterais (a meia-largura cai de cada lado do eixo)
    topo = (_pin(nx, topo[0], k.w - nx) if k.w > 2 * nx else k.hc, topo[1])
    fundo = (2 * k.hc - topo[0], 2 * k.vc - topo[1])
    return [_poli([(k.hc - dx1, y2 - dy1), (k.hc + dx1, y2 - dy1), (k.hc + dx1, y2),
                   (k.hc - dx1, y2)]),
            _poli([(k.hc - dx1, y3), (k.hc + dx1, y3), (k.hc + dx1, y3 + dy1),
                   (k.hc - dx1, y3 + dy1)]),
            _poli([(topo[0] - nx, topo[1]), (topo[0] + nx, topo[1]), (fundo[0] + nx, fundo[1]),
                   (fundo[0] - nx, fundo[1])])]


# -- estrelas -----------------------------------------------------------------------------------

def _estrela(k, n: int, razao: float):
    ref = [(math.cos(math.radians(-90 + 360.0 * i / n)), math.sin(math.radians(-90 + 360.0 * i / n)))
           for i in range(n)]
    pts = []
    for i in range(n):
        pts.append(ref[i])
        a = math.radians(-90 + 360.0 * (i + 0.5) / n)
        pts.append((razao * math.cos(a), razao * math.sin(a)))
    ajustados = _ajustar_ao_retangulo(pts, ref, k.w, k.h)
    return [_poli(ajustados)]


for _n, _padrao in ((4, 12500), (5, 19098), (6, 28868), (7, 34601), (8, 37500), (10, 42533),
                    (12, 37500), (16, 37500), (24, 37500), (32, 37500)):
    _forma(f"star{_n}", ("adj", _padrao))(
        lambda k, n=_n: _estrela(k, n, k.a("adj", 0, 50000) / 50000.0))


# -- fitas, ondas e pergaminhos ----------------------------------------------------------------------

def _fita(k, para_cima: bool):
    a1 = k.a("adj1", 0, 16667) / 100000
    a2 = k.a("adj2", 25000, 75000) / 100000
    w, h = k.w, k.h
    dobra = h * a1 * 2
    banda = h - dobra
    x2, x9 = k.hc - w * a2 / 2, k.hc + w * a2 / 2
    x5, x6 = x2 + w / 8, x9 - w / 8
    esq = _poli([(0, dobra), (x5, dobra), (x5, h), (0, h), (w / 8, (dobra + h) / 2)])
    dire = _poli([(w, dobra), (x6, dobra), (x6, h), (w, h), (w - w / 8, (dobra + h) / 2)])
    centro = _poli([(x2, 0), (x9, 0), (x9, banda), (x2, banda)])
    dobra_e = _poli([(x2, banda), (x5, banda), (x5, h)], "darkenLess")
    dobra_d = _poli([(x9, banda), (x6, banda), (x6, h)], "darkenLess")
    cs = [esq, dire, centro, dobra_e, dobra_d]
    if not para_cima:
        cs = transformar(cs, lambda x, y: (x, h - y))
    return cs


@_forma("ribbon2", ("adj1", 16667), ("adj2", 50000))
def _ribbon2(k):
    return _fita(k, True)


@_forma("ribbon", ("adj1", 16667), ("adj2", 50000))
def _ribbon(k):
    return _fita(k, False)


@_forma("wave", ("adj1", 12500), ("adj2", 0))
def _wave(k):
    y1 = k.h * k.a("adj1", 0, 20000) / 100000
    dy = y1 * 10 / 3
    deslocamento = k.w * k.a("adj2", -10000, 10000) / 100000
    w, h = k.w, k.h
    x0, x1 = max(0.0, deslocamento), w + min(0.0, deslocamento)
    b = _B().m(x0, y1).cu(x0 + (x1 - x0) / 3, y1 - dy, x0 + 2 * (x1 - x0) / 3, y1 + dy, x1, y1)
    b.l(x1, h - y1).cu(x1 - (x1 - x0) / 3, h - y1 + dy, x1 - 2 * (x1 - x0) / 3, h - y1 - dy,
                      x0, h - y1)
    return [b.fim()]


@_forma("doubleWave", ("adj1", 6250), ("adj2", 0))
def _double_wave(k):
    y1 = k.h * k.a("adj1", 0, 12500) / 100000
    dy = y1 * 10 / 3
    w, h = k.w, k.h
    q = w / 4
    b = _B().m(0, y1).cu(q * 0.7, y1 - dy, q * 1.3, y1 + dy, 2 * q, y1) \
        .cu(2 * q + q * 0.7, y1 - dy, 2 * q + q * 1.3, y1 + dy, w, y1)
    b.l(w, h - y1).cu(w - q * 0.7, h - y1 + dy, w - q * 1.3, h - y1 - dy, 2 * q, h - y1) \
        .cu(2 * q - q * 0.7, h - y1 + dy, 2 * q - q * 1.3, h - y1 - dy, 0, h - y1)
    return [b.fim()]


def _pergaminho(k, vertical: bool):
    W, H = (k.w, k.h) if vertical else (k.h, k.w)
    ch = min(min(W, H) * k.a("adj", 0, 25000) / 100000, H / 4.0)
    ch = max(ch, 1e-6)
    margem = ch / 2.0
    corpo = _poli([(margem, ch / 2), (W - margem, ch / 2), (W - margem, H - ch / 2),
                   (margem, H - ch / 2)], "norm", True)

    def rolo(y0):
        rb = _B().m(ch / 2, y0).l(W - ch / 2, y0).arco(ch / 2, ch / 2, 270, 180) \
            .l(ch / 2, y0 + ch).arco(ch / 2, ch / 2, 90, 180)
        ponta_e = _B().elipse(ch / 2 + ch / 4, y0 + ch / 2, ch / 4, ch / 2).fim("darkenLess", True)
        ponta_d = _B().elipse(W - ch / 2 - ch / 4, y0 + ch / 2, ch / 4, ch / 2).fim("darkenLess", True)
        return [rb.fim("norm", True), ponta_e, ponta_d]

    cs = [corpo, *rolo(0.0), *rolo(H - ch)]
    if not vertical:
        cs = transformar(cs, lambda x, y: (y, x))
    return cs


@_forma("verticalScroll", ("adj", 12500))
def _vertical_scroll(k):
    return _pergaminho(k, True)


@_forma("horizontalScroll", ("adj", 12500))
def _horizontal_scroll(k):
    return _pergaminho(k, False)


# -- textos explicativos ------------------------------------------------------------------------

def _ponta_do_balao(k):
    dx = k.w * k.a("adj1", -1000000, 1000000) / 100000
    dy = k.h * k.a("adj2", -1000000, 1000000) / 100000
    return dx, dy


def _balao_retangular(k, raio: float):
    w, h = k.w, k.h
    dx, dy = _ponta_do_balao(k)
    xp, yp = k.hc + dx, k.vc + dy
    dq = dx * h / max(w, 1e-9)
    dz = abs(dy) - abs(dq)
    x1, x2 = w * (7 if dx > 0 else 2) / 12, w * (10 if dx > 0 else 5) / 12
    y1, y2 = h * (7 if dy > 0 else 2) / 12, h * (10 if dy > 0 else 5) / 12
    # as pontas: se a ponta cai em cima ou embaixo (dz > 0) o bico sai da face de cima ou de baixo
    xt = xp if (dz > 0 and dy < 0) else x1 if dz > 0 else x1
    xb = xp if (dz > 0 and dy > 0) else x1
    yt = yp if (dz > 0 and dy < 0) else 0
    yb = yp if (dz > 0 and dy > 0) else h
    xl = xp if (dz <= 0 and dx < 0) else 0
    yl = yp if (dz <= 0 and dx < 0) else y1
    xr = xp if (dz <= 0 and dx > 0) else w
    yr = yp if (dz <= 0 and dx > 0) else y1
    b = _B()
    r = raio
    b.m(0, r)
    if r > 0:
        b.arco(r, r, 180, 90)
    b.l(x1, 0).l(xt, yt).l(x2, 0).l(w - r, 0)
    if r > 0:
        b.arco(r, r, 270, 90)
    b.l(w, y1).l(xr, yr).l(w, y2).l(w, h - r)
    if r > 0:
        b.arco(r, r, 0, 90)
    b.l(x2, h).l(xb, yb).l(x1, h).l(r, h)
    if r > 0:
        b.arco(r, r, 90, 90)
    b.l(0, y2).l(xl, yl).l(0, y1)
    return [b.fim()]


@_forma("wedgeRectCallout", ("adj1", -20833), ("adj2", 62500))
def _wedge_rect(k):
    return _balao_retangular(k, 0.0)


@_forma("wedgeRoundRectCallout", ("adj1", -20833), ("adj2", 62500), ("adj3", 16667))
def _wedge_round(k):
    r = k.ss * k.a("adj3", 0, 50000) / 100000
    return _balao_retangular(k, min(r, k.w / 2, k.h / 2))


@_forma("wedgeEllipseCallout", ("adj1", -20833), ("adj2", 62500))
def _wedge_ellipse(k):
    dx, dy = _ponta_do_balao(k)
    theta = math.atan2(dy / max(k.vc, 1e-9), dx / max(k.hc, 1e-9))
    meio = math.radians(15.0)
    va = math.degrees(math.atan2(k.vc * math.sin(theta + meio), k.hc * math.cos(theta + meio)))
    vb = math.degrees(math.atan2(k.vc * math.sin(theta - meio), k.hc * math.cos(theta - meio)))
    abertura = (va - vb) % 360.0
    b = _B().m(*_ponto_da_elipse(k.hc, k.vc, k.hc, k.vc, va))
    b.arco(k.hc, k.vc, va, 360.0 - abertura)
    b.l(k.hc + dx, k.vc + dy)
    return [b.fim()]


@_forma("cloudCallout", ("adj1", -20833), ("adj2", 62500))
def _cloud_callout(k):
    dx, dy = _ponta_do_balao(k)
    nuvem = _nuvem(k.w, k.h)
    xp, yp = k.hc + dx, k.vc + dy
    saida = [nuvem]
    for frac, escala in ((0.62, 0.075), (0.86, 0.045)):
        cx, cy = k.hc + dx * frac, k.vc + dy * frac
        if abs(dx) < k.hc * 0.8 and abs(dy) < k.vc * 0.8:
            break
        saida.append(_B().elipse(cx, cy, k.w * escala, k.h * escala).fim())
    saida.append(_B().elipse(xp, yp, k.w * 0.03, k.h * 0.03).fim())
    return saida


@_forma("borderCallout1", ("adj1", 18750), ("adj2", -8333), ("adj3", 112500), ("adj4", -38333))
def _border_callout1(k):
    y1, x1 = k.h * k.a("adj1") / 100000, k.w * k.a("adj2") / 100000
    y2, x2 = k.h * k.a("adj3") / 100000, k.w * k.a("adj4") / 100000
    rect = _poli([(0, 0), (k.w, 0), (k.w, k.h), (0, k.h)])
    linha = _B().m(x1, y1).l(x2, y2).fim(None, True, fechar=False)
    return [rect, linha]


# -- fluxograma ---------------------------------------------------------------------------------

@_forma("flowChartProcess")
def _fc_process(k):
    return _rect(k)


@_forma("flowChartAlternateProcess")
def _fc_alt(k):
    r = k.ss / 6.0
    return _retangulo_com_cantos(k, r, r, r, r)


@_forma("flowChartDecision")
def _fc_decision(k):
    return _diamond(k)


@_forma("flowChartInputOutput")
def _fc_io(k):
    return [_poli([(0, k.h), (k.w / 5, 0), (k.w, 0), (k.w * 4 / 5, k.h)])]


@_forma("flowChartPredefinedProcess")
def _fc_predefined(k):
    w, h = k.w, k.h
    return [_poli([(0, 0), (w, 0), (w, h), (0, h)], "norm", True),
            _B().m(w / 8, 0).l(w / 8, h).fim(None, True, False),
            _B().m(w * 7 / 8, 0).l(w * 7 / 8, h).fim(None, True, False)]


@_forma("flowChartInternalStorage")
def _fc_internal(k):
    w, h = k.w, k.h
    return [_poli([(0, 0), (w, 0), (w, h), (0, h)], "norm", True),
            _B().m(w / 8, 0).l(w / 8, h).fim(None, True, False),
            _B().m(0, h / 8).l(w, h / 8).fim(None, True, False)]


@_forma("flowChartDocument")
def _fc_document(k):
    w, h = k.w, k.h
    b = _B().m(0, 0).l(w, 0).l(w, h * 0.80)
    b.cu(w * 0.70, h * 1.12, w * 0.30, h * 0.72, 0, h * 0.84)
    return [b.fim()]


@_forma("flowChartMultidocument")
def _fc_multidoc(k):
    w, h = k.w, k.h
    dx, dy = w * 0.09, h * 0.09
    frente_w, frente_h = w - 2 * dx, h - 2 * dy
    cs = []
    for i in (2, 1, 0):
        ox, oy = dx * i if i else 0, dy * (2 - i)
        ox = dx * (i)
        oy = dy * (2 - i)
        fw, fh = frente_w, frente_h
        b = _B().m(ox, oy).l(ox + fw, oy).l(ox + fw, oy + fh * 0.80)
        b.cu(ox + fw * 0.7, oy + fh * 1.12, ox + fw * 0.3, oy + fh * 0.72, ox, oy + fh * 0.84)
        cs.append(b.fim())
    return cs


@_forma("flowChartTerminator")
def _fc_terminator(k):
    w, h = k.w, k.h
    x1 = w * 3475 / 21600
    b = _B().m(x1, 0).l(w - x1, 0).arco(x1, k.vc, 270, 180).l(x1, h).arco(x1, k.vc, 90, 180)
    return [b.fim()]


@_forma("flowChartPreparation")
def _fc_preparation(k):
    w, h = k.w, k.h
    return [_poli([(0, k.vc), (w / 5, 0), (w * 4 / 5, 0), (w, k.vc), (w * 4 / 5, h), (w / 5, h)])]


@_forma("flowChartManualInput")
def _fc_manual_input(k):
    return [_poli([(0, k.h / 5), (k.w, 0), (k.w, k.h), (0, k.h)])]


@_forma("flowChartManualOperation")
def _fc_manual_op(k):
    return [_poli([(0, 0), (k.w, 0), (k.w * 4 / 5, k.h), (k.w / 5, k.h)])]


@_forma("flowChartConnector")
def _fc_connector(k):
    return _ellipse(k)


@_forma("flowChartOffpageConnector")
def _fc_offpage(k):
    return [_poli([(0, 0), (k.w, 0), (k.w, k.h * 4 / 5), (k.hc, k.h), (0, k.h * 4 / 5)])]


@_forma("flowChartPunchedCard")
def _fc_card(k):
    return [_poli([(0, k.h / 5), (k.w / 5, 0), (k.w, 0), (k.w, k.h), (0, k.h)])]


@_forma("flowChartPunchedTape")
def _fc_tape(k):
    w, h = k.w, k.h
    y1 = h / 10
    b = _B().m(0, y1).arco(w / 4, y1, 180, -180).arco(w / 4, y1, 180, 180).l(w, h - y1) \
        .arco(w / 4, y1, 0, -180).arco(w / 4, y1, 0, 180)
    return [b.fim()]


@_forma("flowChartSummingJunction")
def _fc_summing(k):
    c = math.cos(math.radians(45))
    return [_B().elipse(k.hc, k.vc, k.hc, k.vc).fim("norm", True),
            _B().m(k.hc - k.hc * c, k.vc - k.vc * c).l(k.hc + k.hc * c, k.vc + k.vc * c)
            .fim(None, True, False),
            _B().m(k.hc + k.hc * c, k.vc - k.vc * c).l(k.hc - k.hc * c, k.vc + k.vc * c)
            .fim(None, True, False)]


@_forma("flowChartOr")
def _fc_or(k):
    return [_B().elipse(k.hc, k.vc, k.hc, k.vc).fim("norm", True),
            _B().m(k.hc, 0).l(k.hc, k.h).fim(None, True, False),
            _B().m(0, k.vc).l(k.w, k.vc).fim(None, True, False)]


@_forma("flowChartCollate")
def _fc_collate(k):
    return [_poli([(0, 0), (k.w, 0), (0, k.h), (k.w, k.h)])]


@_forma("flowChartSort")
def _fc_sort(k):
    return [_poli([(k.hc, 0), (k.w, k.vc), (k.hc, k.h), (0, k.vc)]),
            _B().m(0, k.vc).l(k.w, k.vc).fim(None, True, False)]


@_forma("flowChartExtract")
def _fc_extract(k):
    return [_poli([(k.hc, 0), (k.w, k.h), (0, k.h)])]


@_forma("flowChartMerge")
def _fc_merge(k):
    return [_poli([(0, 0), (k.w, 0), (k.hc, k.h)])]


@_forma("flowChartOnlineStorage")
def _fc_online(k):
    w, h = k.w, k.h
    b = _B().m(w / 6, 0).l(w, 0).arco(w / 6, k.vc, 270, -180).l(w / 6, h).arco(w / 6, k.vc, 90, 180)
    return [b.fim()]


@_forma("flowChartDelay")
def _fc_delay(k):
    b = _B().m(0, 0).l(k.hc, 0).arco(k.hc, k.vc, 270, 180).l(0, k.h)
    return [b.fim()]


@_forma("flowChartSequentialAccessStorage")
def _fc_sequential(k):
    return [_B().elipse(k.hc, k.vc, k.hc, k.vc).fim("norm", True),
            _B().m(k.hc, k.h).l(k.w, k.h).fim(None, True, False)]


@_forma("flowChartMagneticDisk")
def _fc_disk(k):
    return _cilindro(k.w, k.h, k.h / 6.0)


@_forma("flowChartDirectAccessStorage")
def _fc_direct(k):
    # o disco deitado: a elipse aberta fica no lado direito
    cs = _cilindro(k.h, k.w, k.w / 6.0)
    return transformar(cs, lambda x, y: (k.w - y, x))


@_forma("flowChartDisplay")
def _fc_display(k):
    w, h = k.w, k.h
    x1, x2 = w / 6, w - w / 6
    b = _B().m(0, k.vc).l(x1, 0).l(x2, 0).arco(w / 6, k.vc, 270, 180).l(x1, h)
    return [b.fim()]


@_forma("flowChartOfflineStorage")
def _fc_offline(k):
    return _fc_merge(k)


@_forma("flowChartMagneticTape")
def _fc_tape_m(k):
    return _fc_sequential(k)


@_forma("flowChartStoredData")
def _fc_stored(k):
    return _fc_online(k)


# -- conectores ---------------------------------------------------------------------------------

@_forma("line")
def _line(k):
    return [_B().m(0, 0).l(k.w, k.h).fim(None, True, False)]


@_forma("straightConnector1")
def _straight(k):
    return _line(k)


@_forma("bentConnector2")
def _bent2(k):
    return [_B().m(0, 0).l(k.w, 0).l(k.w, k.h).fim(None, True, False)]


@_forma("bentConnector3", ("adj1", 50000))
def _bent3(k):
    x = k.w * k.a("adj1", -1000000, 1000000) / 100000
    return [_B().m(0, 0).l(x, 0).l(x, k.h).l(k.w, k.h).fim(None, True, False)]


@_forma("curvedConnector2")
def _curved2(k):
    return [_B().m(0, 0).cu(k.hc, 0, k.w, k.vc, k.w, k.h).fim(None, True, False)]


@_forma("curvedConnector3", ("adj1", 50000))
def _curved3(k):
    x2 = k.w * k.a("adj1", -1000000, 1000000) / 100000
    x1, x3 = x2 / 2.0, (k.w + x2) / 2.0
    return [_B().m(0, 0).cu(x1, 0, x2, k.h / 4, x2, k.vc).cu(x2, k.h * 3 / 4, x3, k.h, k.w, k.h)
            .fim(None, True, False)]
