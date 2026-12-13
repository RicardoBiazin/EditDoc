"""Formas 2: a galeria de geometrias predefinidas (a:prstGeom) e a pintura delas.

- catalogo: toda forma do menu tem geometria conhecida, grupo e comando; nenhuma chave repetida;
- geometria (sem Qt): cada uma das geometrias conhecidas sai finita, dentro do retangulo (menos o
  balao, que tem a ponta fora), com ate' o maximo de comandos; ajustes hostis (negativo, enorme,
  fora da faixa) e tamanhos zero nunca levantam nem saem com NaN; forma desconhecida devolve None;
- formas pontuais: ponta da seta, bico do balao, buraco da moldura e da rosca, estrela que toca o
  retangulo, ajuste lido do arquivo (e preservado ao formatar), nuvem que fecha;
- tela: o coracao, a rosca, o cubo (tres tons), o balao com a ponta fora do retangulo, a seta em U e
  a forma desconhecida (retangulo) aparecem no quadro pintado; contraprova: sem o excesso do balao a
  ponta fica cortada;
- hostil: ajuste absurdo num arquivo gravado e relido nao derruba a pintura.
"""

from __future__ import annotations

import math

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, resumir, secao, pular, \
    usar_fontes_do_documento
import teste_flutuantes as tf

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.formato_docx import flutuantes as fx  # noqa: E402
from editdoc.formato_docx import formas  # noqa: E402
from editdoc.modelo import geometrias as g  # noqa: E402

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A = "{%s}%%s" % A_NS
CM = 360000
TAMANHOS = ((100.0, 60.0), (60.0, 100.0), (1.0, 1.0), (0.0, 0.0), (100.0, 0.0), (0.0, 50.0),
            (3.0e9, 1.0e9))
VALORES_HOSTIS = (-2 ** 31, -1000000, -1, 0, 1, 100000, 10 ** 7, 2 ** 31 - 1, 10 ** 30, -10 ** 30)


def _amostra(c: g.Caminho):
    """Pontos do caminho, com 6 amostras por cubica (a curva de verdade, nao os pontos de controle)."""
    x = y = 0.0
    saida = []
    for cmd in c.comandos:
        if cmd[0] in ("M", "L"):
            x, y = cmd[1], cmd[2]
            saida.append((x, y))
        elif cmd[0] == "C":
            for i in range(1, 7):
                t = i / 6.0
                u = 1 - t
                px = u ** 3 * x + 3 * u * u * t * cmd[1] + 3 * u * t * t * cmd[3] + t ** 3 * cmd[5]
                py = u ** 3 * y + 3 * u * u * t * cmd[2] + 3 * u * t * t * cmd[4] + t ** 3 * cmd[6]
                saida.append((px, py))
            x, y = cmd[5], cmd[6]
    return saida


def _caixa(cs):
    pts = [p for c in cs for p in _amostra(c)]
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    return min(xs), min(ys), max(xs), max(ys)


def testar_catalogo() -> None:
    secao("catalogo: toda forma do menu tem geometria, grupo e comando")
    chaves = [t.chave for t in formas.TIPOS]
    checa(len(chaves) == len(set(chaves)), f"chaves unicas ({len(chaves)} formas)")
    checa(len(formas.FORMAS_DO_MENU) >= 120, f"a galeria tem mais de 120 formas ({len(formas.FORMAS_DO_MENU)})")
    desconhecidas = [t.prst for t in formas.TIPOS if not g.conhecida(t.prst)]
    checa_igual(desconhecidas, [], "toda geometria do menu e' conhecida de geometrias.py")
    grupos = {c for c, _r in formas.CATEGORIAS}
    checa({t.categoria for t in formas.FORMAS_DO_MENU} <= grupos, "toda forma esta' num grupo do menu")
    for chave, rotulo in formas.CATEGORIAS:
        n = sum(1 for t in formas.FORMAS_DO_MENU if t.categoria == chave)
        checa(n > 0, f"o grupo {rotulo} nao esta' vazio ({n})")
    pedidos = {"wedgeRectCallout", "wedgeEllipseCallout", "cloudCallout", "star4", "star32", "heart",
               "moon", "sun", "lightningBolt", "plus", "cube", "can", "frame", "trapezoid",
               "parallelogram", "octagon", "flowChartProcess", "flowChartDecision",
               "flowChartTerminator", "flowChartDocument", "flowChartInputOutput",
               "flowChartConnector", "ribbon", "ribbon2", "uturnArrow", "curvedRightArrow",
               "rightArrowCallout", "bentArrow"}
    checa(pedidos <= {t.prst for t in formas.TIPOS}, "o menu tem as formas pedidas (setas, fluxograma, "
          "balao, estrela, fita, coracao, lua, sol, raio, cruz, cubo, cilindro, moldura...)")
    checa(all(t.largura_emu > 0 and (t.altura_emu > 0 or t.linha) for t in formas.TIPOS),
          "toda forma nasce com tamanho")


def testar_geometrias() -> None:
    secao("geometria (sem Qt): finita, dentro do retangulo, limitada")
    conhecidas = sorted(g.conhecidas())
    checa(len(conhecidas) >= 130, f"{len(conhecidas)} geometrias conhecidas")
    fora = []
    sem_caminho = []
    for prst in conhecidas:
        for w, h in ((100.0, 60.0), (60.0, 100.0), (80.0, 80.0)):
            cs = g.caminhos(prst, w, h)
            if not cs:
                sem_caminho.append((prst, w, h))
                continue
            total = sum(len(c.comandos) for c in cs)
            if total > g.MAXIMO_DE_COMANDOS:
                fora.append((prst, "comandos", total))
            if prst in g.PASSAM_DA_CAIXA:
                continue
            x0, y0, x1, y1 = _caixa(cs)
            tol = 0.012 * max(w, h) + 1e-6
            if x0 < -tol or y0 < -tol or x1 > w + tol or y1 > h + tol:
                fora.append((prst, (w, h), tuple(round(v, 1) for v in (x0, y0, x1, y1))))
    checa_igual(sem_caminho, [], "toda geometria conhecida devolve caminhos")
    checa_igual(fora, [], "todas ficam dentro do retangulo (menos as que passam de proposito)")
    checa_igual(g.caminhos("gear6", 10, 10), None, "geometria desconhecida: None (a tela usa o retangulo)")
    checa_igual(g.caminhos("rect", -1, 5), None, "tamanho negativo: None")
    checa_igual(g.caminhos("rect", float("nan"), 5), None, "tamanho NaN: None")
    # Ajustes hostis e tamanhos degenerados: nunca levanta, nunca NaN, nunca explode em comandos
    ruins = []
    chamadas = 0
    for prst in conhecidas:
        nomes = [n for n, _p in g.ajustes_padrao(prst)] or ["adj"]
        for w, h in TAMANHOS:
            for nome in nomes:
                for v in VALORES_HOSTIS:
                    chamadas += 1
                    try:
                        cs = g.caminhos(prst, w, h, {nome: v, "x": v})
                    except Exception as exc:  # noqa: BLE001 - o teste quer saber
                        ruins.append((prst, nome, v, repr(exc)))
                        continue
                    if cs is None:
                        continue
                    for c in cs:
                        for cmd in c.comandos:
                            if not all(math.isfinite(n) for n in cmd[1:]):
                                ruins.append((prst, nome, v, "nao finito"))
                                break
                    if sum(len(c.comandos) for c in cs) > g.MAXIMO_DE_COMANDOS:
                        ruins.append((prst, nome, v, "comandos demais"))
    checa_igual(ruins[:5], [], f"{chamadas} chamadas com ajuste hostil e tamanho degenerado: nenhuma falha")
    cs = g.caminhos("roundRect", 100, 60, {"adj": "texto", "adj2": None})
    checa(cs is not None, "ajuste que nao e' numero cai no padrao")
    exc_balao = g.excesso("wedgeRectCallout", 100.0, 60.0, {"adj1": 10 ** 12, "adj2": -10 ** 12})
    checa(all(0.0 <= v <= 400.0 for v in exc_balao), f"o excesso do balao hostil e' limitado ({exc_balao})")


def testar_formas_pontuais() -> None:
    secao("formas pontuais: seta, balao, moldura, rosca, estrela, nuvem, ajustes")
    # Seta para a direita: a ponta toca o meio do lado direito
    cs = g.caminhos("rightArrow", 100.0, 40.0)
    x0, y0, x1, y1 = _caixa(cs)
    pts = [p for c in cs for p in _amostra(c)]
    checa(any(abs(p[0] - 100.0) < 1e-6 and abs(p[1] - 20.0) < 1e-6 for p in pts),
          "rightArrow: a ponta esta' no meio do lado direito")
    checa((x0, y0, x1, y1) == (0.0, 0.0, 100.0, 40.0), "rightArrow ocupa o retangulo inteiro")
    for prst, ponta in (("leftArrow", (0.0, 20.0)), ("upArrow", (25.0, 0.0)), ("downArrow", (25.0, 100.0))):
        w, h = (100.0, 40.0) if prst == "leftArrow" else (50.0, 100.0)
        pts = [p for c in g.caminhos(prst, w, h) for p in _amostra(c)]
        checa(any(abs(p[0] - ponta[0]) < 1e-6 and abs(p[1] - ponta[1]) < 1e-6 for p in pts),
              f"{prst}: a ponta esta' no meio do lado certo")
    # Ajuste lido: a espessura do corpo da seta
    fino = g.caminhos("rightArrow", 100.0, 40.0, {"adj1": 20000})
    pts = [p for c in fino for p in _amostra(c)]
    corpo = sorted({round(p[1], 3) for p in pts if p[0] < 10})
    checa_igual(corpo, [16.0, 24.0], "adj1 = 20% deixa o corpo da seta com 20% da altura")
    # Balao: o bico fica no ponto dos ajustes e passa da caixa
    cs = g.caminhos("wedgeRectCallout", 100.0, 60.0)
    pts = [p for c in cs for p in _amostra(c)]
    ponta = (50.0 + 100.0 * -20833 / 100000, 30.0 + 60.0 * 62500 / 100000)
    checa(any(abs(p[0] - ponta[0]) < 1e-6 and abs(p[1] - ponta[1]) < 1e-6 for p in pts),
          f"wedgeRectCallout: o bico esta' em {ponta}")
    ex = g.excesso("wedgeRectCallout", 100.0, 60.0)
    checa(ex[3] > 5.0 and ex[0] == 0.0, f"o bico passa do pe' do retangulo ({ex})")
    cs = g.caminhos("wedgeRectCallout", 100.0, 60.0, {"adj1": -80000, "adj2": 0})
    ex = g.excesso("wedgeRectCallout", 100.0, 60.0, {"adj1": -80000, "adj2": 0})
    checa(ex[0] > 20.0, f"com o bico a' esquerda, passa da esquerda ({ex})")
    # Moldura e rosca: o meio e' vazado (dois contornos no mesmo caminho)
    for prst in ("frame", "donut"):
        cs = g.caminhos(prst, 100.0, 100.0)
        n_m = sum(1 for cmd in cs[0].comandos if cmd[0] == "M")
        checa_igual(n_m, 2, f"{prst}: o caminho tem o contorno de fora e o buraco")
    # A estrela de 5 pontas toca os quatro lados do retangulo
    x0, y0, x1, y1 = _caixa(g.caminhos("star5", 100.0, 100.0))
    checa(abs(x0) < 1e-6 and abs(y0) < 1e-6 and abs(x1 - 100) < 1e-6 and abs(y1 - 100) < 1e-6,
          "star5 enche o retangulo (como a do Office)")
    # Ajuste da estrela: com adj 50000 os vertices de dentro ficam no raio dos de fora
    vs = _amostra(g.caminhos("star5", 100, 100, {"adj": 50000})[0])
    mx, my = sum(p[0] for p in vs) / len(vs), sum(p[1] for p in vs) / len(vs)
    raios = [math.hypot(p[0] - mx, p[1] - my) for p in vs]
    checa(max(raios) - min(raios) < 4.0, f"star5 com adj 50000: vertices num so circulo ({min(raios):.1f} a {max(raios):.1f})")
    # Pontas de estrela: contagem de vertices
    for n in (4, 5, 6, 7, 8, 10, 12, 16, 24, 32):
        cmds = g.caminhos(f"star{n}", 100.0, 100.0)[0].comandos
        checa_igual(sum(1 for c in cmds if c[0] in ("M", "L")), 2 * n, f"star{n}: {2 * n} vertices")
    # roundRect: raio pelo ajuste (0 = quina viva)
    viva = g.caminhos("roundRect", 100.0, 60.0, {"adj": 0})
    checa(any(abs(p[0]) < 1e-9 and abs(p[1]) < 1e-9 for p in _amostra(viva[0])), "roundRect adj 0: quina viva")
    redondo = g.caminhos("roundRect", 100.0, 60.0, {"adj": 50000})
    checa(min(math.hypot(p[0], p[1]) for p in _amostra(redondo[0])) > 10.0, "roundRect adj 50000: quina bem redonda")
    # A nuvem fecha: o ultimo ponto cai no primeiro (os arcos do Office)
    nuvem = g.caminhos("cloud", 200.0, 120.0)[0].comandos
    inicio = nuvem[0][1:3]
    ultimo = nuvem[-2][-2:]
    checa(math.hypot(inicio[0] - ultimo[0], inicio[1] - ultimo[1]) < 3.0,
          f"cloud: o ultimo arco volta ao ponto de partida (distancia {math.hypot(inicio[0] - ultimo[0], inicio[1] - ultimo[1]):.2f})")
    # Cubo e lata: tons
    modos = [c.preenche for c in g.caminhos("cube", 100, 100)]
    checa_igual(sorted(modos), ["darkenLess", "lightenLess", "norm"], "cubo: frente, lado escuro e topo claro")
    modos = [c.preenche for c in g.caminhos("can", 100, 100)]
    checa("lighten" in modos and "norm" in modos, "lata: corpo e tampa mais clara")
    # Forma desconhecida preservada: formatar nao tira a geometria nem o ajuste do arquivo
    obj = formas.criar("retangulo_arredondado")
    xml = obj.xml.replace(b'prst="roundRect"><a:avLst/>',
                          b'prst="gear6"><a:avLst><a:gd name="adj1" fmla="val 1234"/></a:avLst>')
    checa(b"gear6" in xml, "montei uma forma de geometria que o EditDoc nao conhece")
    novo = formas.aplicar(xml, {"preenchimento": "00AA00"})
    checa(b'prst="gear6"' in novo and b'fmla="val 1234"' in novo, "formatar preserva a geometria e o ajuste")
    sem = lambda b: etree.tostring(etree.fromstring(b), method="c14n").replace(b"BDD7EE", b"00AA00")  # noqa: E731
    checa(sem(xml) == sem(novo), "e muda so' a cor (c14n do resto igual)")
    fig = fx.Figura("forma", geometria="gear6", w=100, h=60)
    from PySide6.QtCore import QRectF
    from editdoc.ponte_qt import flutuantes as pf
    caminhos = pf._caminhos(fig, QRectF(10, 20, 100, 60))
    checa(len(caminhos) == 1 and caminhos[0][0].boundingRect() == QRectF(10, 20, 100, 60),
          "geometria desconhecida: a tela pinta o retangulo")
    # Contraprova: uma geometria que falha cai no retangulo, nunca levanta
    original = g._FORMAS["heart"]
    g._FORMAS["heart"] = lambda k: 1 / 0
    try:
        checa_igual(g.caminhos("heart", 10, 10), None, "contraprova: conta que falha vira None")
        c2 = pf._caminhos(fx.Figura("forma", geometria="heart"), QRectF(0, 0, 50, 40))
        checa(c2[0][0].boundingRect() == QRectF(0, 0, 50, 40), "e a tela cai no retangulo")
    finally:
        g._FORMAS["heart"] = original
    checa(g.caminhos("heart", 10, 10) is not None, "heart volta ao normal")


def _painel_com(texto: str = "Texto do paragrafo."):
    painel = tf._painel()
    tf._carregar(painel, tf.doc_do_corpo('<w:p><w:r><w:t>' + texto + '</w:t></w:r></w:p>'))
    painel.show()
    drenar_eventos()
    return painel


def _pintar(painel, dpi: float = 144.0):
    painel.layout_pag.atualizar_flutuantes()
    return tf._folha(painel.layout_pag, 0, dpi=dpi)


def _rect_tw(painel) -> tuple:
    from editdoc.edicao import objetos as ed_objetos
    from editdoc.ponte_qt import flutuantes as pf
    from editdoc.ponte_qt import opacos as pq_opacos
    painel.layout_pag.atualizar_flutuantes()
    doc = painel.documento_corpo()
    pos = pq_opacos.posicoes_de_opacos(doc)[0]
    return pf.retangulo_de(doc, pos)[1]


def _claro(rgb) -> bool:
    return rgb != (255, 255, 255)


def _inserir(chave: str):
    painel = _painel_com()
    painel.inserir_forma(chave)
    drenar_eventos(2)
    return painel


def _fechar(painel) -> None:
    painel.documento_corpo().setModified(False)
    painel.close()
    drenar_eventos()


def testar_tela() -> None:
    secao("tela: coracao, rosca, cubo, balao com a ponta fora, seta em U, forma desconhecida")
    usar_fontes_do_documento()
    from editdoc.ponte_qt import flutuantes as pf
    fundo = (255, 255, 255)

    def cor(img, x, y):
        return tf._cor(img, x, y, 144)

    painel = _inserir("coracao")
    X0, Y0, W, H = _rect_tw(painel)
    img = _pintar(painel)
    checa(_claro(cor(img, X0 + W * 0.5, Y0 + H * 0.6)), "coracao: o meio e' preenchido")
    checa(cor(img, X0 + W * 0.04, Y0 + H * 0.04) == fundo, "coracao: o canto de cima a esquerda e' a folha")
    checa(cor(img, X0 + W * 0.5, Y0 + H * 0.03) == fundo, "coracao: o entalhe entre os dois lobulos e' a folha")
    checa(_claro(cor(img, X0 + W * 0.27, Y0 + H * 0.2)), "coracao: o lobulo da esquerda e' preenchido")
    _fechar(painel)

    painel = _inserir("rosca")
    X0, Y0, W, H = _rect_tw(painel)
    img = _pintar(painel)
    checa(cor(img, X0 + W / 2, Y0 + H / 2) == fundo, "rosca: o furo e' a folha")
    checa(_claro(cor(img, X0 + W * 0.1, Y0 + H / 2)), "rosca: o anel e' preenchido")
    _fechar(painel)

    painel = _inserir("cubo")
    X0, Y0, W, H = _rect_tw(painel)
    img = _pintar(painel)
    frente = cor(img, X0 + W * 0.3, Y0 + H * 0.7)
    topo = cor(img, X0 + W * 0.5, Y0 + H * 0.12)
    lado = cor(img, X0 + W * 0.9, Y0 + H * 0.5)
    brilho = lambda c: sum(c)  # noqa: E731
    checa(brilho(topo) > brilho(frente) > brilho(lado),
          f"cubo: o topo e' mais claro que a frente e o lado mais escuro ({topo}, {frente}, {lado})")
    _fechar(painel)

    # O balao: a ponta passa do retangulo e tem de ser pintada (contraprova: sem o excesso, cortada)
    def ponta_do_balao() -> tuple:
        pf._PINTADOS.clear()
        painel = _inserir("balao_retangular")
        X0, Y0, W, H = _rect_tw(painel)
        img = _pintar(painel)
        dentro = cor(img, X0 + W * 0.5, Y0 + H * 0.5)
        bico = cor(img, X0 + W * 0.2917, Y0 + H * 1.09)
        _fechar(painel)
        return dentro, bico

    dentro, bico = ponta_do_balao()
    checa(_claro(dentro), "balao: o corpo e' preenchido")
    checa(_claro(bico), f"balao: a ponta que passa do retangulo e' pintada ({bico})")
    # A tela guarda o objeto num pixmap do tamanho do retangulo mais a folga: a ponta so' cabe se a
    # folga conta o excesso (contraprova: sem a lista dos baloes a folga fica menor que a ponta)
    from types import SimpleNamespace

    from editdoc.modelo import flutuantes as mf
    w_tw, h_tw = 2267.0, 1417.0
    posto = mf.Posto(0, "k", 0, (0.0, 0.0, w_tw, h_tw),
                     extra={"fl": SimpleNamespace(figura=fx.Figura("forma", geometria="wedgeRectCallout"))})
    ponta = g.excesso("wedgeRectCallout", w_tw, h_tw)[3]
    checa(pf._folga_de_pintura(posto)[3] >= ponta, "a folga de pintura do balao cobre a ponta")
    original = g.PASSAM_DA_CAIXA
    g.PASSAM_DA_CAIXA = frozenset()
    try:
        sem = pf._folga_de_pintura(posto)[3]
    finally:
        g.PASSAM_DA_CAIXA = original
    checa(sem < ponta, f"contraprova: sem o excesso a folga ({sem:.0f}) nao cobre a ponta ({ponta:.0f})")
    pf._PINTADOS.clear()

    painel = _inserir("seta_em_u")
    X0, Y0, W, H = _rect_tw(painel)
    img = _pintar(painel)
    checa(_claro(cor(img, X0 + W * 0.04, Y0 + H * 0.8)), "seta em U: a perna da esquerda e' preenchida")
    checa(cor(img, X0 + W * 0.35, Y0 + H * 0.6) == fundo, "seta em U: o vao entre as pernas e' a folha")
    _fechar(painel)

    painel = _inserir("fluxo_decisao")
    X0, Y0, W, H = _rect_tw(painel)
    img = _pintar(painel)
    checa(_claro(cor(img, X0 + W / 2, Y0 + H / 2)) and cor(img, X0 + W * 0.95, Y0 + H * 0.95) == fundo,
          f"fluxograma: o losango da decisao enche o meio e deixa os cantos ({cor(img, X0 + W / 2, Y0 + H / 2)}, {cor(img, X0 + W * 0.95, Y0 + H * 0.95)})")
    _fechar(painel)

    # forma desconhecida no arquivo: aparece como retangulo e o XML segue igual
    from editdoc.edicao import objetos as ed_objetos
    from editdoc.ponte_qt import opacos as pq_opacos
    painel = _inserir("retangulo")
    doc = painel.documento_corpo()
    pos = pq_opacos.posicoes_de_opacos(doc)[0]
    obj = ed_objetos.objeto_em(doc, pos)
    novo = type(obj)(**{**obj.__dict__, "xml": obj.xml.replace(b'prst="rect"', b'prst="gear6"')}) \
        if hasattr(obj, "__dict__") else None
    if novo is None:
        from dataclasses import replace
        novo = replace(obj, xml=obj.xml.replace(b'prst="rect"', b'prst="gear6"'))
    ed_objetos.trocar(doc, pos, novo)
    drenar_eventos(2)
    X0, Y0, W, H = _rect_tw(painel)
    pf._PINTADOS.clear()
    img = _pintar(painel)
    checa(_claro(cor(img, X0 + W * 0.03, Y0 + H * 0.03)),
          "geometria que o EditDoc nao conhece: aparece como retangulo (o canto e' pintado)")
    checa(b'prst="gear6"' in ed_objetos.objeto_em(doc, pos).xml, "e o XML guarda a geometria de origem")
    _fechar(painel)


def testar_hostil_na_tela() -> None:
    secao("hostil: ajuste absurdo num arquivo nao derruba a pintura")
    from dataclasses import replace

    from editdoc.edicao import objetos as ed_objetos
    from editdoc.ponte_qt import flutuantes as pf
    from editdoc.ponte_qt import opacos as pq_opacos
    painel = _inserir("balao_retangular")
    doc = painel.documento_corpo()
    pos = pq_opacos.posicoes_de_opacos(doc)[0]
    obj = ed_objetos.objeto_em(doc, pos)
    for fmla in ("val 99999999999999999999", "val -2147483648", "val 2147483647", "val x", "*/ 1 2 3"):
        xml = obj.xml.replace(b"<a:avLst/>", ('<a:avLst><a:gd name="adj1" fmla="%s"/>'
                                              '<a:gd name="adj2" fmla="%s"/></a:avLst>' % (fmla, fmla)).encode())
        ed_objetos.trocar(doc, pos, replace(obj, xml=xml))
        drenar_eventos(2)
        pf._PINTADOS.clear()
        try:
            img = _pintar(painel)
            checa(img is not None, f"ajuste {fmla!r}: pintou sem excecao")
        except Exception as exc:  # noqa: BLE001
            checa(False, f"ajuste {fmla!r}: levantou {exc!r}")
        obj = ed_objetos.objeto_em(doc, pos)
    _fechar(painel)


def main() -> int:
    if not QT:
        return pular("PySide6 nao instalado")
    testar_catalogo()
    testar_geometrias()
    testar_formas_pontuais()
    testar_tela()
    testar_hostil_na_tela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
