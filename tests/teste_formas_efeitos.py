"""Formas 2: gradiente de duas cores, sombra externa, alinhamento vertical e margens do texto.

- XML (sem Qt): o gradiente sai como o Word grava (a:gradFill com a:gsLst de duas a:gs e a:lin), no
  lugar do preenchimento e antes do a:ln; a sombra vai em a:effectLst/a:outerShdw depois do a:ln;
  mexer so' na transparencia de um gradiente nao troca as cores; outros efeitos e atributos da
  sombra do arquivo ficam; o resto do XML volta igual (c14n); valores hostis dao FormaRecusada;
- leitura: `formato_de` devolve gradiente, sombra, ancora e margens; gradiente de 3 paradas e
  sombra de cor de tema sao lidos e continuam como estao se ninguem mexe;
- tela: o gradiente vai da cor inicial a final; a sombra aparece fora da forma, deslocada, e some ao
  tirar (contraprova); desfazer volta; arquivo hostil (1000 paradas, desfoque de 2^31) nao derruba;
- dialogo: devolve so' o que mudou.
"""

from __future__ import annotations

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao, \
    usar_fontes_do_documento

QT = preparar_qt()

import teste_flutuantes as tf  # noqa: E402
import teste_formas as t0  # noqa: E402
from lxml import etree  # noqa: E402

from editdoc.formato_docx import flutuantes as fx  # noqa: E402
from editdoc.formato_docx import formas, posicao  # noqa: E402

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A = "{%s}%%s" % A_NS
WPS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}%s"


def _nomes(el) -> list:
    return [etree.QName(x).localname for x in el]


def _sppr(xml: bytes):
    return next(etree.fromstring(xml).iter(WPS % "spPr"))


def _base():
    return formas.criar("retangulo", ident=3)


def testar_gradiente() -> None:
    secao("gradiente (XML): como o Word grava, no lugar do preenchimento")
    base = _base()
    novo = formas.aplicar(base.xml, {"gradiente": ("FF0000", "0000FF", 90.0)})
    sppr = _sppr(novo)
    checa_igual(_nomes(sppr), ["xfrm", "prstGeom", "gradFill", "ln"], "gradFill no lugar do solidFill, antes do ln")
    grad = sppr.find(A % "gradFill")
    checa_igual((grad.get("flip"), grad.get("rotWithShape")), ("none", "1"), "flip none e rotWithShape 1")
    paradas = [(gs.get("pos"), gs[0].get("val")) for gs in grad.find(A % "gsLst")]
    checa_igual(paradas, [("0", "FF0000"), ("100000", "0000FF")], "duas paradas, 0 e 100000")
    lin = grad.find(A % "lin")
    checa_igual((lin.get("ang"), lin.get("scaled")), ("5400000", "0"), "a:lin ang 5400000 (90 graus), scaled 0")
    checa_igual(posicao.problemas(etree.fromstring(novo)), [], "o validador aceita")
    f = formas.formato_de(formas.objeto_com(base, {"gradiente": ("FF0000", "0000FF", 45.0)}))
    checa_igual(f.gradiente, ("FF0000", "0000FF", 45.0), "formato_de le o gradiente")
    # so' a transparencia: as cores ficam, o alfa vai para cada parada
    objeto = formas.objeto_com(base, {"gradiente": ("FF0000", "0000FF", 0.0)})
    com_alfa = formas.aplicar(objeto.xml, {"transparencia": 50})
    grad = _sppr(com_alfa).find(A % "gradFill")
    cores = [gs[0].get("val") for gs in grad.find(A % "gsLst")]
    alfas = [gs[0].find(A % "alpha").get("val") for gs in grad.find(A % "gsLst")]
    checa_igual((cores, alfas), (["FF0000", "0000FF"], ["50000", "50000"]), "transparencia mexe so' no alfa das paradas")
    checa_igual(formas.formato_de(formas.objeto_com(objeto, {"transparencia": 50})).gradiente,
                ("FF0000", "0000FF", 0.0), "e o gradiente continua gradiente")
    # voltar ao liso
    liso = formas.aplicar(objeto.xml, {"preenchimento": "00AA00"})
    checa_igual(_nomes(_sppr(liso)), ["xfrm", "prstGeom", "solidFill", "ln"], "cor lisa troca o gradiente")
    checa_igual(formas.formato_de(formas.objeto_com(objeto, {"preenchimento": "nenhum"})).gradiente, None,
                "sem preenchimento tira o gradiente")
    # o resto fica igual
    sem = lambda b: etree.tostring(etree.fromstring(b), method="c14n")  # noqa: E731
    a = etree.fromstring(base.xml)
    for el in a.iter(A % "solidFill"):
        if el.getparent().tag == WPS % "spPr":
            el.getparent().remove(el)
    b = etree.fromstring(novo)
    for el in b.iter(A % "gradFill"):
        el.getparent().remove(el)
    checa_igual(sem(etree.tostring(a)), sem(etree.tostring(b)), "fora o preenchimento, o XML volta igual (c14n)")
    # gradiente do arquivo com 3 paradas, de tema: lido, e continua como esta' se ninguem mexe
    xml = base.xml.replace(
        b'<a:solidFill><a:srgbClr val="BDD7EE"/></a:solidFill>',
        b'<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>'
        b'<a:gs pos="50000"><a:srgbClr val="FFFF00"/></a:gs><a:gs pos="100000"><a:srgbClr val="00FF00"/>'
        b'</a:gs></a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill>')
    checa(b"gradFill" in xml, "montei um gradiente de 3 paradas com cor de tema")
    fig = fx._figura_drawingml(next(etree.fromstring(xml).iter("{%s}anchor" % "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")), 100, 100)
    checa(fig.gradiente is not None and len(fig.gradiente[0]) == 3, "3 paradas lidas")
    checa_igual(fig.gradiente[1], 2700000, "angulo lido (60000 avos de grau)")
    nomes = formas.aplicar(xml, {"descr": "x"})
    checa(b'schemeClr val="accent1"' in nomes and b'pos="50000"' in nomes, "mexer em outra coisa deixa o gradiente intacto")
    # hostil
    for ruim in (None, ("FF0000",), ("zzzzzz", "000000", 0), ("FF0000", "0000FF", float("nan")),
                 ("FF0000", "0000FF", "x"), "FF0000"):
        if ruim is None:
            continue
        try:
            formas.aplicar(base.xml, {"gradiente": ruim})
            checa(False, f"gradiente {ruim!r} deveria ser recusado")
        except formas.FormaRecusada:
            checa(True, f"gradiente {ruim!r} recusado")
    paradas = "".join(f'<a:gs pos="{i * 7 - 50}"><a:srgbClr val="FF0000"/></a:gs>' for i in range(1000))
    xml = base.xml.replace(b'<a:solidFill><a:srgbClr val="BDD7EE"/></a:solidFill>',
                           f'<a:gradFill><a:gsLst>{paradas}</a:gsLst><a:lin ang="99999999999"/></a:gradFill>'.encode())
    fig = fx._figura_drawingml(next(etree.fromstring(xml).iter(
        "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}anchor")), 100, 100)
    checa(fig.gradiente is not None and len(fig.gradiente[0]) <= 16, "1000 paradas: limitado a 16")
    checa(all(0 <= p <= 100000 for p, _c in fig.gradiente[0]) and 0 <= fig.gradiente[1] < 21600000,
          "posicao e angulo hostis ficam na faixa")


def testar_sombra() -> None:
    secao("sombra (XML): a:effectLst/a:outerShdw depois do a:ln, como o Word")
    base = _base()
    novo = formas.aplicar(base.xml, {"sombra": {"cor": "000000", "transparencia": 60}})
    sppr = _sppr(novo)
    checa_igual(_nomes(sppr), ["xfrm", "prstGeom", "solidFill", "ln", "effectLst"], "effectLst depois do ln")
    sombra = sppr.find(A % "effectLst").find(A % "outerShdw")
    checa_igual((sombra.get("blurRad"), sombra.get("dist"), sombra.get("dir"), sombra.get("algn"),
                 sombra.get("rotWithShape")), ("50800", "38100", "2700000", "tl", "0"),
                "atributos como o Word grava (50800, 38100, 2700000, tl, 0)")
    cor = sombra[0]
    checa_igual((etree.QName(cor).localname, cor.get("val"), cor.find(A % "alpha").get("val")),
                ("srgbClr", "000000", "40000"), "cor preta com alfa 40000 (60% transparente)")
    checa_igual(posicao.problemas(etree.fromstring(novo)), [], "o validador aceita")
    f = formas.formato_de(formas.objeto_com(base, {"sombra": {"cor": "112233", "transparencia": 30,
                                                              "desfoque": 25400, "distancia": 63500, "direcao": 90}}))
    checa_igual(f.sombra, ("112233", 30, 25400, 63500, 90.0), "formato_de le a sombra")
    checa_igual(formas.formato_de(base).sombra, None, "sem sombra no arquivo: None")
    # a forma ganha a linha depois: o ln entra antes do effectLst
    sem_ln = formas.aplicar(formas.aplicar(base.xml, {"contorno": "nenhum"}), {"sombra": {}})
    checa_igual(_nomes(_sppr(sem_ln)), ["xfrm", "prstGeom", "solidFill", "ln", "effectLst"], "sombra com contorno sem cor")
    # mexer so' na distancia: a cor e o alfa ficam
    obj = formas.objeto_com(base, {"sombra": {"cor": "336699", "transparencia": 20}})
    mais = formas.aplicar(obj.xml, {"sombra": {"distancia": 127000}})
    s2 = _sppr(mais).find(A % "effectLst").find(A % "outerShdw")
    checa_igual((s2.get("dist"), s2[0].get("val"), s2[0].find(A % "alpha").get("val")), ("127000", "336699", "80000"),
                "so' a distancia muda")
    # sombra e outros efeitos do arquivo
    xml = obj.xml.replace(
        b"<a:effectLst>", b'<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow>')
    # (o glow vem antes da sombra no XML so' para o teste; a ordem do esquema e' da conta do arquivo)
    sem = formas.aplicar(xml, {"sombra": "nenhuma"})
    ef = _sppr(sem).find(A % "effectLst")
    checa(ef is not None and _nomes(ef) == ["glow"], "tirar a sombra deixa os outros efeitos")
    so = formas.aplicar(obj.xml, {"sombra": "nenhuma"})
    checa(_sppr(so).find(A % "effectLst") is None, "tirar a sombra sem outros efeitos tira o effectLst")
    # atributos que o programa nao edita ficam
    xml2 = obj.xml.replace(b'algn="tl"', b'algn="br" sx="90000" sy="90000"')
    novo2 = formas.aplicar(xml2, {"sombra": {"distancia": 1000}})
    s3 = _sppr(novo2).find(A % "effectLst").find(A % "outerShdw")
    checa_igual((s3.get("algn"), s3.get("sx"), s3.get("sy"), s3.get("dist")), ("br", "90000", "90000", "1000"),
                "algn, sx, sy da sombra do arquivo ficam")
    # sombra de cor de tema: lida; mexer so' na distancia mantem o schemeClr
    xml3 = obj.xml.replace(b'<a:srgbClr val="336699"><a:alpha val="80000"/></a:srgbClr>',
                           b'<a:schemeClr val="accent2"><a:alpha val="70000"/></a:schemeClr>')
    checa(b"accent2" in xml3, "montei uma sombra de cor de tema")
    novo3 = formas.aplicar(xml3, {"sombra": {"distancia": 2000}})
    checa(b'schemeClr val="accent2"' in novo3 and b'val="70000"' in novo3, "cor de tema e alfa ficam")
    # hostil
    for ruim in ({"desfoque": -1}, {"desfoque": float("inf")}, {"distancia": 10 ** 12}, {"direcao": "x"},
                 {"cor": "azul"}, {"transparencia": 101}, {"transparencia": True}, "sombra", 5):
        try:
            formas.aplicar(base.xml, {"sombra": ruim})
            checa(False, f"sombra {ruim!r} deveria ser recusada")
        except formas.FormaRecusada:
            checa(True, f"sombra {ruim!r} recusada")


def testar_corpo() -> None:
    secao("texto (XML): alinhamento vertical e margens internas no bodyPr")
    base = formas.criar("retangulo", ident=1)
    novo = formas.aplicar(base.xml, {"ancora": "b", "margens": (0, 12700, 25400, 38100)})
    corpo = next(etree.fromstring(novo).iter(WPS % "bodyPr"))
    checa_igual((corpo.get("anchor"), corpo.get("lIns"), corpo.get("tIns"), corpo.get("rIns"), corpo.get("bIns")),
                ("b", "0", "12700", "25400", "38100"), "anchor e os quatro insets")
    f = formas.formato_de(formas.objeto_com(base, {"ancora": "ctr", "margens": (1, 2, 3, 4)}))
    checa_igual((f.ancora, f.margens), ("ctr", (1, 2, 3, 4)), "formato_de le anchor e insets")
    sem = lambda b: etree.tostring(etree.fromstring(b), method="c14n")  # noqa: E731
    a = etree.fromstring(base.xml)
    b = etree.fromstring(novo)
    for r in (a, b):
        for el in r.iter(WPS % "bodyPr"):
            for n in ("anchor", "lIns", "tIns", "rIns", "bIns"):
                el.attrib.pop(n, None)
    checa_igual(sem(etree.tostring(a)), sem(etree.tostring(b)), "fora o bodyPr, o XML volta igual")
    for ruim in ({"ancora": "meio"}, {"margens": (1, 2, 3)}, {"margens": (-1, 0, 0, 0)},
                 {"margens": (0, 0, 0, float("nan"))}, {"margens": "x"}, {"margens": (10 ** 12, 0, 0, 0)}):
        try:
            formas.aplicar(base.xml, ruim)
            checa(False, f"{ruim!r} deveria ser recusado")
        except formas.FormaRecusada:
            checa(True, f"{ruim!r} recusado")
    # forma com texto: o txbx fica antes do bodyPr e nada se perde
    com_texto = formas.com_texto(base)
    novo = formas.aplicar(com_texto.xml, {"ancora": "t"})
    checa(b"<wps:txbx>" in novo or b"txbx" in novo, "o texto da forma continua")


def _painel_com_forma(chave: str = "retangulo"):
    usar_fontes_do_documento()
    painel = t0._painel_com()
    painel.show()
    drenar_eventos()
    painel.inserir_forma(chave)
    drenar_eventos(2)
    return painel


def testar_tela() -> None:
    secao("tela: gradiente e sombra aparecem; contraprova; desfazer; arquivo hostil")
    from editdoc.ponte_qt import flutuantes as pf
    painel = _painel_com_forma()
    X0, Y0, W, H = _rect(painel)
    t0._selecionar(painel)
    checa(painel.aplicar_formato_da_forma({"gradiente": ("FF0000", "0000FF", 0.0), "contorno": "nenhum"}),
          "aplicar gradiente da esquerda para a direita")
    img = t0._pintar(painel)
    esq = tf._cor(img, X0 + W * 0.05, Y0 + H / 2, 144)
    meio = tf._cor(img, X0 + W * 0.5, Y0 + H / 2, 144)
    dir_ = tf._cor(img, X0 + W * 0.95, Y0 + H / 2, 144)
    checa(esq[0] > 200 and esq[2] < 60, f"a esquerda e' quase vermelha ({esq})")
    checa(dir_[2] > 200 and dir_[0] < 60, f"a direita e' quase azul ({dir_})")
    checa(60 < meio[0] < 200 and 60 < meio[2] < 200, f"o meio mistura as duas ({meio})")
    painel.aplicar_formato_da_forma({"gradiente": ("FF0000", "0000FF", 90.0)})
    img = t0._pintar(painel)
    cima = tf._cor(img, X0 + W / 2, Y0 + H * 0.06, 144)
    baixo = tf._cor(img, X0 + W / 2, Y0 + H * 0.94, 144)
    checa(cima[0] > 200 and baixo[2] > 200, f"a 90 graus: vermelho em cima, azul embaixo ({cima}, {baixo})")
    painel.undo()
    painel.undo()
    img = t0._pintar(painel)
    checa(t0._preenchido(tf._cor(img, X0 + W * 0.5, Y0 + H / 2, 144), (0xBD, 0xD7, 0xEE)), "dois Ctrl+Z voltam ao liso")

    # sombra
    t0._selecionar(painel)
    fora = (X0 + W + 80, Y0 + H / 2 + 60)  # logo a direita da forma, na faixa da sombra
    antes = tf._cor(t0._pintar(painel), *fora, 144)
    checa(antes == (255, 255, 255), "sem sombra: a folha")
    checa(painel.aplicar_formato_da_forma({"contorno": "nenhum", "sombra": {
        "cor": "000000", "transparencia": 0, "desfoque": 0, "distancia": 190500, "direcao": 0}}),
        "aplicar sombra a direita, de 15 pt")
    img = t0._pintar(painel)
    sombra = tf._cor(img, X0 + W + 100, Y0 + H / 2, 144)
    checa(sombra[0] < 60, f"a sombra preta aparece a direita da forma ({sombra})")
    longe = tf._cor(img, X0 + W + 600, Y0 + H / 2, 144)
    checa(longe == (255, 255, 255), "e acaba onde a distancia manda")
    checa(tf._cor(img, X0 + W / 2, Y0 + H / 2, 144) != (255, 255, 255), "a forma continua por cima")
    # contraprova: sem o campo da sombra no desenho, nada aparece
    original = pf._pintar_sombra
    pf._pintar_sombra = lambda *a, **k: None
    try:
        pf._PINTADOS.clear()
        img = t0._pintar(painel)
        checa(tf._cor(img, X0 + W + 100, Y0 + H / 2, 144) == (255, 255, 255),
              "contraprova: sem o desenho da sombra a folha fica branca")
    finally:
        pf._pintar_sombra = original
    pf._PINTADOS.clear()
    painel.undo()
    img = t0._pintar(painel)
    checa(tf._cor(img, X0 + W + 100, Y0 + H / 2, 144) == (255, 255, 255), "desfazer tira a sombra")
    painel.redo()
    # a folga da pintura em cache cobre a sombra (contraprova: sem sombra a folga e' a base)
    from types import SimpleNamespace

    from editdoc.modelo import flutuantes as mf
    fig = fx.Figura("forma", sombra=(fx.Cor("srgb", "000000"), 50800, 190500, 0))
    posto = mf.Posto(0, "k", 0, (0.0, 0.0, 1000.0, 800.0), extra={"fl": SimpleNamespace(figura=fig)})
    folga = pf._folga_de_pintura(posto)
    checa(folga[2] >= 190500 / 635 and folga[0] < folga[2], f"a folga cobre a sombra a direita ({folga})")
    fig.sombra = None
    checa_igual(pf._folga_de_pintura(posto), (60.0, 60.0, 60.0, 60.0), "contraprova: sem sombra a folga e' a base")
    painel.documento_corpo().setModified(False)
    painel.close()
    drenar_eventos()

    # arquivo hostil: sombra e gradiente absurdos
    painel = _painel_com_forma()
    t0._selecionar(painel)
    from dataclasses import replace

    from editdoc.edicao import objetos as ed_objetos
    doc = painel.documento_corpo()
    pos = t0._objetos(painel)[0][0]
    obj = ed_objetos.objeto_em(doc, pos)
    paradas = "".join(f'<a:gs pos="{i * 1000}"><a:srgbClr val="FF0000"/></a:gs>' for i in range(2000))
    xml = obj.xml.replace(
        b'<a:solidFill><a:srgbClr val="BDD7EE"/></a:solidFill>',
        f'<a:gradFill><a:gsLst>{paradas}</a:gsLst><a:lin ang="-99999999999"/></a:gradFill>'.encode())
    xml = xml.replace(b"</wps:spPr>", (b'<a:effectLst><a:outerShdw blurRad="2147483647" dist="2147483647" '
                                      b'dir="-5"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></wps:spPr>'))
    checa(b"effectLst" in xml, "montei o arquivo hostil")
    ed_objetos.trocar(doc, pos, replace(obj, xml=xml))
    drenar_eventos(2)
    pf._PINTADOS.clear()
    try:
        img = t0._pintar(painel)
        checa(img is not None, "sombra de 2^31 e 2000 paradas: pintou sem excecao")
    except Exception as exc:  # noqa: BLE001
        checa(False, f"hostil levantou {exc!r}")
    painel.documento_corpo().setModified(False)
    painel.close()
    drenar_eventos()


def _rect(painel) -> tuple:
    from editdoc.ponte_qt import flutuantes as pf
    painel.layout_pag.atualizar_flutuantes()
    return pf.retangulo_de(painel.documento_corpo(), t0._objetos(painel)[0][0])[1]


def testar_texto_na_tela() -> None:
    secao("tela: o alinhamento vertical e as margens movem o texto")
    painel = _painel_com_forma("retangulo")
    t0._selecionar(painel)
    painel.aplicar_formato_da_forma({"contorno": "nenhum", "preenchimento": "FFFFFF"})
    pos = t0._objetos(painel)[0][0]
    from editdoc.edicao import objetos as ed_objetos
    obj = formas.com_texto(ed_objetos.objeto_em(painel.documento_corpo(), pos))
    xml = obj.xml.replace(b"<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:p>",
                          b'<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="48"/></w:rPr><w:t>MMMM</w:t></w:r></w:p>')
    checa(b"MMMM" in xml, "montei uma forma com texto")
    from dataclasses import replace
    ed_objetos.trocar(painel.documento_corpo(), pos, replace(obj, xml=xml))
    drenar_eventos(2)
    X0, Y0, W, H = _rect(painel)

    def escuro_em(img, faixa) -> bool:
        y0, y1 = faixa
        for y in range(int((Y0 + H * y0) * 144 / 1440), int((Y0 + H * y1) * 144 / 1440)):
            for x in range(int((X0 + 20) * 144 / 1440), int((X0 + W - 20) * 144 / 1440)):
                c = img.pixelColor(x, y)
                if c.red() < 90 and c.green() < 90 and c.blue() < 90:
                    return True
        return False

    painel.aplicar_formato_da_forma({"ancora": "t"})
    img = t0._pintar(painel)
    checa(escuro_em(img, (0.0, 0.45)) and not escuro_em(img, (0.6, 1.0)), "anchor t: o texto fica em cima")
    painel.aplicar_formato_da_forma({"ancora": "b"})
    img = t0._pintar(painel)
    checa(escuro_em(img, (0.55, 1.0)) and not escuro_em(img, (0.0, 0.4)), "anchor b: o texto vai para baixo")
    painel.aplicar_formato_da_forma({"ancora": "ctr"})
    img = t0._pintar(painel)
    checa(escuro_em(img, (0.3, 0.7)) and not escuro_em(img, (0.0, 0.2)), "anchor ctr: o texto fica no meio")
    painel.aplicar_formato_da_forma({"margens": (round(W * 635 * 0.5), 45720, 91440, 45720), "ancora": "t"})
    img = t0._pintar(painel)
    esquerda_vazia = True
    for y in range(int(Y0 * 144 / 1440), int((Y0 + H) * 144 / 1440)):
        for x in range(int((X0 + 20) * 144 / 1440), int((X0 + W * 0.4) * 144 / 1440)):
            c = img.pixelColor(x, y)
            if c.red() < 90 and c.green() < 90:
                esquerda_vazia = False
    checa(esquerda_vazia, "margem esquerda de metade da largura: o texto sai da metade da esquerda")
    painel.documento_corpo().setModified(False)
    painel.close()
    drenar_eventos()


def testar_dialogo() -> None:
    secao("dialogo: gradiente, sombra, alinhamento e margens devolvem so' o que mudou")
    from editdoc.interface import dialogo_forma
    base = formas.formato_de(formas.criar("retangulo"))
    d = dialogo_forma.DialogoForma(None, base)
    checa_igual(d.escolha(), {}, "sem mexer, nada muda")
    d.gradiente.setChecked(True)
    d.cor_gradiente_fim.definir("123456")
    d.angulo_gradiente.setValue(30)
    escolha = d.escolha()
    checa_igual(escolha.get("gradiente"), (base.preenchimento, "123456", 30.0), "gradiente: inicial, final, angulo")
    checa("preenchimento" not in escolha, "e nao manda a cor lisa junto")
    d.gradiente.setChecked(False)
    checa_igual(d.escolha(), {}, "desligar o gradiente que nao existia: nada muda")
    d.com_sombra.setChecked(True)
    escolha = d.escolha()
    checa_igual(sorted(escolha["sombra"]), ["cor", "desfoque", "direcao", "distancia", "transparencia"],
                "sombra nova: tudo")
    checa_igual((escolha["sombra"]["desfoque"], escolha["sombra"]["distancia"]), (50800, 38100),
                "desfoque e distancia em EMU (4 pt e 3 pt)")
    d.com_sombra.setChecked(False)
    d.ancora.setCurrentIndex(d.ancora.findData("b"))
    d.margens[0].setValue(0.0)
    escolha = d.escolha()
    checa_igual(escolha.get("ancora"), "b", "alinhamento vertical")
    checa_igual(escolha.get("margens"), (0, 45720, 91440, 45720), "margens: so' a esquerda mudou, o resto em EMU")
    d.deleteLater()
    # forma com gradiente e sombra: o dialogo mostra e volta a liso / sem sombra
    obj = formas.objeto_com(formas.criar("retangulo"), {"gradiente": ("FF0000", "0000FF", 90.0),
                                                        "sombra": {"cor": "000000"}})
    d = dialogo_forma.DialogoForma(None, formas.formato_de(obj))
    checa(d.gradiente.isChecked() and d.com_sombra.isChecked(), "o dialogo mostra gradiente e sombra do arquivo")
    checa_igual(d.escolha(), {}, "sem mexer, nada muda")
    d.gradiente.setChecked(False)
    d.com_sombra.setChecked(False)
    escolha = d.escolha()
    checa_igual(escolha.get("sombra"), "nenhuma", "desligar a sombra")
    checa_igual(escolha.get("preenchimento"), "FF0000", "desligar o gradiente volta a cor lisa")
    d.deleteLater()
    linha = dialogo_forma.DialogoForma(None, formas.formato_de(formas.criar("seta_linha")))
    checa(linha.ancora is None, "linha: sem texto na forma")
    checa_igual(linha.escolha(), {}, "linha sem mexer: nada muda")
    linha.deleteLater()


def main() -> int:
    if not QT:
        return pular("PySide6 nao instalado")
    testar_gradiente()
    testar_sombra()
    testar_corpo()
    testar_dialogo()
    testar_tela()
    testar_texto_na_tela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
