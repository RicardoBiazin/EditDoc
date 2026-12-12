"""Formas 2: agrupar, desagrupar, selecao de varios objetos, alinhar e distribuir.

- XML (sem Qt): o grupo sai como o Word grava (wpg:wgp com cNvGrpSpPr, grpSpPr/xfrm com off, ext,
  chOff e chExt, e os filhos no espaco do filho); cada filho perde o wp:anchor e guarda o docPr como
  cNvPr; as imagens levam as relacoes com rIds que nao repetem; desagrupar devolve os objetos no
  mesmo lugar (ida e volta), com escala e grupo dentro de grupo; recusas (um objeto so', na linha,
  equacao, grupo girado, profundidade, quantidade); hostil (aninhamento fundo, milhares de filhos);
- contas: alinhar e distribuir em cada modo (e uma contraprova);
- tela: Ctrl e Shift+clique juntam e tiram objetos; alinhar, distribuir (a' selecao, a' pagina e a'
  margem), agrupar, desagrupar, mover e redimensionar o grupo, setas movem todos: cada acao e' um
  passo de desfazer e o quadro pintado confere;
- arquivo: um documento com o grupo grava, relê e grava de novo sem mudar nada.
"""

from __future__ import annotations

import time

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao, \
    usar_fontes_do_documento

QT = preparar_qt()

import fixtures_docx as fx  # noqa: E402
import teste_flutuantes as tf  # noqa: E402
import teste_formas as t0  # noqa: E402
from lxml import etree  # noqa: E402

from editdoc.edicao import arranjo  # noqa: E402
from editdoc.formato_docx import conferencia, formas, grupos, posicao  # noqa: E402
from editdoc.formato_docx import flutuantes as fx_flut  # noqa: E402
from editdoc.formato_docx import opacos as fx_opacos  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo.documento import (CARACTERE_OBJETO, Documento, ParteOpaca, Paragrafo,  # noqa: E402
                                      Run)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "{%s}%%s" % A_NS
WP = "{%s}%%s" % WP_NS
WPS = "{%s}%%s" % WPS_NS
WPG = "{%s}%%s" % WPG_NS
PIC = "{%s}%%s" % PIC_NS
EMU = 635  # EMU por twip


def _raiz(xml: bytes):
    return etree.fromstring(xml)


def _forma(chave: str, ident: int, **extra):
    return formas.criar(chave, ident=ident, **extra)


def _nomes(el) -> list:
    return [etree.QName(x).localname for x in el if isinstance(x.tag, str)]


def _imagem(rid: str, cor: tuple, nome: str, ident: int = 50):
    """Um objeto de imagem flutuante (anchor) com a relacao `rid` e a parte da imagem."""
    xml = fx.imagem_flutuante(ident=ident, rid=rid)
    decl = " ".join(f'xmlns:{k}="{v}"' for k, v in (
        ("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"), ("wp", WP_NS),
        ("a", A_NS), ("pic", PIC_NS), ("r", R_NS),
        ("wp14", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing")))
    xml = xml.replace("<w:r>", f"<w:r {decl}>", 1)
    nome = f"word/media/{nome}.png"
    dados = tf.png_cor(cor)
    return formas._objeto(xml.encode("utf-8"), relacoes=((rid, fx.RT_IMAGEM, nome, False),),
                          partes=(ParteOpaca(nome=nome, tipo_conteudo="image/png", dados=dados),),
                          previa=dados)


def _item(obj, x, y, w, h):
    return obj, (x * EMU, y * EMU, w * EMU, h * EMU)


def testar_xml() -> None:
    secao("agrupar (XML): o grupo como o Word grava")
    a = formas.objeto_com(_forma("retangulo", 11, largura=2000 * EMU, altura=1000 * EMU),
                          {"preenchimento": "FF0000"})
    b = formas.objeto_com(_forma("elipse", 12, largura=1500 * EMU, altura=1500 * EMU),
                          {"preenchimento": "00FF00", "descr": "Verde"})
    c = _forma("estrela_5", 13, largura=800 * EMU, altura=800 * EMU)
    grupo = grupos.agrupar([_item(a, 1000, 2000, 2000, 1000), _item(b, 4000, 2500, 1500, 1500),
                            _item(c, 2500, 5000, 800, 800)], ident=90)
    raiz = _raiz(grupo.xml)
    anc = next(raiz.iter(WP % "anchor"))
    checa_igual(posicao.problemas(raiz), [], "o validador aceita")
    checa(next(raiz.iter("{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice")).get("Requires") == "wpg",
          "Choice Requires wpg")
    wgp = next(raiz.iter(WPG % "wgp"))
    checa_igual(_nomes(wgp), ["cNvGrpSpPr", "grpSpPr", "wsp", "wsp", "wsp"], "wgp: cNvGrpSpPr, grpSpPr e tres filhos")
    xfrm = wgp.find(WPG % "grpSpPr").find(A % "xfrm")
    ext = xfrm.find(A % "ext")
    ch_ext = xfrm.find(A % "chExt")
    largura = (4000 + 1500 - 1000) * EMU
    altura = (5000 + 800 - 2000) * EMU
    checa_igual((ext.get("cx"), ext.get("cy")), (str(largura), str(altura)), "ext do grupo = caixa que envolve os filhos")
    checa_igual((ch_ext.get("cx"), ch_ext.get("cy")), (ext.get("cx"), ext.get("cy")), "chExt = ext (escala 1)")
    checa_igual((xfrm.find(A % "chOff").get("x"), xfrm.find(A % "chOff").get("y")), ("0", "0"), "chOff 0, 0")
    ancora = {t: anc.find(WP % t).get("relativeFrom") for t in ("positionH", "positionV")}
    checa_igual(ancora, {"positionH": "page", "positionV": "page"}, "posicao relativa a pagina")
    checa_igual((anc.find(WP % "positionH").find(WP % "posOffset").text, anc.find(WP % "positionV").find(WP % "posOffset").text),
                (str(1000 * EMU), str(2000 * EMU)), "o grupo fica no canto de cima da esquerda dos filhos")
    filhos = list(wgp.findall(WPS % "wsp"))
    offs = [(f.find(WPS % "spPr").find(A % "xfrm").find(A % "off").get("x"),
             f.find(WPS % "spPr").find(A % "xfrm").find(A % "off").get("y")) for f in filhos]
    checa_igual(offs, [("0", "0"), (str(3000 * EMU), str(500 * EMU)), (str(1500 * EMU), str(3000 * EMU))],
                "cada filho na posicao relativa ao canto do grupo")
    cnv = [(f.find(WPS % "cNvPr").get("id"), f.find(WPS % "cNvPr").get("name")) for f in filhos]
    checa_igual([x[0] for x in cnv], ["11", "12", "13"], "o docPr de cada filho virou cNvPr")
    checa_igual(filhos[1].find(WPS % "cNvPr").get("descr"), "Verde", "o texto alternativo vai junto")
    checa_igual(anc.find(WP % "docPr").get("id"), "90", "docPr do grupo com o id pedido")
    checa(anc.find(WP % "docPr").get("name").startswith("Grupo"), "e um nome de grupo")
    # leitura da tela
    fig = fx_flut._figura_drawingml(anc, int(ext.get("cx")), int(ext.get("cy")))
    checa_igual((fig.tipo, len(fig.filhos)), ("grupo", 3), "o leitor da tela entende o grupo")
    checa_igual([(f.x, f.y, f.w, f.h) for f in fig.filhos],
                [(0, 0, 2000 * EMU, 1000 * EMU), (3000 * EMU, 500 * EMU, 1500 * EMU, 1500 * EMU),
                 (1500 * EMU, 3000 * EMU, 800 * EMU, 800 * EMU)], "filhos lidos no espaco do filho")
    checa_igual(fx_opacos.classificar(raiz), "grupo", "tipo do objeto: grupo")
    checa(grupos.eh_grupo(grupo) and grupos.pode_desagrupar(grupo) is None, "e' um grupo que se desagrupa")
    checa(grupos.pode_agrupar(a) is None, "uma forma se agrupa")

    secao("desagrupar (XML): volta no mesmo lugar, com a mesma forma")
    soltos = grupos.desagrupar(grupo, (1000 * EMU, 2000 * EMU, largura, altura), ident=200)
    checa_igual(len(soltos), 3, "tres objetos")
    originais = [a, b, c]
    for i, (solto, orig) in enumerate(zip(soltos, originais)):
        raiz = _raiz(solto.xml)
        anc = next(raiz.iter(WP % "anchor"))
        wsp = next(raiz.iter(WPS % "wsp"))
        wo = next(_raiz(orig.xml).iter(WPS % "wsp"))
        for e in (wsp, wo):
            etree.cleanup_namespaces(e)
            for tag in ("cNvPr",):
                for velho in e.findall(WPS % tag):
                    e.remove(velho)
            xf = e.find(WPS % "spPr").find(A % "xfrm")
            for off in xf.findall(A % "off"):
                off.set("x", "0")
                off.set("y", "0")
        checa_igual(wsp.find(WPS % "spPr").find(A % "xfrm").find(A % "ext").attrib,
                    wo.find(WPS % "spPr").find(A % "xfrm").find(A % "ext").attrib, f"filho {i + 1}: o tamanho volta igual")
        etree.cleanup_namespaces(wsp)
        etree.cleanup_namespaces(wo)
        checa_igual(etree.tostring(wsp, method="c14n", exclusive=True), etree.tostring(wo, method="c14n", exclusive=True),
                    f"filho {i + 1}: o wps:wsp volta igual (fora cNvPr e off)")
        pos = (anc.find(WP % "positionH").find(WP % "posOffset").text, anc.find(WP % "positionV").find(WP % "posOffset").text)
        esperado = [(1000, 2000), (4000, 2500), (2500, 5000)][i]
        checa_igual(pos, (str(esperado[0] * EMU), str(esperado[1] * EMU)), f"filho {i + 1}: na mesma posicao")
        checa_igual(posicao.problemas(raiz), [], f"filho {i + 1}: o validador aceita")
        checa(formas.formatavel(solto), f"filho {i + 1}: e' uma forma que se formata")
    checa_igual([formas.formato_de(s).preenchimento for s in soltos[:2]], ["FF0000", "00FF00"], "cores intactas")
    checa_igual(formas.formato_de(soltos[2]).geometria, "star5", "geometria intacta")
    checa_igual([next(_raiz(s.xml).iter(WP % "docPr")).get("id") for s in soltos], ["200", "201", "202"], "ids novos")
    checa_igual([next(_raiz(s.xml).iter(WP % "docPr")).get("descr") for s in soltos], [None, "Verde", None],
                "o texto alternativo volta ao docPr")

    secao("agrupar e desagrupar (XML): imagens, escala e grupo dentro de grupo")
    i1 = _imagem("rId51", (255, 0, 0), "um", ident=61)
    i2 = _imagem("rId51", (0, 0, 255), "dois", ident=62)  # o mesmo rId de origem, outra imagem
    g2 = grupos.agrupar([_item(i1, 0, 0, 1000, 500), _item(i2, 1200, 0, 1000, 500)], ident=70)
    rids = [(r[0], r[2]) for r in g2.relacoes]
    checa_igual(len({r for r, _a in rids}), 2, f"os dois rIds de origem iguais viram dois diferentes ({rids})")
    checa_igual(sorted(p.nome for p in g2.partes), ["word/media/dois.png", "word/media/um.png"], "as duas imagens vao junto")
    blips = [e.get("{%s}embed" % R_NS) for e in _raiz(g2.xml).iter(A % "blip")]
    checa_igual(sorted(blips), sorted(r for r, _a in rids), "cada blip aponta para a relacao do grupo")
    por_rid = dict(rids)
    checa_igual([por_rid[b] for b in blips], ["word/media/um.png", "word/media/dois.png"], "e para a imagem certa")
    checa_igual(posicao.problemas(_raiz(g2.xml)), [], "o validador aceita o grupo de imagens")
    soltas = grupos.desagrupar(g2, (0, 0, 2200 * EMU, 500 * EMU), ident=300)
    checa_igual([(s.relacoes[0][2], len(s.relacoes), len(s.partes)) for s in soltas],
                [("word/media/um.png", 1, 1), ("word/media/dois.png", 1, 1)], "cada imagem solta leva so' a sua relacao e parte")
    checa_igual([s.partes[0].dados == i.partes[0].dados for s, i in zip(soltas, (i1, i2))], [True, True],
                "e os bytes da propria imagem")
    checa(all(s.tipo == "imagem" and s.flutuante for s in soltas), "voltam como imagem flutuante")
    # escala: o grupo foi redimensionado (ext maior que chExt)
    esc = posicao.objeto_com(grupo, posicao.Mudanca(tamanho=(2 * largura, altura)))
    soltos2 = grupos.desagrupar(esc, (1000 * EMU, 2000 * EMU, 2 * largura, altura), ident=400)
    larguras = [next(_raiz(s.xml).iter(WP % "extent")).get("cx") for s in soltos2]
    checa_igual(larguras, [str(4000 * EMU), str(3000 * EMU), str(1600 * EMU)], "largura dos filhos acompanha a escala")
    pos_x = [next(_raiz(s.xml).iter(WP % "positionH")).find(WP % "posOffset").text for s in soltos2]
    checa_igual(pos_x, [str(1000 * EMU), str(7000 * EMU), str(4000 * EMU)], "e a posicao dos filhos tambem")
    # grupo dentro de grupo
    externo = grupos.agrupar([_item(grupo, 1000, 2000, 4500, 3800), _item(_forma("losango", 14), 7000, 2000, 1000, 1000)],
                             ident=95)
    raiz = _raiz(externo.xml)
    wgp = next(raiz.iter(WPG % "wgp"))
    checa_igual(_nomes(wgp), ["cNvGrpSpPr", "grpSpPr", "grpSp", "wsp"], "grupo dentro do grupo vira wpg:grpSp")
    checa_igual(posicao.problemas(raiz), [], "validador aceita grupo em grupo")
    sub = wgp.find(WPG % "grpSp")
    checa_igual((sub.find(WPG % "cNvPr").get("id"), _nomes(sub)[:3]), ("90", ["cNvPr", "cNvGrpSpPr", "grpSpPr"]),
                "o grupo de dentro leva o cNvPr do docPr dele")
    fig = fx_flut._figura_drawingml(next(raiz.iter(WP % "anchor")), 8000 * EMU, 3800 * EMU)
    checa_igual([f.tipo for f in fig.filhos], ["grupo", "forma"], "a tela le o grupo dentro do grupo")
    soltos3 = grupos.desagrupar(externo, (1000 * EMU, 2000 * EMU, 7000 * EMU, 3800 * EMU), ident=500)
    checa_igual([s.tipo for s in soltos3], ["grupo", "forma"], "desagrupar uma vez solta o grupo e a forma")
    checa(grupos.eh_grupo(soltos3[0]), "o grupo de dentro volta a ser um grupo solto")
    interno = grupos.desagrupar(soltos3[0], (1000 * EMU, 2000 * EMU, 4500 * EMU, 3800 * EMU), ident=600)
    checa_igual([formas.formato_de(s).preenchimento for s in interno[:2]], ["FF0000", "00FF00"],
                "e se desagrupa de novo, com as formas originais")
    # quebra
    atras = [formas.objeto_com(_forma("retangulo", 21, quebra="atras"), {}), _forma("elipse", 22, quebra="atras")]
    ga = grupos.agrupar([_item(atras[0], 0, 0, 100, 100), _item(atras[1], 200, 0, 100, 100)], ident=3)
    checa_igual(posicao.estado(ga.xml).quebra, "atras", "todos atras do texto: o grupo fica atras do texto")


def testar_recusas() -> None:
    secao("agrupar e desagrupar (XML): recusas e arquivo hostil")
    a, b = _forma("retangulo", 1), _forma("elipse", 2)

    def recusa(rotulo, funcao):
        try:
            funcao()
            checa(False, f"{rotulo}: deveria recusar")
        except grupos.GrupoRecusado as erro:
            checa(bool(str(erro)), f"{rotulo}: recusado com mensagem ({erro})")
        except Exception as erro:  # noqa: BLE001
            checa(False, f"{rotulo}: levantou {erro!r}")

    recusa("um objeto so'", lambda: grupos.agrupar([_item(a, 0, 0, 10, 10)]))
    recusa("nenhum", lambda: grupos.agrupar([]))
    linha = _forma("retangulo", 3, quebra="linha")
    recusa("objeto na linha", lambda: grupos.agrupar([_item(a, 0, 0, 10, 10), _item(linha, 0, 0, 10, 10)]))
    recusa("caixa fora da pagina (NaN)", lambda: grupos.agrupar([_item(a, 0, 0, 10, 10), (b, (float("nan"), 0, 1, 1))]))
    recusa("desagrupar o que nao e' grupo", lambda: grupos.desagrupar(a, (0, 0, 1, 1)))
    equacao = a.__class__(xml=b"<m:oMath xmlns:m='http://schemas.openxmlformats.org/officeDocument/2006/math'/>", tipo="equacao")
    checa(grupos.pode_agrupar(equacao) is not None, "equacao nao se agrupa")
    checa(grupos.pode_agrupar(a.__class__(xml=b"nao e xml", tipo="forma")) is not None, "XML quebrado nao se agrupa")
    checa(not grupos.eh_grupo(None) and not grupos.eh_grupo(a), "eh_grupo recusa None e forma")
    # muitos membros
    itens = [_item(a, i, 0, 5, 5) for i in range(grupos.MAXIMO_DE_MEMBROS + 1)]
    recusa(f"mais de {grupos.MAXIMO_DE_MEMBROS} objetos", lambda: grupos.agrupar(itens))
    # grupo girado: nao se desagrupa
    g = grupos.agrupar([_item(a, 0, 0, 1000, 1000), _item(b, 2000, 0, 1000, 1000)], ident=5)
    girado = g.__class__(**{**g.__dict__, "xml": g.xml.replace(b"<a:xfrm>", b'<a:xfrm rot="2700000">', 1)})
    recusa("grupo girado", lambda: grupos.desagrupar(girado, (0, 0, 3000 * EMU, 1000 * EMU)))
    # grupo com 700 filhos: nao se desagrupa; grupo vazio
    filhos = "".join(f'<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="{i}" y="0"/><a:ext cx="10" cy="10"/></a:xfrm>'
                     f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>'
                     for i in range(grupos.MAXIMO_DE_MEMBROS + 200))
    gordo = g.__class__(**{**g.__dict__, "xml": g.xml.replace(b"</wpg:wgp>", filhos.encode() + b"</wpg:wgp>")})
    checa(b"wps:wsp" in gordo.xml and grupos.pode_desagrupar(gordo) is not None, "700 filhos: nao se desagrupa")
    vazio = g.__class__(**{**g.__dict__, "xml": etree.tostring(_sem_filhos(g.xml))})
    checa(grupos.pode_desagrupar(vazio) is not None, "grupo vazio: nao se desagrupa")
    # elemento que o EditDoc nao separa (graphicFrame no grupo)
    estranho = g.__class__(**{**g.__dict__, "xml": g.xml.replace(
        b"</wpg:wgp>", b'<wpg:graphicFrame xmlns:wpg="%b"/></wpg:wgp>' % WPG_NS.encode())})
    recusa("filho que o EditDoc nao separa", lambda: grupos.desagrupar(estranho, (0, 0, 3000 * EMU, 1000 * EMU)))
    # aninhamento fundo: nunca estoura, nunca levanta
    t = time.perf_counter()
    profundo = _grupo_aninhado(40)
    checa(grupos.pode_agrupar(profundo) is not None, "40 niveis de grupo: recusado ('grupos demais')")
    checa(grupos._profundidade(_raiz(profundo.xml)) > grupos.MAXIMA_PROFUNDIDADE, "a profundidade medida passa do limite")
    muito = _grupo_aninhado(200)
    checa(grupos.pode_agrupar(muito) is not None and grupos._profundidade(_raiz(muito.xml)) <= grupos.MAXIMA_PROFUNDIDADE + 3,
          "200 niveis: recusado e a medida para cedo (nao varre tudo)")
    abismo = a.__class__(xml=b"<w:r xmlns:w='urn:x'>" + b"<w:r>" * 3000 + b"</w:r>" * 3001, tipo="grupo")
    checa(grupos.pode_agrupar(abismo) is not None and not grupos.eh_grupo(abismo),
          "3000 niveis de XML: o leitor recusa (profundidade do parser) e nada levanta")
    recusa("grupo de 40 niveis", lambda: grupos.agrupar([_item(profundo, 0, 0, 10, 10), _item(a, 20, 0, 10, 10)]))
    ate = _grupo_aninhado(grupos.MAXIMA_PROFUNDIDADE + 1)
    recusa("dois grupos que juntos passam do limite", lambda: grupos.agrupar([_item(ate, 0, 0, 10, 10), _item(a, 20, 0, 10, 10)]))
    checa(time.perf_counter() - t < 5.0, "e rapido (menos de 5 s)")
    # contraprova: com o limite subido a recusa some (o limite e' que segura)
    original = grupos.MAXIMA_PROFUNDIDADE
    grupos.MAXIMA_PROFUNDIDADE = 100
    try:
        checa(grupos.pode_agrupar(profundo) is None, "contraprova: com o limite em 100, 40 niveis passam")
    finally:
        grupos.MAXIMA_PROFUNDIDADE = original


def _sem_filhos(xml: bytes):
    raiz = etree.fromstring(xml)
    wgp = next(raiz.iter(WPG % "wgp"))
    for f in list(wgp):
        if etree.QName(f).localname in ("wsp", "pic", "grpSp"):
            wgp.remove(f)
    return raiz


def _grupo_aninhado(niveis: int):
    """Um grupo (objeto) com `niveis` grupos um dentro do outro, feito a mao."""
    miolo = ('<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm>'
             '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>')
    for _ in range(niveis):
        miolo = ('<wpg:grpSp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/>'
                 '<a:chOff x="0" y="0"/><a:chExt cx="10" cy="10"/></a:xfrm></wpg:grpSpPr>' + miolo + '</wpg:grpSp>')
    miolo = miolo.replace("<wpg:grpSp>", "<wpg:wgp>", 1)
    i = miolo.rindex("</wpg:grpSp>")
    miolo = miolo[:i] + "</wpg:wgp>" + miolo[i + len("</wpg:grpSp>"):]
    xml = ('<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
           f'xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:wps="{WPS_NS}" xmlns:wpg="{WPG_NS}" '
           'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
           '<mc:AlternateContent><mc:Choice Requires="wpg"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" '
           'simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
           '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
           '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
           '<wp:extent cx="10" cy="10"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
           '<wp:docPr id="1" name="G"/><wp:cNvGraphicFramePr/><a:graphic>'
           f'<a:graphicData uri="{WPG_NS}">{miolo}</a:graphicData></a:graphic></wp:anchor></w:drawing>'
           '</mc:Choice></mc:AlternateContent></w:r>')
    return formas._objeto(xml.encode("utf-8"))


def testar_contas() -> None:
    secao("alinhar e distribuir: as contas")
    r = [(100.0, 100.0, 200.0, 100.0), (500.0, 300.0, 100.0, 50.0), (900.0, 50.0, 300.0, 400.0)]
    esq = arranjo.novas_posicoes(r, "esquerda")
    checa_igual([p[0] for p in esq], [100.0, 100.0, 100.0], "esquerda: todos na menor esquerda")
    checa_igual([p[1] for p in esq], [100.0, 300.0, 50.0], "e a altura nao muda")
    dire = arranjo.novas_posicoes(r, "direita")
    checa_igual([p[0] + w for p, (_x, _y, w, _h) in zip(dire, r)], [1200.0] * 3, "direita: todos na maior direita")
    cen = arranjo.novas_posicoes(r, "centro")
    checa_igual([p[0] + w / 2 for p, (_x, _y, w, _h) in zip(cen, r)], [650.0] * 3, "centro: no meio do retangulo da selecao")
    top = arranjo.novas_posicoes(r, "topo")
    checa_igual([p[1] for p in top], [50.0] * 3, "topo: todos no menor topo")
    bas = arranjo.novas_posicoes(r, "base")
    checa_igual([p[1] + h for p, (_x, _y, _w, h) in zip(bas, r)], [450.0] * 3, "base: todos na maior base")
    meio = arranjo.novas_posicoes(r, "meio")
    checa_igual([p[1] + h / 2 for p, (_x, _y, _w, h) in zip(meio, r)], [250.0] * 3, "meio: no meio da selecao")
    pagina = (0.0, 0.0, 11906.0, 16838.0)
    checa_igual([p[0] for p in arranjo.novas_posicoes(r, "esquerda", pagina)], [0.0] * 3, "esquerda da pagina")
    checa_igual([p[0] + w for p, (_x, _y, w, _h) in zip(arranjo.novas_posicoes(r, "direita", pagina), r)],
                [11906.0] * 3, "direita da pagina")
    checa_igual([p[1] + h / 2 for p, (_x, _y, _w, h) in zip(arranjo.novas_posicoes(r, "meio", pagina), r)],
                [8419.0] * 3, "meio da pagina")
    dist = arranjo.novas_posicoes(r, "distribuir_h")
    folgas = [dist[1][0] - (dist[0][0] + 200.0), dist[2][0] - (dist[1][0] + 100.0)]
    checa(abs(folgas[0] - folgas[1]) < 1e-6 and dist[0][0] == 100.0 and dist[2][0] + 300.0 == 1200.0,
          f"distribuir na horizontal: vaos iguais ({folgas}), pontas fixas")
    checa_igual([p[1] for p in dist], [100.0, 300.0, 50.0], "e a altura nao muda")
    desordem = [r[2], r[0], r[1]]
    d2 = arranjo.novas_posicoes(desordem, "distribuir_h")
    checa_igual([d2[1][0], d2[2][0], d2[0][0]], [dist[0][0], dist[1][0], dist[2][0]], "a ordem da lista nao importa: vale a posicao")
    dv = arranjo.novas_posicoes(r, "distribuir_v")
    ordem = sorted(range(3), key=lambda i: r[i][1])
    vaos = [dv[ordem[1]][1] - (dv[ordem[0]][1] + r[ordem[0]][3]), dv[ordem[2]][1] - (dv[ordem[1]][1] + r[ordem[1]][3])]
    checa(abs(vaos[0] - vaos[1]) < 1e-6, f"distribuir na vertical: vaos iguais ({vaos})")
    dp = arranjo.novas_posicoes(r[:2], "distribuir_h", pagina)
    checa(dp[0][0] == 0.0 and dp[1][0] + 100.0 == 11906.0, "dois objetos distribuidos pela pagina: um em cada ponta")
    checa(arranjo.novas_posicoes([], "esquerda") == [], "lista vazia: nada")
    try:
        arranjo.novas_posicoes(r, "diagonal")
        checa(False, "modo desconhecido deveria recusar")
    except arranjo.AlinhamentoRecusado:
        checa(True, "modo desconhecido recusado")
    checa(arranjo.novas_posicoes(r, "esquerda") != arranjo.novas_posicoes(r, "direita"), "contraprova: esquerda e direita diferem")
    # milhares de objetos: recusa antes de mexer no documento
    for rotulo, chamada, erro in (
            ("alinhar 3000 objetos", lambda: arranjo.alinhar(None, None, None, list(range(3000)), "esquerda",
                                                              lambda p: None, None, None), arranjo.AlinhamentoRecusado),
            ("agrupar 600 objetos", lambda: arranjo.agrupar(None, list(range(600)), lambda p: None), arranjo.GrupoRecusado)):
        try:
            chamada()
            checa(False, f"{rotulo}: deveria recusar")
        except erro as e:
            checa(True, f"{rotulo}: recusado ({e})")
    a = _forma("retangulo", 1, largura=100 * EMU, altura=100 * EMU)
    t0_ = time.perf_counter()
    cheio = grupos.agrupar([_item(a, (i % 50) * 120, (i // 50) * 120, 100, 100) for i in range(grupos.MAXIMO_DE_MEMBROS)], ident=7)
    soltos = grupos.desagrupar(cheio, (0, 0, 6000 * EMU, 12000 * EMU), ident=1000)
    checa(len(soltos) == grupos.MAXIMO_DE_MEMBROS and time.perf_counter() - t0_ < 10.0,
          f"agrupar e desagrupar {grupos.MAXIMO_DE_MEMBROS} formas: tudo volta, em {time.perf_counter() - t0_:.2f} s")
    # numeros hostis: nunca levanta
    for hostil in ([(1e300, 1e300, 1e300, 1e300), (-1e300, 0, 1, 1)], [(float("nan"), 0, 1, 1), (0, 0, 1, 1)]):
        try:
            for m in arranjo.MODOS:
                arranjo.novas_posicoes(hostil, m)
            checa(True, "numeros absurdos: sem excecao")
        except Exception as erro:  # noqa: BLE001
            checa(False, f"numeros absurdos levantaram {erro!r}")


def _painel_com_formas(especificacao: list):
    """Painel com uma forma por item de `especificacao` [(chave, x, y, w, h)], na folha 0."""
    from editdoc.edicao import objetos as ed_objetos
    usar_fontes_do_documento()
    painel = t0._painel_com()
    painel.show()
    drenar_eventos()
    for chave, x, y, w, h in especificacao:
        painel.inserir_forma(chave)
        drenar_eventos(2)
        pos = painel.flutuante_selecionado()
        doc, g, layout = painel._gerente_atual()
        ed_objetos.mover(doc, g, pos, 0, x, y, (w, h), layout=layout, reancorar=False)
        painel._depois_de_mudar_objeto(pos)
        drenar_eventos(2)
    painel.layout_pag.atualizar_flutuantes()
    return painel


def _rects(painel) -> list:
    drenar_eventos(2)
    painel.layout_pag.atualizar_flutuantes()
    return [painel.objeto_na_folha(p)[1] for p in sorted(p for p, _o in t0._objetos(painel))]


def _clicar(painel, pos: int, modificador=None):
    from PySide6.QtCore import QPoint, Qt
    from PySide6.QtTest import QTest
    r = painel.retangulo_flutuante_na_tela(pos)
    ponto = QPoint(round(r.center().x()), round(r.center().y()))
    QTest.mouseClick(painel.viewport(), Qt.MouseButton.LeftButton,
                     modificador or Qt.KeyboardModifier.NoModifier, ponto)
    drenar_eventos(2)


def testar_selecao_e_alinhamento() -> None:
    secao("tela: Ctrl e Shift+clique juntam objetos; alinhar e distribuir, um passo de desfazer cada")
    from PySide6.QtCore import Qt
    painel = _painel_com_formas([("retangulo", 2000, 3000, 1200, 800), ("elipse", 5000, 4500, 1600, 600),
                                 ("losango", 8500, 3600, 1000, 1000)])
    posicoes = sorted(p for p, _o in t0._objetos(painel))
    checa_igual(len(posicoes), 3, "tres formas")
    _clicar(painel, posicoes[0])
    checa_igual(painel.objetos_selecionados(), [posicoes[0]], "clique: um objeto")
    _clicar(painel, posicoes[1], Qt.KeyboardModifier.ControlModifier)
    checa_igual(painel.objetos_selecionados(), posicoes[:2], "Ctrl+clique junta o segundo")
    _clicar(painel, posicoes[2], Qt.KeyboardModifier.ShiftModifier)
    checa_igual(painel.objetos_selecionados(), posicoes, "Shift+clique junta o terceiro")
    _clicar(painel, posicoes[1], Qt.KeyboardModifier.ControlModifier)
    checa_igual(painel.objetos_selecionados(), [posicoes[0], posicoes[2]], "Ctrl+clique num selecionado tira da selecao")
    _clicar(painel, posicoes[1], Qt.KeyboardModifier.ControlModifier)
    checa_igual(painel.objetos_selecionados(), posicoes, "e volta a juntar")
    painel.viewport().grab()  # a pintura da selecao multipla nao levanta
    checa(len(painel._extras_para_pintar()) == 2, "dois quadros tracejados para os que nao sao o principal")
    checa_igual(painel.estado_do_arranjo(), {"objetos": 3, "grupo": False}, "estado: tres objetos, nenhum grupo")
    antes = _rects(painel)

    checa(painel.alinhar_selecionados("esquerda"), "alinhar a esquerda")
    depois = _rects(painel)
    checa_igual([round(r[0]) for r in depois], [2000] * 3, "todos na esquerda do mais a esquerda")
    checa_igual([round(r[1]) for r in depois], [round(r[1]) for r in antes], "a altura nao muda")
    checa_igual(painel.objetos_selecionados(), posicoes, "a selecao continua para o proximo comando")
    painel.undo()
    checa_igual([tuple(round(v) for v in r) for r in _rects(painel)], [tuple(round(v) for v in r) for r in antes],
                "um Ctrl+Z desfaz o alinhamento de todos")
    painel.redo()
    checa_igual([round(r[0]) for r in _rects(painel)], [2000] * 3, "e Ctrl+Y refaz")
    painel.undo()
    _selecionar_todos(painel, posicoes)
    checa(painel.alinhar_selecionados("meio"), "centralizar na vertical")
    centros = {round(r[1] + r[3] / 2) for r in _rects(painel)}
    checa(len(centros) == 1, f"todos com o mesmo meio ({centros})")
    painel.undo()
    _selecionar_todos(painel, posicoes)
    checa(painel.alinhar_selecionados("distribuir_h"), "distribuir na horizontal")
    rs = sorted(_rects(painel))
    vaos = [rs[1][0] - (rs[0][0] + rs[0][2]), rs[2][0] - (rs[1][0] + rs[1][2])]
    checa(abs(vaos[0] - vaos[1]) < 1.0, f"vaos iguais ({[round(v) for v in vaos]})")
    checa_igual((round(rs[0][0]), round(rs[2][0] + rs[2][2])), (2000, 9500), "as pontas ficam onde estavam")
    painel.undo()
    # a pagina e a margem
    painel.definir_alinhar_a("pagina")
    _selecionar_todos(painel, posicoes)
    ef = painel.layout_pag.efetiva_da(0)
    checa(painel.alinhar_selecionados("direita"), "alinhar a' direita da pagina")
    checa_igual([round(r[0] + r[2]) for r in _rects(painel)], [ef.largura_tw] * 3, "pela folha de papel")
    painel.undo()
    painel.definir_alinhar_a("margem")
    _selecionar_todos(painel, posicoes)
    checa(painel.alinhar_selecionados("esquerda"), "alinhar a' esquerda da margem")
    checa_igual([round(r[0]) for r in _rects(painel)], [ef.margem_esq_tw] * 3, "pela margem esquerda")
    painel.undo()
    # um objeto so': so' com pagina ou margem
    painel.definir_alinhar_a("selecao")
    _clicar(painel, posicoes[0])
    mensagens = []
    painel.mensagem.connect(mensagens.append)
    checa(not painel.alinhar_selecionados("esquerda") and mensagens, "um objeto so' alinhado a' selecao: recusa com recado")
    painel.definir_alinhar_a("pagina")
    checa(painel.alinhar_selecionados("centro"), "um objeto so' alinhado a' pagina: centraliza")
    r0 = _rects(painel)[0]
    checa(abs(r0[0] + r0[2] / 2 - ef.largura_tw / 2) < 2, "no meio da folha")
    painel.undo()
    painel.definir_alinhar_a("selecao")
    # distribuir com dois e referencia a' selecao: recusa
    _selecionar_todos(painel, posicoes[:2])
    mensagens.clear()
    checa(not painel.alinhar_selecionados("distribuir_h") and mensagens, "distribuir dois objetos entre si: recusa (pede tres)")
    # clique sem modificador desfaz a juncao
    _clicar(painel, posicoes[2])
    checa_igual(painel.objetos_selecionados(), [posicoes[2]], "clique simples volta a um objeto so'")
    # selecionar todos da pagina
    checa_igual(painel.selecionar_objetos_da_pagina(), 3, "Selecionar objetos da pagina")
    checa_igual(painel.objetos_selecionados(), posicoes, "pega os tres")
    # setas movem todos juntos, num passo
    antes = _rects(painel)
    checa(painel.mover_objeto_selecionado(300.0, 200.0), "setas com varios objetos")
    checa_igual([(round(r[0] - a[0]), round(r[1] - a[1])) for r, a in zip(_rects(painel), antes)], [(300, 200)] * 3,
                "os tres andam juntos")
    painel.undo()
    checa_igual([tuple(round(v) for v in r) for r in _rects(painel)], [tuple(round(v) for v in r) for r in antes],
                "e um Ctrl+Z volta os tres")
    # editar o documento tira a juncao
    _selecionar_todos(painel, posicoes)
    painel.alinhar_selecionados("topo")
    painel.undo()
    checa_igual(painel.objetos_selecionados(), [painel._posicao_flutuante_selecionado()] if painel._posicao_flutuante_selecionado() is not None else [],
                "desfazer solta a selecao multipla (a revisao do documento mudou)")
    painel.documento_corpo().setModified(False)
    painel.close()
    drenar_eventos()


def _selecionar_todos(painel, posicoes: list) -> None:
    painel._definir_selecao_multipla(list(posicoes), posicoes[-1])
    drenar_eventos(2)


def testar_agrupar_na_tela() -> None:
    secao("tela: agrupar, mover e redimensionar o grupo, desagrupar")
    from editdoc.edicao import objetos as ed_objetos
    painel = _painel_com_formas([("retangulo", 2000, 3000, 1400, 900), ("elipse", 4200, 3600, 1400, 1400)])
    por_geometria = {formas.formato_de(o).geometria: p for p, o in t0._objetos(painel)}
    posicoes = sorted(por_geometria.values())
    painel._selecionar_objeto(por_geometria["rect"])
    painel.aplicar_formato_da_forma({"preenchimento": "FF0000"})
    painel._selecionar_objeto(por_geometria["ellipse"])
    painel.aplicar_formato_da_forma({"preenchimento": "0000FF"})
    centro1 = (2000 + 700, 3000 + 450)
    centro2 = (4200 + 700, 3600 + 700)

    def cor(img, ponto):
        return tf._cor(img, ponto[0], ponto[1], 144)

    img = t0._pintar(painel)
    antes = (cor(img, centro1), cor(img, centro2))
    checa(t0._preenchido(antes[0], (255, 0, 0)) and t0._preenchido(antes[1], (0, 0, 255)), f"antes: vermelho e azul ({antes})")
    _selecionar_todos(painel, posicoes)
    checa_igual(painel.estado_do_arranjo(), {"objetos": 2, "grupo": False}, "dois objetos: pode agrupar")
    checa(painel.agrupar_selecionados(), "agrupar")
    drenar_eventos(2)
    objs = t0._objetos(painel)
    checa_igual(len(objs), 1, "um objeto so': o grupo")
    checa(grupos.eh_grupo(objs[0][1]), "e' um grupo")
    img = t0._pintar(painel)
    checa_igual((cor(img, centro1), cor(img, centro2)), antes, "o quadro pintado e' o mesmo depois de agrupar")
    n, (x, y, w, h) = painel.objeto_na_folha(objs[0][0])
    checa_igual((round(x), round(y), round(w), round(h)), (2000, 3000, 3600, 2000), "o grupo envolve os dois (2000, 3000, 3600 x 2000)")
    checa_igual(painel.estado_do_arranjo(), {"objetos": 1, "grupo": True}, "com o grupo selecionado: pode desagrupar")
    # mover
    checa(painel.mover_objeto_selecionado(600.0, 400.0), "mover o grupo pelas setas")
    img = t0._pintar(painel)
    checa(t0._preenchido(cor(img, (centro1[0] + 600, centro1[1] + 400)), (255, 0, 0)) and
          t0._preenchido(cor(img, (centro2[0] + 600, centro2[1] + 400)), (0, 0, 255)),
          "os filhos andaram junto com o grupo")
    checa(cor(img, (2100, 3100)) == (255, 255, 255), "e o canto de onde o grupo saiu ficou livre")
    painel.undo()
    # redimensionar (o dobro): os filhos acompanham pela escala
    pos_g = t0._objetos(painel)[0][0]
    doc, g, layout = painel._gerente_atual()
    ed_objetos.mover(doc, g, pos_g, 0, 2000, 3000, (7200, 4000), layout=layout, reancorar=False)
    painel._depois_de_mudar_objeto(pos_g)
    drenar_eventos(2)
    img = t0._pintar(painel)
    checa(t0._preenchido(cor(img, (2000 + 1400, 3000 + 900)), (255, 0, 0)) and
          t0._preenchido(cor(img, (2000 + 2 * (2200 + 700), 3000 + 2 * (600 + 700))), (0, 0, 255)),
          "no dobro do tamanho, os dois filhos acompanham a escala")
    painel.undo()
    # desagrupar
    painel._selecionar_objeto(t0._objetos(painel)[0][0])
    checa(painel.desagrupar_selecionado(), "desagrupar")
    drenar_eventos(2)
    objs = t0._objetos(painel)
    checa_igual([o.tipo for _p, o in objs], ["forma", "forma"], "voltam as duas formas")
    checa_igual([tuple(round(v) for v in r) for r in sorted(_rects(painel))],
                [(2000, 3000, 1400, 900), (4200, 3600, 1400, 1400)], "no mesmo lugar e do mesmo tamanho")
    img = t0._pintar(painel)
    checa_igual((cor(img, centro1), cor(img, centro2)), antes, "e pintadas como antes")
    painel.undo()
    checa_igual(len(t0._objetos(painel)), 1, "um Ctrl+Z desfaz o desagrupar (volta o grupo)")
    painel.undo()
    checa_igual(len(t0._objetos(painel)), 2, "outro Ctrl+Z desfaz o agrupar (voltam as duas formas)")
    painel.redo()
    checa_igual(len(t0._objetos(painel)), 1, "e Ctrl+Y agrupa de novo")
    # recusas pela tela: objetos na linha nao se agrupam; um so' nao se agrupa
    mensagens = []
    painel.mensagem.connect(mensagens.append)
    checa(not painel.agrupar_selecionados() and mensagens, "agrupar com um objeto so': recusa com recado")
    painel.documento_corpo().setModified(False)
    painel.close()
    drenar_eventos()


def testar_arquivo() -> None:
    secao("arquivo: grava, relê e grava de novo sem mudar nada")
    a = formas.objeto_com(_forma("retangulo", 11), {"preenchimento": "FF0000"})
    b = formas.com_texto(_forma("elipse", 12))
    i1 = _imagem("rId51", (255, 0, 0), "um", ident=61)
    grupo = grupos.agrupar([_item(a, 1000, 2000, 2000, 1000), _item(b, 4000, 2500, 1500, 1500),
                            _item(i1, 0, 0, 1000, 500)], ident=90)
    interno = grupos.agrupar([_item(a, 0, 0, 500, 500), _item(_forma("losango", 15), 600, 0, 500, 500)], ident=91)
    externo = grupos.agrupar([_item(grupo, 0, 0, 5000, 4000), _item(interno, 6000, 0, 1100, 500)], ident=92)
    base = Documento(paragrafos=[Paragrafo(runs=[Run("Antes "), Run(CARACTERE_OBJETO, objeto=grupo), Run(" meio "),
                                                  Run(CARACTERE_OBJETO, objeto=externo), Run(" depois.")])])
    dados = escrever(base)
    lido, _avisos = ler(dados)
    voltaram = list(t0.objetos_de(lido))
    checa_igual(len(voltaram), 2, "os dois grupos voltam")
    checa_igual([fx_opacos.assinatura(o) for o in voltaram], [fx_opacos.assinatura(o) for o in (grupo, externo)],
                "assinatura igual (c14n sem os ids renumerados)")
    conferencia.conferir(dados, lido)
    checa(True, "passa na conferencia do arquivo gravado")
    segundo, _ = ler(escrever(lido))
    checa_igual([fx_opacos.assinatura(o) for o in t0.objetos_de(segundo)], [fx_opacos.assinatura(o) for o in voltaram],
                "uma segunda volta nao muda nada")
    checa(any(p.nome.endswith("um.png") or "image" in p.nome or p.nome.endswith(".png") for p in voltaram[0].partes),
          "a imagem do grupo foi junto")
    ids = [e.get("id") for o in voltaram for e in _raiz(o.xml).iter(WP % "docPr")]
    checa_igual(len(ids), len(set(ids)), "docPr com ids unicos")


def testar_janela() -> None:
    secao("janela: comandos, estado e protecao")
    from editdoc import configuracao
    from editdoc.interface.janela_principal import JanelaPrincipal
    from editdoc.modelo import protecao
    usar_fontes_do_documento()
    janela = JanelaPrincipal(configuracao.padrao())
    tf._carregar(janela.painel, tf.doc_do_corpo('<w:p><w:r><w:t>Texto.</w:t></w:r></w:p>'))
    janela.show()
    drenar_eventos()
    janela.atualizador.atualizar()
    acao = janela.comandos.acao
    ids = ("selecionar_objetos", "agrupar_objetos", "desagrupar_objetos", "objetos_esquerda", "objetos_centro",
           "objetos_direita", "objetos_topo", "objetos_meio", "objetos_base", "objetos_distribuir_h",
           "objetos_distribuir_v", "objetos_a_selecao", "objetos_a_pagina", "objetos_a_margem")
    checa(all(acao(i) is not None for i in ids), "todos os comandos existem")
    checa(not acao("agrupar_objetos").isEnabled() and not acao("objetos_esquerda").isEnabled(),
          "sem objeto selecionado: agrupar e alinhar desabilitados")
    checa(acao("objetos_a_selecao").isChecked() and not acao("objetos_a_pagina").isChecked(), "alinhar a' selecao marcado")
    acao("forma_retangulo").trigger()
    drenar_eventos(2)
    acao("forma_elipse").trigger()
    drenar_eventos(2)
    janela.atualizador.atualizar()
    checa(acao("objetos_esquerda").isEnabled() and not acao("agrupar_objetos").isEnabled()
          and not acao("objetos_distribuir_h").isEnabled(), "um objeto: alinha, mas nao agrupa nem distribui")
    acao("selecionar_objetos").trigger()
    drenar_eventos(2)
    janela.atualizador.atualizar()
    checa(len(janela.painel.objetos_selecionados()) == 2, "Selecionar objetos da pagina pega os dois")
    checa(acao("agrupar_objetos").isEnabled() and acao("objetos_distribuir_h").isEnabled()
          and not acao("desagrupar_objetos").isEnabled(), "dois objetos: agrupa e distribui")
    acao("objetos_a_pagina").trigger()
    drenar_eventos(2)
    checa(acao("objetos_a_pagina").isChecked() and not acao("objetos_a_selecao").isChecked(), "alinhar a' pagina marcado, o outro desmarcado")
    acao("objetos_a_selecao").trigger()
    drenar_eventos(2)
    acao("agrupar_objetos").trigger()
    drenar_eventos(2)
    janela.atualizador.atualizar()
    checa_igual(len(t0._objetos(janela.painel)), 1, "Agrupar pelo comando")
    checa(acao("desagrupar_objetos").isEnabled() and not acao("agrupar_objetos").isEnabled(), "com o grupo: so' desagrupar")
    acao("desagrupar_objetos").trigger()
    drenar_eventos(2)
    checa_igual(len(t0._objetos(janela.painel)), 2, "Desagrupar pelo comando")
    for _ in range(3):
        janela.painel.undo()
    janela.painel.documento_corpo().setModified(False)
    for id_ in ids:
        checa(not protecao.permitido("leitura", id_), f"{id_}: travado em documento protegido")
    janela.close()


def testar_grupo_do_word() -> None:
    secao("desagrupar um grupo no estilo do Word (chOff e chExt com escala)")
    xml = tf._r(tf.ancora(84, tf.URI_GRUPO, tf.grupo(1828800, 1828800), 1828800, 1828800))
    obj = formas._objeto(xml)
    checa(grupos.eh_grupo(obj), "o grupo do Word e' reconhecido como grupo")
    motivo = grupos.pode_desagrupar(obj)
    checa(motivo is None, f"e' desagrupavel ({motivo})")
    soltos = grupos.desagrupar(obj, (100 * EMU, 200 * EMU, 1828800, 1828800), ident=300)
    checa_igual(len(soltos), 2, "dois objetos soltos")
    medidas = []
    for s in soltos:
        r = _raiz(s.xml)
        anc = next(r.iter(WP % "anchor"))
        ext = anc.find(WP % "extent")
        medidas.append((int(ext.get("cx")), int(ext.get("cy")),
                        int(anc.find(WP % "positionH").find(WP % "posOffset").text),
                        int(anc.find(WP % "positionV").find(WP % "posOffset").text)))
        checa_igual(posicao.problemas(r), [], "cada solto passa no validador")
    # o filho tem 500 no espaco do filho (1000): com a caixa em 1828800 a escala e' 1828,8
    checa_igual(medidas[0][:2], (914400, 914400), "o filho 1 ganhou o tamanho da escala")
    checa_igual(medidas[0][2:], (100 * EMU, 200 * EMU), "o filho 1 fica no canto do grupo")
    checa_igual(medidas[1][2:], (100 * EMU + 914400, 200 * EMU + 914400),
                "o filho 2 fica deslocado pela escala")
    de_novo = grupos.agrupar([(s, (m[2], m[3], m[0], m[1])) for s, m in zip(soltos, medidas)],
                             ident=400)
    wgp = next(_raiz(de_novo.xml).iter(WPG % "wgp"))
    ext = wgp.find(WPG % "grpSpPr").find(A % "xfrm").find(A % "ext")
    checa_igual((int(ext.get("cx")), int(ext.get("cy"))), (1828800, 1828800),
                "reagrupar devolve a caixa original")


def main() -> int:
    if not QT:
        return pular("PySide6 nao instalado")
    testar_grupo_do_word()
    testar_xml()
    testar_recusas()
    testar_contas()
    testar_selecao_e_alinhamento()
    testar_agrupar_na_tela()
    testar_arquivo()
    testar_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
