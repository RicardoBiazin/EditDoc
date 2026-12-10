"""Formas e caixa de texto (0.1.45): Inserir > Formas, Formatar forma, texto na forma.

- criar (sem Qt): cada forma do menu e a caixa de texto saem como `wps:wsp` dentro de
  `mc:AlternateContent` > `w:drawing` > `wp:anchor`, no que o leitor classifica (forma ou
  caixa), flutuante, com as medidas e a ordem do esquema; passa no validador; a linha e a
  seta sao conectores de altura zero; so' a caixa (e a forma com texto) leva `wps:txbx`;
- formatar (sem Qt): `aplicar` muda so' o que o usuario pediu (c14n do resto igual, com a
  contraprova), a cor de tema segue de tema ao mexer so' na transparencia, o contorno que
  vinha do `wps:style` fica explicito, rotacao refaz o `wp:effectExtent`, recusas;
- ida e volta: gravar e reler devolve cada objeto igual (c14n e assinatura) e o arquivo passa
  na conferencia;
- tela: inserir pelo painel e' um passo de desfazer e deixa o objeto selecionado; o texto da
  caixa se edita pelo dialogo ja' existente (Enter e duplo clique) e a forma sem texto ganha
  um `wps:txbx` ao escrever (cancelar e deixar vazio nao mexem em nada); o formato muda no
  quadro pintado (preenchimento, giro de 90 graus, estrela, chave, ponta de seta,
  transparencia); Trazer para a frente e Enviar para tras; o PDF leva a forma;
- dialogo: devolve so' o que mudou; comandos, faixa, menu de contexto e a protecao do
  documento (nasce travado em documento protegido).
"""

from __future__ import annotations

import re

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao, \
    usar_fontes_do_documento
import fixtures_docx as fx
import teste_flutuantes as tf

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.formato_docx import conferencia, formas, ordem, posicao  # noqa: E402
from editdoc.formato_docx import opacos as fx_opacos  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import protecao  # noqa: E402
from editdoc.modelo.documento import (CARACTERE_OBJETO, Documento, Paragrafo, Run,  # noqa: E402
                                      objetos_de)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
A = "{%s}%%s" % A_NS
WP = "{%s}%%s" % WP_NS
WPS = "{%s}%%s" % WPS_NS
CM = 360000


def _raiz(xml: bytes):
    return etree.fromstring(xml)


def _c14n(xml: bytes) -> bytes:
    return etree.tostring(_raiz(xml), method="c14n")


def _sem(xml: bytes, *tags: str, atributos=()) -> bytes:
    """O XML sem os elementos `tags` (nomes locais) e sem os atributos (nome local) dados."""
    raiz = _raiz(xml)
    for el in list(raiz.iter()):
        if isinstance(el.tag, str) and etree.QName(el).localname in tags and el.getparent() is not None:
            el.getparent().remove(el)
    for el in raiz.iter():
        if not isinstance(el.tag, str):
            continue
        for nome in list(el.attrib):
            if etree.QName(nome).localname in atributos:
                del el.attrib[nome]
    return etree.tostring(raiz, method="c14n")


def _wsp(obj):
    return next(_raiz(obj.xml).iter(WPS % "wsp"))


def _sppr(obj):
    return _wsp(obj).find(WPS % "spPr")


# -- criar ----------------------------------------------------------------------------------

def testar_criar() -> None:
    secao("criar: cada forma do menu e a caixa de texto, como o Word 2010+ grava")
    chaves = [t.chave for t in formas.TIPOS]
    checa(len(chaves) == len(set(chaves)) and "caixa_de_texto" in chaves, "chaves unicas e a caixa existe")
    prsts = {t.prst for t in formas.TIPOS}
    for pedido in ("rect", "roundRect", "ellipse", "triangle", "diamond", "rightArrow", "leftArrow",
                   "line", "straightConnector1", "star5", "leftBrace", "rightBrace"):
        checa(pedido in prsts, f"o menu tem a geometria {pedido}")
    checa_igual([t.chave for t in formas.FORMAS_DO_MENU if t.caixa], [], "a caixa nao esta' no menu das formas")
    for tipo in formas.TIPOS:
        obj = formas.criar(tipo.chave, ident=7)
        raiz = _raiz(obj.xml)
        esperado = "caixa_de_texto" if tipo.caixa else "forma"
        checa_igual(obj.tipo, esperado, f"{tipo.chave}: o leitor classifica como {esperado}")
        checa(obj.flutuante and formas.formatavel(obj), f"{tipo.chave}: flutuante e formatavel")
        escolha = raiz.find(".//{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice")
        checa(escolha is not None and escolha.get("Requires") == "wps",
              f"{tipo.chave}: mc:AlternateContent > mc:Choice Requires=wps")
        ancora = raiz.find(".//" + WP % "anchor")
        checa(ancora is not None and ancora.get("relativeHeight") is not None,
              f"{tipo.chave}: wp:anchor com a ordem z")
        filhos = [etree.QName(f).localname for f in ancora]
        checa(filhos.index("positionH") < filhos.index("positionV") < filhos.index("extent")
              < filhos.index("effectExtent") < filhos.index("docPr") < filhos.index("graphic"),
              f"{tipo.chave}: a ordem dos filhos do wp:anchor e' a do esquema")
        sp = _sppr(obj)
        checa_igual(sp.find(A % "prstGeom").get("prst"), tipo.prst, f"{tipo.chave}: prstGeom {tipo.prst}")
        ext = ancora.find(WP % "extent")
        checa_igual((obj.largura_emu, obj.altura_emu), (int(ext.get("cx")), int(ext.get("cy"))),
                    f"{tipo.chave}: medidas lidas = wp:extent")
        checa_igual(posicao.problemas(raiz), [], f"{tipo.chave}: o validador da posicao aceita")
        wsp = _wsp(obj)
        filhos_wsp = [etree.QName(f).localname for f in wsp]
        checa(filhos_wsp[0] in ("cNvSpPr", "cNvCnPr") and filhos_wsp[1] == "spPr"
              and filhos_wsp[-1] == "bodyPr", f"{tipo.chave}: wps:wsp na ordem do esquema ({filhos_wsp})")
        pre = [etree.QName(f).localname for f in sp]
        checa(pre[:2] == ["xfrm", "prstGeom"] and pre[-1] == "ln", f"{tipo.chave}: spPr na ordem ({pre})")
        if tipo.linha:
            checa(wsp.find(WPS % "cNvCnPr") is not None and obj.altura_emu == 0
                  and wsp.find(WPS % "txbx") is None, f"{tipo.chave}: conector de altura zero, sem texto")
            checa(not any(etree.QName(f).localname in ("solidFill", "noFill") for f in sp),
                  f"{tipo.chave}: sem preenchimento")
        if tipo.caixa:
            checa(wsp.find(WPS % "cNvSpPr").get("txBox") == "1" and wsp.find(WPS % "txbx") is not None,
                  f"{tipo.chave}: txBox=1 e wps:txbx")
            checa_igual(ancora.find(WP % "wrapSquare") is not None, True, "a caixa nasce com quebra quadrada")
        else:
            checa(wsp.find(WPS % "txbx") is None, f"{tipo.chave}: nasce sem texto")
    seta = formas.criar("seta_linha")
    ln = _sppr(seta).find(A % "ln")
    checa_igual([etree.QName(f).localname for f in ln], ["solidFill", "tailEnd"], "seta de linha: ponta no fim")
    f = formas.formato_de(seta)
    checa(f.eh_linha and f.seta_fim == "triangle" and f.seta_ini == "none", "o formato lido: ponta so' no fim")
    f = formas.formato_de(formas.criar("retangulo"))
    checa_igual((f.preenchimento, f.contorno, f.espessura_emu, f.transparencia, f.rotacao),
                (formas.COR_PREENCHIMENTO, formas.COR_CONTORNO, 12700, 0, 0.0),
                "o retangulo nasce com o preenchimento, o contorno e a espessura padrao")
    for chave in ("quadrado", "comprimido", "atraves", "superior_inferior", "atras", "frente", "linha"):
        o = formas.criar("elipse", quebra=chave)
        checa_igual(posicao.estado(o.xml).quebra, chave, f"quebra {chave} na criacao")
        checa_igual(posicao.problemas(_raiz(o.xml)), [], f"quebra {chave}: validador aceita")
    o = formas.criar("retangulo", h=("page", 3 * CM), v=("margin", 2 * CM), largura=2 * CM, altura=CM,
                     z=300000000)
    e = posicao.estado(o.xml)
    raiz = _raiz(o.xml)
    desloc = [(p.get("relativeFrom"), p.find(WP % "posOffset").text)
              for p in (raiz.find(".//" + WP % "positionH"), raiz.find(".//" + WP % "positionV"))]
    checa_igual((e.h_rel, e.v_rel, desloc), ("page", "margin", [("page", str(3 * CM)), ("margin", str(2 * CM))]),
                "posicao pedida na criacao (relativa a' pagina e a' margem)")
    checa_igual((o.largura_emu, o.altura_emu, posicao.z_de(o.xml)), (2 * CM, CM, 300000000),
                "tamanho e ordem pedidos")
    # Recusas
    for chamada, nome in ((lambda: formas.criar("nao_existe"), "forma desconhecida"),
                          (lambda: formas.criar("linha", texto=True), "texto em linha"),
                          (lambda: formas.criar("retangulo", quebra="nada"), "quebra desconhecida")):
        try:
            chamada()
            checa(False, f"recusa: {nome}")
        except (formas.FormaRecusada, ValueError):
            checa(True, f"recusa: {nome}")
    # Texto na forma
    com = formas.criar("elipse", texto=True)
    checa(com.tipo == "caixa_de_texto" and formas.formatavel(com), "forma criada com texto vira caixa de texto")
    checa(formas.aceita_texto(formas.criar("retangulo")) and not formas.aceita_texto(formas.criar("linha"))
          and not formas.aceita_texto(formas.criar("chave_esquerda"))
          and not formas.aceita_texto(formas.criar("caixa_de_texto")),
          "aceita_texto: forma sim; linha e chave nao; a caixa ja' tem texto")
    base = formas.criar("losango")
    t = formas.com_texto(base)
    checa(t.tipo == "caixa_de_texto" and t.xml != base.xml and formas.com_texto(t) is t,
          "com_texto poe o wps:txbx e e' idempotente")
    checa_igual(posicao.problemas(_raiz(t.xml)), [], "e o objeto com texto passa no validador")
    checa(_sem(t.xml, "txbx", atributos=("anchor",)) == _sem(base.xml, "txbx", atributos=("anchor",)),
          "com_texto mexe so' no wps:txbx (e no anchor do corpo) (c14n do resto igual)")
    try:
        formas.com_texto(formas.criar("linha"))
        checa(False, "com_texto recusa a linha")
    except formas.FormaRecusada:
        checa(True, "com_texto recusa a linha")


# -- formatar -------------------------------------------------------------------------------

def _forma_do_word(extra_sppr: str = "", extra_wsp: str = "") -> object:
    """Uma forma como o Word grava, com cor de tema e o contorno pelo wps:style."""
    conteudo = ('<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" '
                'cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>'
                '</a:solidFill>' + extra_sppr + '</wps:spPr>'
                '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/>'
                '</a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
                '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor">'
                '<a:schemeClr val="lt1"/></a:fontRef></wps:style>' + extra_wsp +
                '<wps:bodyPr rot="0" vert="horz" anchor="ctr"/></wps:wsp>')
    corpo = '<w:p>' + tf.ancora(31, tf.URI_FORMA, conteudo, 1800000, 900000) + '</w:p>'
    modelo, _ = ler(tf.doc_do_corpo(corpo))
    return next(o for o in objetos_de(modelo) if o.tipo == "forma")


def testar_formatar() -> None:
    secao("formatar (XML): so' o que se pede muda, o resto volta igual")
    base = formas.criar("retangulo", ident=5)
    for nome, escolha, tira in (
            ("preenchimento", {"preenchimento": "FF0000"}, ("solidFill",)),
            ("sem preenchimento", {"preenchimento": "nenhum"}, ("solidFill", "noFill")),
            ("contorno", {"contorno": "00AA00"}, ()),
            ("espessura", {"espessura": 38100}, ()),
            ("estilo", {"estilo": "dash"}, ()),
            ("texto alternativo", {"descr": "Um quadro"}, ()),
    ):
        novo = formas.aplicar(base.xml, escolha)
        checa(novo != base.xml, f"{nome}: o XML muda")
        checa_igual(posicao.problemas(_raiz(novo)), [], f"{nome}: o validador aceita")
    f = formas.formato_de(formas.objeto_com(base, {"preenchimento": "FF0000", "transparencia": 40}))
    checa_igual((f.preenchimento, f.transparencia), ("FF0000", 40), "preenchimento vermelho com 40% de transparencia")
    alfa = _sppr(formas.objeto_com(base, {"transparencia": 25})).find(A % "solidFill")[0].find(A % "alpha")
    checa_igual(alfa.get("val"), "75000", "transparencia 25% = a:alpha 75000")
    checa_igual(formas.formato_de(formas.objeto_com(base, {"preenchimento": "nenhum"})).preenchimento, None,
                "sem preenchimento: noFill")
    f = formas.formato_de(formas.objeto_com(base, {"contorno": "112233", "espessura": 38100, "estilo": "sysDot"}))
    checa_igual((f.contorno, f.espessura_emu, f.estilo), ("112233", 38100, "sysDot"), "contorno: cor, espessura, estilo")
    ln = _sppr(formas.objeto_com(base, {"estilo": "dash", "contorno": "112233"})).find(A % "ln")
    checa_igual([etree.QName(x).localname for x in ln], ["solidFill", "prstDash"], "a:ln na ordem do esquema")
    checa_igual(formas.formato_de(formas.objeto_com(base, {"contorno": "nenhum"})).contorno, None,
                "sem contorno")
    sem_estilo = formas.objeto_com(formas.objeto_com(base, {"estilo": "dash"}), {"estilo": "solid"})
    checa(_sppr(sem_estilo).find(A % "ln").find(A % "prstDash") is None, "estilo continuo tira o prstDash")
    # O resto volta igual (c14n) e a contraprova.
    mudou = formas.aplicar(base.xml, {"descr": "Quadro"})
    checa_igual(_sem(mudou, atributos=("descr",)), _sem(base.xml, atributos=("descr",)),
                "texto alternativo: o resto do XML e' igual (c14n)")
    checa(_c14n(mudou) != _c14n(base.xml), "contraprova: com o descr o XML e' diferente")
    checa_igual(formas.formato_de(formas.objeto_com(base, {"descr": "Quadro"})).descr, "Quadro", "descr lido")
    sem = formas.objeto_com(formas.objeto_com(base, {"descr": "Quadro"}), {"descr": "  "})
    checa(_raiz(sem.xml).find(".//" + WP % "docPr").get("descr") is None, "descr vazio tira o atributo")
    checa_igual(_c14n(formas.aplicar(base.xml, {})), _c14n(base.xml), "escolha vazia: nada muda")

    secao("formatar (XML): forma do Word com cor de tema e contorno pelo wps:style")
    word = _forma_do_word()
    f0 = formas.formato_de(word)
    checa(f0.preenchimento is not None and f0.contorno is not None, f"cores resolvidas do tema ({f0.preenchimento}, {f0.contorno})")
    so_alfa = formas.objeto_com(word, {"transparencia": 50})
    cor = _sppr(so_alfa).find(A % "solidFill")[0]
    checa(etree.QName(cor).localname == "schemeClr" and cor.find(A % "lumMod") is not None
          and cor.find(A % "alpha").get("val") == "50000",
          "so' a transparencia: a cor de tema fica de tema (com o lumMod) e ganha o a:alpha")
    checa_igual(_sem(so_alfa.xml, "alpha"), _sem(word.xml), "e o resto fica igual (c14n)")
    espesso = formas.objeto_com(word, {"espessura": 25400})
    ln = _sppr(espesso).find(A % "ln")
    checa(ln.get("w") == "25400" and ln.find(A % "solidFill") is not None,
          "mudar a espessura de um contorno do wps:style grava o contorno explicito (cor ja' resolvida)")
    checa_igual(formas.formato_de(espesso).contorno, f0.contorno, "e a cor do contorno nao muda")
    checa(_raiz(espesso.xml).find(".//" + WPS % "style") is not None, "o wps:style continua la'")
    # Giro
    g = formas.objeto_com(base, {"rotacao": 90})
    xf = _sppr(g).find(A % "xfrm")
    checa_igual(xf.get("rot"), "5400000", "rotacao de 90 graus = rot 5400000")
    efeito = _raiz(g.xml).find(".//" + WP % "effectExtent")
    ext = _raiz(g.xml).find(".//" + WP % "extent")
    cx, cy = int(ext.get("cx")), int(ext.get("cy"))
    l, t, r, b = (int(efeito.get(k)) for k in "ltrb")
    checa(abs(t - (cx - cy) / 2) <= 12700 and l <= 12700,
          f"effectExtent refeito para o giro de 90 graus (a caixa fica mais alta que larga: l={l}, t={t})")
    checa_igual(formas.formato_de(g).rotacao, 90.0, "rotacao lida")
    livre = formas.formato_de(formas.objeto_com(base, {"rotacao": 33.5}))
    checa(abs(livre.rotacao - 33.5) < 0.001, f"rotacao livre ({livre.rotacao})")
    volta = formas.objeto_com(g, {"rotacao": 0})
    checa("rot" not in _sppr(volta).find(A % "xfrm").attrib, "rotacao 0 tira o atributo")
    checa_igual(_c14n(volta.xml), _c14n(base.xml), "girar e desgirar devolve o XML (c14n)")
    e = formas.formato_de(formas.objeto_com(base, {"espelho_h": True, "espelho_v": True}))
    checa(e.espelho_h and e.espelho_v, "espelhos")
    # Ordem
    z = formas.objeto_com(base, {"z": 999})
    checa_igual(posicao.z_de(z.xml), 999, "relativeHeight pedido")
    checa_igual(formas.formato_de(z).z, 999, "z lido no formato")
    # Seta e ponta
    linha = formas.criar("linha")
    p = formas.formato_de(formas.objeto_com(linha, {"seta_ini": "oval", "seta_fim": "arrow"}))
    checa_igual((p.seta_ini, p.seta_fim), ("oval", "arrow"), "pontas da linha")
    ln = _sppr(formas.objeto_com(linha, {"seta_fim": "triangle", "estilo": "dash"})).find(A % "ln")
    checa_igual([etree.QName(x).localname for x in ln], ["solidFill", "prstDash", "tailEnd"],
                "a:ln com prstDash antes de tailEnd")
    # Recusas
    for escolha, nome in (({"preenchimento": "azul"}, "cor invalida"), ({"transparencia": 120}, "transparencia 120"),
                          ({"espessura": -1}, "espessura negativa"), ({"espessura": 10 ** 12}, "espessura enorme"),
                          ({"estilo": "xx"}, "estilo desconhecido"), ({"seta_fim": "xx"}, "ponta desconhecida")):
        try:
            formas.aplicar(base.xml, escolha)
            checa(False, f"recusa: {nome}")
        except formas.FormaRecusada:
            checa(True, f"recusa: {nome}")
    for xml, nome in ((tf._r('<w:r><w:t>x</w:t></w:r>'), "run sem objeto"),
                      (fx_opacos.parser_seguro and tf._r(tf.ancora(1, tf.URI_GRUPO, tf.grupo(100, 100), 100, 100)),
                       "grupo")):
        try:
            formas.aplicar(xml, {"descr": "x"})
            checa(False, f"recusa: {nome}")
        except formas.FormaRecusada:
            checa(True, f"recusa: {nome}")
    checa(not formas.formatavel(None) and formas.formato_de(None) is None, "None nao e' formatavel")
    imagem, _ = ler(fx.docx_com_objetos())
    checa(all(not formas.formatavel(o) or o.tipo in ("forma", "caixa_de_texto") for o in objetos_de(imagem)),
          "so' forma e caixa de texto sao formataveis")


# -- ida e volta ----------------------------------------------------------------------------

def testar_ida_e_volta() -> None:
    secao("ida e volta: gravar e reler cada objeto criado e formatado")
    objetos = [formas.criar(t.chave, ident=10 + i, v=("paragraph", i * 100000))
               for i, t in enumerate(formas.TIPOS)]
    objetos.append(formas.objeto_com(formas.criar("elipse", ident=40),
                                     {"preenchimento": "FF8800", "transparencia": 30, "rotacao": 45.5,
                                      "contorno": "112233", "espessura": 25400, "estilo": "dash",
                                      "descr": "Elipse laranja"}))
    objetos.append(formas.com_texto(formas.criar("losango", ident=41)))
    runs = [Run("Antes ")]
    for o in objetos:
        runs.append(Run(CARACTERE_OBJETO, objeto=o))
    runs.append(Run(" depois."))
    base = Documento(paragrafos=[Paragrafo(runs=runs)])
    dados = escrever(base)  # o validador de ordem roda aqui dentro
    lido, _avisos = ler(dados)
    voltaram = list(objetos_de(lido))
    checa_igual(len(voltaram), len(objetos), "todos os objetos voltam")
    checa_igual([o.tipo for o in voltaram], [o.tipo for o in objetos], "o mesmo tipo de cada um")
    checa_igual([fx_opacos.assinatura(o) for o in voltaram], [fx_opacos.assinatura(o) for o in objetos],
                "assinatura igual (c14n sem os ids renumerados)")
    ids = [int(e.get("id")) for o in voltaram for e in _raiz(o.xml).iter(WP % "docPr")]
    checa_igual(len(ids), len(set(ids)), "os docPr tem ids unicos")
    conferencia.conferir(dados, lido)
    checa(True, "o arquivo gravado passa na conferencia")
    de_novo = escrever(lido)
    segundo, _ = ler(de_novo)
    checa_igual([fx_opacos.assinatura(o) for o in objetos_de(segundo)], [fx_opacos.assinatura(o) for o in voltaram],
                "uma segunda volta (gravar, reler) nao muda nada")


# -- tela -----------------------------------------------------------------------------------

def _painel_com(texto: str = "Texto do paragrafo."):
    painel = tf._painel()
    tf._carregar(painel, tf.doc_do_corpo('<w:p><w:r><w:t>' + texto + '</w:t></w:r></w:p>'))
    return painel


def _objetos(painel):
    from editdoc.edicao import objetos as ed_objetos
    from editdoc.ponte_qt import opacos as pq_opacos
    doc = painel.documento_corpo()
    return [(p, ed_objetos.objeto_em(doc, p)) for p in pq_opacos.posicoes_de_opacos(doc)]


def _pintar(painel, dpi: float = 144.0):
    painel.layout_pag.atualizar_flutuantes()
    return tf._folha(painel.layout_pag, 0, dpi=dpi)


def _tw(x_tw: float, y_tw: float):
    return x_tw, y_tw


def _selecionar(painel) -> int:
    pos = _objetos(painel)[0][0]
    painel._selecionar_objeto(pos)
    return pos


def _preenchido(rgb, alvo) -> bool:
    return all(abs(a - b) <= 6 for a, b in zip(rgb, alvo))


def testar_inserir() -> None:
    secao("tela: inserir pelo painel, um passo de desfazer, objeto selecionado")
    usar_fontes_do_documento()
    painel = _painel_com()
    painel.show()
    drenar_eventos()
    doc = painel.documento_corpo()
    checa_igual(painel.estado_da_forma(), None, "sem objeto: sem estado de forma")
    pos = painel.inserir_forma("retangulo")
    drenar_eventos(2)
    achados = _objetos(painel)
    checa(len(achados) == 1 and achados[0][1].tipo == "forma", "o retangulo entrou no documento")
    checa_igual(painel.objeto_selecionado(), pos, "e ficou selecionado")
    checa_igual(painel.estado_da_forma(), {"texto": True}, "o retangulo aceita texto")
    checa(doc.isModified(), "o documento fica alterado")
    checa_igual(posicao.estado(achados[0][1].xml).quebra, "frente", "a forma nasce na frente do texto")
    painel.undo()
    drenar_eventos(2)
    checa_igual(_objetos(painel), [], "um Ctrl+Z desfaz a insercao inteira")
    checa(not doc.isModified(), "e devolve o documento ao estado salvo")
    painel.redo()
    drenar_eventos(2)
    checa_igual(len(_objetos(painel)), 1, "refazer traz a forma")
    painel.undo()
    drenar_eventos(2)
    # Caixa de texto
    painel.inserir_forma("caixa_de_texto")
    drenar_eventos(2)
    achados = _objetos(painel)
    checa(len(achados) == 1 and achados[0][1].tipo == "caixa_de_texto", "a caixa de texto entrou")
    checa_igual(posicao.estado(achados[0][1].xml).quebra, "quadrado", "caixa com quebra quadrada")
    # Mais uma: ids e ordem z novos
    painel.inserir_forma("elipse")
    painel.inserir_forma("linha")
    achados = _objetos(painel)
    checa_igual(len(achados), 3, "tres objetos")
    ids = [e.get("id") for _p, o in achados for e in _raiz(o.xml).iter(WP % "docPr")]
    zs = [posicao.z_de(o.xml) for _p, o in achados]
    checa(len(set(ids)) == 3, f"ids de docPr distintos ({ids})")
    # Cada insercao entra antes do objeto selecionado (o da vez), na frente de todos pela ordem z.
    checa(len(set(zs)) == 3 and zs == sorted(zs, reverse=True),
          f"ordem z: cada forma nova fica acima da anterior ({zs})")
    nomes = [_raiz(o.xml).find(".//" + WP % "docPr").get("name") for _p, o in achados]
    checa(len(set(nomes)) == 3, f"nomes distintos ({nomes})")
    for _ in range(3):
        painel.undo()
    checa_igual(_objetos(painel), [], "tres desfazeres tiram os tres")
    # Texto selecionado: nao e' apagado
    c = painel.textCursor()
    c.setPosition(0)
    c.setPosition(5, c.MoveMode.KeepAnchor)
    painel.setTextCursor(c)
    painel.inserir_forma("triangulo")
    checa("Texto" in doc.toPlainText() and len(_objetos(painel)) == 1, "a selecao de texto nao e' apagada")
    painel.undo()
    # Documento so' de leitura
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_texto_na_caixa() -> None:
    secao("texto: caixa pelo dialogo existente; forma sem texto ganha o wps:txbx")
    from PySide6.QtCore import QPoint, Qt
    from PySide6.QtGui import QTextCursor
    from PySide6.QtTest import QTest
    from PySide6.QtWidgets import QDialog
    usar_fontes_do_documento()
    painel = _painel_com()
    painel.show()
    drenar_eventos()
    doc = painel.documento_corpo()
    original = QDialog.exec
    chamadas = []
    digitar = {"texto": "Olá, mundo"}

    def exec_editando(dialogo):
        chamadas.append(dialogo)
        dialogo.show()
        drenar_eventos(2)
        if dialogo.painel is None or digitar["texto"] is None:
            dialogo.hide()
            return QDialog.DialogCode.Rejected
        d = dialogo.painel.documento_corpo()
        c = QTextCursor(d)
        c.movePosition(QTextCursor.MoveOperation.End)
        if digitar["texto"]:
            c.insertText(digitar["texto"])
        dialogo.hide()
        return QDialog.DialogCode.Accepted

    QDialog.exec = exec_editando
    try:
        painel.inserir_forma("caixa_de_texto")
        drenar_eventos(2)
        pos = _objetos(painel)[0][0]
        doc.setModified(False)
        checa(painel.editar_caixa(), "Editar texto da caixa abre o dialogo da caixa nova e confirma")
        o = _objetos(painel)[0][1]
        checa("Olá, mundo" in o.resumo, f"o texto esta' na caixa ({o.resumo!r})")
        checa_igual(posicao.problemas(_raiz(o.xml)), [], "e o validador aceita")
        painel.undo()
        checa_igual(_objetos(painel)[0][1].resumo, "", "um Ctrl+Z tira o texto")
        painel.undo()
        checa_igual(_objetos(painel), [], "e o seguinte tira a caixa")

        # Forma sem texto: duplo clique
        painel.inserir_forma("elipse")
        drenar_eventos(2)
        pos = _objetos(painel)[0][0]
        doc.setModified(False)
        chamadas.clear()
        digitar["texto"] = None  # cancelar
        checa(not painel.editar_caixa(), "cancelar: nada muda")
        o_antes = _objetos(painel)[0][1]
        checa(o_antes.tipo == "forma" and not doc.isModified(), "a forma continua sem texto, documento intacto")
        digitar["texto"] = ""  # confirmar sem escrever
        checa(not painel.editar_caixa(), "confirmar sem escrever: nada muda")
        checa(_objetos(painel)[0][1].xml == o_antes.xml and not doc.isModified(),
              "a forma segue igual (nao ganha txbx vazio)")
        digitar["texto"] = "Dentro"
        painel.layout_pag.atualizar_flutuantes()
        painel.viewport().update()
        r = painel.retangulo_flutuante_na_tela(pos)
        checa(r is not None, f"retangulo da elipse na tela ({r})")
        chamadas.clear()
        QTest.mouseDClick(painel.viewport(), Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                          QPoint(round(r.center().x()), round(r.center().y())))
        drenar_eventos(2)
        checa_igual(len(chamadas), 1, "duplo clique na forma sem texto abre o dialogo")
        o = _objetos(painel)[0][1]
        checa(o.tipo == "caixa_de_texto" and "Dentro" in o.resumo, "a forma ganhou o texto (wps:txbx)")
        checa_igual(formas.formato_de(o).geometria, "ellipse", "e continua uma elipse")
        checa(formas.formato_de(o).com_texto, "o formato diz que tem texto")
        wsp = _wsp(o)
        checa(wsp.find(WPS % "txbx") is not None and wsp.find(WPS % "cNvSpPr").get("txBox") is None,
              "a forma com texto nao vira txBox (continua forma)")
        painel.undo()
        checa(_objetos(painel)[0][1].xml == o_antes.xml, "um Ctrl+Z devolve a forma sem texto")
        painel.redo()
        # Enter com a forma selecionada
        painel.undo()
        c = painel.textCursor()
        c.setPosition(pos)
        c.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
        painel.setTextCursor(c)
        chamadas.clear()
        QTest.keyClick(painel.viewport(), Qt.Key.Key_Return)
        drenar_eventos(2)
        checa(len(chamadas) == 1 and "Dentro" in _objetos(painel)[0][1].resumo,
              "Enter com a forma selecionada abre o dialogo (e nao parte o paragrafo)")
        # A linha nao aceita texto
        painel.undo()
        painel.undo()
        painel.inserir_forma("linha")
        pos = _objetos(painel)[0][0]
        chamadas.clear()
        checa(not painel.editar_caixa() and not chamadas, "a linha nao abre o dialogo de texto")
        checa_igual(painel.estado_da_forma(), {"texto": False}, "e o estado diz que nao aceita texto")
    finally:
        QDialog.exec = original
    doc.setModified(False)
    painel.close()
    drenar_eventos()


def _rect_tw(painel) -> tuple:
    """(x, y, largura, altura) do primeiro objeto na folha, em twips (a ancora cai no paragrafo
    do corpo, que nao comeca no topo: o cabecalho e o primeiro paragrafo vem antes)."""
    from editdoc.ponte_qt import flutuantes as pf
    painel.layout_pag.atualizar_flutuantes()
    return pf.retangulo_de(painel.documento_corpo(), _objetos(painel)[0][0])[1]


def testar_formato_na_tela() -> None:
    secao("tela: o formato aparece no quadro pintado")
    usar_fontes_do_documento()
    painel = _painel_com()
    painel.show()
    drenar_eventos()
    painel.inserir_forma("retangulo")
    drenar_eventos(2)
    X0, Y0, W, H = _rect_tw(painel)
    checa(abs(W - 4 * CM / 635) < 2 and abs(H - 2.5 * CM / 635) < 2, f"retangulo de 4 x 2,5 cm ({W:.0f} x {H:.0f} twips)")
    centro = (X0 + W / 2, Y0 + H / 2)
    cima = (X0 + W / 2, Y0 + H / 2 - W / 2 + 100)  # logo abaixo do alto da forma girada
    baixo = (X0 + W / 2, Y0 + H / 2 + W / 2 - 100)
    esquerda = (X0 + 100, Y0 + H / 2)
    img = _pintar(painel)
    cor = tf._cor(img, *centro, 144)
    checa(_preenchido(cor, (0xBD, 0xD7, 0xEE)), f"preenchimento padrao no meio ({cor})")
    checa(tf._cor(img, X0 + W + 300, centro[1], 144) == (255, 255, 255), "fora da forma, a folha branca")
    checa(painel.aplicar_formato_da_forma({"preenchimento": "FF0000"}), "aplicar preenchimento vermelho")
    img = _pintar(painel)
    cor = tf._cor(img, *centro, 144)
    checa(_preenchido(cor, (255, 0, 0)), f"preenchimento vermelho no meio ({cor})")
    painel.undo()
    img = _pintar(painel)
    checa(_preenchido(tf._cor(img, *centro, 144), (0xBD, 0xD7, 0xEE)), "um Ctrl+Z devolve o preenchimento")
    painel.redo()
    _selecionar(painel)
    # Sem preenchimento: o meio vira a folha
    painel.aplicar_formato_da_forma({"preenchimento": "nenhum"})
    img = _pintar(painel)
    checa(tf._cor(img, *centro, 144) == (255, 255, 255), "sem preenchimento: o meio e' a folha")
    borda = tf._cor(img, X0 + 2, centro[1], 144)
    checa(borda != (255, 255, 255), f"mas o contorno continua ({borda})")
    painel.aplicar_formato_da_forma({"contorno": "nenhum"})
    img = _pintar(painel)
    checa(tf._cor(img, X0 + 2, centro[1], 144) == (255, 255, 255), "sem contorno: a borda some")
    painel.aplicar_formato_da_forma({"preenchimento": "FF0000", "transparencia": 50})
    img = _pintar(painel)
    cor = tf._cor(img, *centro, 144)
    checa(cor[0] > 240 and 100 < cor[1] < 160 and 100 < cor[2] < 160, f"50% de transparencia sobre a folha ({cor})")
    painel.aplicar_formato_da_forma({"transparencia": 0})
    # Girar 90 graus: o retangulo (mais largo que alto) passa a ser mais alto que largo.
    img = _pintar(painel)
    checa(tf._cor(img, *baixo, 144) == (255, 255, 255) and _preenchido(tf._cor(img, *esquerda, 144), (255, 0, 0)),
          "antes de girar: abaixo da forma e' a folha, e a ponta esquerda e' vermelha")
    checa(painel.aplicar_formato_da_forma({"rotacao": 90}), "girar 90 graus")
    img = _pintar(painel)
    for nome, ponto in (("em cima", cima), ("embaixo", baixo)):
        cor = tf._cor(img, *ponto, 144)
        checa(_preenchido(cor, (255, 0, 0)), f"depois de girar 90, a forma cobre o ponto {nome} ({cor})")
    lado = tf._cor(img, *esquerda, 144)
    checa(lado == (255, 255, 255), f"e deixa a folha onde a ponta esquerda estava ({lado})")
    checa_igual(painel.formato_da_forma().rotacao, 90.0, "o formato lido diz 90")
    painel.undo()
    checa(tf._cor(_pintar(painel), *baixo, 144) == (255, 255, 255), "desfazer o giro")
    _selecionar(painel)
    # Texto alternativo
    painel.aplicar_formato_da_forma({"descr": "Retângulo vermelho"})
    o = _objetos(painel)[0][1]
    checa_igual(_raiz(o.xml).find(".//" + WP % "docPr").get("descr"), "Retângulo vermelho", "descr no wp:docPr")
    checa_igual(painel.formato_da_forma().descr, "Retângulo vermelho", "e no formato lido")
    # Mudar nada
    n = painel.documento_corpo().revision()
    checa(not painel.aplicar_formato_da_forma({}) and painel.documento_corpo().revision() == n,
          "escolha vazia nao mexe no documento")
    painel.documento_corpo().setModified(False)
    painel.close()

    secao("tela: estrela, chave, seta de linha")
    painel = _painel_com()
    painel.show()
    drenar_eventos()
    painel.inserir_forma("estrela_5")
    drenar_eventos(2)
    X0, Y0, w, _h = _rect_tw(painel)
    img = _pintar(painel)
    meio = tf._cor(img, X0 + w / 2, Y0 + w * 0.55, 144)
    checa(_preenchido(meio, (0xBD, 0xD7, 0xEE)), f"estrela: o centro e' preenchido ({meio})")
    ponta = tf._cor(img, X0 + w / 2, Y0 + w * 0.15, 144)
    checa(_preenchido(ponta, (0xBD, 0xD7, 0xEE)), f"estrela: a ponta de cima e' preenchida ({ponta})")
    canto = tf._cor(img, X0 + w * 0.05, Y0 + w * 0.95, 144)
    checa(canto == (255, 255, 255), f"estrela: o canto de baixo do retangulo e' a folha ({canto})")
    entre = tf._cor(img, X0 + w * 0.3, Y0 + w * 0.3, 144)
    checa(entre == (255, 255, 255), f"estrela: o vao entre a ponta de cima e a da esquerda e' a folha ({entre})")
    painel.documento_corpo().setModified(False)
    painel.close()

    painel = _painel_com()
    painel.show()
    drenar_eventos()
    painel.inserir_forma("chave_esquerda")
    drenar_eventos(2)
    X0, Y0, bw, bh = _rect_tw(painel)
    img = _pintar(painel)
    traco = tf._cor(img, X0 + bw / 2, Y0 + bh * 0.25, 144)
    checa(traco != (255, 255, 255), f"chave: o traco vertical passa no meio da largura ({traco})")
    dentro = tf._cor(img, X0 + bw * 0.85, Y0 + bh / 2, 144)
    checa(dentro == (255, 255, 255), f"chave: sem preenchimento, o lado de dentro da curva e' a folha ({dentro})")
    painel.documento_corpo().setModified(False)
    painel.close()

    painel = _painel_com()
    painel.show()
    drenar_eventos()
    painel.inserir_forma("linha")
    drenar_eventos(2)
    X0, Y0, lw, _lh = _rect_tw(painel)
    img = _pintar(painel)
    na_linha = tf._cor(img, X0 + lw / 2, Y0, 144)
    checa(na_linha != (255, 255, 255), f"linha: o traco esta' na altura da ancora ({na_linha})")
    perto = tf._cor(img, X0 + lw - 50, Y0 - 30, 144)
    checa(perto == (255, 255, 255), f"linha simples: sem ponta, ao lado do fim e' a folha ({perto})")
    painel.aplicar_formato_da_forma({"seta_fim": "triangle"})
    img = _pintar(painel)
    perto = tf._cor(img, X0 + lw - 50, Y0 - 30, 144)
    checa(perto != (255, 255, 255), f"com a ponta de seta, o lado do fim tem tinta ({perto})")
    painel.undo()
    img = _pintar(painel)
    checa(tf._cor(img, X0 + lw - 50, Y0 - 30, 144) == (255, 255, 255), "desfazer tira a ponta")
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_gravar_pela_tela() -> None:
    secao("gravar pela tela: o que o painel fez volta igual do arquivo")
    from dataclasses import replace

    from editdoc.ponte_qt import de_qt
    painel = _painel_com()
    base = tf._carregar(painel, tf.doc_do_corpo('<w:p><w:r><w:t>Texto do paragrafo.</w:t></w:r></w:p>'))
    painel.show()
    drenar_eventos()
    for chave in ("caixa_de_texto", "elipse", "seta_linha", "estrela_5"):
        painel.inserir_forma(chave)
    painel.aplicar_formato_da_forma({"preenchimento": "FF8800", "transparencia": 20, "rotacao": 45,
                                     "descr": "Estrela laranja"})
    esperados = [fx_opacos.assinatura(o) for _p, o in _objetos(painel)]
    modelo = de_qt.extrair(painel.documento_corpo())
    modelo.pagina = replace(painel.configuracao_pagina())
    modelo.cabecalhos, modelo.rodapes = painel.faixas_do_modelo()
    modelo.pacote = base.pacote
    dados = escrever(modelo)  # o validador de ordem roda aqui dentro
    conferencia.conferir(dados, modelo)
    lido, _ = ler(dados)
    checa_igual([fx_opacos.assinatura(o) for o in objetos_de(lido)], [fx_opacos.assinatura(o) for o in objetos_de(modelo)],
                "gravar e reler: cada objeto volta igual (c14n)")
    checa_igual(len(list(objetos_de(lido))), 4, "os quatro objetos estao no arquivo")
    checa_igual(sorted(esperados), sorted(fx_opacos.assinatura(o) for o in objetos_de(lido)),
                "e sao os mesmos que estavam na tela")
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_ordem() -> None:
    secao("ordem: Trazer para a frente e Enviar para tras")
    painel = _painel_com()
    painel.show()
    drenar_eventos()
    for chave in ("retangulo", "elipse", "losango"):
        painel.inserir_forma(chave)
    achados = _objetos(painel)  # na ordem do documento: o ultimo inserido vem primeiro
    zs = [posicao.z_de(o.xml) for _p, o in achados]
    checa(zs == sorted(zs, reverse=True) and len(set(zs)) == 3, f"ordem inicial {zs}")
    # O de baixo (o primeiro inserido, no fim do documento) vai para a frente.
    painel._selecionar_objeto(achados[2][0])
    checa(painel.aplicar_formato_da_forma({"ordem": "frente"}), "o de baixo vai para a frente")
    zs2 = [posicao.z_de(o.xml) for _p, o in _objetos(painel)]
    checa(zs2[2] > max(zs2[:2]), f"agora ele e' o de maior ordem ({zs2})")
    painel.undo()
    checa_igual([posicao.z_de(o.xml) for _p, o in _objetos(painel)], zs, "um Ctrl+Z devolve a ordem")
    painel._selecionar_objeto(achados[0][0])
    checa(painel.aplicar_formato_da_forma({"ordem": "tras"}), "o de cima vai para tras")
    zs3 = [posicao.z_de(o.xml) for _p, o in _objetos(painel)]
    checa(zs3[0] < min(zs3[1:]), f"agora ele e' o de menor ordem ({zs3})")
    checa(not painel.aplicar_formato_da_forma({"ordem": "tras"}), "ja' atras de todos: nada a fazer")
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_pdf() -> None:
    secao("PDF: a forma vai para o arquivo")
    from editdoc.interface import impressao
    from leitor_pdf import ler_pdf
    usar_fontes_do_documento()
    painel = _painel_com()
    painel.show()
    drenar_eventos()
    painel.inserir_forma("retangulo")
    painel.aplicar_formato_da_forma({"preenchimento": "FF0000"})
    painel.layout_pag.atualizar_flutuantes()
    pdf = ler_pdf(impressao.gerar_pdf(painel.layout_pag, [0], impressao.Metadados()))
    checa(pdf.paginas and len(pdf.paginas) == 1, "o PDF tem a pagina")
    checa(b"1 0 0 rg" in pdf.conteudo_bruto or b"1 0 0 RG" in pdf.conteudo_bruto or b"1. 0. 0." in pdf.conteudo_bruto
          or re.search(rb"\b1(\.0+)? 0(\.0+)? 0(\.0+)? (rg|scn)\b", pdf.conteudo_bruto) is not None,
          "o conteudo da pagina pinta de vermelho")
    painel.documento_corpo().setModified(False)
    painel.close()


# -- dialogo, comandos, faixa, protecao ---------------------------------------------------------

def testar_dialogo() -> None:
    secao("dialogo: devolve so' o que mudou")
    from editdoc.interface import dialogo_forma
    base = formas.formato_de(formas.criar("retangulo"))
    d = dialogo_forma.DialogoForma(None, base)
    checa_igual(d.escolha(), {}, "sem mexer, nada muda")
    d.cor_preenchimento.definir("00FF00")
    checa_igual(d.escolha(), {"preenchimento": "00FF00"}, "so' a cor do preenchimento")
    d.transparencia.setValue(20)
    checa_igual(d.escolha(), {"preenchimento": "00FF00", "transparencia": 20}, "e a transparencia")
    d.sem_preenchimento.setChecked(True)
    checa_igual(d.escolha().get("preenchimento"), "nenhum", "sem preenchimento")
    d.sem_preenchimento.setChecked(False)
    d.espessura.setValue(3.0)
    escolha = d.escolha()
    checa_igual(escolha.get("espessura"), 38100, "espessura de 3 pt em EMU")
    d.estilo.setCurrentIndex(d.estilo.findData("dash"))
    checa_igual(d.escolha().get("estilo"), "dash", "estilo do contorno")
    d.rotacao.setValue(90)
    checa_igual(d.escolha().get("rotacao"), 90.0, "rotacao")
    d.descr.setPlainText("Texto alternativo")
    checa_igual(d.escolha().get("descr"), "Texto alternativo", "texto alternativo")
    d.ordem.setCurrentIndex(d.ordem.findData("frente"))
    checa_igual(d.escolha().get("ordem"), "frente", "ordem")
    d.deleteLater()
    linha = dialogo_forma.DialogoForma(None, formas.formato_de(formas.criar("seta_linha")))
    checa(linha.sem_preenchimento is None and linha.seta_fim is not None, "a linha nao tem preenchimento e tem pontas")
    checa_igual(linha.escolha(), {}, "linha sem mexer: nada muda")
    linha.seta_ini.setCurrentIndex(linha.seta_ini.findData("oval"))
    checa_igual(linha.escolha(), {"seta_ini": "oval"}, "ponta do inicio")
    linha.deleteLater()


def testar_janela() -> None:
    secao("janela: comandos, faixa, menu de contexto, protecao")
    from PySide6.QtWidgets import QDialog
    from editdoc import configuracao
    from editdoc.interface import dialogo_forma
    from editdoc.interface.janela_principal import JanelaPrincipal
    usar_fontes_do_documento()
    janela = JanelaPrincipal(configuracao.padrao())
    tf._carregar(janela.painel, tf.doc_do_corpo('<w:p><w:r><w:t>Texto.</w:t></w:r></w:p>'))
    janela.show()
    drenar_eventos()
    janela.atualizador.atualizar()
    acao = janela.comandos.acao
    checa(acao("forma_retangulo").isEnabled() and acao("inserir_caixa_texto").isEnabled(),
          "inserir forma e caixa: habilitados com o documento aberto")
    checa(not acao("formatar_forma").isEnabled() and not acao("forma_para_frente").isEnabled(),
          "sem forma selecionada: formatar e ordem desabilitados")
    acao("forma_estrela_5").trigger()
    drenar_eventos(2)
    janela.atualizador.atualizar()
    corpo = janela.painel.documento_corpo()
    checa_igual(len(_objetos(janela.painel)), 1, "a acao do menu insere a forma")
    checa(acao("formatar_forma").isEnabled() and acao("forma_para_tras").isEnabled()
          and acao("editar_texto_forma").isEnabled(), "com a forma selecionada: formatar, ordem e texto habilitados")
    pedido = []
    original = dialogo_forma.pedir
    dialogo_forma.pedir = lambda pai, formato: pedido.append(formato) or {"preenchimento": "00AA00"}
    try:
        acao("formatar_forma").trigger()
    finally:
        dialogo_forma.pedir = original
    drenar_eventos(2)
    checa(len(pedido) == 1 and pedido[0].geometria == "star5", "Formatar forma abre o dialogo com o formato da forma")
    checa_igual(janela.painel.formato_da_forma().preenchimento, "00AA00", "e aplica o que o dialogo devolveu")
    janela.painel.undo()
    _selecionar(janela.painel)
    checa_igual(janela.painel.formato_da_forma().preenchimento, formas.COR_PREENCHIMENTO, "num passo de desfazer")
    checa_igual([a.text() for a in janela.painel._acoes_forma],
                ["Formatar forma...", "Trazer para a frente", "Enviar para trás"],
                "o menu de contexto da forma: formatar e a ordem (o texto ja' tem o item da caixa)")
    acao("inserir_caixa_texto").trigger()
    drenar_eventos(2)
    checa(any(o.tipo == "caixa_de_texto" for _p, o in _objetos(janela.painel)), "a caixa de texto entra pela faixa")
    # Faixa: botoes do grupo
    from PySide6.QtWidgets import QToolButton
    rotulos = {b.text() for b in janela.findChildren(QToolButton)}
    checa({"Caixa de Texto", "Formatar Forma"} <= rotulos and any(r.startswith("Formas") for r in rotulos),
          f"a faixa tem os botoes do grupo ({sorted(r for r in rotulos if 'orma' in r or 'Caixa' in r)})")
    for _ in range(3):
        janela.painel.undo()
    corpo.setModified(False)
    # Protecao: nasce travado
    for id_ in ("inserir_caixa_texto", "formatar_forma", "editar_texto_forma", "forma_para_frente",
                "forma_para_tras", "forma_retangulo", "forma_linha"):
        checa(not protecao.permitido("leitura", id_), f"{id_}: travado em documento protegido")
    janela.close()


def main() -> int:
    if not QT:
        return pular("PySide6 nao instalado")
    testar_criar()
    testar_formatar()
    testar_ida_e_volta()
    testar_inserir()
    testar_texto_na_caixa()
    testar_formato_na_tela()
    testar_gravar_pela_tela()
    testar_ordem()
    testar_pdf()
    testar_dialogo()
    testar_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
