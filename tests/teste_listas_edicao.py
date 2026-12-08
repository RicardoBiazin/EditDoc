"""Editar a definicao de uma lista (0.1.41): "Definir novo formato de numero" e "Ajustar recuos".

Muda o nivel (1 a 9) da definicao da lista do arquivo: formato, texto, "iniciar em", alinhamento,
posicao do numero, recuo do texto, sufixo, fonte, negrito e cor do numero. Vale para a lista
inteira (a abstrata, como no Word), num passo de desfazer, e o arquivo gravado so' muda o w:lvl
que mudou. As fixtures vem de teste_listas.py (montadas em codigo, nenhum documento real).
"""

from __future__ import annotations

from dataclasses import replace

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

import fixtures_docx as fx  # noqa: E402
from lxml import etree  # noqa: E402
from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QTextCursor  # noqa: E402

import teste_listas as base  # noqa: E402
from editdoc.edicao import listas as ed_listas  # noqa: E402
from editdoc.formato_docx import conferencia, ordem  # noqa: E402
from editdoc.formato_docx import numeracao as fx_numeracao  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface.dialogo_lista import DialogoLista  # noqa: E402
from editdoc.modelo import numeracao as mod  # noqa: E402
from editdoc.modelo.documento import paragrafos_de  # noqa: E402
from editdoc.ponte_qt import de_qt  # noqa: E402
from editdoc.ponte_qt import estilos as pq  # noqa: E402
from editdoc.ponte_qt import listas as pl  # noqa: E402

q = base.q


# -- ajudantes ------------------------------------------------------------------------------

def _painel():
    doc, _ = ler(base.docx_de_listas())
    return base._painel_com(doc)


def _bloco(painel, texto: str):
    b = painel.document().begin()
    while b.isValid() and b.text() != texto:
        b = b.next()
    assert b.isValid(), texto
    return b


def _em(painel, texto: str) -> None:
    base._sel(painel, _bloco(painel, texto).position())


def _rot(painel) -> dict:
    """texto do bloco -> numero (so' os blocos com texto)."""
    return base._rotulos_do_qt(painel.document())


def _nivel(painel, ilvl: int):
    return ed_listas.definicao_no_cursor(painel)["niveis"][ilvl]


def _editar(painel, item: str, ilvl: int = 0, **campos) -> bool:
    """Poe o cursor no item e edita o nivel `ilvl` da lista dele com os `campos` do Nivel."""
    _em(painel, item)
    return ed_listas.editar_definicao(painel, {ilvl: replace(_nivel(painel, ilvl), **campos)})


def _numbering(painel) -> tuple:
    """(partes do arquivo gravado, o numbering.xml como arvore, o arquivo)."""
    modelo = de_qt.extrair(painel.document())
    dados = escrever(modelo)
    partes = fx.partes_de(dados)
    return partes, etree.fromstring(partes["word/numbering.xml"]), dados, modelo


def _por_id(raiz, tag: str, atributo: str, ident: int):
    return next(e for e in raiz.findall(q(tag)) if e.get(q(atributo)) == str(ident))


def _c14n(el) -> bytes:
    return etree.tostring(el, method="c14n")


def _desordem(raiz) -> list[str]:
    """Filhos de w:lvl (que o validador de ordem nao confere), w:pPr e w:rPr fora da ordem do esquema."""
    ruins = []
    for nome, lista in (("lvl", ordem.ORDEM_LVL), ("pPr", ordem.ORDEM_PPR), ("rPr", ordem.ORDEM_RPR)):
        for el in raiz.iter(q(nome)):
            indices = [lista.index(etree.QName(f).localname) for f in el
                       if etree.QName(f).localname in lista]
            if indices != sorted(indices):
                ruins.append(f"{nome}: {[etree.QName(f).localname for f in el]}")
    return ruins


def _esquerdo(painel, texto: str) -> int:
    return round(_bloco(painel, texto).blockFormat().leftMargin())


def _estado(painel) -> tuple:
    """O que o desfazer tem de devolver: os numeros, o recuo de cada bloco e o catalogo."""
    blocos = []
    b = painel.document().begin()
    while b.isValid():
        bf = b.blockFormat()
        blocos.append((round(bf.leftMargin()), round(bf.textIndent()), pl.lista_do_bloco(bf)))
        b = b.next()
    return base._rotulos(painel), blocos, pl.assinatura(painel.document())[1]


# -- modelo sem Qt --------------------------------------------------------------------------

def testar_modelo() -> None:
    secao("modelo: editar_nivel na abstrata, o iniciar em, o nivel do w:lvlOverride e o JSON")
    cat = mod.Numeracao()
    a = cat.adicionar_abstrata(mod.niveis_de_numeracao("decimal_ponto"))
    n1 = cat.adicionar_instancia(a.id, (mod.Sobrescrita(ilvl=0, inicio=5),)).id
    n2 = cat.adicionar_instancia(a.id).id

    def numeros(c, seq):
        cont = mod.Contador(c)
        return [cont.proximo(n, 0).texto for n in seq]

    checa_igual(numeros(cat, (n1, n1, n2)), ["5.", "6.", "7."], "antes: a instancia recomeca em 5")
    velho = cat.nivel_de(n1, 0)
    c1 = cat.copia()
    checa(c1.editar_nivel(n1, 0, replace(velho, formato="upperRoman", texto="%1)")),
          "trocar formato e texto muda")
    checa_igual(numeros(c1, (n1, n1, n2)), ["V)", "VI)", "VII)"],
                "o formato novo vale para todas as instancias da abstrata; o override 5 fica")
    checa_igual(c1.abstratas[a.id].nivel(0).inicio, 1,
                "o inicio que o usuario nao mexeu nao vai para a abstrata (as outras instancias)")
    c2 = cat.copia()
    c2.editar_nivel(n1, 0, replace(velho, inicio=9))
    checa_igual(numeros(c2, (n1, n2)), ["9.", "10."], "iniciar em 9: o override acompanha e a lista segue")
    checa(not cat.copia().editar_nivel(n1, 0, velho), "contraprova: o mesmo nivel nao e' mudanca")

    # JSON: so' o que mudou, e volta igual (acrescimos, ja' que a abstrata e' do EditDoc)
    base_vazia = mod.Numeracao()
    volta = base_vazia.com_adicoes(c1.adicoes_json())
    checa_igual(numeros(volta, (n1, n2)), ["V)", "VI)"], "o JSON do catalogo guarda a edicao")

    # nivel que veio de um w:lvlOverride muda dentro da instancia, sem tocar na abstrata
    c3 = cat.copia()
    ov = c3.adicionar_instancia(a.id, (mod.Sobrescrita(
        ilvl=0, inicio=1, nivel=replace(c3.abstratas[a.id].nivel(0), formato="lowerLetter")),)).id
    c3.editar_nivel(ov, 0, replace(c3.nivel_de(ov, 0), texto="(%1)"))
    checa(c3.instancias[ov].sobrescrita(0).nivel.texto == "(%1)"
          and c3.abstratas[a.id].nivel(0).texto == "%1.",
          "o nivel do lvlOverride muda na instancia e a abstrata fica")

    # nivel que a lista nao tem entra na abstrata
    pequena = mod.Numeracao()
    p = pequena.adicionar_abstrata((mod.Nivel(ilvl=0, inicio=1, texto="%1."),))
    pn = pequena.adicionar_instancia(p.id).id
    checa(pequena.nivel_de(pn, 3) is None, "a lista de um nivel nao tem o nivel 4")
    pequena.editar_nivel(pn, 3, ed_listas.nivel_padrao(3))
    checa_igual([n.ilvl for n in pequena.abstratas[p.id].niveis], [0, 3],
                "o nivel novo entra na abstrata, em ordem de ilvl")

    # valores hostis do dialogo
    hostil = cat.copia()
    hostil.editar_nivel(n2, 0, replace(velho, texto="a\x01b" + "x" * 600, inicio=10 ** 9,
                                       recuo_esquerdo_tw=10 ** 9, sufixo="xx", alinhamento="yy",
                                       formato="bad fmt",
                                       caractere=(("cor_hex", "ZZZ"), ("fonte", "Ar\x02ial"))))
    n = hostil.nivel_de(n2, 0)
    checa(len(n.texto) == mod.LIMITES["lista_texto"] and "\x01" not in n.texto
          and n.inicio == mod.INICIO_MAXIMO and n.recuo_esquerdo_tw == mod.RECUO_MAXIMO_TW
          and n.sufixo == "tab" and n.alinhamento == "left" and n.formato == "decimal"
          and n.simbolo() == {"fonte": "Arial"},
          "valor fora do que o arquivo aceita e' corrigido (controle, tamanho, enum, cor)")


# -- lista do arquivo, na tela e no arquivo ---------------------------------------------------

def testar_formato_vale_para_a_lista() -> None:
    secao("formato e texto: a abstrata muda, todas as instancias seguem, e o arquivo remenda so' o w:lvl")
    p = _painel()
    antes = _rot(p)
    checa_igual((antes["c01"], antes["c04 outra instancia, mesma abstrata"], antes["c05 startOverride 5"]),
                ("1.", "3.", "5."), "antes: c01, c04 (outra instancia) e c05 (override 5)")
    _em(p, "c01")
    dado = ed_listas.definicao_no_cursor(p)
    checa(dado is not None and dado["num"] == 3 and dado["ilvl"] == 0 and len(dado["niveis"]) == 9
          and dado["niveis"][0].formato == "decimal" and dado["niveis"][1] is None,
          "a definicao do cursor: lista 3, nivel 1, e a abstrata so' tem o nivel 1")
    checa(ed_listas.editar_definicao(p, {0: replace(dado["niveis"][0], formato="upperLetter",
                                                    texto="%1)")}), "a edicao muda a lista")
    drenar_eventos()
    depois = _rot(p)
    checa_igual((depois["c01"], depois["c02"], depois["c04 outra instancia, mesma abstrata"],
                 depois["c05 startOverride 5"], depois["c06"]), ("A)", "B)", "C)", "E)", "F)"),
                "todas as instancias da abstrata: A) B) C), e o startOverride 5 vira E)")
    checa_igual((depois["o01 lvlOverride com lvl"], depois["m01"], depois["r01"]),
                (antes["o01 lvlOverride com lvl"], antes["m01"], antes["r01"]),
                "contraprova: o lvlOverride e as outras listas ficam como estavam")

    partes, raiz, dados, modelo = _numbering(p)
    checa_igual(ordem.validar(partes), [], "o arquivo gravado passa no validador (ordem dos filhos)")
    original = etree.fromstring(base.NUMERACAO.encode("utf-8"))
    iguais = [(t, i) for t, a in (("abstractNum", "abstractNumId"), ("num", "numId"))
              for i in range(0, 13) if i != 2 or t == "num"
              if any(e.get(q(a)) == str(i) for e in original.findall(q(t)))
              and _c14n(_por_id(raiz, t, a, i)) != _c14n(_por_id(original, t, a, i))]
    checa_igual(iguais, [], "so' a abstrata 2 mudou: as outras definicoes e todas as instancias "
                            "voltam iguais (c14n)")
    ab = _por_id(raiz, "abstractNum", "abstractNumId", 2)
    lvl = ab.find(q("lvl"))
    checa_igual((lvl.find(q("numFmt")).get(q("val")), lvl.find(q("lvlText")).get(q("val")),
                 lvl.find(q("start")).get(q("val"))), ("upperLetter", "%1)", "1"),
                "o w:lvl novo: numFmt e lvlText trocados, start igual")
    checa(ab.get("{http://schemas.microsoft.com/office/word/2012/wordml}restartNumberingAfterBreak") == "0"
          and ab.find(q("nsid")).get(q("val")) == "00001002",
          "a abstrata continua com os atributos e o nsid do Word")
    checa_igual(fx_numeracao.validar(partes), [], "e o numbering.xml e' consistente")
    checa_igual(_desordem(raiz), [], "os filhos do w:lvl continuam na ordem do esquema (lvlText volta ao lugar)")
    relido, avisos = ler(dados)
    r = base._rotulos_do_modelo(relido)
    checa(r["c01"] == "A)" and r["c05 startOverride 5"] == "E)" and not avisos,
          "relido do arquivo: os mesmos numeros, sem aviso")
    conferencia.conferir(dados, modelo)
    checa(True, "a conferencia pos-gravacao aceita o arquivo")
    checa_igual(escrever(relido), dados, "idempotente: gravar o relido da' os mesmos bytes")


def testar_desfazer() -> None:
    secao("desfazer e refazer: um passo devolve o catalogo, os numeros e o recuo de cada bloco")
    p = _painel()
    p.document().clearUndoRedoStacks()
    _em(p, "m01")
    antes = _estado(p)
    base._um_passo(p, lambda: ed_listas.editar_definicao(
        p, {0: replace(_nivel(p, 0), formato="lowerRoman", texto="%1.", recuo_esquerdo_tw=1134,
                       recuo_primeira_linha_tw=-567)}), "editar a definicao e' um passo de desfazer")
    _em(p, "m01")
    ed_listas.editar_definicao(p, {0: replace(_nivel(p, 0), formato="lowerRoman",
                                              recuo_esquerdo_tw=1134, recuo_primeira_linha_tw=-567)})
    drenar_eventos()
    editado = _estado(p)
    checa(editado != antes and base._rotulos(p)[8] == "i.", "o estado muda (m01 vira i.)")
    p.undo()
    drenar_eventos()
    checa_igual(_estado(p), antes, "um desfazer devolve numeros, recuos e catalogo")
    checa(pl.catalogo(p.document()).editadas() == ([], []), "o catalogo voltou ao do arquivo")
    p.redo()
    drenar_eventos()
    checa_igual(_estado(p), editado, "refazer devolve a edicao")
    partes, _raiz, _dados, _m = _numbering(p)
    checa_igual(ordem.validar(partes), [], "depois de desfazer e refazer o arquivo e' valido")


def testar_recuos() -> None:
    secao("recuos: o recuo do nivel muda em todos os itens; recuo direto do paragrafo fica")
    p = _painel()
    checa_igual(_esquerdo(p, "m01"), 360, "antes: o nivel 1 da lista 2 recua 360")
    _em(p, "m01")
    # Um item com recuo proprio (direto): diferente do que o nivel da'.
    bloco = _bloco(p, "m06")
    bf = bloco.blockFormat()
    pq.definir_recuo_esquerdo(bf, 3000.0)
    QTextCursor(bloco).setBlockFormat(bf)
    drenar_eventos()
    checa(_editar(p, "m01", recuo_esquerdo_tw=1134, recuo_primeira_linha_tw=-567),
          "ajustar recuos: texto em 2 cm, numero em 1 cm")
    drenar_eventos()
    checa_igual((_esquerdo(p, "m01"), _esquerdo(p, "m04"), _esquerdo(p, "m06")), (1134, 792, 3000),
                "m01 segue o nivel novo; m04 (outro nivel) e m06 (recuo proprio) ficam")
    _em(p, "m01")
    _editar(p, "m01", ilvl=1, recuo_esquerdo_tw=1701)
    drenar_eventos()
    checa_igual(_esquerdo(p, "m04"), 1701, "e o nivel 2 da mesma lista muda sem tocar no nivel 1")
    b1 = _bloco(p, "m01")
    numerador = pl.numerador_de(p.document())
    a, texto = pl.posicoes(b1, numerador.rotulos()[b1.blockNumber()], numerador,
                           pl.catalogo(p.document()))
    checa_igual((round(a), round(texto)), (567, 1134),
                "o numero fica em 1 cm e o texto em 2 cm (posicao pintada)")
    modelo = de_qt.extrair(p.document())
    por_texto = {"".join(r.texto for r in x.runs): x for x in paragrafos_de(modelo.paragrafos)}
    checa_igual((por_texto["m01"].recuo_esquerdo_tw, por_texto["m04"].recuo_esquerdo_tw,
                 por_texto["m06"].recuo_esquerdo_tw), (None, None, 3000),
                "no modelo, so' o recuo proprio vira formatacao direta (o do nivel nao)")
    partes, raiz, dados, _m = _numbering(p)
    lvl = _por_id(raiz, "abstractNum", "abstractNumId", 1).findall(q("lvl"))[0]
    ind = lvl.find(q("pPr") + "/" + q("ind"))
    checa_igual((ind.get(q("left")), ind.get(q("hanging")), ind.get(q("firstLine"))),
                ("1134", "567", None), "o w:ind do nivel: left 1134, hanging 567")
    checa_igual(ordem.validar(partes), [], "o arquivo e' valido")
    relido, _ = ler(dados)
    cat = relido.numeracao
    checa_igual((cat.nivel_de(2, 0).recuo_esquerdo_tw, cat.nivel_de(2, 0).recuo_primeira_linha_tw,
                 cat.nivel_de(2, 1).recuo_esquerdo_tw), (1134, -567, 1701),
                "relido: os recuos novos")
    # numero depois do texto (firstLine positivo) tambem grava valido
    _editar(p, "m01", recuo_esquerdo_tw=720, recuo_primeira_linha_tw=360)
    partes, raiz, _d, _m = _numbering(p)
    ind = _por_id(raiz, "abstractNum", "abstractNumId", 1).find(q("lvl")).find(q("pPr") + "/" + q("ind"))
    checa_igual((ind.get(q("firstLine")), ind.get(q("hanging"))), ("360", None),
                "primeira linha positiva grava w:firstLine e tira o w:hanging")


def testar_ind_com_chars() -> None:
    secao("w:ind com hangingChars/leftChars: sai junto, senao o Word usaria o valor em caracteres")
    numeracao = base.NUMERACAO.replace(
        '<w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>'
        '</w:abstractNum><w:abstractNum w:abstractNumId="3"',
        '<w:ind w:left="720" w:leftChars="300" w:hanging="360" w:hangingChars="150"/></w:pPr></w:lvl>'
        '</w:abstractNum><w:abstractNum w:abstractNumId="3"', 1)
    checa(numeracao != base.NUMERACAO, "a fixture tem leftChars e hangingChars")
    doc, _ = ler(base.docx_de_listas(numeracao))
    p = base._painel_com(doc)
    _editar(p, "c01", recuo_esquerdo_tw=1000, recuo_primeira_linha_tw=-400)
    _partes, raiz, _d, _m = _numbering(p)
    ind = _por_id(raiz, "abstractNum", "abstractNumId", 2).find(q("lvl")).find(q("pPr") + "/" + q("ind"))
    checa_igual(dict((etree.QName(k).localname, v) for k, v in ind.attrib.items()),
                {"left": "1000", "hanging": "400"}, "so' left e hanging ficam, sem os Chars")


def testar_titulos_pelo_estilo() -> None:
    secao("lista ligada ao estilo (titulos numerados): o paragrafo herda o formato e o recuo novos")
    p = _painel()
    antes = _rot(p)
    checa_igual(antes["t03 Escopo"], "1.1", "antes: titulo 2 numerado 1.1 pelo estilo")
    _em(p, "t03 Escopo")
    checa(_nivel(p, 1).texto == "%1.%2", "o cursor no titulo mostra o nivel 2 da lista dos titulos")
    checa(_editar(p, "t03 Escopo", ilvl=1, texto="Seção %1.%2", recuo_esquerdo_tw=1000,
                  recuo_primeira_linha_tw=-1000), "editar o nivel do titulo")
    drenar_eventos()
    depois = _rot(p)
    checa_igual((depois["t03 Escopo"], depois["t04 Termos"], depois["t01 Introducao"]),
                ("Seção 1.1", "Seção 1.2", "1"), "os titulos de nivel 2 ganham o texto novo; o nivel 1 fica")
    checa_igual(_esquerdo(p, "t03 Escopo"), 1000, "e o recuo novo, sem numPr direto no paragrafo")
    modelo = de_qt.extrair(p.document())
    t03 = next(x for x in paragrafos_de(modelo.paragrafos) if "".join(r.texto for r in x.runs) == "t03 Escopo")
    checa_igual((t03.lista, t03.recuo_esquerdo_tw), (None, None), "o titulo continua herdando (sem numId nem recuo direto)")
    partes, raiz, dados, _m = _numbering(p)
    checa_igual(ordem.validar(partes), [], "arquivo valido")
    checa_igual(base._rotulos_do_modelo(ler(dados)[0])["t03 Escopo"], "Seção 1.1", "relido: Seção 1.1")


def testar_override() -> None:
    secao("nivel de w:lvlOverride: a edicao fica na instancia, a abstrata nao muda")
    p = _painel()
    checa_igual(_rot(p)["o01 lvlOverride com lvl"], "a)", "antes: a) pelo lvlOverride")
    checa(_editar(p, "o01 lvlOverride com lvl", formato="decimal", texto="Item %1:"), "edita a instancia")
    drenar_eventos()
    r = _rot(p)
    checa_igual((r["o01 lvlOverride com lvl"], r["o02"], r["c01"]), ("Item 1:", "Item 2:", "1."),
                "a lista 11 muda; a lista 3, que usa a mesma abstrata, nao")
    partes, raiz, dados, _m = _numbering(p)
    num = _por_id(raiz, "num", "numId", 11)
    sob = num.find(q("lvlOverride"))
    checa_igual((sob.find(q("startOverride")).get(q("val")), sob.find(q("lvl") + "/" + q("numFmt")).get(q("val")),
                 sob.find(q("lvl") + "/" + q("lvlText")).get(q("val"))), ("1", "decimal", "Item %1:"),
                "o w:lvl dentro do w:lvlOverride foi remendado e o startOverride ficou")
    checa_igual(_c14n(_por_id(raiz, "abstractNum", "abstractNumId", 2)),
                _c14n(_por_id(etree.fromstring(base.NUMERACAO.encode("utf-8")), "abstractNum",
                              "abstractNumId", 2)), "a abstrata 2 voltou igual")
    checa_igual(ordem.validar(partes), [], "arquivo valido")


def testar_fonte_negrito_cor() -> None:
    secao("fonte, negrito e cor do numero: rPr do nivel na ordem do esquema, simbolo intacto")
    p = _painel()
    _em(p, "s01")
    nivel = _nivel(p, 0)
    checa_igual((nivel.texto, nivel.simbolo()), (base.SIMBOLO, {"fonte": "Symbol"}), "antes: Symbol")
    novo = dict(nivel.simbolo(), fonte="Arial", negrito=True, cor_hex="FF0000")
    checa(_editar(p, "s01", caractere=tuple(sorted(novo.items()))), "troca fonte, negrito e cor")
    partes, raiz, dados, _m = _numbering(p)
    lvl = _por_id(raiz, "abstractNum", "abstractNumId", 4).find(q("lvl"))
    rpr = lvl.find(q("rPr"))
    checa_igual([etree.QName(f).localname for f in rpr], ["rFonts", "b", "color"],
                "rPr: rFonts, b e color, nessa ordem")
    rf = rpr.find(q("rFonts"))
    checa_igual((rf.get(q("ascii")), rf.get(q("hAnsi")), rf.get(q("cs")), rf.get(q("hint"))),
                ("Arial", "Arial", "Arial", "default"), "a fonte vai em ascii, hAnsi e cs")
    checa_igual(lvl.find(q("lvlText")).get(q("val")), base.SIMBOLO, "o simbolo (caractere privado) nao mudou")
    checa_igual(ordem.validar(partes), [], "o arquivo passa no validador (ordem de filhos do lvl e do rPr)")
    relido, _ = ler(dados)
    checa_igual(relido.numeracao.nivel_de(7, 0).simbolo(),
                {"fonte": "Arial", "negrito": True, "cor_hex": "FF0000"}, "relido: fonte, negrito e cor")
    # italico depois da cor: o w:i tem de ficar antes do w:color
    _editar(p, "s01", caractere=tuple(sorted(dict(novo, italico=True).items())))
    _partes, raiz, _d, _m = _numbering(p)
    checa_igual(([etree.QName(f).localname for f in _por_id(
        raiz, "abstractNum", "abstractNumId", 4).find(q("lvl")).find(q("rPr"))], _desordem(raiz)),
        (["rFonts", "b", "i", "color"], []), "rPr com italico: rFonts, b, i, color, na ordem")
    # negrito desligado, cor automatica, fonte do texto
    _editar(p, "s01", caractere=(("negrito", False),))
    _partes, raiz, _d, _m = _numbering(p)
    rpr = _por_id(raiz, "abstractNum", "abstractNumId", 4).find(q("lvl")).find(q("rPr"))
    checa_igual([(etree.QName(f).localname, f.get(q("val"))) for f in rpr], [("b", "0")],
                "negrito falso grava w:b w:val=0; sem fonte e sem cor o resto sai do rPr")
    _editar(p, "s01", caractere=())
    _partes, raiz, _d, _m = _numbering(p)
    lvl = _por_id(raiz, "abstractNum", "abstractNumId", 4).find(q("lvl"))
    checa(lvl.find(q("rPr")) is None, "sem nada de caractere, o w:rPr do nivel some")
    # a outra definicao com a mesma fonte original nao e' tocada
    checa_igual(_c14n(_por_id(raiz, "abstractNum", "abstractNumId", 5)),
                _c14n(_por_id(etree.fromstring(base.NUMERACAO.encode("utf-8")), "abstractNum",
                              "abstractNumId", 5)), "a abstrata 5 (marcador de figura) volta igual")


def testar_nivel_que_nao_existe() -> None:
    secao("nivel que a abstrata nao tem: entra no arquivo, no lugar certo")
    p = _painel()
    _em(p, "tb1")
    dado = ed_listas.definicao_no_cursor(p)
    checa(dado["niveis"][1] is None and dado["niveis"][0] is not None, "a lista da tabela so' tem o nivel 1")
    novo = replace(ed_listas.nivel_padrao(1), formato="lowerLetter", texto="%2)")
    checa(ed_listas.editar_definicao(p, {1: novo}), "define o nivel 2")
    _em(p, "tb2")
    checa(ed_listas.mudar_nivel(p, 1, [_bloco(p, "tb2")]), "o item desce para o nivel 2")
    drenar_eventos()
    checa_igual(_rot(p)["tb2"], "a)", "o item no nivel novo mostra a)")
    partes, raiz, dados, _m = _numbering(p)
    lvls = _por_id(raiz, "abstractNum", "abstractNumId", 8).findall(q("lvl"))
    checa_igual([l.get(q("ilvl")) for l in lvls], ["0", "1"], "a abstrata 8 tem os w:lvl 0 e 1, em ordem")
    checa_igual(ordem.validar(partes), [], "arquivo valido")
    relido, avisos = ler(dados)
    checa(relido.numeracao.nivel_de(12, 1).texto == "%2)" and not avisos, "relido: o nivel 2 existe, sem aviso")


def testar_hostil_no_arquivo() -> None:
    secao("valores hostis do dialogo: o arquivo continua valido e a numeracao continua lida")
    p = _painel()
    checa(_editar(p, "c01", texto="a\x01\x02b" + "%1" * 400, recuo_esquerdo_tw=10 ** 9,
                  inicio=10 ** 9, caractere=(("cor_hex", "ZZZ"), ("fonte", "Ar\x03ial"))),
          "edita com valores fora do que o arquivo aceita")
    partes, raiz, dados, _m = _numbering(p)
    checa_igual(ordem.validar(partes), [], "o arquivo passa no validador")
    relido, avisos = ler(dados)
    checa(relido.numeracao is not None and not any(a.codigo == "LISTA" for a in avisos),
          "a numeracao e' lida de volta (o lvlText cabe no limite de 256)")
    n = relido.numeracao.nivel_de(3, 0)
    checa(len(n.texto) <= 256 and n.inicio == mod.INICIO_MAXIMO and n.simbolo() == {"fonte": "Arial"},
          "texto, inicio, cor e fonte corrigidos")


def testar_sem_alteracao() -> None:
    secao("sem mudanca: nada e' gravado e nao ha' passo de desfazer")
    p = _painel()
    p.document().clearUndoRedoStacks()
    _em(p, "c01")
    n = _nivel(p, 0)
    checa(not ed_listas.editar_definicao(p, {0: n}), "o mesmo nivel nao e' mudanca")
    checa(not ed_listas.editar_definicao(p, {}), "sem niveis nao e' mudanca")
    checa(not p.document().isUndoAvailable(), "nenhum passo de desfazer foi criado")
    _em(p, "t02 texto")
    checa(ed_listas.definicao_no_cursor(p) is None, "fora de uma lista nao ha' definicao")
    checa(not ed_listas.editar_definicao(p, {0: n}), "e nao edita")
    checa(pl.catalogo(p.document()).editadas() == ([], []), "o catalogo continua o do arquivo")
    partes = fx.partes_de(escrever(de_qt.extrair(p.document())))
    checa_igual(partes["word/numbering.xml"], base.NUMERACAO.encode("utf-8"),
                "o numbering.xml volta byte a byte")


# -- dialogo --------------------------------------------------------------------------------------

def _dialogo(texto: str = "c01", ilvl: int | None = None, foco: str = "formato") -> DialogoLista:
    p = _painel()
    _em(p, texto)
    dado = ed_listas.definicao_no_cursor(p)
    return DialogoLista(None, dado["niveis"], dado["ilvl"] if ilvl is None else ilvl, foco)


def testar_dialogo() -> None:
    secao("dialogo: campos do nivel, so' o que mudou volta, o que nao foi mexido fica como o arquivo")
    d = _dialogo("c01")
    checa_igual((d.formato.currentData(), d.texto.text(), d.inicio.value(), d.alinhamento.currentData(),
                 d.sufixo.currentData(), d.nivel_atual()), ("decimal", "%1.", 1, "left", "tab", 0),
                "os campos mostram o nivel 1 da lista 3")
    checa_igual((d.recuo.value(), d.posicao.value()), (1.27, 0.64),
                "recuo do texto 720 tw = 1,27 cm; numero em 360 tw = 0,64 cm")
    checa_igual(d.escolha(), {}, "sem mexer: nada muda (o arredondamento dos cm nao vira mudanca)")
    d.formato.setCurrentIndex(d.formato.findData("upperRoman"))
    d.inicio.setValue(4)
    d.posicao.setValue(0.5)
    d.recuo.setValue(2.0)
    d.sufixo.setCurrentIndex(d.sufixo.findData("space"))
    d.alinhamento.setCurrentIndex(d.alinhamento.findData("right"))
    d.negrito.setCheckState(Qt.CheckState.Checked)
    d.definir_cor("00AA00")
    d.fonte.setCurrentText("Arial")
    e = d.escolha()
    n = e[0]
    checa(list(e) == [0] and n.formato == "upperRoman" and n.inicio == 4 and n.sufixo == "space"
          and n.alinhamento == "right" and n.recuo_esquerdo_tw == 1134
          and n.recuo_primeira_linha_tw == round(0.5 * 1440 / 2.54) - 1134
          and n.simbolo() == {"fonte": "Arial", "negrito": True, "cor_hex": "00AA00"},
          "os campos viram o nivel: formato, inicio, sufixo, alinhamento, recuos, fonte, negrito e cor")
    checa(d.previa.text().startswith("Prévia: ") and "IV." in d.previa.text(),
          f"a previa mostra o numero novo ({d.previa.text()})")
    # trocar de nivel guarda o que foi digitado
    d.nivel.setCurrentIndex(1)
    checa(d.formato.currentData() == "decimal" and d.texto.text() == "%2.",
          "o nivel 2, que a lista nao tem, vem com o padrao")
    d.texto.setText("%1.%2)")
    d.nivel.setCurrentIndex(0)
    checa(d.formato.currentData() == "upperRoman" and d.inicio.value() == 4,
          "voltar ao nivel 1 mostra o que foi digitado nele")
    e = d.escolha()
    checa(sorted(e) == [0, 1] and e[1].texto == "%1.%2)", "os dois niveis editados voltam")
    d.deleteLater()

    d = _dialogo("m02", ilvl=1)
    checa(d.texto.text() == "%1.%2." and "1.1." in d.previa.text(),
          f"nivel 2 da lista de varios niveis: texto e previa ({d.previa.text()})")
    d.texto.setText("%1.%2)")
    checa("1.1)" in d.previa.text() and "1.2)" in d.previa.text(), "a previa acompanha o texto")
    d.deleteLater()

    d = _dialogo("s01")
    checa(d.texto.text() == "•" and d.fonte.currentText() == "Symbol" and not d.inicio.isEnabled()
          and d.formato.currentData() == "bullet",
          "marcador Symbol: o simbolo aparece em Unicode, e 'iniciar em' fica desligado")
    checa_igual(d.escolha(), {}, "sem mexer o simbolo da fonte Symbol volta como veio")
    d.formato.setCurrentIndex(d.formato.findData("lowerLetter"))
    checa(d.texto.text() == "%1." and d.inicio.isEnabled(), "marcador -> letra: texto padrao %1. e inicio ligado")
    d.formato.setCurrentIndex(d.formato.findData("bullet"))
    checa_igual(d.texto.text(), "•", "letra -> marcador: o texto vira o marcador")
    d.deleteLater()

    d = _dialogo("c01")
    d.fonte.setCurrentIndex(0)
    d.negrito.setCheckState(Qt.CheckState.PartiallyChecked)
    checa_igual(d.escolha(), {}, "fonte do texto e negrito parcial: igual ao que a lista tinha")
    checa(d.texto.maxLength() == mod.LIMITES["lista_texto"], "o texto do numero tem o tamanho maximo do arquivo")
    d.deleteLater()

    d = _dialogo("c01", foco="recuos")
    checa("recuos" in d.windowTitle().lower(), "aberto pelo 'Ajustar recuos' o titulo diz recuos")
    d.deleteLater()


# -- janela, comandos e menus -----------------------------------------------------------------------

def testar_janela() -> None:
    secao("janela: comandos habilitados so' em lista, menus, dialogo trocado, desfazer e cancelar")
    from editdoc import configuracao
    from editdoc.interface.janela_principal import JanelaPrincipal
    doc, _ = ler(base.docx_de_listas())
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1100, 900)
    janela.show()
    janela.carregar(doc, [], None)
    janela.painel.setFocus()
    drenar_eventos()
    p = janela.painel
    try:
        c = janela.comandos
        pedidos = []

        def pedir(dado, foco):
            pedidos.append((dado["num"], dado["ilvl"], foco))
            return {0: replace(dado["niveis"][0], formato="upperLetter", texto="%1)")}
        janela._pedir_definicao_lista = pedir
        _em(p, "t02 texto")
        drenar_eventos()
        checa(not c.acao("definir_formato_lista").isEnabled() and not c.acao("ajustar_recuos_lista").isEnabled(),
              "fora de lista os dois comandos ficam desligados")
        checa(not janela.editar_definicao_lista() and not pedidos, "e chamar o comando nao abre o dialogo")
        _em(p, "s01")
        drenar_eventos()
        checa(c.acao("definir_formato_lista").isEnabled() and c.acao("ajustar_recuos_lista").isEnabled(),
              "num item de marcador os dois ficam ligados")
        _em(p, "c01")
        drenar_eventos()
        checa(c.acao("definir_formato_lista").isEnabled(), "num item numerado tambem")
        contexto = [a.text() for a in p._acoes_contexto]
        checa("Definir novo formato de número..." in contexto and "Ajustar recuos da lista..." in contexto,
              "os dois comandos estao no menu de contexto")
        from PySide6.QtWidgets import QToolButton
        textos = set()
        for botao in janela.faixa.findChildren(QToolButton):
            menu = botao.menu()
            if menu is not None:
                textos.update(a.text() for a in menu.actions())
        checa("Definir novo formato de número..." in textos and "Ajustar recuos da lista..." in textos,
              "e nos menus dos botoes Numeracao e Marcadores da faixa")
        antes = _estado(p)
        p.document().clearUndoRedoStacks()
        c.acao("definir_formato_lista").trigger()
        drenar_eventos()
        checa_igual(pedidos, [(3, 0, "formato")], "o comando abre o dialogo com a lista 3, nivel 1")
        checa_igual(_rot(p)["c01"], "A)", "e aplica o que o dialogo devolveu")
        p.undo()
        drenar_eventos()
        checa_igual(_estado(p)[:2], antes[:2], "um Ctrl+Z desfaz")
        c.acao("ajustar_recuos_lista").trigger()
        drenar_eventos()
        checa_igual(pedidos[-1][2], "recuos", "'Ajustar recuos' abre com o foco nos recuos")
        p.undo()
        drenar_eventos()
        janela._pedir_definicao_lista = lambda dado, foco: None
        p.document().clearUndoRedoStacks()
        _em(p, "c01")
        checa(not janela.editar_definicao_lista() and _rot(p)["c01"] == "1." and not p.document().isUndoAvailable(),
              "cancelar o dialogo nao muda nada nem cria passo de desfazer")
        janela._pedir_definicao_lista = pedir
        janela.editar_definicao_lista()
        modelo = janela._modelo_atual()
        dados = escrever(modelo)
        partes = fx.partes_de(dados)
        checa(ordem.validar(partes) == [] and base._rotulos_do_modelo(ler(dados)[0])["c06"] == "F)",
              "gravado pela janela: arquivo valido e relido com os numeros novos")
    finally:
        p.sair_da_faixa()
        p.documento_corpo().setModified(False)
        janela.close()
        drenar_eventos()


def main() -> int:
    testar_modelo()
    testar_formato_vale_para_a_lista()
    testar_desfazer()
    testar_recuos()
    testar_ind_com_chars()
    testar_titulos_pelo_estilo()
    testar_override()
    testar_fonte_negrito_cor()
    testar_nivel_que_nao_existe()
    testar_hostil_no_arquivo()
    testar_sem_alteracao()
    testar_dialogo()
    testar_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
