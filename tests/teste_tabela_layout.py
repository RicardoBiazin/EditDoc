"""Layout da tabela: propriedades, autoajuste, distribuir, bordas, sombreamento e ordenar.

- leitura de numero e chave de texto (puras);
- propriedades da tabela: largura (automatica, cm, %), alinhamento, recuo, margens padrao das
  celulas, texto alternativo (w:tblCaption e w:tblDescription), altura da linha (pelo menos,
  exatamente), w:cantSplit e linha de cabecalho: o que muda no Qt, no modelo e no .docx, a ordem dos
  filhos pelo validador, salvar-reabrir sem diferenca (c14n) e as recusas com motivo;
- autoajuste (conteudo, janela, fixa) e distribuir colunas e linhas;
- bordas (todas, externas, internas, cada lado, nenhuma) e sombreamento da selecao;
- ordenar: texto e numero, crescente e decrescente, cabecalho, selecao, estabilidade, o conteudo e o
  formato andam e a altura da linha fica; recusa com mescla vertical, horizontal e controle ligado;
  sorteio de tabelas comparado com a ordenacao do modelo;
- um passo de desfazer e de refazer;
- janela: a aba contextual "Layout da Tabela" so' aparece na tabela, os comandos abrem os
  dialogos (trocados por registros) e a recusa vira aviso.
"""

from __future__ import annotations

import random

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

QT = preparar_qt()

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo.documento import (Borda, BordasCelula, Celula, Documento, Linha,  # noqa: E402
                                      Paragrafo, Run, Tabela, normalizar)


# -- ajudantes ------------------------------------------------------------------------------

class _EditorFalso:
    """So' o que os comandos de tabela usam do editor: o cursor, o documento e a pagina."""

    def __init__(self, qdoc, corpo_tw: int = 9026) -> None:
        from PySide6.QtGui import QTextCursor
        self._doc = qdoc
        self._cursor = QTextCursor(qdoc)
        self._corpo = corpo_tw

    def document(self):
        return self._doc

    def textCursor(self):  # noqa: N802
        from PySide6.QtGui import QTextCursor
        return QTextCursor(self._cursor)

    def setTextCursor(self, cursor) -> None:  # noqa: N802
        from PySide6.QtGui import QTextCursor
        self._cursor = QTextCursor(cursor)

    def configuracao_pagina(self):
        from editdoc.modelo.pagina import Pagina
        pagina = Pagina()
        pagina.largura_tw = self._corpo + pagina.margem_esq_tw + pagina.margem_dir_tw
        return pagina


def _montar(modelo: Tabela, corpo_tw: int = 9026):
    from PySide6.QtGui import QTextDocument

    from editdoc.ponte_qt import para_qt
    qdoc = QTextDocument()
    para_qt.preencher(qdoc, Documento(paragrafos=[modelo]))
    tabela = qdoc.rootFrame().childFrames()[0]
    editor = _EditorFalso(qdoc, corpo_tw)
    editor.setTextCursor(tabela.cellAt(0, 0).firstCursorPosition())
    return qdoc, tabela, editor


def _simples(linhas: int, colunas: int, larguras: list[int] | None = None, texto=None) -> Tabela:
    larguras = larguras or [2000] * colunas
    texto = texto or (lambda r, c: f"{r}{c}")
    return Tabela(colunas_tw=list(larguras), layout_fixo=True, linhas=[
        Linha(celulas=[Celula(blocos=[Paragrafo(runs=[Run(texto(r, c))])]) for c in range(colunas)])
        for r in range(linhas)])


def _ir_para(editor, tabela, r: int, c: int) -> None:
    editor.setTextCursor(tabela.cellAt(r, c).firstCursorPosition())


def _selecionar(editor, tabela, r0: int, c0: int, r1: int, c1: int) -> None:
    from PySide6.QtGui import QTextCursor
    cur = tabela.cellAt(r0, c0).firstCursorPosition()
    cur.setPosition(tabela.cellAt(r1, c1).lastCursorPosition().position(),
                    QTextCursor.MoveMode.KeepAnchor)
    editor.setTextCursor(cur)


def _larguras(tabela) -> list[int]:
    from editdoc.edicao import tabelas
    return tabelas._larguras_tw(tabela)


def _texto(tabela, r: int, c: int) -> str:
    from PySide6.QtGui import QTextCursor
    cel = tabela.cellAt(r, c)
    cur = cel.firstCursorPosition()
    cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    return cur.selectedText().replace(" ", "|")


def _coluna(tabela, c: int) -> list[str]:
    return [_texto(tabela, r, c) for r in range(tabela.rows())]


def _roundtrip(qdoc):
    """Qt -> modelo -> .docx -> modelo. Devolve (modelo da tela, modelo lido, partes do .docx)."""
    from editdoc.ponte_qt import de_qt
    doc = de_qt.extrair(qdoc)
    dados = fx.bytes_de(doc)
    lido, _avisos = ler(dados)
    return doc, lido, fx.partes_de(dados)


def _tbl(partes):
    from lxml import etree

    from editdoc.formato_docx.nomes import q
    raiz = etree.fromstring(partes["word/document.xml"])
    return raiz.find(".//" + q("tbl"))


def _confere_arquivo(qdoc, rotulo: str):
    """Salva e reabre: mesmo modelo, validador sem queixa, e salvar de novo da' o mesmo XML."""
    from lxml import etree
    doc, lido, partes = _roundtrip(qdoc)
    checa(normalizar(doc).paragrafos == normalizar(lido).paragrafos,
          f"{rotulo}: o arquivo gravado volta igual ao da tela")
    checa_igual(ordem.validar(partes), [], f"{rotulo}: o validador de ordem nao acusa nada")
    p2 = fx.partes_de(fx.bytes_de(lido))
    checa(etree.tostring(etree.fromstring(partes["word/document.xml"]), method="c14n")
          == etree.tostring(etree.fromstring(p2["word/document.xml"]), method="c14n"),
          f"{rotulo}: salvar, reabrir e salvar de novo da' o mesmo document.xml (c14n)")
    return doc, lido, partes


def _modelo(qdoc) -> Tabela:
    from editdoc.ponte_qt import de_qt
    return de_qt.extrair(qdoc).paragrafos[0]


# -- funcoes puras ---------------------------------------------------------------------------

def testar_puras() -> None:
    secao("numero do texto e chave de texto (puras)")
    from editdoc.edicao.tabelas_layout import _chave_de_texto, numero_do_texto

    for texto, esperado in (("12", 12.0), ("1.234,56", 1234.56), ("1,5", 1.5), ("1.5", 1.5),
                            ("1.234", 1234.0), ("1.234.567", 1234567.0), ("12,345.67", 12345.67),
                            ("R$ 10,50", 10.5), ("-3", -3.0), ("(1.200,00)", -1200.0),
                            ("−2,5", -2.5), ("50%", 50.0), ("abc", None), ("", None),
                            ("Item 7 de 9", 7.0), ("2 000", 2000.0)):
        checa_igual(numero_do_texto(texto), esperado, f"numero_do_texto({texto!r})")
    checa(_chave_de_texto("Água") < _chave_de_texto("Bola"), "sem acento: Água vem antes de Bola")
    checa_igual(_chave_de_texto("ÁRVORE"), _chave_de_texto("arvore"), "sem acento e sem caixa")


# -- propriedades ------------------------------------------------------------------------------

def testar_largura_e_posicao() -> None:
    secao("propriedades: largura (cm, %, automatica), alinhamento, recuo")
    from lxml import etree

    from editdoc.edicao import tabelas_layout as tl
    from editdoc.formato_docx.nomes import q
    from editdoc.ponte_qt import para_qt

    qdoc, tab, ed = _montar(_simples(2, 3, [2000, 2000, 2000]))
    p = tl.propriedades_atuais(ed)
    checa_igual((p.largura_tipo, p.total_tw, p.alinhamento, p.recuo_tw, p.disponivel_tw),
                ("auto", 6000, "esquerda", 0, 9026), "a tabela nova: automatica, a esquerda, sem recuo")
    checa_igual(p.margens_tw, (0, 108, 0, 108), "margens padrao do Word")
    checa_igual((p.titulo, p.descricao, p.cabecalho, p.nao_partir, p.altura_regra),
                ("", "", False, False, "auto"), "sem texto alternativo, cabecalho, cantSplit nem altura")

    checa_igual(tl.aplicar_propriedades(ed, {"largura": ("dxa", 9000)}), None, "largura em cm (dxa 9000)")
    checa_igual(_larguras(tab), [3000, 3000, 3000], "a grade seguiu: colunas iguais somando 9000")
    checa_igual(tl.propriedades_atuais(ed).largura, 9000, "o dialogo le' a largura gravada")
    modelo = _modelo(qdoc)
    checa_igual((modelo.largura, sum(modelo.colunas_tw)), (("dxa", 9000), 9000), "modelo: tblW dxa 9000")

    checa_igual(tl.aplicar_propriedades(ed, {"largura": ("pct", 2500)}), None, "largura em % (50%)")
    checa_igual(sum(_larguras(tab)), 4513, "50% de 9026 vira a grade")
    modelo = _modelo(qdoc)
    checa_igual(modelo.largura, ("pct", 2500), "modelo: tblW pct 2500 (50 avos de %)")

    checa_igual(tl.aplicar_propriedades(ed, {"largura": ("auto", 0)}), None, "largura automatica")
    checa_igual(_modelo(qdoc).largura, ("auto", 0), "modelo: tblW auto")
    checa_igual(sum(_larguras(tab)), 4513, "automatica nao mexe na grade")

    checa_igual(tl.aplicar_propriedades(ed, {"alinhamento": "centro", "recuo_tw": 400}), None,
                "alinhamento e recuo")
    modelo = _modelo(qdoc)
    checa_igual((modelo.alinhamento, modelo.recuo_tw), ("centro", 400), "modelo: jc e tblInd")
    fmt = tab.format()
    checa(fmt.alignment() & __import__("PySide6.QtCore", fromlist=["Qt"]).Qt.AlignmentFlag.AlignHCenter,
          "o Qt desenha centralizada")
    checa(abs(fmt.leftMargin() - 400 / 15) < 0.01, f"o Qt leva o recuo ({fmt.leftMargin()})")
    checa_igual(tl.aplicar_propriedades(ed, {"recuo_tw": 0}), None, "tirar o recuo")
    checa_igual(_modelo(qdoc).recuo_tw, None, "sem recuo: tblInd some do modelo")
    checa(abs(tab.format().leftMargin()) < 0.01, "e a margem do Qt volta a zero")

    doc, lido, partes = _confere_arquivo(qdoc, "largura e posicao")
    tbl = _tbl(partes)
    pr = tbl.find(q("tblPr"))
    checa_igual(pr.find(q("jc")).get(q("val")), "center", "w:jc center no arquivo")
    checa_igual((pr.find(q("tblW")).get(q("w")), pr.find(q("tblW")).get(q("type"))), ("0", "auto"),
                "w:tblW auto no arquivo")

    # recusas: nada muda
    antes = _larguras(tab)
    for pedido, trecho in (({"largura": ("dxa", 300)}, "estreita"), ({"largura": ("pct", 0)}, "percentual"),
                           ({"largura": ("dxa", 99999)}, "largura vai"), ({"recuo_tw": 99999}, "recuo"),
                           ({"margens_tw": (0, -1, 0, 0)}, "margem"),
                           ({"altura": ("exata", 5)}, "altura"), ({"alinhamento": "meio"}, "alinhamento"),
                           ({"coluna_tw": 10}, "coluna")):
        motivo = tl.aplicar_propriedades(ed, pedido)
        checa(motivo is not None and trecho in motivo, f"recusa {pedido}: {motivo}")
    checa_igual(_larguras(tab), antes, "as recusas nao mexeram na grade")

    # largura de uma coluna: a tabela cresce, e a largura em cm acompanha
    qdoc, tab, ed = _montar(_simples(2, 3, [2000, 2000, 2000]))
    tl.aplicar_propriedades(ed, {"largura": ("dxa", 6000)})
    _ir_para(ed, tab, 0, 1)
    p = tl.propriedades_atuais(ed)
    checa_igual((p.coluna, p.coluna_tw, p.colunas), (1, 2000, 3), "a coluna do cursor")
    checa_igual(tl.aplicar_propriedades(ed, {"coluna_tw": 3000}), None, "largura da coluna 2")
    checa_igual(_larguras(tab), [2000, 3000, 2000], "so' a coluna do cursor mudou")
    checa_igual(_modelo(qdoc).largura, ("dxa", 7000), "tblW dxa segue a soma nova")
    # numa tabela aninhada a largura disponivel e' a da celula de fora (nao o corpo)
    interna = _simples(1, 2, [1000, 1000])
    externa = Tabela(colunas_tw=[4000, 4000], layout_fixo=True, linhas=[Linha(celulas=[
        Celula(blocos=[interna, Paragrafo()]), Celula(blocos=[Paragrafo(runs=[Run("x")])])])])
    qdoc, tab, ed = _montar(externa)
    dentro = [f for f in tab.childFrames() if hasattr(f, "rows")] or \
        [f for f in qdoc.rootFrame().childFrames()[0].childFrames()]
    ed.setTextCursor(dentro[0].cellAt(0, 0).firstCursorPosition())
    p = tl.propriedades_atuais(ed)
    checa_igual(p.disponivel_tw, 4000 - 216, "tabela aninhada: cabe na celula de fora, menos o acolchoamento")


def testar_margens_e_texto_alternativo() -> None:
    secao("propriedades: margens padrao das celulas e texto alternativo")
    from editdoc.edicao import tabelas_layout as tl
    from editdoc.formato_docx.nomes import q
    from editdoc.ponte_qt import para_qt

    qdoc, tab, ed = _montar(_simples(2, 2))
    checa_igual(tl.aplicar_propriedades(ed, {"margens_tw": (50, 200, 60, 300)}), None, "margens das celulas")
    f = tab.cellAt(1, 1).format().toTableCellFormat()
    checa_igual((f.topPadding(), f.leftPadding(), f.bottomPadding(), f.rightPadding()),
                (50 / 15, 200 / 15, 60 / 15, 300 / 15), "o Qt acolchoa cada celula com a margem nova")
    checa_igual(_modelo(qdoc).margens_celula_tw, (50, 200, 60, 300), "modelo: tblCellMar")
    checa_igual(tl.propriedades_atuais(ed).margens_tw, (50, 200, 60, 300), "o dialogo le' de volta")

    checa_igual(tl.aplicar_propriedades(ed, {"titulo": "Vendas de 2026", "descricao": "Por região\ne mês"}),
                None, "texto alternativo")
    modelo = _modelo(qdoc)
    checa(modelo.extras and "tblCaption" in modelo.extras and "tblDescription" in modelo.extras,
          f"modelo: os dois w:tblCaption e w:tblDescription nos extras ({modelo.extras})")
    p = tl.propriedades_atuais(ed)
    checa_igual((p.titulo, p.descricao), ("Vendas de 2026", "Por região\ne mês"), "o dialogo le' os dois textos")
    # caracter de controle (invalido em XML) sai; limite de tamanho
    checa_igual(tl.aplicar_propriedades(ed, {"titulo": "a\x01b\x0bc"}), None, "controle no titulo")
    checa_igual(tl.propriedades_atuais(ed).titulo, "abc", "o caractere de controle saiu")
    checa_igual(tl.aplicar_propriedades(ed, {"descricao": "x" * 5000}), None, "descricao enorme")
    checa_igual(len(tl.propriedades_atuais(ed).descricao), tl.TEXTO_ALTERNATIVO_MAXIMO, "cortada no limite")
    tl.aplicar_propriedades(ed, {"descricao": "Por região"})

    doc, lido, partes = _confere_arquivo(qdoc, "margens e texto alternativo")
    pr = _tbl(partes).find(q("tblPr"))
    nomes = [etree_local(f) for f in pr]
    checa("tblCellMar" in nomes and "tblCaption" in nomes and "tblDescription" in nomes,
          f"o arquivo tem tblCellMar, tblCaption e tblDescription ({nomes})")
    checa(nomes.index("tblCellMar") < nomes.index("tblCaption") < nomes.index("tblDescription"),
          "na ordem do esquema (tblCellMar, tblCaption, tblDescription)")
    # o texto alternativo sobrevive ao arquivo
    qdoc2 = _para_qt(lido)
    ed2 = _EditorFalso(qdoc2)
    t2 = qdoc2.rootFrame().childFrames()[0]
    ed2.setTextCursor(t2.cellAt(0, 0).firstCursorPosition())
    p2 = tl.propriedades_atuais(ed2)
    checa_igual((p2.titulo, p2.descricao, p2.margens_tw), ("abc", "Por região", (50, 200, 60, 300)),
                "reaberto: o dialogo mostra o que foi gravado")
    # apagar o texto tira os elementos
    tl.aplicar_propriedades(ed, {"titulo": "", "descricao": ""})
    checa(_modelo(qdoc).extras is None, "sem texto alternativo, os extras somem")


def etree_local(el) -> str:
    from lxml import etree
    return etree.QName(el).localname


def _para_qt(doc):
    from PySide6.QtGui import QTextDocument

    from editdoc.ponte_qt import para_qt
    qdoc = QTextDocument()
    para_qt.preencher(qdoc, doc)
    return qdoc


def testar_linhas() -> None:
    secao("propriedades: altura da linha, w:cantSplit e linha de cabecalho")
    from editdoc.edicao import tabelas_layout as tl
    from editdoc.formato_docx.nomes import q
    from editdoc.ponte_qt import para_qt

    qdoc, tab, ed = _montar(_simples(4, 2))
    _ir_para(ed, tab, 1, 0)
    checa_igual(tl.aplicar_propriedades(ed, {"altura": ("minima", 800), "nao_partir": True}), None,
                "altura pelo menos 800 e nao partir, na linha do cursor")
    modelo = _modelo(qdoc)
    checa_igual([(l.altura_tw, l.altura_exata, l.altura_auto) for l in modelo.linhas],
                [(None, False, False), (800, False, False), (None, False, False), (None, False, False)],
                "so' a linha 2 ganhou altura")
    checa([("cantSplit" in (l.extras or "")) for l in modelo.linhas] == [False, True, False, False],
          "so' a linha 2 tem cantSplit nos extras")
    p = tl.propriedades_atuais(ed)
    checa_igual((p.altura_regra, p.altura_tw, p.nao_partir), ("minima", 800, True), "o dialogo le' de volta")

    _selecionar(ed, tab, 2, 0, 3, 1)
    checa_igual(tl.propriedades_atuais(ed).linhas_selecionadas, 2, "duas linhas selecionadas")
    checa_igual(tl.aplicar_propriedades(ed, {"altura": ("exata", 500)}), None, "exatamente 500 nas duas")
    modelo = _modelo(qdoc)
    checa_igual([(l.altura_tw, l.altura_exata) for l in modelo.linhas][1:], [(800, False), (500, True), (500, True)],
                "as duas linhas da selecao ficaram exatas")
    checa_igual(tl.aplicar_propriedades(ed, {"altura": ("auto", 0)}), None, "altura automatica")
    checa_igual([l.altura_tw for l in _modelo(qdoc).linhas], [None, 800, None, None], "automatica tira o trHeight")
    _ir_para(ed, tab, 1, 0)
    tl.aplicar_propriedades(ed, {"nao_partir": False})
    checa(all(l.extras is None for l in _modelo(qdoc).linhas), "desligar o cantSplit limpa os extras")
    tl.aplicar_propriedades(ed, {"nao_partir": True})

    # extras que ja' existem na linha ficam (jc) e o cantSplit entra sem trocar a ordem do resto
    modelo2 = _simples(2, 2)
    from editdoc.formato_docx import propriedades as fx_props
    from lxml import etree
    jc = etree.Element(q("jc"))
    jc.set(q("val"), "center")
    modelo2.linhas[0].extras = fx_props.canonico("trPr", [jc])
    qdoc2, tab2, ed2 = _montar(modelo2)
    tl.aplicar_propriedades(ed2, {"nao_partir": True})
    extras = _modelo(qdoc2).linhas[0].extras
    checa("cantSplit" in extras and "w:jc" in extras, f"cantSplit entra junto do jc ({extras})")
    tl.aplicar_propriedades(ed2, {"nao_partir": False})
    extras = _modelo(qdoc2).linhas[0].extras
    checa("cantSplit" not in extras and "w:jc" in extras, "e sai sem levar o jc")

    # linha de cabecalho
    qdoc, tab, ed = _montar(_simples(4, 2))
    _ir_para(ed, tab, 0, 0)
    checa_igual(tl.definir_cabecalho(ed, True), None, "repetir a linha 1 como cabecalho")
    checa_igual(tab.format().headerRowCount(), 1, "o Qt guarda 1 linha de cabecalho")
    checa(tl.cabecalho_na_selecao(ed), "a linha 1 repete")
    _ir_para(ed, tab, 2, 0)
    checa_igual(tl.definir_cabecalho(ed, True), None, "ligar na linha 3 traz as de cima junto")
    checa_igual(tab.format().headerRowCount(), 3, "tres linhas de cabecalho (so' vale a partir do alto)")
    checa_igual([l.cabecalho for l in _modelo(qdoc).linhas], [True, True, True, False], "modelo: tblHeader nas 3")
    checa_igual(tl.definir_cabecalho(ed, False), None, "desligar na linha 3")
    checa_igual(tab.format().headerRowCount(), 2, "desligar tira dela para baixo")
    _ir_para(ed, tab, 0, 0)
    tl.definir_cabecalho(ed)  # inverte
    checa_igual(tab.format().headerRowCount(), 0, "sem argumento, inverte: a linha 1 deixa de repetir")
    _selecionar(ed, tab, 0, 0, 3, 1)
    checa("pelo menos uma linha" in (tl.definir_cabecalho(ed, True) or "").lower(),
          "todas as linhas como cabecalho: recusa")
    # cabecalho nao corta celula mesclada na vertical
    qdoc, tab, ed = _montar(_simples(4, 2))
    _selecionar(ed, tab, 1, 0, 2, 0)
    from editdoc.edicao import tabelas
    tabelas.mesclar_celulas(ed)
    _ir_para(ed, tab, 1, 1)
    tl.definir_cabecalho(ed, True)
    checa_igual(tab.format().headerRowCount(), 3, "o cabecalho vai ate' o fim da celula mesclada (linhas 1 a 3)")
    doc, lido, partes = _confere_arquivo(qdoc, "linhas")
    trs = _tbl(partes).findall(q("tr"))
    checa([tr.find(q("trPr")) is not None and tr.find(q("trPr")).find(q("tblHeader")) is not None
           for tr in trs] == [True, True, True, False], "tblHeader nas tres primeiras w:tr")

    qdoc, tab, ed = _montar(_simples(3, 2))
    _ir_para(ed, tab, 0, 0)
    tl.aplicar_propriedades(ed, {"altura": ("exata", 700), "nao_partir": True, "cabecalho": True})
    doc, lido, partes = _confere_arquivo(qdoc, "altura, cantSplit e cabecalho juntos")
    trpr = _tbl(partes).findall(q("tr"))[0].find(q("trPr"))
    filhos = [etree_local(f) for f in trpr]
    checa(set(filhos) == {"trHeight", "tblHeader", "cantSplit"}, f"w:trPr com os tres ({filhos})")
    checa_igual(trpr.find(q("trHeight")).get(q("hRule")), "exact", "hRule exact")


# -- autoajuste e distribuir ----------------------------------------------------------------

def testar_autoajuste_e_distribuir() -> None:
    secao("autoajuste e distribuir colunas e linhas")
    from editdoc.edicao import tabelas_layout as tl
    from editdoc.formato_docx.nomes import q

    usar_fonte_windows(9)
    modelo = _simples(3, 3, [2000, 3000, 4000], texto=lambda r, c: ("x" * (1 + 6 * c)) + str(r))
    qdoc, tab, ed = _montar(modelo)
    checa_igual(tl.autoajustar(ed, "fixa"), None, "largura fixa")
    m = _modelo(qdoc)
    checa_igual((m.layout_fixo, _larguras(tab)), (True, [2000, 3000, 4000]), "fixa: so' liga o layout fixo")
    checa_igual(tl.autoajustar(ed, "janela"), None, "ajustar a janela")
    m = _modelo(qdoc)
    checa_igual((m.largura, m.layout_fixo, sum(_larguras(tab))), (("pct", 5000), False, 9026),
                "janela: 100%, layout automatico, a grade ocupa o corpo")
    checa(_larguras(tab)[0] < _larguras(tab)[1] < _larguras(tab)[2], "as proporcoes das colunas continuam")
    checa_igual(tl.autoajustar(ed, "conteudo"), None, "ajustar ao conteudo")
    m = _modelo(qdoc)
    larg = _larguras(tab)
    checa_igual((m.largura, m.layout_fixo), (("auto", 0), False), "conteudo: largura automatica, layout automatico")
    checa(larg[0] < larg[1] < larg[2], f"o conteudo maior pede a coluna maior ({larg})")
    checa(sum(larg) <= 9026, f"cabe no corpo ({sum(larg)})")
    checa(all(w >= 216 for w in larg), "cada coluna tem pelo menos o acolchoamento")
    checa(tl.autoajustar(ed, "nada") is not None, "modo desconhecido: recusa")
    _confere_arquivo(qdoc, "autoajuste")

    # conteudo enorme: nao passa do corpo, e a maior palavra fica inteira
    texto = "palavra " * 200
    qdoc, tab, ed = _montar(_simples(1, 2, [4000, 4000], texto=lambda r, c: texto if c == 0 else "curto"))
    tl.autoajustar(ed, "conteudo")
    larg = _larguras(tab)
    checa_igual(sum(larg), 9026, f"conteudo que nao cabe: ocupa o corpo todo ({larg})")
    checa(larg[0] > 3 * larg[1], "e a coluna do texto longo leva o que sobra")
    # celula vazia: coluna estreita
    qdoc, tab, ed = _montar(_simples(2, 2, [4000, 4000], texto=lambda r, c: "" if c == 0 else "texto"))
    tl.autoajustar(ed, "conteudo")
    larg = _larguras(tab)
    checa(larg[0] <= 300, f"coluna vazia: so' o acolchoamento ({larg})")

    # distribuir colunas
    qdoc, tab, ed = _montar(_simples(2, 4, [1000, 2000, 3000, 4001]))
    _selecionar(ed, tab, 0, 1, 0, 3)
    checa_igual(tl.distribuir_colunas(ed), None, "distribuir as colunas 2 a 4")
    larg = _larguras(tab)
    checa_igual(larg[0], 1000, "a coluna de fora nao mexeu")
    checa(max(larg[1:]) - min(larg[1:]) <= 1 and sum(larg[1:]) == 9001, f"as tres ficaram iguais ({larg})")
    _ir_para(ed, tab, 0, 0)
    checa_igual(tl.distribuir_colunas(ed), None, "cursor numa celula so': todas as colunas")
    larg = _larguras(tab)
    checa(max(larg) - min(larg) <= 1 and sum(larg) == 10001, f"todas iguais, mesma soma ({larg})")
    qdoc, tab, ed = _montar(_simples(2, 1))
    checa("uma coluna só" in (tl.distribuir_colunas(ed) or ""), "tabela de uma coluna: recusa")
    _confere_arquivo(qdoc, "distribuir colunas")

    # distribuir linhas: medido na tela (offscreen); a regra fica "pelo menos"
    modelo = _simples(3, 2, texto=lambda r, c: "\n".join(["linha"] * (1 + 3 * r)) if c == 0 else "x")
    modelo.linhas[0].celulas[0].blocos = [Paragrafo(runs=[Run("a")])]
    modelo.linhas[1].celulas[0].blocos = [Paragrafo(runs=[Run("a")]), Paragrafo(runs=[Run("b")]),
                                         Paragrafo(runs=[Run("c")]), Paragrafo(runs=[Run("d")])]
    qdoc, tab, ed = _montar(modelo)
    medidas = tl.alturas_medidas_tw(tab)
    checa(medidas is not None and len(medidas) == 3, f"as linhas foram medidas ({medidas})")
    checa(medidas[1] > medidas[0], "a linha com quatro paragrafos e' mais alta que a de um")
    checa_igual(tl.distribuir_linhas(ed), None, "distribuir as linhas")
    alturas = [l.altura_tw for l in _modelo(qdoc).linhas]
    checa(len(set(alturas)) == 1 and alturas[0] > 0, f"as tres linhas ficaram com a mesma altura ({alturas})")
    checa(abs(alturas[0] - sum(medidas) / 3) <= 1, f"a media do que tinham ({alturas[0]} x {sum(medidas) / 3:.0f})")
    checa(not any(l.altura_exata for l in _modelo(qdoc).linhas), "regra pelo menos")
    qdoc, tab, ed = _montar(_simples(1, 2))
    checa("uma linha só" in (tl.distribuir_linhas(ed) or ""), "tabela de uma linha: recusa")


# -- bordas e sombreamento ----------------------------------------------------------------------

def _bordas(tabela) -> dict:
    """(linha, coluna) -> lados com borda propria, do JSON da celula."""
    from editdoc.ponte_qt import para_qt
    saida = {}
    for r in range(tabela.rows()):
        for c in range(tabela.columns()):
            cel = tabela.cellAt(r, c)
            if (cel.row(), cel.column()) != (r, c):
                continue
            dado = para_qt.ler_json(cel.format(), para_qt.PROP_CELULA).get("bordas")
            if isinstance(dado, dict):
                saida[(r, c)] = {k: v["estilo"] for k, v in dado.items() if v}
    return saida


def testar_bordas_e_sombreamento() -> None:
    secao("bordas e sombreamento da selecao")
    from editdoc.edicao import tabelas_layout as tl
    from editdoc.formato_docx.nomes import q
    from editdoc.ponte_qt import para_qt
    from PySide6.QtGui import QBrush, QColor

    qdoc, tab, ed = _montar(_simples(3, 3))
    _selecionar(ed, tab, 0, 0, 1, 1)
    checa_igual(tl.aplicar_bordas(ed, "externas", "dupla", 12, "FF0000"), None, "bordas externas da selecao 2 x 2")
    b = _bordas(tab)
    checa_igual(b[(0, 0)], {"sup": "dupla", "esq": "dupla"}, "o canto de cima: so' os lados de fora")
    checa_igual(b[(1, 1)], {"inf": "dupla", "dir": "dupla"}, "o canto de baixo")
    checa_igual(b[(2, 0)], {"sup": "dupla"}, "a celula de fora, do outro lado da linha de baixo, recebe o mesmo")
    checa_igual(b[(0, 2)], {"esq": "dupla"}, "e a da direita")
    checa((1, 2) in b and b[(1, 2)] == {"esq": "dupla"}, "a da direita, linha 2")
    f = tab.cellAt(0, 0).format().toTableCellFormat()
    checa(f.topBorder() > 0 and f.topBorderBrush().color() == QColor("#FF0000"), "o Qt desenha vermelha")
    checa(f.rightBorder() == f.rightBorder() and tab.cellAt(0, 0).format().toTableCellFormat().rightBorderStyle()
          != f.topBorderStyle(), "o lado de dentro continua o da tabela")

    qdoc, tab, ed = _montar(_simples(3, 3))
    _selecionar(ed, tab, 0, 0, 2, 2)
    checa_igual(tl.aplicar_bordas(ed, "internas", "tracejada", 8), None, "bordas internas")
    b = _bordas(tab)
    checa_igual(b[(1, 1)], {k: "tracejada" for k in ("sup", "inf", "esq", "dir")}, "o centro: os quatro lados")
    checa_igual(b[(0, 0)], {"inf": "tracejada", "dir": "tracejada"}, "o canto: so' os de dentro")
    # o lado de uma celula e o da vizinha sempre dizem o mesmo
    for (r, c), lados in b.items():
        if "dir" in lados and (r, c + 1) in b:
            checa("esq" in b[(r, c + 1)], f"direita de ({r},{c}) = esquerda de ({r},{c + 1})")
    _ir_para(ed, tab, 1, 1)
    checa("internas" in (tl.aplicar_bordas(ed, "internas") or "") or tl.aplicar_bordas(ed, "internas") is not None,
          "internas numa celula so': recusa com motivo")
    checa_igual(tl.aplicar_bordas(ed, "superior", "simples", 18, "0000FF"), None, "borda superior da celula")
    checa_igual(_bordas(tab)[(1, 1)]["sup"], "simples", "a superior mudou")
    checa_igual(_bordas(tab)[(0, 1)]["inf"], "simples", "e a inferior da de cima tambem")
    _selecionar(ed, tab, 0, 0, 2, 2)
    checa_igual(tl.aplicar_bordas(ed, "nenhuma"), None, "sem borda")
    b = _bordas(tab)
    checa(all(set(v.values()) == {"nenhuma"} for v in b.values()) and len(b) == 9, "as nove, sem borda nenhuma")
    f = tab.cellAt(1, 1).format().toTableCellFormat()
    checa(f.topBorder() == 0 and f.leftBorder() == 0, "o Qt nao desenha nada")
    checa_igual(tl.aplicar_bordas(ed, "todas", "simples", 4), None, "todas")
    checa(all(len(v) == 4 and set(v.values()) == {"simples"} for v in _bordas(tab).values()), "quatro lados em todas")

    for ruim, trecho in ((("diagonal", "simples", 4, None), "onde"), (("todas", "ondulada", 4, None), "estilo"),
                         (("todas", "simples", 1, None), "espessura"), (("todas", "simples", 4, "azul"), "cor")):
        motivo = tl.aplicar_bordas(ed, ruim[0], *ruim[1:])
        checa(motivo is not None and trecho in motivo.lower(), f"recusa {ruim}: {motivo}")
    _confere_arquivo(qdoc, "bordas")
    doc, lido, partes = _roundtrip(qdoc)
    tc = _tbl(partes).findall(q("tr"))[0].findall(q("tc"))[0]
    nomes = [etree_local(x) for x in tc.find(q("tcPr")).find(q("tcBorders"))]
    checa_igual(nomes, ["top", "left", "bottom", "right"], "tcBorders na ordem do esquema")

    # sombreamento
    qdoc, tab, ed = _montar(_simples(3, 3))
    _selecionar(ed, tab, 1, 0, 2, 1)
    checa_igual(tl.sombrear(ed, "ffe699"), None, "sombrear 4 celulas")
    for r, c in ((1, 0), (1, 1), (2, 0), (2, 1)):
        f = tab.cellAt(r, c).format().toTableCellFormat()
        checa(f.background() == QBrush(QColor("#FFE699")), f"({r},{c}): fundo no Qt")
        checa_igual(para_qt.ler_json(f, para_qt.PROP_CELULA)["sombreamento_hex"], "FFE699", f"({r},{c}): no JSON")
    f = tab.cellAt(0, 0).format().toTableCellFormat()
    checa(not f.hasProperty(f.Property.BackgroundBrush), "a de fora ficou sem fundo")
    m = _modelo(qdoc)
    checa_igual([[c.sombreamento_hex for c in l.celulas] for l in m.linhas],
                [[None] * 3, ["FFE699", "FFE699", None], ["FFE699", "FFE699", None]], "modelo: shd")
    _confere_arquivo(qdoc, "sombreamento")
    _ir_para(ed, tab, 1, 1)
    checa_igual(tl.sombrear(ed, None), None, "tirar o sombreamento de uma celula")
    f = tab.cellAt(1, 1).format().toTableCellFormat()
    checa(not f.hasProperty(f.Property.BackgroundBrush), "sem fundo no Qt")
    checa_igual(_modelo(qdoc).linhas[1].celulas[1].sombreamento_hex, None, "e no modelo")
    checa("inválida" in (tl.sombrear(ed, "xyz") or ""), "cor invalida: recusa")
    # celula mesclada: a faixa toca a celula que comeca fora
    qdoc, tab, ed = _montar(_simples(3, 3))
    from editdoc.edicao import tabelas
    _selecionar(ed, tab, 0, 0, 1, 0)
    tabelas.mesclar_celulas(ed)
    _ir_para(ed, tab, 1, 0)
    tl.sombrear(ed, "00FF00")
    checa_igual(_modelo(qdoc).linhas[0].celulas[0].sombreamento_hex, "00FF00",
                "cursor na parte de baixo da mesclada: sombreia a celula inteira")


# -- ordenar -----------------------------------------------------------------------------------

#: Marca de cada linha original no sorteio (sem digito, para nao virar numero).
_SUFIXO = ["~" + letra for letra in "abcdefghijk"]


def testar_ordenar() -> None:
    secao("ordenar: texto, numero, sentido, cabecalho, selecao, estabilidade, formato")
    from editdoc.edicao import tabelas, tabelas_layout as tl
    from editdoc.ponte_qt import para_qt

    nomes = ["Zeca", "água", "Bia", "Ana", "ana", "Édson"]
    nums = ["10", "9", "1.250,5", "-3", "", "R$ 7,25"]
    modelo = _simples(7, 2, texto=lambda r, c: ("Nome", "Valor")[c] if r == 0 else
                      (nomes, nums)[c][r - 1])
    qdoc, tab, ed = _montar(modelo)
    checa_igual(tl.problema_de_ordenar(ed, 0, "texto", True), None, "tabela sem mescla: pode")
    checa_igual(tl.ordenar(ed, 0, "texto", True, cabecalho=True), None, "texto crescente com cabecalho")
    checa_igual(_coluna(tab, 0), ["Nome", "água", "Ana", "ana", "Bia", "Édson", "Zeca"],
                "sem acento e sem caixa; iguais ficam na ordem de antes (Ana antes de ana)")
    checa_igual(_coluna(tab, 1), ["Valor", "9", "-3", "", "1.250,5", "R$|7,25", "10"],
                "a outra coluna anda junto, linha por linha")
    tl.ordenar(ed, 0, "texto", False, cabecalho=True)
    checa_igual(_coluna(tab, 0), ["Nome", "Zeca", "Édson", "Bia", "Ana", "ana", "água"],
                "decrescente (os iguais continuam na ordem de antes)")
    tl.ordenar(ed, 1, "numero", True, cabecalho=True)
    checa_igual(_coluna(tab, 1), ["Valor", "", "-3", "9", "R$|7,25", "10", "1.250,5"][:1] + ["", "-3", "R$|7,25", "9", "10", "1.250,5"],
                "numero crescente: sem numero primeiro, depois -3, 7,25, 9, 10, 1250,5")
    tl.ordenar(ed, 1, "numero", False, cabecalho=True)
    checa_igual(_coluna(tab, 1)[1:], ["1.250,5", "10", "9", "R$|7,25", "-3", ""], "numero decrescente")
    checa_igual(_texto(tab, 0, 0) + _texto(tab, 0, 1), "NomeValor", "o cabecalho nao saiu do lugar")
    # sem cabecalho a primeira linha entra
    tl.ordenar(ed, 0, "texto", True, cabecalho=False)
    checa_igual(_texto(tab, 0, 0), "água", "sem cabecalho: 'Nome' foi para o meio")
    checa_igual(_coluna(tab, 0)[-1], "Zeca", "e Zeca e' o ultimo")
    _confere_arquivo(qdoc, "ordenar")

    # so' a selecao
    qdoc, tab, ed = _montar(_simples(5, 1, texto=lambda r, c: "edcba"[r]))
    _selecionar(ed, tab, 1, 0, 3, 0)
    checa_igual(tl.ordenar(ed, 0, "texto", True, so_selecao=True), None, "ordenar so' as linhas 2 a 4")
    checa_igual(_coluna(tab, 0), ["e", "b", "c", "d", "a"], "as de fora ficaram")
    # o cabecalho repetido (tblHeader) tambem fica fora
    qdoc, tab, ed = _montar(_simples(4, 1, texto=lambda r, c: "dcba"[r]))
    tl.definir_cabecalho(ed, True)
    tl.ordenar(ed, 0, "texto", True)
    checa_igual(_coluna(tab, 0), ["d", "a", "b", "c"], "a linha de cabecalho que repete fica no alto")

    # formato anda com a linha: fundo, borda e paragrafos; altura e extras da linha ficam
    modelo = _simples(3, 2, texto=lambda r, c: "cba"[r] if c == 0 else f"v{r}")
    modelo.linhas[0].celulas[0].sombreamento_hex = "FF0000"
    modelo.linhas[0].celulas[0].blocos = [Paragrafo(runs=[Run("c", negrito=True)]),
                                         Paragrafo(runs=[Run("c2")], alinhamento="centro")]
    modelo.linhas[2].celulas[0].bordas = BordasCelula(sup=Borda("dupla", 8, "00FF00"))
    modelo.linhas[0].altura_tw = 900
    modelo.linhas[1].altura_tw = 400
    modelo.linhas[1].altura_exata = True
    qdoc, tab, ed = _montar(modelo)
    checa_igual(tl.ordenar(ed, 0, "texto", True), None, "ordenar com formato")
    m = _modelo(qdoc)
    checa_igual([l.celulas[0].blocos[0].runs[0].texto for l in m.linhas], ["a", "b", "c"], "ordem")
    checa_igual([l.celulas[0].sombreamento_hex for l in m.linhas], [None, None, "FF0000"],
                "o fundo foi com a linha")
    checa(m.linhas[0].celulas[0].bordas is not None and m.linhas[0].celulas[0].bordas.sup.estilo == "dupla",
          "a borda propria foi com a linha")
    ultima = m.linhas[2].celulas[0].blocos
    checa(len(ultima) == 2 and ultima[0].runs[0].negrito and ultima[1].alinhamento == "centro",
          "os dois paragrafos da celula, o negrito e o alinhamento foram juntos")
    checa_igual([(l.altura_tw, l.altura_exata) for l in m.linhas], [(900, False), (400, True), (None, False)],
                "a altura fica na posicao da linha, nao anda")
    checa_igual([l.celulas[1].blocos[0].runs[0].texto for l in m.linhas], ["v2", "v1", "v0"], "a coluna 2 foi junto")
    _confere_arquivo(qdoc, "ordenar com formato")

    # recusas
    qdoc, tab, ed = _montar(_simples(4, 3))
    _selecionar(ed, tab, 1, 0, 2, 0)
    tabelas.mesclar_celulas(ed)
    antes = [_coluna(tab, c) for c in range(3)]
    motivo = tl.ordenar(ed, 1, "texto")
    checa(motivo is not None and "mescladas na vertical" in motivo, f"mescla vertical: recusa ({motivo})")
    checa_igual([_coluna(tab, c) for c in range(3)], antes, "a recusa nao mexeu em nada")
    qdoc, tab, ed = _montar(_simples(4, 3))
    _selecionar(ed, tab, 2, 0, 2, 1)
    tabelas.mesclar_celulas(ed)
    motivo = tl.ordenar(ed, 2, "texto")
    checa(motivo is not None and "na horizontal" in motivo, f"mescla horizontal: recusa ({motivo})")
    # a mescla no cabecalho (fora das linhas ordenadas) nao atrapalha
    qdoc, tab, ed = _montar(_simples(4, 3, texto=lambda r, c: "dcba"[r]))
    _selecionar(ed, tab, 0, 0, 0, 1)
    tabelas.mesclar_celulas(ed)
    checa_igual(tl.ordenar(ed, 2, "texto", cabecalho=True), None, "mescla so' no cabecalho: ordena")
    checa_igual(_coluna(tab, 2), ["d", "a", "b", "c"], "ordenou sem mexer no cabecalho")
    qdoc, tab, ed = _montar(_simples(1, 2))
    checa("menos de duas" in (tl.ordenar(ed, 0) or ""), "uma linha so': recusa")
    qdoc, tab, ed = _montar(_simples(3, 2))
    checa("não existe" in (tl.ordenar(ed, 5) or ""), "coluna que nao existe: recusa")
    checa("número" in (tl.ordenar(ed, 0, "data") or ""), "tipo desconhecido: recusa")
    # linha com revisao pendente
    qdoc, tab, ed = _montar(_simples(3, 2))
    celula = tab.cellAt(1, 0)
    dado = para_qt.ler_json(celula.format(), para_qt.PROP_CELULA)
    dado["extras_linha"] = '<w:trPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:ins w:author="x" w:date="2026-01-01T00:00:00Z"/></w:trPr>'
    fmt = celula.format().toTableCellFormat()
    fmt.setProperty(para_qt.PROP_CELULA, __import__("json").dumps(dado))
    celula.setFormat(fmt)
    checa("pendentes" in (tl.ordenar(ed, 0) or ""), "linha inserida com controle de alteracoes: recusa")

    # estabilidade num sorteio: o resultado e' o do sorted do Python no modelo
    rng = random.Random(7)
    defeitos, feitos = [], 0
    for caso in range(60):
        n_l, n_c = rng.randint(2, 8), rng.randint(1, 4)
        textos = [[rng.choice(["a", "A", "b", "B", "á", "10", "9", "2,5", "", "z1", "z", "x 3"])
                   for _c in range(n_c)] for _r in range(n_l)]
        # cada celula carrega a posicao original, para provar que a linha andou inteira
        modelo = _simples(n_l, n_c, texto=lambda r, c: textos[r][c] + _SUFIXO[r])
        col = rng.randrange(n_c)
        tipo = rng.choice(["texto", "numero"])
        cres = rng.random() < 0.5
        cab = rng.random() < 0.5
        qdoc, tab, ed = _montar(modelo)
        motivo = tl.ordenar(ed, col, tipo, cres, cabecalho=cab)
        if n_l - (1 if cab else 0) < 2:
            if motivo is None:
                defeitos.append(f"caso {caso}: devia recusar")
            continue
        if motivo is not None:
            defeitos.append(f"caso {caso}: recusou ({motivo})")
            continue
        feitos += 1
        inicio = 1 if cab else 0
        if tipo == "numero":
            def chave(r):
                n = tl.numero_do_texto(textos[r][col])
                return (0, 0.0) if n is None else (1, n)
        else:
            def chave(r):
                return tl._chave_de_texto(textos[r][col] + _SUFIXO[r])
        esperado = list(range(inicio)) + sorted(range(inicio, n_l), key=chave, reverse=not cres)
        obtido = [[_texto(tab, r, c).replace("|", " ") for c in range(n_c)] for r in range(n_l)]
        previsto = [[textos[o][c] + _SUFIXO[o] for c in range(n_c)] for o in esperado]
        if obtido != previsto:
            defeitos.append(f"caso {caso} ({tipo}, col {col}, cres {cres}, cab {cab}): {obtido} != {previsto}")
            continue
        if caso % 4 == 0:
            doc, lido, partes = _roundtrip(qdoc)
            if normalizar(doc).paragrafos != normalizar(lido).paragrafos or ordem.validar(partes):
                defeitos.append(f"caso {caso}: o arquivo gravado nao volta igual ou nao valida")
    for d in defeitos[:8]:
        checa(False, d)
    checa(not defeitos, f"{feitos} ordenacoes sorteadas iguais a do modelo (estavel)")
    checa(feitos >= 40, f"o sorteio exercitou pelo menos 40 ordenacoes ({feitos})")


# -- desfazer ----------------------------------------------------------------------------------

def testar_desfazer() -> None:
    secao("desfazer e refazer: cada comando e' um passo so'")
    from editdoc.edicao import tabelas, tabelas_layout as tl
    from editdoc.interface.painel_documento import PainelDocumento
    from editdoc.ponte_qt import de_qt

    painel = PainelDocumento("Calibri", 11)
    painel.resize(1000, 800)
    painel.show()
    drenar_eventos(2)
    painel.setFocus()
    tab = tabelas.inserir_tabela(painel, 4, 3)
    for r in range(4):
        for c in range(3):
            tab.cellAt(r, c).firstCursorPosition().insertText("dcba"[r] + str(c))
    painel.document().setModified(False)

    def foto():
        return repr(de_qt.extrair(painel.document()).paragrafos[0]) + repr(tab.format().headerRowCount())

    def ir(r, c):
        painel.setTextCursor(tab.cellAt(r, c).firstCursorPosition())

    def selecionar(r0, c0, r1, c1):
        _selecionar(painel, tab, r0, c0, r1, c1)

    comandos = [
        ("propriedades", lambda: tl.aplicar_propriedades(painel, {
            "largura": ("dxa", 6000), "alinhamento": "direita", "recuo_tw": 300, "margens_tw": (10, 20, 30, 40),
            "titulo": "t", "descricao": "d", "altura": ("minima", 600), "nao_partir": True, "cabecalho": True})),
        ("autoajuste conteudo", lambda: tl.autoajustar(painel, "conteudo")),
        ("autoajuste janela", lambda: tl.autoajustar(painel, "janela")),
        ("distribuir colunas", lambda: (ir(0, 0), tl.distribuir_colunas(painel))[1]),
        ("distribuir linhas", lambda: (ir(0, 0), tl.distribuir_linhas(painel))[1]),
        ("cabecalho", lambda: (ir(1, 0), tl.definir_cabecalho(painel, True))[1]),
        ("bordas", lambda: (selecionar(0, 0, 1, 1), tl.aplicar_bordas(painel, "todas", "dupla", 12, "FF0000"))[1]),
        ("sombreamento", lambda: (selecionar(0, 0, 1, 1), tl.sombrear(painel, "ABCDEF"))[1]),
        ("ordenar", lambda: (ir(0, 0), tl.ordenar(painel, 0, "texto", True))[1]),
    ]
    for rotulo, comando in comandos:
        antes = foto()
        checa_igual(comando(), None, f"{rotulo}: executa")
        depois = foto()
        checa(depois != antes, f"{rotulo}: a tabela mudou")
        painel.undo()
        checa_igual(foto(), antes, f"{rotulo}: um desfazer devolve tudo")
        painel.redo()
        checa_igual(foto(), depois, f"{rotulo}: refazer repete")
    painel.document().setModified(False)
    painel.close()


# -- dialogos -----------------------------------------------------------------------------------

def testar_dialogos() -> None:
    secao("dialogos: so' o que o usuario mudou volta; valores quebrados nao viram mudanca")
    from editdoc.edicao import tabelas_layout as tl
    from editdoc.interface.dialogo_tabela import (DialogoBorda, DialogoOrdenar,
                                                  DialogoPropriedadesTabela)

    modelo = _simples(3, 3, [2000, 2500, 3000])
    modelo.recuo_tw = 401
    modelo.margens_celula_tw = (13, 107, 29, 111)
    modelo.linhas[1].altura_tw = 777
    qdoc, tab, ed = _montar(modelo)
    tl.aplicar_propriedades(ed, {"titulo": "Título", "descricao": "Uma\nDescrição"})
    _ir_para(ed, tab, 1, 1)
    atual = tl.propriedades_atuais(ed)
    d = DialogoPropriedadesTabela(None, atual)
    checa_igual(d.mudancas(), {}, "sem tocar em nada: nenhuma mudanca (os cm arredondam, o arredondamento nao conta)")
    checa_igual((d.titulo.text(), d.descricao.toPlainText()), ("Título", "Uma\nDescrição"), "o texto alternativo aparece")
    checa(d.abas.count() == 4, "quatro abas: Tabela, Linha, Coluna e Texto alternativo")
    checa(not d.largura.isEnabled(), "largura automatica: o valor fica desabilitado")
    d.largura_tipo.setCurrentIndex(d.largura_tipo.findData("pct"))
    checa(d.largura.isEnabled() and d.largura.suffix() == " %", "percentual: o valor liga, em %")
    d.largura.setValue(60)
    d.alinhamento.setCurrentIndex(d.alinhamento.findData("direita"))
    d.recuo.setValue(1.0)
    d.margens["esquerda"].setValue(0.5)
    d.altura_regra.setCurrentIndex(d.altura_regra.findData("exata"))
    d.altura.setValue(2.0)
    d.quebrar.setChecked(False)
    d.cabecalho.setChecked(True)
    d.coluna.setValue(5.0)
    d.titulo.setText("Outro")
    m = d.mudancas()
    checa_igual(m["largura"], ("pct", 3000), "60% = 3000 (50 avos de %)")
    checa_igual((m["alinhamento"], m["nao_partir"], m["cabecalho"], m["titulo"]),
                ("direita", True, True, "Outro"), "alinhamento, cantSplit, cabecalho e titulo")
    checa_igual(m["altura"], ("exata", round(2.0 * 1440 / 2.54)), "altura exata em twips")
    checa_igual(m["recuo_tw"], round(1440 / 2.54), "recuo em twips")
    checa_igual(m["margens_tw"], (13, round(0.5 * 1440 / 2.54), 29, 111),
                "so' a margem tocada muda; as outras voltam como vieram (13, 29, 111)")
    checa("descricao" not in m, "a descricao nao mudou")
    # o que o dialogo devolve passa pelo comando sem recusa
    checa_igual(tl.aplicar_propriedades(ed, m), None, "as mudancas do dialogo sao aplicaveis")
    d2 = DialogoPropriedadesTabela(None, tl.propriedades_atuais(ed))
    checa_igual(d2.mudancas(), {}, "reabrir o dialogo logo depois: nada mudou")
    d2.largura_tipo.setCurrentIndex(d2.largura_tipo.findData("dxa"))
    checa(d2.largura.suffix() == " cm", "trocar para centimetros troca a unidade")

    d = DialogoOrdenar(None, 4, 2, True, True)
    checa_igual(d.escolha(), (2, "texto", True, True, True), "ordenar: padrao do cursor, texto, crescente, com cabecalho e selecao")
    d.decrescente.setChecked(True)
    d.tipo.setCurrentIndex(d.tipo.findData("numero"))
    d.selecao.setChecked(False)
    checa_igual(d.escolha(), (2, "numero", False, True, False), "ordenar: as escolhas")
    checa_igual(DialogoOrdenar(None, 2, 9, False, False).escolha()[0], 1, "coluna fora da tabela vira a ultima")

    d = DialogoBorda(None)
    checa_igual(d.escolha(), ("todas", "simples", 4, None), "borda: padrao todas, simples, 1/2 pt, cor automatica")
    DialogoBorda.escolher = staticmethod(lambda atual, pai: __import__("PySide6.QtGui", fromlist=["QColor"]).QColor("#0A0B0C"))
    d.automatica.setChecked(False)
    d.cor.click()
    d.onde.setCurrentIndex(d.onde.findData("inferior"))
    d.espessura.setCurrentIndex(d.espessura.findData(18))
    checa_igual(d.escolha(), ("inferior", "simples", 18, "0A0B0C"), "borda: a cor escolhida")


# -- janela --------------------------------------------------------------------------------------

def testar_janela() -> None:
    secao("janela: aba contextual, comandos, dialogos trocados por registros, aviso na recusa")
    from PySide6.QtCore import QEvent, QPoint
    from PySide6.QtGui import QContextMenuEvent

    from editdoc import configuracao
    from editdoc.edicao import tabelas, tabelas_layout as tl
    from editdoc.interface import dialogos_modais
    from editdoc.interface.faixa import ABA_TABELA
    from editdoc.interface.janela_principal import JanelaPrincipal

    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.show()
    drenar_eventos()
    c = janela.comandos
    faixa = janela.faixa
    painel = janela.painel
    checa(ABA_TABELA not in faixa.abas_visiveis(), "fora da tabela a aba Layout da Tabela nao aparece")
    for id_ in ("propriedades_tabela", "ordenar_tabela", "distribuir_colunas", "distribuir_linhas",
                "autoajuste_conteudo", "repetir_cabecalho", "bordas_todas", "sombreamento_cor"):
        checa(not c.acao(id_).isEnabled(), f"fora da tabela, {id_} fica desabilitado")
    tabelas.inserir_tabela(painel, 3, 2)
    for r in range(3):
        for k in range(2):
            painel.textCursor().currentTable().cellAt(r, k).firstCursorPosition().insertText("cba"[r] + str(k))
    drenar_eventos()
    tab = painel.textCursor().currentTable()
    checa(ABA_TABELA in faixa.abas_visiveis(), "com o cursor na tabela a aba aparece")
    for id_ in ("propriedades_tabela", "ordenar_tabela", "distribuir_colunas", "distribuir_linhas",
                "autoajuste_conteudo", "autoajuste_janela", "autoajuste_fixa", "repetir_cabecalho",
                "bordas_todas", "bordas_nenhuma", "sombreamento_cor", "sombreamento_nenhum"):
        checa(c.acao(id_).isEnabled(), f"na tabela, {id_} fica habilitado")
    checa("Propriedades da tabela" in c.acao("propriedades_tabela").text(), "texto do comando em portugues")

    # os grupos da aba: os comandos que ja' existiam e os novos
    ids = faixa.comandos_da_aba(ABA_TABELA)
    for id_ in ("inserir_linha_acima", "inserir_linha_abaixo", "inserir_coluna_esquerda",
                "inserir_coluna_direita", "excluir_linha", "excluir_coluna", "mesclar_celulas",
                "dividir_celula", "repetir_cabecalho", "propriedades_tabela", "ordenar_tabela",
                "distribuir_colunas", "distribuir_linhas", "excluir_tabela", "autoajuste_conteudo",
                "bordas_todas", "sombreamento_cor"):
        checa(id_ in ids, f"a aba oferece {id_}")
    checa_igual(faixa.grupos_da_aba(ABA_TABELA)[:3], ["Tabela", "Linhas e Colunas", "Mesclar"],
                "os grupos vem na ordem do Word")

    # acessibilidade e dica de tecla da aba contextual
    from PySide6.QtWidgets import QToolButton
    from editdoc.interface.dicas_teclas import LETRAS_DAS_ABAS
    botoes = faixa._tabela.findChildren(QToolButton)
    checa(len(botoes) > 15, "a aba tem botoes")
    checa(all(b.accessibleName().strip() for b in botoes), "todo botao da aba tem nome acessivel")
    checa(LETRAS_DAS_ABAS.get(ABA_TABELA) == "T", "a aba tem letra de dica de tecla")
    checa(len(set(LETRAS_DAS_ABAS.values())) == len(LETRAS_DAS_ABAS), "letras das abas sem repeticao")

    # repetir linha de cabecalho: comando marcavel que reflete a linha do cursor
    checa(not c.acao("repetir_cabecalho").isChecked(), "a linha 1 ainda nao repete")
    painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    c.acao("repetir_cabecalho").trigger()
    drenar_eventos()
    checa_igual(tab.format().headerRowCount(), 1, "o comando repete a linha 1")
    checa(c.acao("repetir_cabecalho").isChecked(), "e o botao fica marcado")
    painel.setTextCursor(tab.cellAt(2, 0).firstCursorPosition())
    drenar_eventos()
    checa(not c.acao("repetir_cabecalho").isChecked(), "numa linha que nao repete, desmarcado")
    painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    c.acao("repetir_cabecalho").trigger()
    checa_igual(tab.format().headerRowCount(), 0, "disparar de novo desliga")

    # comandos diretos, com um desfazer
    painel.document().setModified(False)
    larg_antes = _larguras(tab)
    painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    c.acao("autoajuste_janela").trigger()
    drenar_eventos()
    checa(sum(_larguras(tab)) == painel.configuracao_pagina().corpo_largura_tw(),
          "autoajuste a janela pelo comando: a grade ocupa o corpo")
    painel.undo()
    checa_igual(_larguras(tab), larg_antes, "um desfazer devolve a grade")
    c.acao("distribuir_colunas").trigger()
    drenar_eventos()
    larg = _larguras(tab)
    checa(abs(larg[0] - larg[1]) <= 1, "distribuir colunas pelo comando")
    painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    c.acao("sombreamento_amarelo").trigger()
    checa_igual(de_qt_modelo(painel).linhas[0].celulas[0].sombreamento_hex, "FFF2CC",
                "sombreamento rapido pelo comando")
    c.acao("sombreamento_nenhum").trigger()
    checa_igual(de_qt_modelo(painel).linhas[0].celulas[0].sombreamento_hex, None, "sem sombreamento")
    c.acao("bordas_todas").trigger()
    drenar_eventos()
    checa(_bordas(tab).get((0, 0)) == {"sup": "simples", "inf": "simples", "esq": "simples", "dir": "simples"},
          "bordas todas pelo comando: simples, os quatro lados")
    # a recusa de um comando direto vai para a barra de estado
    mensagens = []
    painel.mensagem.connect(mensagens.append)
    _ir_para(painel, tab, 0, 0)
    painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    _selecionar(painel, tab, 0, 0, 2, 1)
    c.acao("repetir_cabecalho").trigger()
    drenar_eventos()
    checa(any("fora do cabeçalho" in m for m in mensagens), f"cabecalho em todas as linhas: a recusa vai para a barra ({mensagens})")
    painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())

    # propriedades: o dialogo (registro) recebe o estado e devolve as mudancas
    pedidos = []
    original = dialogos_modais.pedir_propriedades_tabela

    def falso(pai, atual):
        pedidos.append(atual)
        return {"alinhamento": "centro", "largura": ("pct", 5000), "descricao": "Tabela de teste",
                "altura": ("minima", 500)}

    try:
        dialogos_modais.pedir_propriedades_tabela = falso
        c.acao("propriedades_tabela").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_propriedades_tabela = original
    checa(len(pedidos) == 1 and pedidos[0].alinhamento == "esquerda", "o dialogo abre com o estado da tabela")
    m = de_qt_modelo(painel)
    checa_igual((m.alinhamento, m.largura), ("centro", ("pct", 5000)), "as mudancas do dialogo foram aplicadas")
    painel.undo()
    checa(de_qt_modelo(painel).alinhamento is None, "um desfazer desfaz o dialogo todo")
    avisos = []
    original_aviso = dialogos_modais.avisar
    try:
        dialogos_modais.pedir_propriedades_tabela = lambda *a: {"largura": ("dxa", 200)}
        dialogos_modais.avisar = lambda pai, titulo, texto: avisos.append((titulo, texto))
        c.acao("propriedades_tabela").trigger()
        dialogos_modais.pedir_propriedades_tabela = lambda *a: None
        c.acao("propriedades_tabela").trigger()
    finally:
        dialogos_modais.pedir_propriedades_tabela = original
        dialogos_modais.avisar = original_aviso
    checa(len(avisos) == 1 and avisos[0][0] == "Propriedades da tabela" and "estreita" in avisos[0][1],
          f"a recusa do dialogo vira aviso; cancelar nao muda nada ({avisos})")
    checa(de_qt_modelo(painel).alinhamento is None, "cancelar nao muda nada")

    # ordenar: o dialogo recebe colunas, coluna do cursor e cabecalho; aplica; a recusa vira aviso
    pedidos.clear()
    avisos.clear()
    original_ord = dialogos_modais.pedir_ordenar
    try:
        dialogos_modais.pedir_ordenar = lambda pai, colunas, coluna, cabecalho, selecao: (
            pedidos.append((colunas, coluna, cabecalho, selecao)) or (1, "texto", True, False, False))
        painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        c.acao("ordenar_tabela").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_ordenar = original_ord
    checa_igual(pedidos, [(2, 0, False, False)], "o dialogo de ordenar recebe colunas, coluna do cursor, cabecalho e selecao")
    checa_igual([_texto(tab, r, 1) for r in range(3)], ["a1", "b1", "c1"], "ordenou pela coluna 2, crescente")
    painel.undo()
    checa_igual([_texto(tab, r, 1) for r in range(3)], ["c1", "b1", "a1"], "um desfazer devolve a ordem")
    _selecionar(painel, tab, 0, 0, 1, 0)
    tabelas.mesclar_celulas(painel)
    try:
        dialogos_modais.pedir_ordenar = lambda *a: (1, "texto", True, False, False)
        dialogos_modais.avisar = lambda pai, titulo, texto: avisos.append((titulo, texto))
        c.acao("ordenar_tabela").trigger()
    finally:
        dialogos_modais.pedir_ordenar = original_ord
        dialogos_modais.avisar = original_aviso
    checa(len(avisos) == 1 and avisos[0][0] == "Ordenar" and "mescladas" in avisos[0][1],
          f"a recusa vira aviso com o motivo ({avisos})")
    painel.undo()

    # estilo da borda e cor do sombreamento: dialogos trocados por registros
    original_borda, original_cor = dialogos_modais.pedir_borda, dialogos_modais.pedir_cor
    try:
        dialogos_modais.pedir_borda = lambda pai: ("externas", "dupla", 12, "FF0000")
        dialogos_modais.pedir_cor = lambda pai, titulo, atual="FFFFFF": "123456"
        painel.setTextCursor(tab.cellAt(1, 1).firstCursorPosition())
        c.acao("bordas_dialogo").trigger()
        c.acao("sombreamento_cor").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_borda, dialogos_modais.pedir_cor = original_borda, original_cor
    celula = de_qt_modelo(painel).linhas[1].celulas[1]
    checa_igual((celula.bordas.sup.estilo, celula.bordas.sup.cor_hex, celula.sombreamento_hex),
                ("dupla", "FF0000", "123456"), "borda dupla vermelha e fundo escolhidos nos dialogos")

    # menu de contexto
    capturado = []
    original_menu = type(painel).exibir_menu
    type(painel).exibir_menu = staticmethod(lambda menu, ponto: capturado.append(
        [a.text() for a in menu.actions() if a.isEnabled()]))
    try:
        painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        ev = QContextMenuEvent(QContextMenuEvent.Reason.Keyboard, QPoint(10, 10), painel.mapToGlobal(QPoint(10, 10)))
        painel.contextMenuEvent(ev)
    finally:
        type(painel).exibir_menu = original_menu
    itens = capturado[0] if capturado else []
    checa(any("Propriedades da tabela" in t for t in itens), "o menu de contexto oferece Propriedades da tabela")
    checa(any("Ordenar" in t for t in itens), "e Ordenar")

    # saiu da tabela: a aba some e volta para a que estava
    faixa.abrir_aba(ABA_TABELA)
    drenar_eventos()
    checa_igual(faixa.aba_atual(), ABA_TABELA, "o usuario abre a aba contextual")
    painel.moveCursor(painel.textCursor().MoveOperation.Start)
    drenar_eventos()
    checa(painel.textCursor().currentTable() is None, "o cursor saiu da tabela")
    checa(ABA_TABELA not in faixa.abas_visiveis(), "a aba contextual some")
    checa(faixa.aba_atual() != ABA_TABELA, f"e a faixa volta para outra aba ({faixa.aba_atual()})")
    painel.document().setModified(False)
    janela.close()
    drenar_eventos()


def de_qt_modelo(painel) -> Tabela:
    from editdoc.ponte_qt import de_qt
    return de_qt.extrair(painel.document()).paragrafos[0]


def main() -> int:
    testar_puras()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    if not usar_fonte_windows(9):
        return pular("Segoe UI nao esta instalada")
    testar_largura_e_posicao()
    testar_margens_e_texto_alternativo()
    testar_linhas()
    testar_autoajuste_e_distribuir()
    testar_bordas_e_sombreamento()
    testar_ordenar()
    testar_desfazer()
    testar_dialogos()
    testar_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
