"""Dividir celulas (0.1.41): a celula (ou a selecao) em N colunas e M linhas, em qualquer tabela.

- planejador das colunas (puro): onde cai cada corte, quando usa a grade que ja' existe e
  quando recusa por coluna estreita demais;
- no Qt: dividir a celula comum em colunas, em linhas e nas duas; as outras linhas ganham
  gridSpan e as outras colunas ganham vMerge (rowSpan); o conteudo fica na primeira parte;
- celula mesclada: o padrao do dialogo desfaz a mescla; larguras diferentes tambem;
- selecao de varias celulas: mesclar antes, ou dividir cada uma;
- cabecalho, limites, exclusao rastreada, marcas de revisao que nao passam para as partes novas;
- um passo de desfazer e de refazer;
- fuzz: grades aleatorias com mesclas, celula e tamanho sorteados; a grade continua valida, as
  outras celulas guardam texto e largura, a celula vira N x M partes iguais, e o arquivo gravado
  volta igual (mesma grade na tela depois de reabrir) e passa no validador;
- janela: o comando abre o dialogo (trocado por um registro) e o menu de contexto o oferece.
"""

from __future__ import annotations

import random

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

QT = preparar_qt()

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo.documento import (Celula, Documento, Linha, Paragrafo, Run, Tabela,  # noqa: E402
                                      normalizar)


# -- ajudantes ------------------------------------------------------------------------------

def _texto(tabela, r: int, c: int) -> str:
    from PySide6.QtGui import QTextCursor
    cel = tabela.cellAt(r, c)
    cur = cel.firstCursorPosition()
    cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    return cur.selectedText().replace(" ", "|")


def _mestres(tabela) -> list[tuple[int, int, int, int]]:
    """(linha, coluna, linhas, colunas) de cada celula, em ordem de leitura."""
    saida = []
    for r in range(tabela.rows()):
        for c in range(tabela.columns()):
            x = tabela.cellAt(r, c)
            if (x.row(), x.column()) == (r, c):
                saida.append((r, c, x.rowSpan(), x.columnSpan()))
    return saida


def _grade_valida(tabela) -> str:
    """"" se as celulas ladrilham a grade sem buraco nem sobreposicao; senao o defeito."""
    dono = {}
    for r, c, rs, cs in _mestres(tabela):
        for rr in range(r, r + rs):
            for cc in range(c, c + cs):
                if (rr, cc) in dono:
                    return f"posicao {(rr, cc)} coberta por duas celulas"
                dono[(rr, cc)] = (r, c)
    for r in range(tabela.rows()):
        for c in range(tabela.columns()):
            x = tabela.cellAt(r, c)
            if dono.get((r, c)) != (x.row(), x.column()):
                return f"posicao {(r, c)}: o Qt diz {(x.row(), x.column())}, o ladrilho {dono.get((r, c))}"
    return ""


def _larguras(tabela) -> list[int]:
    from editdoc.edicao import tabelas
    return tabelas._larguras_tw(tabela)


def _extensao_x(larguras: list[int], c: int, cs: int) -> tuple[int, int]:
    return sum(larguras[:c]), sum(larguras[:c + cs])


class _EditorFalso:
    """So' o que os comandos de tabela usam do editor: o cursor e o documento."""

    def __init__(self, qdoc) -> None:
        from PySide6.QtGui import QTextCursor
        self._doc = qdoc
        self._cursor = QTextCursor(qdoc)

    def document(self):
        return self._doc

    def textCursor(self):  # noqa: N802
        from PySide6.QtGui import QTextCursor
        return QTextCursor(self._cursor)

    def setTextCursor(self, cursor) -> None:  # noqa: N802
        from PySide6.QtGui import QTextCursor
        self._cursor = QTextCursor(cursor)


def _montar(modelo: Tabela):
    """Documento do Qt so' com a tabela do modelo, e o editor falso com o cursor na 1a celula."""
    from PySide6.QtGui import QTextDocument

    from editdoc.ponte_qt import para_qt
    qdoc = QTextDocument()
    para_qt.preencher(qdoc, Documento(paragrafos=[modelo]))
    tabela = qdoc.rootFrame().childFrames()[0]
    editor = _EditorFalso(qdoc)
    editor.setTextCursor(tabela.cellAt(0, 0).firstCursorPosition())
    return qdoc, tabela, editor


def _simples(linhas: int, colunas: int, larguras: list[int] | None = None) -> Tabela:
    larguras = larguras or [2000] * colunas
    return Tabela(colunas_tw=list(larguras), layout_fixo=True, linhas=[
        Linha(celulas=[Celula(blocos=[Paragrafo(runs=[Run(f"{r}{c}")])]) for c in range(colunas)])
        for r in range(linhas)])


def _ir_para(editor, tabela, r: int, c: int) -> None:
    editor.setTextCursor(tabela.cellAt(r, c).firstCursorPosition())


def _selecionar(editor, tabela, r0: int, c0: int, r1: int, c1: int) -> None:
    from PySide6.QtGui import QTextCursor
    cur = tabela.cellAt(r0, c0).firstCursorPosition()
    cur.setPosition(tabela.cellAt(r1, c1).lastCursorPosition().position(),
                    QTextCursor.MoveMode.KeepAnchor)
    editor.setTextCursor(cur)


def _roundtrip(qdoc):
    """Qt -> modelo -> .docx -> modelo. Devolve (modelo da tela, modelo lido, partes do .docx)."""
    from editdoc.ponte_qt import de_qt
    doc = de_qt.extrair(qdoc)
    dados = fx.bytes_de(doc)
    lido, _avisos = ler(dados)
    return doc, lido, fx.partes_de(dados)


# -- planejador ------------------------------------------------------------------------------

def testar_planejador() -> None:
    secao("planejador das colunas: cortes iguais, grade que ja' existe, coluna estreita")
    from editdoc.edicao.tabelas import COLUNA_MINIMA_TW, planejar_colunas

    checa_igual(planejar_colunas([3000], 1), ([], [], [3000]), "1 coluna: nada a fazer")
    checa_igual(planejar_colunas([3000], 2), ([(0, 1500, 1500)], [1], [1500, 1500]),
                "celula de uma coluna em 2: uma coluna nova da grade, ao meio")
    passos, cortes, w = planejar_colunas([3000], 3)
    checa_igual((len(passos), cortes, sum(w)), (2, [1, 2], 3000), "em 3: duas colunas novas")
    checa(all(abs(x - 1000) <= 1 for x in w), f"em 3: partes iguais ({w})")
    checa_igual(planejar_colunas([1000, 2000, 500], 3), ([], [1, 2], [1000, 2000, 500]),
                "celula mesclada de 3 colunas em 3: usa a grade que ja' existe (desfaz a mescla)")
    checa_igual(planejar_colunas([1000, 1000], 2), ([], [1], [1000, 1000]),
                "celula mesclada de 2 colunas em 2: usa a grade")
    passos, cortes, w = planejar_colunas([1000, 1000, 1000, 1000], 2)
    checa_igual((passos, cortes), ([], [2]), "4 colunas iguais em 2: o corte cai na grade, sem coluna nova")
    passos, cortes, w = planejar_colunas([1500, 1500], 4)
    checa_igual((len(passos), sum(w), len(cortes)), (2, 3000, 3),
                "2 colunas iguais em 4: so' as duas que faltam sao criadas")
    checa_igual(planejar_colunas([3000, 1000], 2), ([], [1], [3000, 1000]),
                "mesclada de 2 colunas desiguais em 2: usa a grade, nao o meio")
    passos, cortes, w = planejar_colunas([5000, 1000, 1000], 2)
    checa(passos and passos[0] == (0, 3500, 1500) and sum(w) == 7000 and cortes == [1],
          f"larguras diferentes: o corte cai a 3500 (dentro da 1a coluna): {passos} {w}")
    checa_igual(planejar_colunas([2010, 1990], 2), ([], [1], [2010, 1990]),
                "grade a 10 twips do ponto ideal: usa a grade")
    checa(planejar_colunas([COLUNA_MINIMA_TW * 2 - 1], 2) is None,
          "coluna que ficaria abaixo do minimo: recusa")
    checa(planejar_colunas([COLUNA_MINIMA_TW * 2], 2) is not None, "no minimo exato: aceita")
    checa(planejar_colunas([], 2) is None and planejar_colunas([100], 0) is None,
          "entradas sem sentido: recusa")
    for larguras, n in (([3000], 5), ([700, 900, 1300], 4), ([4000, 1000], 3), ([800] * 6, 4)):
        plano = planejar_colunas(larguras, n)
        if plano is None:
            continue
        passos, cortes, w = plano
        limites = [0, *cortes, len(w)]
        partes = [sum(w[limites[i]:limites[i + 1]]) for i in range(n)]
        checa(len(set(cortes)) == n - 1 and sum(w) == sum(larguras) and len(partes) == n,
              f"{larguras} em {n}: {n - 1} cortes distintos e largura total igual ({partes})")


# -- no Qt -----------------------------------------------------------------------------------

def testar_celula_comum() -> None:
    secao("celula comum: colunas viram w:gridSpan nas outras linhas; linhas viram vMerge nas outras colunas")
    from editdoc.edicao import tabelas

    # 3 x 3, larguras 2000: divide a do meio (1, 1) em 2 colunas
    qdoc, tab, ed = _montar(_simples(3, 3))
    _ir_para(ed, tab, 1, 1)
    checa(tabelas.pode_dividir(ed.textCursor()), "qualquer celula pode ser dividida")
    checa(tabelas.dividir_celulas(ed, 2, 1), "dividir em 2 colunas")
    checa_igual((tab.rows(), tab.columns()), (3, 4), "a grade ganha uma coluna")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa_igual(_larguras(tab), [2000, 1000, 1000, 2000], "a coluna da celula e' partida ao meio")
    checa_igual([(x.columnSpan()) for x in (tab.cellAt(0, 1), tab.cellAt(2, 1))], [2, 2],
                "as celulas de cima e de baixo atravessam o ponto novo: gridSpan 2")
    checa_igual((_texto(tab, 1, 1), _texto(tab, 1, 2)), ("11", ""),
                "o conteudo fica na primeira parte; a nova esta' vazia")
    checa_igual([_texto(tab, 0, 1), _texto(tab, 2, 1)], ["01", "21"], "o texto das outras linhas fica")
    checa_igual(tab.cellAt(1, 1).columnSpan(), 1, "a parte e' celula comum (1 coluna)")

    # em 3 linhas
    qdoc, tab, ed = _montar(_simples(3, 3))
    _ir_para(ed, tab, 1, 1)
    checa(tabelas.dividir_celulas(ed, 1, 3), "dividir em 3 linhas")
    checa_igual((tab.rows(), tab.columns()), (5, 3), "a grade ganha duas linhas")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa_igual([(tab.cellAt(1, c).rowSpan(), tab.cellAt(1, c).row()) for c in (0, 2)],
                [(3, 1), (3, 1)], "as outras colunas da linha ganham mescla vertical (vMerge)")
    checa_igual([tab.cellAt(r, 1).row() for r in (1, 2, 3)], [1, 2, 3], "tres partes na coluna dividida")
    checa_igual([_texto(tab, 1, 1), _texto(tab, 2, 1), _texto(tab, 3, 1)], ["11", "", ""],
                "o conteudo fica na primeira (de cima)")
    checa_igual([_texto(tab, 0, 1), _texto(tab, 4, 1)], ["01", "21"], "as linhas de fora ficam")
    checa_igual([_texto(tab, 1, 0), _texto(tab, 1, 2)], ["10", "12"], "o texto das celulas empurradas fica")

    # 2 colunas x 2 linhas, na ultima celula (borda da tabela)
    qdoc, tab, ed = _montar(_simples(2, 2, [3000, 1000]))
    _ir_para(ed, tab, 1, 1)
    checa(tabelas.dividir_celulas(ed, 2, 2), "dividir a ultima celula em 2 x 2")
    checa_igual((tab.rows(), tab.columns()), (3, 3), "grade 3 x 3")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa_igual(_larguras(tab), [3000, 500, 500], "a coluna estreita e' partida ao meio")
    checa_igual(sorted((r, c) for r, c, _a, _b in _mestres(tab)),
                [(0, 0), (0, 1), (1, 0), (1, 1), (1, 2), (2, 1), (2, 2)],
                "a celula de cima, que cobre as duas colunas novas, e as 4 partes")
    checa_igual((tab.cellAt(0, 1).columnSpan(), tab.cellAt(1, 0).rowSpan()), (2, 2),
                "a de cima alarga (gridSpan) e a da esquerda cresce (vMerge)")

    # dividir a celula unica de uma tabela 1 x 1 em 2 x 2
    qdoc, tab, ed = _montar(_simples(1, 1, [4000]))
    checa(tabelas.dividir_celulas(ed, 2, 2), "tabela de uma celula so': 2 x 2")
    checa_igual((tab.rows(), tab.columns(), len(_mestres(tab))), (2, 2, 4), "vira 2 x 2 celulas")
    checa_igual(_texto(tab, 0, 0), "00", "o texto fica na primeira")

    # n = m = 1 nao faz nada; limites
    qdoc, tab, ed = _montar(_simples(2, 2))
    antes = _mestres(tab)
    checa(not tabelas.dividir_celulas(ed, 1, 1), "1 x 1 nao divide")
    checa_igual(_mestres(tab), antes, "e nao mexe na tabela")
    checa(tabelas.problema_da_divisao(ed, 1, 1) is not None, "1 x 1: mensagem de motivo")
    checa(not tabelas.dividir_celulas(ed, 0, 2) and not tabelas.dividir_celulas(ed, 2, 0),
          "zero colunas ou linhas: recusa")
    checa(not tabelas.dividir_celulas(ed, tabelas.COLUNAS_MAXIMAS + 1, 1), "mais colunas que o limite: recusa")


def testar_celula_mesclada() -> None:
    secao("celula mesclada: o padrao do dialogo desfaz a mescla (larguras diferentes tambem)")
    from editdoc.edicao import tabelas

    qdoc, tab, ed = _montar(_simples(3, 3, [3000, 1000, 2000]))
    _selecionar(ed, tab, 0, 0, 1, 1)
    checa(tabelas.mesclar_celulas(ed), "mescla 2 x 2")
    checa_igual((tab.cellAt(0, 0).rowSpan(), tab.cellAt(0, 0).columnSpan()), (2, 2), "mesclada 2 x 2")
    _ir_para(ed, tab, 0, 0)
    checa_igual(tabelas.padrao_da_divisao(ed.textCursor()), (2, 2), "o padrao e' a propria grade da celula")
    checa(tabelas.dividir_celula(ed), "dividir com o padrao")
    checa_igual((tab.rows(), tab.columns(), len(_mestres(tab))), (3, 3, 9),
                "a mescla foi desfeita: sem coluna nem linha nova, mesmo com larguras diferentes")
    checa_igual(_larguras(tab), [3000, 1000, 2000], "as larguras ficam")
    checa_igual(_grade_valida(tab), "", "grade valida")

    # mesclada 1 x 3 dividida em 2: nova coluna da grade (corte no meio)
    qdoc, tab, ed = _montar(_simples(2, 3, [1000, 1000, 1000]))
    _selecionar(ed, tab, 0, 0, 0, 2)
    tabelas.mesclar_celulas(ed)
    _ir_para(ed, tab, 0, 0)
    checa(tabelas.dividir_celulas(ed, 2, 1), "mesclada de 3 colunas em 2")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa_igual(_larguras(tab), [1000, 500, 500, 1000], "o corte (1500) parte a coluna do meio")
    checa_igual([c for _r, c, _a, _b in _mestres(tab) if _r == 0], [0, 2], "duas partes, 2 + 2 colunas")

    # celula mesclada na vertical em 2 linhas: so' redistribui
    qdoc, tab, ed = _montar(_simples(4, 2))
    _selecionar(ed, tab, 0, 0, 2, 0)
    tabelas.mesclar_celulas(ed)
    _ir_para(ed, tab, 0, 0)
    checa(tabelas.dividir_celulas(ed, 1, 2), "mesclada de 3 linhas em 2 linhas")
    checa_igual(tab.rows(), 4, "nenhuma linha nova: 3 linhas ja' cabem 2 partes")
    checa_igual([(r, rs) for r, c, rs, _cs in _mestres(tab) if c == 0], [(0, 1), (1, 2), (3, 1)],
                "partes de 1 e 2 linhas (a coluna 0 continua com a de baixo)")
    checa_igual(_grade_valida(tab), "", "grade valida")


def testar_selecao() -> None:
    secao("selecao de varias celulas: mesclar antes (padrao) ou dividir cada uma")
    from editdoc.edicao import tabelas

    qdoc, tab, ed = _montar(_simples(3, 3))
    _selecionar(ed, tab, 0, 0, 1, 1)
    checa_igual(tabelas.padrao_da_divisao(ed.textCursor()), (2, 2), "selecao 2 x 2: padrao 2 x 2")
    checa(tabelas.dividir_celulas(ed, 3, 1, mesclar_antes=True), "mesclar antes e dividir em 3 colunas")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa(tab.cellAt(0, 0).columnSpan() >= 1 and _texto(tab, 0, 0) == "00 01|10 11",
          f"o conteudo das quatro celulas ficou na primeira ({_texto(tab, 0, 0)})")

    qdoc, tab, ed = _montar(_simples(3, 3))
    _selecionar(ed, tab, 0, 0, 1, 1)
    checa(tabelas.dividir_celulas(ed, 2, 1, mesclar_antes=False), "dividir cada celula da selecao em 2 colunas")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa_igual([_texto(tab, r, c) for r, c, _a, _b in _mestres(tab) if _texto(tab, r, c)],
                ["00", "01", "02", "10", "11", "12", "20", "21", "22"],
                "todo o texto fica, na ordem")
    checa_igual(tab.columns(), 5, "as duas colunas selecionadas viram 4 (e a 3a fica): 5 colunas")
    checa_igual(sum(_larguras(tab)), 6000, "a tabela nao muda de largura")
    checa_igual(len([1 for r, c, _a, _b in _mestres(tab) if r == 0]), 5, "a 1a linha tem 5 celulas")
    checa_igual(len([1 for r, c, _a, _b in _mestres(tab) if r == 2]), 3, "a 3a linha continua com 3 celulas")

    # coluna inteira selecionada, cada celula em 2 linhas
    qdoc, tab, ed = _montar(_simples(3, 2))
    _selecionar(ed, tab, 0, 0, 2, 0)
    checa(tabelas.dividir_celulas(ed, 1, 2, mesclar_antes=False), "cada celula da coluna em 2 linhas")
    checa_igual(_grade_valida(tab), "", "grade valida")
    checa_igual(tab.rows(), 6, "6 linhas")
    checa_igual([_texto(tab, r, 0) for r in range(6)], ["00", "", "10", "", "20", ""],
                "o texto de cada celula fica na primeira parte dela")
    checa_igual([(tab.cellAt(r, 1).row(), tab.cellAt(r, 1).rowSpan()) for r in (0, 2, 4)],
                [(0, 2), (2, 2), (4, 2)], "a outra coluna acompanha: cada celula cresce 2 linhas")


def testar_cabecalho_e_revisoes() -> None:
    secao("cabecalho, formato das partes, exclusao e marcas de revisao")
    import json

    from PySide6.QtGui import QBrush, QColor

    from editdoc.edicao import tabelas
    from editdoc.formato_docx import revisoes as fx_revisoes
    from editdoc.ponte_qt import para_qt

    # linha de cabecalho: a linha nova tambem repete no alto da pagina
    modelo = _simples(3, 2)
    modelo.linhas[0].cabecalho = True
    qdoc, tab, ed = _montar(modelo)
    checa_igual(tab.format().headerRowCount(), 1, "cabecalho de 1 linha")
    _ir_para(ed, tab, 0, 0)
    tabelas.dividir_celulas(ed, 1, 2)
    checa_igual(tab.format().headerRowCount(), 2, "dividir celula do cabecalho em linhas: cabecalho de 2 linhas")
    _ir_para(ed, tab, 2, 0)
    tabelas.dividir_celulas(ed, 1, 2)
    checa_igual(tab.format().headerRowCount(), 2, "dividir fora do cabecalho nao muda o cabecalho")

    # formato: fundo e alinhamento passam; altura da linha nova volta ao automatico
    modelo = _simples(2, 2)
    modelo.linhas[0].altura_tw = 700
    modelo.linhas[0].celulas[0].sombreamento_hex = "FFE699"
    modelo.linhas[0].celulas[0].alinhamento_vertical = "centro"
    qdoc, tab, ed = _montar(modelo)
    _ir_para(ed, tab, 0, 0)
    tabelas.dividir_celulas(ed, 2, 2)
    novas = [(r, c) for r, c, _a, _b in _mestres(tab) if (r, c) != (0, 0)]
    f = tab.cellAt(1, 0).format().toTableCellFormat()
    checa(f.background() == QBrush(QColor("#FFE699")), "o fundo passa para a parte nova")
    checa_igual(para_qt.ler_json(f, para_qt.PROP_CELULA).get("sombreamento_hex"), "FFE699",
                "o sombreamento vai no JSON (volta ao salvar)")
    dado_nova = para_qt.ler_json(tab.cellAt(1, 0).format(), para_qt.PROP_CELULA)
    dado_mesma = para_qt.ler_json(tab.cellAt(0, 1).format(), para_qt.PROP_CELULA)
    checa_igual((dado_nova.get("altura_tw"), dado_mesma.get("altura_tw")), (None, 700),
                "a linha nova tem altura automatica; a parte da mesma linha guarda a altura")
    checa_igual(len(novas), 6, "a tabela ficou com 7 celulas (a de cima alarga: 2 + 4 partes + 1)")

    # marcas de revisao da celula nao passam para a parte nova
    modelo = _simples(2, 2)
    marca = ('<w:tcPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
             '<w:cellIns w:author="Ana" w:date="2026-01-01T00:00:00Z"/><w:noWrap/></w:tcPr>')
    modelo.linhas[0].celulas[0].extras = fx_revisoes.canonico(_el(marca))
    qdoc, tab, ed = _montar(modelo)
    _ir_para(ed, tab, 0, 0)
    original = para_qt.ler_json(tab.cellAt(0, 0).format(), para_qt.PROP_CELULA).get("extras")
    checa(fx_revisoes.tem_revisao(original), "a celula de origem tem cellIns")
    tabelas.dividir_celulas(ed, 2, 1)
    nova = para_qt.ler_json(tab.cellAt(0, 1).format(), para_qt.PROP_CELULA).get("extras")
    checa(not fx_revisoes.tem_revisao(nova), "a parte nova nao herda o cellIns")
    checa(nova is not None and "noWrap" in nova, "mas herda o resto das propriedades (w:noWrap)")
    checa(fx_revisoes.tem_revisao(para_qt.ler_json(tab.cellAt(0, 0).format(), para_qt.PROP_CELULA).get("extras")),
          "a primeira parte (a celula original) guarda a marca")

    # celula excluida com controle de alteracoes: recusa, com motivo
    modelo = _simples(2, 2)
    qdoc, tab, ed = _montar(modelo)
    cel = tab.cellAt(0, 0)
    fmt = cel.format().toTableCellFormat()
    dado = para_qt.ler_json(fmt, para_qt.PROP_CELULA)
    dado["extras"] = fx_revisoes.canonico(_el(
        '<w:tcPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:cellDel w:author="Ana" w:date="2026-01-01T00:00:00Z"/></w:tcPr>'))
    fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado, sort_keys=True))
    cel.setFormat(fmt)
    _ir_para(ed, tab, 0, 0)
    motivo = tabelas.problema_da_divisao(ed, 2, 1)
    checa(motivo is not None and "controle de alterações" in motivo, f"celula excluida: recusa com motivo ({motivo})")
    checa(not tabelas.dividir_celulas(ed, 2, 1) and tab.columns() == 2, "e nao mexe na tabela")
    _ir_para(ed, tab, 1, 1)
    checa(tabelas.problema_da_divisao(ed, 2, 1) is None, "outra celula da mesma tabela divide")

    # limites
    qdoc, tab, ed = _montar(_simples(1, 1, [200]))
    motivo = tabelas.problema_da_divisao(ed, 2, 1)
    checa(motivo is not None and "estreita" in motivo, f"coluna estreita demais: recusa com motivo ({motivo})")
    qdoc, tab, ed = _montar(_simples(60, 60, [100] * 60))
    _ir_para(ed, tab, 0, 0)
    motivo = tabelas.problema_da_divisao(ed, 2, 1)
    checa(motivo is not None, f"3600 celulas + a coluna nova passa de {tabelas.COLUNAS_MAXIMAS} colunas ({motivo})")


def _el(xml: str):
    from lxml import etree
    return etree.fromstring(xml)


# -- desfazer --------------------------------------------------------------------------------

def testar_desfazer() -> None:
    secao("desfazer e refazer: um passo so'")
    from editdoc.edicao import tabelas
    from editdoc.interface.painel_documento import PainelDocumento

    painel = PainelDocumento("Calibri", 11)
    painel.resize(1000, 800)
    painel.show()
    drenar_eventos(2)
    painel.setFocus()
    tab = tabelas.inserir_tabela(painel, 3, 3)
    for r in range(3):
        for c in range(3):
            tab.cellAt(r, c).firstCursorPosition().insertText(f"{r}{c}")
    painel.document().setModified(False)

    def medida():
        return (tab.rows(), tab.columns(), tuple(_mestres(tab)), tuple(_larguras(tab)))

    for colunas, linhas, rotulo in ((2, 1, "colunas"), (1, 3, "linhas"), (3, 2, "colunas e linhas")):
        painel.setTextCursor(tab.cellAt(1, 1).firstCursorPosition())
        antes = medida()
        checa(tabelas.dividir_celulas(painel, colunas, linhas), f"dividir em {rotulo}")
        depois = medida()
        checa(depois != antes, f"{rotulo}: a tabela mudou")
        painel.undo()
        checa_igual(medida(), antes, f"{rotulo}: um desfazer devolve a tabela")
        painel.redo()
        checa_igual(medida(), depois, f"{rotulo}: refazer repete")
        painel.undo()
        checa_igual(_grade_valida(tab), "", f"{rotulo}: grade valida depois de desfazer")
    painel.document().setModified(False)
    painel.close()


# -- fuzz ------------------------------------------------------------------------------------

def _tabela_aleatoria(rng: random.Random) -> Tabela:
    """Grade com mesclas aleatorias (retangulos alinhados), larguras diferentes e texto unico."""
    linhas, colunas = rng.randint(1, 5), rng.randint(1, 5)
    larguras = [rng.choice((400, 700, 1000, 1500, 2300)) for _ in range(colunas)]
    dono = [[(r, c) for c in range(colunas)] for r in range(linhas)]
    retangulo = {(r, c): (r, c, 1, 1) for r in range(linhas) for c in range(colunas)}
    for _ in range(rng.randint(0, 4)):
        r0, c0 = rng.randrange(linhas), rng.randrange(colunas)
        r1, c1 = rng.randint(r0, linhas - 1), rng.randint(c0, colunas - 1)
        donos = {dono[r][c] for r in range(r0, r1 + 1) for c in range(c0, c1 + 1)}
        cabe = True
        for d in donos:
            dr, dc, drs, dcs = retangulo[d]
            if not (r0 <= dr and dr + drs - 1 <= r1 and c0 <= dc and dc + dcs - 1 <= c1):
                cabe = False
        if not cabe or len(donos) < 2:
            continue
        for d in donos:
            retangulo.pop(d)
        retangulo[(r0, c0)] = (r0, c0, r1 - r0 + 1, c1 - c0 + 1)
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                dono[r][c] = (r0, c0)
    cabecalho = rng.randint(0, min(1, linhas - 1))
    saida = []
    for r in range(linhas):
        celulas = []
        c = 0
        while c < colunas:
            d = dono[r][c]
            _dr, dc, drs, dcs = retangulo[d]
            texto = f"t{d[0]}x{d[1]}" if d[0] == r else ""
            celulas.append(Celula(blocos=[Paragrafo(runs=[Run(texto)] if texto else [])],
                                  colunas=dcs,
                                  mescla_vertical=None if drs == 1 else ("inicio" if d[0] == r else "continua")))
            c += dcs
        saida.append(Linha(celulas=celulas, cabecalho=r < cabecalho))
    return Tabela(colunas_tw=larguras, layout_fixo=True, linhas=saida)


def _coletar(tabela):
    """Estado comparavel: {texto: (x0, x1, y0, y1)} das celulas com texto, e a lista de mestres."""
    larg = _larguras(tabela)
    dados = {}
    for r, c, rs, cs in _mestres(tabela):
        t = _texto(tabela, r, c)
        x0, x1 = _extensao_x(larg, c, cs)
        dados[(r, c, rs, cs)] = (t, x0, x1, r, r + rs)
    return dados, larg


def testar_fuzz() -> None:
    secao("fuzz: grades aleatorias; a grade, o texto e as larguras das outras celulas seguem certos")
    from editdoc.edicao import tabelas

    rng = random.Random(41)
    feitos = recusados = 0
    defeitos: list[str] = []
    for caso in range(220):
        modelo = _tabela_aleatoria(rng)
        qdoc, tab, ed = _montar(modelo)
        if _grade_valida(tab):
            defeitos.append(f"caso {caso}: a grade de partida e' invalida")
            continue
        antes, larg_antes = _coletar(tab)
        mestres = list(antes)
        alvo = rng.choice(mestres)
        n, m = rng.randint(1, 4), rng.randint(1, 4)
        _ir_para(ed, tab, alvo[0], alvo[1])
        problema = tabelas.problema_da_divisao(ed, n, m)
        ok = tabelas.dividir_celulas(ed, n, m)
        if problema is not None:
            recusados += 1
            if ok or _coletar(tab)[0] != antes:
                defeitos.append(f"caso {caso}: recusou ({problema}) mas mexeu na tabela")
            continue
        if not ok:
            defeitos.append(f"caso {caso}: sem problema declarado, mas nao dividiu")
            continue
        feitos += 1
        ar, ac, ars, acs = alvo
        k = max(0, m - ars)
        p = ar + ars  # as linhas novas entram aqui
        rotulo = f"caso {caso} ({len(modelo.linhas)}x{len(modelo.colunas_tw)}, alvo {alvo}, {n}x{m})"
        erro = _grade_valida(tab)
        if erro:
            defeitos.append(f"{rotulo}: {erro}")
            continue
        depois, larg_depois = _coletar(tab)
        if sum(larg_depois) != sum(larg_antes):
            defeitos.append(f"{rotulo}: largura total {sum(larg_antes)} -> {sum(larg_depois)}")
        if tab.rows() != len(modelo.linhas) + k:
            defeitos.append(f"{rotulo}: linhas {len(modelo.linhas)} + {k} != {tab.rows()}")
        ax0, ax1 = _extensao_x(larg_antes, ac, acs)
        # as outras celulas: mesmo texto, mesma largura, linhas deslocadas como o Word faz
        esperado = {}
        for (r, c, rs, cs), (t, x0, x1, y0, y1) in antes.items():
            if (r, c, rs, cs) == alvo:
                continue
            ny0 = y0 if y0 < p else y0 + k
            ny1 = y1 if y1 < p else y1 + k
            esperado[(t, x0, x1, ny0, ny1)] = esperado.get((t, x0, x1, ny0, ny1), 0) + 1
        achado = {}
        pecas = []
        for (r, c, rs, cs), (t, x0, x1, y0, y1) in depois.items():
            dentro = ax0 <= x0 and x1 <= ax1 and ar <= y0 and y1 <= ar + ars + k
            if dentro:
                pecas.append((t, x0, x1, y0, y1))
            else:
                achado[(t, x0, x1, y0, y1)] = achado.get((t, x0, x1, y0, y1), 0) + 1
        # (celula de fora com a mesma extensao de uma parte nao existe: o retangulo e' exclusivo)
        if achado != esperado:
            faltam = {k_: v for k_, v in esperado.items() if achado.get(k_) != v}
            sobram = {k_: v for k_, v in achado.items() if esperado.get(k_) != v}
            defeitos.append(f"{rotulo}: celulas de fora mudaram. esperado e nao achado {faltam}; achado a mais {sobram}")
            continue
        xs = sorted({(x0, x1) for _t, x0, x1, _a, _b in pecas})
        ys = sorted({(y0, y1) for _t, _a, _b, y0, y1 in pecas})
        if len(pecas) != n * m or len(xs) != n or len(ys) != m:
            defeitos.append(f"{rotulo}: {len(pecas)} partes, {len(xs)} faixas de x, {len(ys)} de y")
            continue
        if xs[0][0] != ax0 or xs[-1][1] != ax1 or any(xs[i][1] != xs[i + 1][0] for i in range(n - 1)):
            defeitos.append(f"{rotulo}: as colunas das partes nao cobrem a celula ({xs})")
        if ys[0][0] != ar or ys[-1][1] != ar + ars + k or any(ys[i][1] != ys[i + 1][0] for i in range(m - 1)):
            defeitos.append(f"{rotulo}: as linhas das partes nao cobrem a celula ({ys})")
        textos = [t for t, *_r in pecas if t]
        if textos != [antes[alvo][0]] and (antes[alvo][0] or textos):
            defeitos.append(f"{rotulo}: o texto da celula dividida: {textos}")
        primeiro = [t for t, x0, _x1, y0, _y1 in pecas if (x0, y0) == (ax0, ar)]
        if primeiro != [antes[alvo][0]]:
            defeitos.append(f"{rotulo}: o texto nao ficou na primeira parte ({primeiro})")
        # salvar e reabrir: mesmo modelo, arquivo valido, mesma grade na tela
        if caso % 2 == 0:
            doc, lido, partes = _roundtrip(qdoc)
            if normalizar(doc).paragrafos != normalizar(lido).paragrafos:
                defeitos.append(f"{rotulo}: o arquivo gravado nao volta igual")
            problemas = ordem.validar(partes)
            if problemas:
                defeitos.append(f"{rotulo}: validador: {problemas[:2]}")
            from PySide6.QtGui import QTextDocument

            from editdoc.ponte_qt import para_qt
            q2 = QTextDocument()
            para_qt.preencher(q2, lido)
            t2 = q2.rootFrame().childFrames()[0]
            if sorted(_mestres(t2)) != sorted(_mestres(tab)) or _larguras(t2) != _larguras(tab):
                defeitos.append(f"{rotulo}: a tabela reaberta tem outra grade")
    for d in defeitos[:12]:
        checa(False, d)
    checa(not defeitos, f"{feitos} divisoes sorteadas sem defeito ({recusados} recusadas pelas regras)")
    checa(feitos >= 120, f"o sorteio exercitou pelo menos 120 divisoes ({feitos})")


# -- arquivo ---------------------------------------------------------------------------------

def testar_arquivo() -> None:
    secao("arquivo: gridCol novo, gridSpan e vMerge como o Word grava; salvar e reabrir igual")
    from lxml import etree

    from editdoc.formato_docx.nomes import q
    from editdoc.edicao import tabelas

    qdoc, tab, ed = _montar(_simples(3, 3, [3000, 3000, 3000]))
    _ir_para(ed, tab, 1, 1)
    tabelas.dividir_celulas(ed, 2, 2)
    doc, lido, partes = _roundtrip(qdoc)
    checa(normalizar(doc).paragrafos == normalizar(lido).paragrafos, "o modelo lido e' igual ao da tela")
    raiz = etree.fromstring(partes["word/document.xml"])
    tbl = raiz.find(".//" + q("tbl"))
    grade = [int(g.get(q("w"))) for g in tbl.find(q("tblGrid")).findall(q("gridCol"))]
    checa_igual(grade, [3000, 1500, 1500, 3000], "tblGrid: a coluna dividida vira duas (dividir W em N cria N-1)")
    linhas = tbl.findall(q("tr"))
    checa_igual(len(linhas), 4, "w:tr: uma linha nova")

    def spans(tr):
        out = []
        for tc in tr.findall(q("tc")):
            gs = tc.find(q("tcPr") + "/" + q("gridSpan"))
            vm = tc.find(q("tcPr") + "/" + q("vMerge"))
            out.append((int(gs.get(q("val"))) if gs is not None else 1,
                        None if vm is None else (vm.get(q("val")) or "continue")))
        return out

    checa_igual(spans(linhas[0]), [(1, None), (2, None), (1, None)], "linha de cima: gridSpan 2 sobre a coluna dividida")
    checa_igual(spans(linhas[1]), [(1, "restart"), (1, None), (1, None), (1, "restart")],
                "linha dividida: vMerge restart nas colunas de fora")
    checa_igual(spans(linhas[2]), [(1, "continue"), (1, None), (1, None), (1, "continue")],
                "linha nova: vMerge continue nas colunas de fora, e as duas partes de baixo")
    checa_igual(spans(linhas[3]), [(1, None), (2, None), (1, None)], "linha de baixo: gridSpan 2")
    checa_igual(ordem.validar(partes), [], "o validador do pacote nao acusa nada")

    # c14n: salvar, reabrir, salvar de novo: as partes do documento sao identicas
    dados2 = fx.bytes_de(lido)
    p2 = fx.partes_de(dados2)
    checa(etree.tostring(etree.fromstring(partes["word/document.xml"]), method="c14n")
          == etree.tostring(etree.fromstring(p2["word/document.xml"]), method="c14n"),
          "salvar, reabrir e salvar de novo: document.xml igual (c14n)")


# -- janela ----------------------------------------------------------------------------------

def testar_janela() -> None:
    secao("janela: o comando abre o dialogo; menu de contexto e faixa o oferecem")
    from PySide6.QtCore import QEvent, QPoint, Qt
    from PySide6.QtGui import QContextMenuEvent
    from PySide6.QtWidgets import QApplication

    from editdoc import configuracao
    from editdoc.edicao import tabelas
    from editdoc.interface import dialogos_modais
    from editdoc.interface.janela_principal import JanelaPrincipal

    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.show()
    drenar_eventos()
    c = janela.comandos
    checa(not c.acao("dividir_celula").isEnabled(), "fora da tabela, dividir fica desabilitado")
    tabelas.inserir_tabela(janela.painel, 2, 2)
    drenar_eventos()
    tab = janela.painel.textCursor().currentTable()
    checa(c.acao("dividir_celula").isEnabled(), "numa celula comum, dividir fica habilitado (antes so' a mesclada)")
    checa("Dividir células" in c.acao("dividir_celula").text(), "texto do comando em portugues")

    pedidos = []
    original = dialogos_modais.pedir_dividir_celulas

    def falso(pai, colunas, linhas, varias, max_colunas, max_linhas):
        pedidos.append((colunas, linhas, varias))
        return 3, 2, True

    try:
        dialogos_modais.pedir_dividir_celulas = falso
        c.acao("dividir_celula").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_dividir_celulas = original
    checa_igual(pedidos, [(2, 1, False)], "o dialogo abre com 2 colunas x 1 linha numa celula comum")
    tab = janela.painel.textCursor().currentTable()
    checa_igual((tab.rows(), tab.columns()), (3, 4), "o comando dividiu em 3 colunas x 2 linhas (2x2 -> 3 linhas, 4 colunas)")
    janela.painel.undo()
    checa_igual((janela.painel.textCursor().currentTable().rows(),
                 janela.painel.textCursor().currentTable().columns()), (2, 2), "um desfazer volta")

    # cancelar nao muda nada
    try:
        dialogos_modais.pedir_dividir_celulas = lambda *a: None
        c.acao("dividir_celula").trigger()
    finally:
        dialogos_modais.pedir_dividir_celulas = original
    tab = janela.painel.textCursor().currentTable()
    checa_igual((tab.rows(), tab.columns()), (2, 2), "cancelar o dialogo nao muda a tabela")

    # recusa mostra aviso
    avisos = []
    original_aviso = dialogos_modais.avisar
    try:
        dialogos_modais.pedir_dividir_celulas = lambda *a: (1, 1, True)
        dialogos_modais.avisar = lambda pai, titulo, texto: avisos.append((titulo, texto))
        c.acao("dividir_celula").trigger()
    finally:
        dialogos_modais.pedir_dividir_celulas = original
        dialogos_modais.avisar = original_aviso
    checa(len(avisos) == 1 and avisos[0][0] == "Dividir células", f"1 x 1: o aviso explica ({avisos})")

    # menu de contexto
    painel = janela.painel
    capturado = []
    original_menu = type(painel).exibir_menu
    type(painel).exibir_menu = staticmethod(lambda menu, ponto: capturado.append(
        [a.text() for a in menu.actions() if a.isEnabled()]))
    try:
        ev = QContextMenuEvent(QContextMenuEvent.Reason.Keyboard, QPoint(10, 10), painel.mapToGlobal(QPoint(10, 10)))
        painel.contextMenuEvent(ev)
    finally:
        type(painel).exibir_menu = original_menu
    checa(any("Dividir células" in t for t in (capturado[0] if capturado else [])),
          "o menu de contexto da tabela oferece Dividir células")
    painel.document().setModified(False)
    janela.close()
    drenar_eventos()


def main() -> int:
    testar_planejador()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    if not usar_fonte_windows(9):
        return pular("Segoe UI nao esta instalada")
    testar_celula_comum()
    testar_celula_mesclada()
    testar_selecao()
    testar_cabecalho_e_revisoes()
    testar_desfazer()
    testar_arquivo()
    testar_fuzz()
    testar_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
