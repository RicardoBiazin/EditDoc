"""Comandos de tabela sobre o editor (PainelDocumento, com a API do QTextEdit).

Cada comando e' UM passo de desfazer: a mudanca na grade e o redesenho das bordas
(ver para_qt.aplicar_formatos_das_celulas) ficam no mesmo bloco de edicao.

Medidas medidas no Qt 6.11 antes de escrever isto (docs/SPIKES.md, M4):
  - insertTable no meio de um bloco parte o bloco: o texto antes fica acima da
    tabela, o depois vai para o bloco de baixo, como no Word;
  - remover a tabela inteira funde o bloco de cima com o de baixo. Excluir tabela
    parte de novo o bloco, para nao juntar dois paragrafos;
  - insertRows nao copia o formato da celula; insertColumns copia o da vizinha e
    repete a largura da coluna da esquerda.
"""

from __future__ import annotations

from PySide6.QtGui import QTextCursor, QTextLength, QTextTable, QTextTableCellFormat

from editdoc.modelo.documento import Celula, Linha, Paragrafo, Tabela
from editdoc.modelo.unidades import px_de_twips, twips_de_px
from editdoc.ponte_qt import para_qt

#: Limites da tabela criada pelo usuario: os mesmos do leitor (formato_docx/leitor.py).
LINHAS_MAXIMAS = 2000
COLUNAS_MAXIMAS = 63
CELULAS_MAXIMAS = 5000
#: Largura minima de coluna, em twips (0,2 cm), para a coluna nao sumir.
COLUNA_MINIMA_TW = 113


def tabela_do_cursor(cursor: QTextCursor) -> QTextTable | None:
    return cursor.currentTable()


def _largura_disponivel_tw(editor, cursor: QTextCursor) -> int:
    """Largura para uma tabela nova: o corpo da pagina, ou a celula onde o cursor esta'."""
    corpo = editor.configuracao_pagina().corpo_largura_tw()
    externa = cursor.currentTable()
    if externa is None:
        return corpo
    celula = externa.cellAt(cursor)
    restricoes = externa.format().columnWidthConstraints()
    inicio, span = celula.column(), celula.columnSpan()
    largura = sum(twips_de_px(r.rawValue()) for r in restricoes[inicio:inicio + span])
    margens = para_qt.margens_da_tabela_em(externa.format())
    return max(COLUNA_MINIMA_TW * span, largura - margens[1] - margens[3])


def pode_inserir(linhas: int, colunas: int) -> bool:
    return (1 <= linhas <= LINHAS_MAXIMAS and 1 <= colunas <= COLUNAS_MAXIMAS
            and linhas * colunas <= CELULAS_MAXIMAS)


def inserir_tabela(editor, linhas: int, colunas: int) -> QTextTable | None:
    """Tabela nova no cursor, com as bordas do "Table Grid" e colunas iguais.

    No meio de um paragrafo, parte o paragrafo (como o Word). Se o bloco de cima ficar
    vazio, ele vira estrutural: o arquivo nao ganha um paragrafo vazio antes da tabela.
    """
    if not pode_inserir(linhas, colunas):
        return None
    cursor = editor.textCursor()
    largura = _largura_disponivel_tw(editor, cursor)
    coluna_tw = max(COLUNA_MINIMA_TW, largura // colunas)
    modelo = Tabela(colunas_tw=[coluna_tw] * colunas, layout_fixo=True,
                    linhas=[Linha(celulas=[Celula(blocos=[Paragrafo()]) for _ in range(colunas)])
                            for _ in range(linhas)])
    cursor.beginEditBlock()
    if cursor.hasSelection():
        cursor.removeSelectedText()
    tabela = para_qt.inserir_tabela_modelo(cursor, modelo)
    antes = editor.document().findBlock(tabela.firstPosition() - 1)
    if antes.isValid() and antes.text() == "":
        QTextCursor(antes).mergeBlockFormat(para_qt.formato_estrutural())
    cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(0, 0).firstCursorPosition())
    return tabela


def _celula_atual(editor):
    cursor = editor.textCursor()
    tabela = cursor.currentTable()
    if tabela is None:
        return None, None, cursor
    return tabela, tabela.cellAt(cursor), cursor


def _faixa_selecionada(cursor: QTextCursor, tabela: QTextTable, celula) -> tuple[int, int, int, int]:
    """(linha, n de linhas, coluna, n de colunas) da selecao de celulas, ou da celula atual."""
    if cursor.hasComplexSelection():
        r, n_r, c, n_c = cursor.selectedTableCells()
        if n_r > 0 and n_c > 0:
            return r, n_r, c, n_c
    return celula.row(), celula.rowSpan(), celula.column(), celula.columnSpan()


def _copiar_formato(origem, destino) -> None:
    """Formato de celula do modelo (JSON, fundo, alinhamento) de uma celula para outra."""
    fmt_origem = origem.format().toTableCellFormat()
    fmt = QTextTableCellFormat()
    if fmt_origem.hasProperty(para_qt.PROP_CELULA):
        fmt.setProperty(para_qt.PROP_CELULA, fmt_origem.property(para_qt.PROP_CELULA))
    if fmt_origem.hasProperty(fmt_origem.Property.BackgroundBrush):
        fmt.setBackground(fmt_origem.background())
    if fmt_origem.hasProperty(fmt_origem.Property.TextVerticalAlignment):
        fmt.setVerticalAlignment(fmt_origem.verticalAlignment())
    destino.setFormat(fmt)


def inserir_linha(editor, abaixo: bool) -> bool:
    tabela, celula, cursor = _celula_atual(editor)
    if tabela is None or tabela.rows() >= LINHAS_MAXIMAS \
            or (tabela.rows() + 1) * tabela.columns() > CELULAS_MAXIMAS:
        return False
    r, n_r, _c, _n = _faixa_selecionada(cursor, tabela, celula)
    coluna_atual = celula.column()  # a QTextTableCell fica invalida depois de mexer na grade
    nova = r + n_r if abaixo else r
    # A linha de onde o formato e' copiado: a de cima da nova, ou a que desceu uma posicao.
    linha_ref = r + n_r - 1 if abaixo else r + 1
    cursor.beginEditBlock()
    tabela.insertRows(nova, 1)
    for c in range(tabela.columns()):
        destino = tabela.cellAt(nova, c)
        if destino.row() == nova and destino.column() == c:
            _copiar_formato(tabela.cellAt(linha_ref, c), destino)
    para_qt.aplicar_formatos_das_celulas(tabela)
    cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(nova, coluna_atual).firstCursorPosition())
    return True


def acrescentar_linha_no_fim(editor) -> bool:
    """Tab na ultima celula: linha nova no fim, e o cursor vai para a primeira celula dela."""
    tabela, _celula, cursor = _celula_atual(editor)
    if tabela is None:
        return False
    ultima = tabela.cellAt(tabela.rows() - 1, 0)
    cursor.setPosition(ultima.firstCursorPosition().position())
    editor.setTextCursor(cursor)
    if not inserir_linha(editor, abaixo=True):
        return False
    editor.setTextCursor(tabela.cellAt(tabela.rows() - 1, 0).firstCursorPosition())
    return True


def _definir_larguras(tabela: QTextTable, larguras_tw: list[int]) -> None:
    fmt = tabela.format()
    fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, px_de_twips(w))
                                   for w in larguras_tw])
    tabela.setFormat(fmt)


def _larguras_tw(tabela: QTextTable) -> list[int]:
    restricoes = tabela.format().columnWidthConstraints()
    larguras = [twips_de_px(r.rawValue()) if r.type() == QTextLength.Type.FixedLength else 0
                for r in restricoes]
    while len(larguras) < tabela.columns():
        larguras.append(0)
    media = round(sum(larguras) / max(1, sum(1 for w in larguras if w))) if any(larguras) else 2000
    return [w or media for w in larguras[:tabela.columns()]]


def inserir_coluna(editor, direita: bool) -> bool:
    """Coluna nova; as larguras sao reduzidas na proporcao para a tabela nao crescer."""
    tabela, celula, cursor = _celula_atual(editor)
    if tabela is None or tabela.columns() >= COLUNAS_MAXIMAS \
            or tabela.rows() * (tabela.columns() + 1) > CELULAS_MAXIMAS:
        return False
    _r, _n, c, n_c = _faixa_selecionada(cursor, tabela, celula)
    linha_atual = celula.row()  # a QTextTableCell fica invalida depois de mexer na grade
    larguras = _larguras_tw(tabela)
    total = sum(larguras)
    nova = c + n_c if direita else c
    referencia = c + n_c - 1 if direita else c
    cursor.beginEditBlock()
    tabela.insertColumns(nova, 1)
    larguras.insert(nova, larguras[referencia])
    escala = total / sum(larguras)
    _definir_larguras(tabela, [max(COLUNA_MINIMA_TW, round(w * escala)) for w in larguras])
    para_qt.aplicar_formatos_das_celulas(tabela)
    cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(linha_atual, nova).firstCursorPosition())
    return True


def _controle(editor) -> bool:
    from editdoc.edicao import revisoes as ed_revisoes
    try:
        return ed_revisoes.controle_ligado(editor)
    except (AttributeError, RuntimeError):
        return False


def _marcar_celula(editor, tabela: QTextTable, r: int, c: int, chave: str, recipiente: str,
                   tipo: str) -> None:
    """Poe a marca `tipo` (w:del da linha ou w:cellDel da celula) no JSON da celula (chave
    "extras_linha" ou "extras") e marca o texto dela como excluido (0.1.14)."""
    import json
    from editdoc.edicao import revisoes as ed_revisoes
    from editdoc.formato_docx import revisoes as fx_revisoes
    celula = tabela.cellAt(r, c)
    fmt = celula.format().toTableCellFormat()
    dado = para_qt.ler_json(fmt, para_qt.PROP_CELULA)
    atual = dado.get(chave) if isinstance(dado.get(chave), str) else None
    dado[chave] = fx_revisoes.com_marca(atual, recipiente, ed_revisoes.nova(editor, tipo))
    fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado, sort_keys=True))
    celula.setFormat(fmt)
    from editdoc.ponte_qt import revisoes as pq_revisoes
    pq_revisoes.marcar_revisado(tabela.document())
    tabela.document()._lista_revisoes = None
    a = celula.firstCursorPosition().position()
    b = celula.lastCursorPosition().position()
    if b > a:
        ed_revisoes.apagar_intervalo(editor, tabela.document(), a, b)


def _inserida_pelo_autor(editor, extras: str | None, nome: str) -> bool:
    """A linha (w:ins no trPr) ou a celula (w:cellIns) foi inserida pelo proprio autor, com o
    controle ligado, e ainda nao aceita: excluir a remove de verdade (como o texto)."""
    from editdoc.edicao import revisoes as ed_revisoes
    from editdoc.formato_docx import revisoes as fx_revisoes
    from editdoc.formato_docx.nomes import q
    el = fx_revisoes.elemento_canonico(extras)
    marca = el.find(q(nome)) if el is not None else None
    return marca is not None and (marca.get(q("author")) or "") == ed_revisoes.autor(editor)


def _excluir_linhas_rastreando(editor, tabela: QTextTable, r: int, n_r: int,
                               cursor: QTextCursor) -> bool:
    """Excluir linha com o controle ligado (0.1.14): a linha fica, com w:del no w:trPr e o texto
    das celulas excluido, como no Word. A linha que o proprio autor inseriu sai de verdade."""
    cursor.beginEditBlock()
    try:
        for linha in reversed(range(r, r + n_r)):
            dado = para_qt.ler_json(tabela.cellAt(linha, 0).format(), para_qt.PROP_CELULA)
            extras = dado.get("extras_linha") if isinstance(dado.get("extras_linha"), str) else None
            if _inserida_pelo_autor(editor, extras, "ins"):
                if tabela.rows() > 1:
                    tabela.removeRows(linha, 1)
                continue
            for c in range(tabela.columns()):
                cel = tabela.cellAt(linha, c)
                if cel.row() == linha and cel.column() == c:
                    _marcar_celula(editor, tabela, linha, c, "extras_linha", "trPr", "del")
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(min(r, tabela.rows() - 1), 0).firstCursorPosition())
    return True


def _excluir_colunas_rastreando(editor, tabela: QTextTable, c: int, n_c: int,
                                linha_atual: int, cursor: QTextCursor) -> bool:
    """Excluir coluna com o controle ligado (0.1.14): as celulas ficam, com w:cellDel no w:tcPr
    e o texto excluido. A coluna que o proprio autor inseriu (todas as celulas com w:cellIns
    dele) sai de verdade."""
    larguras = _larguras_tw(tabela)
    cursor.beginEditBlock()
    try:
        for col in reversed(range(c, c + n_c)):
            todas_dele = all(_inserida_pelo_autor(
                editor, para_qt.ler_json(tabela.cellAt(x, col).format(),
                                         para_qt.PROP_CELULA).get("extras"), "cellIns")
                for x in range(tabela.rows()))
            if todas_dele and tabela.columns() > 1:
                tabela.removeColumns(col, 1)
                del larguras[col]
                _definir_larguras(tabela, larguras)
                continue
            for x in range(tabela.rows()):
                cel = tabela.cellAt(x, col)
                if cel.row() == x and cel.column() == col:
                    _marcar_celula(editor, tabela, x, col, "extras", "tcPr", "cellDel")
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(linha_atual, min(c, tabela.columns() - 1))
                         .firstCursorPosition())
    return True


def excluir_linhas(editor) -> bool:
    tabela, celula, cursor = _celula_atual(editor)
    if tabela is None:
        return False
    r, n_r, _c, _n = _faixa_selecionada(cursor, tabela, celula)
    if _controle(editor):
        return _excluir_linhas_rastreando(editor, tabela, r, n_r, cursor)
    if n_r >= tabela.rows():
        return excluir_tabela(editor)
    cursor.beginEditBlock()
    tabela.removeRows(r, n_r)
    para_qt.aplicar_formatos_das_celulas(tabela)
    cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(min(r, tabela.rows() - 1), 0).firstCursorPosition())
    return True


def excluir_colunas(editor) -> bool:
    tabela, celula, cursor = _celula_atual(editor)
    if tabela is None:
        return False
    _r, _n, c, n_c = _faixa_selecionada(cursor, tabela, celula)
    if _controle(editor):
        return _excluir_colunas_rastreando(editor, tabela, c, n_c, celula.row(), cursor)
    if n_c >= tabela.columns():
        return excluir_tabela(editor)
    linha_atual = celula.row()  # a QTextTableCell fica invalida depois de mexer na grade
    larguras = _larguras_tw(tabela)
    cursor.beginEditBlock()
    tabela.removeColumns(c, n_c)
    del larguras[c:c + n_c]
    _definir_larguras(tabela, larguras)
    para_qt.aplicar_formatos_das_celulas(tabela)
    cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(linha_atual, min(c, tabela.columns() - 1))
                         .firstCursorPosition())
    return True


def excluir_tabela(editor) -> bool:
    """Remove a tabela do cursor. Os paragrafos de cima e de baixo continuam separados."""
    tabela, _celula, cursor = _celula_atual(editor)
    if tabela is None:
        return False
    doc = editor.document()
    antes = doc.findBlock(tabela.firstPosition() - 1)
    depois = doc.findBlock(tabela.lastPosition() + 1)
    texto_antes = antes.text()
    formato_depois = depois.blockFormat()
    formato_char_depois = depois.charFormat()
    formato_depois.clearProperty(para_qt.PROP_ESTRUTURAL)
    cursor.beginEditBlock()
    cursor.setPosition(tabela.firstPosition() - 1)
    cursor.setPosition(tabela.lastPosition() + 1, QTextCursor.MoveMode.KeepAnchor)
    cursor.removeSelectedText()
    # O Qt fundiu o bloco de cima com o de baixo, no ponto do cursor.
    if texto_antes == "":
        cursor.setBlockFormat(formato_depois)
    else:
        cursor.insertBlock(formato_depois, formato_char_depois)
    cursor.endEditBlock()
    editor.setTextCursor(cursor)
    return True


def pode_mesclar(cursor: QTextCursor) -> bool:
    if cursor.currentTable() is None or not cursor.hasComplexSelection():
        return False
    _r, n_r, _c, n_c = cursor.selectedTableCells()
    return n_r * n_c > 1


def mesclar_celulas(editor) -> bool:
    tabela, _celula, cursor = _celula_atual(editor)
    if tabela is None or not pode_mesclar(cursor):
        return False
    r, _n_r, c, _n_c = cursor.selectedTableCells()
    cursor.beginEditBlock()
    tabela.mergeCells(cursor)
    para_qt.aplicar_formatos_das_celulas(tabela)
    cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(r, c).firstCursorPosition())
    return True


def pode_dividir(cursor: QTextCursor) -> bool:
    """Qualquer celula de tabela pode ser dividida (0.1.41); antes so' a mesclada."""
    return cursor.currentTable() is not None


# -- dividir celulas (0.1.41) ---------------------------------------------------------------
#
# O Qt so' divide celula que ja' foi mesclada (splitCell). Para dividir a celula comum, e' preciso
# mexer na grade: o EditDoc abre colunas e linhas na grade (insertColumns, insertRows) e junta o
# que sobrou, como o Word grava (w:gridCol novo, w:gridSpan nas outras linhas, w:vMerge nas outras
# colunas); depois solta a celula em celulas 1 x 1 (splitCell) e junta cada pedaco (mergeCells).
# Medido no Qt 6.12: insertColumns/insertRows alargam sozinhos a celula que atravessa o ponto e
# criam celula nova (vazia, sem formato) onde a celula acabava; o EditDoc junta essa celula nova a'
# que acabava ali. Mesclar com celula vazia nao acrescenta paragrafo.

#: Marcas de revisao que a celula ou a linha nova NAO herda da celula dividida.
_MARCAS_CELULA = ("cellIns", "cellDel", "cellMerge", "tcPrChange")
_MARCAS_LINHA = ("ins", "del", "trPrChange")
#: Chaves do JSON da celula que descrevem a LINHA (altura e propriedades do w:trPr).
_PROPS_LINHA = ("altura_tw", "altura_exata", "altura_auto", "extras_linha")
_ESTREITA = ("A célula ficaria estreita demais: cada coluna precisa ter pelo menos 0,2 cm. "
             "Escolha menos colunas.")


def _grupos(total: int, partes: int) -> list[int]:
    """`total` posicoes da grade repartidas em `partes` grupos, o mais iguais possivel."""
    return [(i + 1) * total // partes - i * total // partes for i in range(partes)]


def planejar_colunas(larguras: list[int], n: int, minimo: int = COLUNA_MINIMA_TW):
    """Como dividir em `n` colunas a celula que cobre as colunas da grade de `larguras` (twips).

    Cada corte cai onde a celula ficaria dividida em partes iguais; se ja' existe uma linha da
    grade perto (a tolerancia e' pequena), o corte usa ela; senao a coluna da grade que contem o
    ponto e' partida em duas. Com `n` igual ao numero de colunas da celula (a mesclada), os cortes
    sao as linhas da grade que ja' existem (desfaz a mescla). Devolve `(passos, cortes, larguras)`
    ou None se nao der (parte mais estreita que `minimo`): `passos` = (coluna partida, largura da
    esquerda, largura da direita) na ordem em que se aplicam, cada coluna indexada na lista ja'
    com os passos anteriores; `cortes` = as linhas da grade (indice da coluna que vem depois)
    onde a celula se parte; `larguras` = a lista final.
    """
    w = [int(x) for x in larguras]
    if n < 1 or not w:
        return None
    if n == 1:
        return [], [], w
    if n == len(w):
        return [], list(range(1, n)), w
    total = sum(w)
    tolerancia = max(2, min(30, total // 100))
    passos: list[tuple[int, int, int]] = []
    usados: list[int] = []
    for k in range(1, n):
        alvo = round(total * k / n)
        acumulado = [0]
        for x in w:
            acumulado.append(acumulado[-1] + x)
        livres = [i for i in range(1, len(w)) if i not in usados]
        perto = min(livres, key=lambda i: abs(acumulado[i] - alvo), default=None)
        if perto is not None and abs(acumulado[perto] - alvo) <= tolerancia:
            usados.append(perto)
            continue
        g = next((i for i in range(len(w)) if acumulado[i] < alvo < acumulado[i + 1]), None)
        if g is not None:
            a, b = alvo - acumulado[g], w[g] - (alvo - acumulado[g])
            if a >= minimo and b >= minimo:
                w[g:g + 1] = [a, b]
                passos.append((g, a, b))
                usados = [u + 1 if u > g else u for u in usados]
                usados.append(g + 1)
                continue
        if perto is None:
            return None
        usados.append(perto)
    cortes = sorted(usados)
    limites = [0, *cortes, len(w)]
    for i in range(len(limites) - 1):
        if sum(w[limites[i]:limites[i + 1]]) < minimo:
            return None
    return passos, cortes, w


def _mestres_da_faixa(tabela: QTextTable, r: int, n_r: int, c: int, n_c: int) -> list[tuple[int, int]]:
    """(linha, coluna) das celulas que comecam dentro da faixa, em ordem de leitura."""
    achadas = []
    for rr in range(r, r + n_r):
        for cc in range(c, c + n_c):
            cel = tabela.cellAt(rr, cc)
            if (cel.row(), cel.column()) == (rr, cc):
                achadas.append((rr, cc))
    return achadas


def _exclusao_rastreada(celula) -> bool:
    """A celula (w:cellDel) ou a linha dela (w:del no w:trPr) esta' excluida com revisao."""
    from editdoc.formato_docx import revisoes as fx_revisoes
    from editdoc.formato_docx.nomes import q
    dado = para_qt.ler_json(celula.format(), para_qt.PROP_CELULA)
    for chave, marca in (("extras", "cellDel"), ("extras_linha", "del")):
        valor = dado.get(chave)
        el = fx_revisoes.elemento_canonico(valor) if isinstance(valor, str) else None
        if el is not None and el.find(q(marca)) is not None:
            return True
    return False


def _plano_da_celula(tabela: QTextTable, r0: int, c0: int, n: int, m: int):
    """O que dividir a celula que comeca em (r0, c0) em `n` colunas e `m` linhas pede: uma
    mensagem (str) se nao pode, senao o dicionario do plano."""
    celula = tabela.cellAt(r0, c0)
    altura, largura = celula.rowSpan(), celula.columnSpan()
    if _exclusao_rastreada(celula):
        return ("A célula tem uma exclusão com controle de alterações. Aceite ou rejeite a "
                "alteração antes de dividir.")
    plano = planejar_colunas(_larguras_tw(tabela)[c0:c0 + largura], n)
    if plano is None:
        return _ESTREITA
    passos, cortes, _larguras = plano
    novas_linhas = max(0, m - altura)
    colunas, linhas = tabela.columns() + len(passos), tabela.rows() + novas_linhas
    if colunas > COLUNAS_MAXIMAS:
        return f"A tabela pode ter no máximo {COLUNAS_MAXIMAS} colunas."
    if linhas > LINHAS_MAXIMAS:
        return f"A tabela pode ter no máximo {LINHAS_MAXIMAS} linhas."
    if colunas * linhas > CELULAS_MAXIMAS:
        return (f"A tabela pode ter no máximo {CELULAS_MAXIMAS} células. Com mais que isso a "
                "digitação fica lenta demais.")
    return {"r0": r0, "c0": c0, "altura": altura, "largura": largura, "plano": plano,
            "novas_linhas": novas_linhas}


def padrao_da_divisao(cursor: QTextCursor) -> tuple[int, int]:
    """(colunas, linhas) que o dialogo oferece: a celula mesclada volta ao que era; a comum
    oferece duas colunas; a selecao de varias celulas, a propria grade dela."""
    tabela = cursor.currentTable()
    if tabela is None:
        return 2, 1
    r, n_r, c, n_c = _faixa_selecionada(cursor, tabela, tabela.cellAt(cursor))
    padrao = (n_c, n_r) if n_c * n_r > 1 else (2, 1)
    return min(padrao[0], COLUNAS_MAXIMAS), min(padrao[1], LINHAS_MAXIMAS)


def varias_celulas(cursor: QTextCursor) -> bool:
    """A selecao cobre mais de uma celula (o dialogo oferece "Mesclar antes de dividir")."""
    tabela = cursor.currentTable()
    if tabela is None:
        return False
    r, n_r, c, n_c = _faixa_selecionada(cursor, tabela, tabela.cellAt(cursor))
    return len(_mestres_da_faixa(tabela, r, n_r, c, n_c)) > 1


def problema_da_divisao(editor, colunas: int, linhas: int, mesclar_antes: bool = True) -> str | None:
    """Por que nao da' para dividir a selecao em `colunas` x `linhas`, em portugues; None se da'."""
    tabela, celula, cursor = _celula_atual(editor)
    if tabela is None:
        return "O cursor não está em uma tabela."
    if not (1 <= colunas <= COLUNAS_MAXIMAS and 1 <= linhas <= LINHAS_MAXIMAS):
        return (f"Use de 1 a {COLUNAS_MAXIMAS} colunas e de 1 a {LINHAS_MAXIMAS} linhas.")
    if colunas * linhas < 2:
        return "Escolha mais de uma coluna ou mais de uma linha."
    r, n_r, c, n_c = _faixa_selecionada(cursor, tabela, celula)
    mestres = _mestres_da_faixa(tabela, r, n_r, c, n_c)
    if len(mestres) > 1 and mesclar_antes:
        if any(_exclusao_rastreada(tabela.cellAt(*m)) for m in mestres):
            return ("Há células excluídas com controle de alterações na seleção. Aceite ou "
                    "rejeite a alteração antes de dividir.")
        largura = sum(_larguras_tw(tabela)[c:c + n_c])
        if largura // colunas < COLUNA_MINIMA_TW:
            return _ESTREITA
        return None
    plano = _plano_da_celula(tabela, *mestres[0], colunas, linhas)
    return plano if isinstance(plano, str) else None


def _formato_derivado(formato_origem, linha_nova: bool, propriedades_da_linha: dict | None):
    """Formato (JSON, fundo, alinhamento vertical) para a celula que nasce da divisao da de
    `formato_origem` (o formato guardado antes de mexer na grade: a celula do Qt fica invalida).
    As marcas de revisao nao passam. `propriedades_da_linha` (altura e extras da linha) vale
    quando a celula cai numa linha ja' existente; numa linha nova a altura volta ao automatico."""
    import json
    from editdoc.formato_docx import revisoes as fx_revisoes
    fmt_origem = formato_origem.toTableCellFormat()
    fmt = QTextTableCellFormat()
    if fmt_origem.hasProperty(para_qt.PROP_CELULA):
        dado = para_qt.ler_json(fmt_origem, para_qt.PROP_CELULA)
        extras = dado.get("extras")
        if isinstance(extras, str):
            dado["extras"] = fx_revisoes.sem_elementos(extras, _MARCAS_CELULA)
        if linha_nova:
            for chave in _PROPS_LINHA:
                dado.pop(chave, None)
            dado["altura_tw"] = None
            dado["altura_exata"] = False
            dado["extras_linha"] = None
        if propriedades_da_linha is not None:
            for chave in _PROPS_LINHA:
                dado.pop(chave, None)
            dado.update(propriedades_da_linha)
        fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado, sort_keys=True))
    if fmt_origem.hasProperty(fmt_origem.Property.BackgroundBrush):
        fmt.setBackground(fmt_origem.background())
    if fmt_origem.hasProperty(fmt_origem.Property.TextVerticalAlignment):
        fmt.setVerticalAlignment(fmt_origem.verticalAlignment())
    return fmt


def _inserir_coluna_na_grade(tabela: QTextTable, pos: int) -> None:
    """`insertColumns(pos, 1)` do Qt sem o defeito dele: para cada linha o Qt poe a celula nova
    antes da celula que esta' em (linha, pos) (no fim da tabela, antes da primeira da linha de
    baixo); se essa celula vem de uma mescla vertical que comecou acima, a celula nova cai na linha
    errada e a grade fica corrompida (medido no Qt 6.12; 189 de 3000 tabelas sorteadas, e a
    mesclada em todas as linhas derruba o processo). O EditDoc solta antes essas celulas por linha
    (splitCell) e junta de novo depois (mergeCells), na grade nova."""
    linhas, colunas = tabela.rows(), tabela.columns()
    soltas = set()
    for i in range(linhas):
        if pos < colunas:
            ref, linha_ref = tabela.cellAt(i, pos), i
        elif i < linhas - 1:
            ref, linha_ref = tabela.cellAt(i + 1, 0), i + 1
        else:
            continue
        if ref.row() < linha_ref:
            soltas.add((ref.row(), ref.column(), ref.rowSpan(), ref.columnSpan()))
    for r, c, _rs, cs in soltas:
        tabela.splitCell(r, c, 1, cs)
    tabela.insertColumns(pos, 1)
    for r, c, rs, cs in soltas:
        tabela.mergeCells(r, c + 1 if c >= pos else c, rs, cs + 1 if c < pos < c + cs else cs)


def _abrir_coluna(tabela: QTextTable, g: int) -> None:
    """Abre uma coluna nova na grade logo depois da coluna `g`. A celula que atravessa o ponto
    alarga sozinha (o Qt); onde a celula acabava em `g` o Qt cria uma celula nova, que se junta a'
    que acabava ali (gridSpan a mais nas outras linhas)."""
    _inserir_coluna_na_grade(tabela, g + 1)
    r = 0
    while r < tabela.rows():
        cel = tabela.cellAt(r, g)
        mr, mc, rs = cel.row(), cel.column(), cel.rowSpan()
        outro = tabela.cellAt(r, g + 1)
        if (outro.row(), outro.column()) != (mr, mc):
            tabela.mergeCells(mr, mc, rs, g - mc + 2)
        r = mr + rs


def _abrir_linhas(tabela: QTextTable, pos: int, n: int, c0: int, largura: int) -> None:
    """Abre `n` linhas na grade antes da linha `pos`. As celulas fora das colunas [c0, c0 +
    largura) que acabavam na linha `pos - 1` crescem `n` linhas (vMerge nas linhas novas)."""
    tabela.insertRows(pos, n)
    col = 0
    while col < tabela.columns():
        if c0 <= col < c0 + largura:
            col = c0 + largura
            continue
        x = tabela.cellAt(pos - 1, col)
        xr, xc, xrs, xcs = x.row(), x.column(), x.rowSpan(), x.columnSpan()
        if xr + xrs == pos:
            tabela.mergeCells(xr, xc, xrs + n, xcs)
        col = xc + xcs


def _dividir_na_grade(tabela: QTextTable, ancora: QTextCursor, n: int, m: int) -> bool:
    """Divide em `n` colunas e `m` linhas a celula que contem `ancora` (um cursor que acompanha
    a edicao). False, sem mexer em nada, se o plano nao fecha."""
    celula = tabela.cellAt(ancora)
    r0, c0 = celula.row(), celula.column()
    plano = _plano_da_celula(tabela, r0, c0, n, m)
    if isinstance(plano, str):
        return False
    altura, largura = plano["altura"], plano["largura"]
    passos, cortes, larguras_finais = plano["plano"]
    k = plano["novas_linhas"]
    formato_origem = tabela.cellAt(r0, c0).format()
    cabecalho = tabela.format().headerRowCount()
    larguras = _larguras_tw(tabela)
    # 1. colunas da grade (a celula passa a cobrir `largura + len(passos)` colunas)
    for g, a, b in passos:
        _abrir_coluna(tabela, c0 + g)
        larguras[c0 + g:c0 + g + 1] = [a, b]
    largura += len(passos)
    # 2. linhas da grade, e a celula volta a ser uma so', cobrindo tudo
    if k:
        _abrir_linhas(tabela, r0 + altura, k, c0, largura)
        tabela.mergeCells(r0, c0, altura + k, largura)
        if r0 < cabecalho:
            cabecalho += k  # a linha nova de um cabecalho tambem e' cabecalho
    fmt_tabela = tabela.format()
    fmt_tabela.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, px_de_twips(w))
                                          for w in larguras])
    if k:
        fmt_tabela.setHeaderRowCount(cabecalho)
    tabela.setFormat(fmt_tabela)
    # 3. solta em celulas 1 x 1 e junta cada pedaco
    altura_total = altura + k
    tabela.splitCell(r0, c0, 1, 1)
    limites_c = [0, *cortes, len(larguras_finais)]
    colunas_dos_pedacos = [(limites_c[i], limites_c[i + 1] - limites_c[i]) for i in range(n)]
    linhas_dos_pedacos = []
    inicio = 0
    for tam in _grupos(altura_total, m):
        linhas_dos_pedacos.append((inicio, tam))
        inicio += tam
    pedacos = [(r0 + ri, c0 + ci, rt, ct) for ri, rt in linhas_dos_pedacos
               for ci, ct in colunas_dos_pedacos]
    for pr, pc, rt, ct in pedacos:
        if rt * ct > 1:
            tabela.mergeCells(pr, pc, rt, ct)
    # 4. formato dos pedacos novos (o primeiro e' a propria celula, que ja' tem o dela)
    for pr, pc, _rt, _ct in pedacos[1:]:
        propriedades = None
        nova = pr >= r0 + altura
        if not nova and pr != r0:
            # linha antiga que a celula atravessava: a altura e' da outra celula que comeca nela
            propriedades = _propriedades_da_linha(tabela, pr, pedacos)
            nova = propriedades is None
        destino = tabela.cellAt(pr, pc)
        destino.setFormat(_formato_derivado(formato_origem, nova, propriedades))
    return True


def _propriedades_da_linha(tabela: QTextTable, linha: int, pedacos) -> dict | None:
    """Altura e extras da linha `linha`, lidos da primeira celula que comeca nela e nao e' pedaco
    da divisao; None se nao ha' (a linha so' tinha a celula dividida)."""
    inicios = {(pr, pc) for pr, pc, _a, _b in pedacos}
    for c in range(tabela.columns()):
        cel = tabela.cellAt(linha, c)
        if cel.row() == linha and cel.column() == c and (linha, c) not in inicios:
            dado = para_qt.ler_json(cel.format(), para_qt.PROP_CELULA)
            return {k: dado[k] for k in _PROPS_LINHA if k in dado}
    return None


def dividir_celulas(editor, colunas: int, linhas: int, mesclar_antes: bool = True) -> bool:
    """Divide a celula do cursor (ou cada celula da selecao) em `colunas` x `linhas`, como o
    Word (0.1.41). Com varias celulas selecionadas e `mesclar_antes`, elas viram uma so', que
    e' dividida (o conteudo todo fica na primeira); sem isso, cada uma e' dividida sozinha. Um
    passo de desfazer. O conteudo da celula fica na primeira parte (a de cima, a da esquerda).
    Sem controle de alteracoes na estrutura: como inserir linha/coluna e mesclar, a divisao nao
    e' rastreada (as marcas de revisao da celula dividida nao passam para as partes novas)."""
    tabela, celula, cursor = _celula_atual(editor)
    if tabela is None or problema_da_divisao(editor, colunas, linhas, mesclar_antes) is not None:
        return False
    r, n_r, c, n_c = _faixa_selecionada(cursor, tabela, celula)
    mestres = _mestres_da_faixa(tabela, r, n_r, c, n_c)
    cursor.beginEditBlock()
    try:
        if len(mestres) > 1 and mesclar_antes:
            tabela.mergeCells(r, c, n_r, n_c)
            mestres = [(r, c)]
        ancoras = []
        for mr, mc in mestres:
            ancora = tabela.cellAt(mr, mc).firstCursorPosition()
            ancora.setKeepPositionOnInsert(True)
            ancoras.append(ancora)
        primeira = ancoras[0]
        # de tras para frente: dividir uma celula desloca so' as que vem depois dela
        for ancora in reversed(ancoras):
            if not _dividir_na_grade(tabela, ancora, colunas, linhas):
                break  # passou do limite no meio da selecao: o que ja' foi dividido fica
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(primeira).firstCursorPosition())
    return True


def dividir_celula(editor) -> bool:
    """Divide com o tamanho padrao do dialogo (sem dialogo): a celula mesclada volta ao que era,
    a comum ganha uma coluna."""
    tabela, _celula, cursor = _celula_atual(editor)
    if tabela is None:
        return False
    colunas, linhas = padrao_da_divisao(cursor)
    return dividir_celulas(editor, colunas, linhas)


def tabelas_do_documento(doc) -> list[QTextTable]:
    """Todas as tabelas, inclusive as aninhadas."""
    saida: list[QTextTable] = []
    pilha = [doc.rootFrame()]
    while pilha:
        quadro = pilha.pop()
        for filho in quadro.childFrames():
            if isinstance(filho, QTextTable):
                saida.append(filho)
            pilha.append(filho)
    return saida


def ajustar_tabelas_coladas(editor) -> int:
    """Tabela que entrou por HTML (colar) vira tabela do EditDoc: largura fixa, borda
    colapsada e as bordas do "Table Grid". Sem isto ela aparece com a borda dupla do
    HTML na tela e com a grade simples depois de salvar. Devolve quantas ajustou."""
    from editdoc.ponte_qt import de_qt

    corpo = editor.configuracao_pagina().corpo_largura_tw()
    ajustadas = 0
    for tabela in tabelas_do_documento(editor.document()):
        if tabela.format().hasProperty(para_qt.PROP_TABELA):
            continue
        cabecalho = tabela.format().headerRowCount()
        modelo = Tabela(colunas_tw=de_qt.larguras_tw(tabela, corpo), layout_fixo=True)
        formato = para_qt.formato_da_tabela(modelo)
        formato.setHeaderRowCount(cabecalho)
        tabela.setFormat(formato)
        for r in range(tabela.rows()):
            for c in range(tabela.columns()):
                celula = tabela.cellAt(r, c)
                if celula.row() == r and celula.column() == c and \
                        not celula.format().hasProperty(para_qt.PROP_CELULA):
                    celula.setFormat(para_qt.formato_da_celula(Celula()))
        para_qt.aplicar_formatos_das_celulas(tabela)
        ajustadas += 1
    return ajustadas


def proxima_celula(tabela: QTextTable, celula, para_tras: bool):
    """Celula seguinte (ou anterior) na ordem de leitura; None se nao houver."""
    inicios = [(r, c) for r in range(tabela.rows()) for c in range(tabela.columns())
               if tabela.cellAt(r, c).row() == r and tabela.cellAt(r, c).column() == c]
    atual = inicios.index((celula.row(), celula.column()))
    alvo = atual - 1 if para_tras else atual + 1
    if 0 <= alvo < len(inicios):
        return tabela.cellAt(*inicios[alvo])
    return None
