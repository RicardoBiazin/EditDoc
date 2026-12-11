"""Converter texto em tabela e tabela em texto (0.1.48), como no Word. Um passo de desfazer cada.

- Texto em tabela: os paragrafos da selecao viram as linhas, e cada um e' partido por tabulacao,
  ponto e virgula ou virgula nas colunas; com "paragrafo" cada paragrafo e' uma celula e o dialogo
  diz quantas colunas (as celulas enchem a grade linha por linha). A tabela leva as bordas do
  "Table Grid" e colunas iguais, como Inserir tabela. O conteudo de cada celula e' o trecho do
  paragrafo (runs, campos, imagens) copiado como fragmento, e o primeiro paragrafo da celula leva o
  formato do paragrafo de origem. Recusa a selecao dentro de tabela, o paragrafo com nota ou quebra
  de secao, o campo, marcador ou comentario que a divisao partiria, e o controle de alteracoes ligado.
- Tabela em texto: a tabela inteira (o cursor nela, ou a selecao de celulas que cobre todas as
  linhas) vira um paragrafo por linha, com as celulas separadas por tabulacao, ponto e virgula ou
  virgula, ou um paragrafo por celula. O que cada celula tinha (runs, paragrafos, imagens) volta
  como esta': a celula de varios paragrafos vira varios paragrafos. A celula mesclada entra uma vez.
  Recusa a tabela que tem outra tabela dentro, a selecao de so' algumas linhas, o controle de
  alteracoes ligado e a linha com revisao pendente.
"""

from __future__ import annotations

import math

from PySide6.QtGui import QTextCursor, QTextDocumentFragment

from editdoc.edicao import classificar as ed_classificar
from editdoc.edicao import tabelas as ed_tabelas
from editdoc.edicao import tabelas_layout as tl
from editdoc.modelo.classificar import SEPARADORES
from editdoc.ponte_qt import para_qt
from editdoc.ponte_qt import revisoes as pq_revisoes

#: Os separadores que o dialogo oferece, na ordem. "paragrafo" nao e' caractere: cada paragrafo e'
#: uma celula.
SEPARADORES_DA_CONVERSAO = ("tabulacao", "ponto_e_virgula", "virgula", "paragrafo")


def _caractere(nome: str) -> str | None:
    return SEPARADORES.get(nome)


# -- texto em tabela -------------------------------------------------------------------------------

def _partes_do_bloco(bloco, separador: str | None) -> list[tuple[int, int]]:
    """Os trechos [a, b) do documento em que o separador parte o paragrafo."""
    texto = bloco.text()
    base = bloco.position()
    if not separador:
        return [(base, base + len(texto))]
    saida, inicio = [], 0
    for i, ch in enumerate(texto):
        if ch == separador:
            saida.append((base + inicio, base + i))
            inicio = i + 1
    saida.append((base + inicio, base + len(texto)))
    return saida


def problema_de_texto_em_tabela(editor, separador: str, colunas: int = 1) -> str | None:
    """Por que a selecao nao vira tabela; None se vira. `separador`: um de
    `SEPARADORES_DA_CONVERSAO`; `colunas` so' vale com "paragrafo"."""
    if separador not in SEPARADORES_DA_CONVERSAO:
        return "Escolha como separar o texto."
    cursor = editor.textCursor()
    if not cursor.hasSelection():
        return "Selecione o texto que será convertido em tabela."
    if cursor.hasComplexSelection() or cursor.currentTable() is not None:
        return "O texto já está em uma tabela."
    if ed_tabelas._controle(editor):
        return ("Não é possível converter com o controle de alterações ligado. Desligue o controle "
                "e tente de novo.")
    blocos = ed_classificar._blocos_da_selecao(cursor)
    if not blocos:
        return "Selecione o texto que será convertido em tabela."
    if len(blocos) > ed_tabelas.LINHAS_MAXIMAS * 2:
        return f"São parágrafos demais para uma tabela (o limite é {ed_tabelas.LINHAS_MAXIMAS} linhas)."
    caractere = _caractere(separador)
    if separador == "paragrafo":
        if not 1 <= colunas <= ed_tabelas.COLUNAS_MAXIMAS:
            return f"A tabela pode ter de 1 a {ed_tabelas.COLUNAS_MAXIMAS} colunas."
        n_colunas, n_linhas = colunas, math.ceil(len(blocos) / colunas)
    else:
        n_colunas = max(len(_partes_do_bloco(b, caractere)) for b in blocos)
        n_linhas = len(blocos)
    if not ed_tabelas.pode_inserir(n_linhas, n_colunas):
        return (f"A tabela teria {n_linhas} linhas e {n_colunas} colunas; o limite é "
                f"{ed_tabelas.LINHAS_MAXIMAS} linhas, {ed_tabelas.COLUNAS_MAXIMAS} colunas e "
                f"{ed_tabelas.CELULAS_MAXIMAS} células.")
    for bloco in blocos:
        if pq_revisoes.bloco_revisado(bloco):
            return ("Há parágrafos com alterações controladas pendentes. Aceite ou rejeite as "
                    "alterações antes de converter.")
        for a, b in _partes_do_bloco(bloco, None if separador == "paragrafo" else caractere):
            if not ed_classificar._marcas_ficam_inteiras(
                    ed_classificar._marcas_do_bloco(bloco, a, b)):
                return ("Há texto com nota, quebra de seção, campo, marcador ou comentário que a "
                        "divisão partiria ao meio. Mude o separador ou tire esse texto da seleção.")
    return None


def texto_em_tabela(editor, separador: str, colunas: int = 1) -> str | None:
    """Converte os paragrafos da selecao em tabela. None se fez; senao o motivo da recusa."""
    problema = problema_de_texto_em_tabela(editor, separador, colunas)
    if problema is not None:
        return problema
    cursor = editor.textCursor()
    doc = cursor.document()
    blocos = ed_classificar._blocos_da_selecao(cursor)
    caractere = _caractere(separador)
    # as celulas, lidas antes de mexer: (fragmento, formato do paragrafo, formato do caractere)
    linhas: list[list[tuple]] = []
    if separador == "paragrafo":
        celulas = []
        for bloco in blocos:
            a, b = bloco.position(), bloco.position() + len(bloco.text())
            celulas.append(_ler_trecho(doc, bloco, a, b))
        for i in range(0, len(celulas), colunas):
            linhas.append(celulas[i:i + colunas])
    else:
        for bloco in blocos:
            linhas.append([_ler_trecho(doc, bloco, a, b)
                           for a, b in _partes_do_bloco(bloco, caractere)])
    n_colunas = max(len(linha) for linha in linhas)
    ultimo = blocos[-1]
    inicio = blocos[0].position()
    fim = ultimo.position() + len(ultimo.text())
    proximo = ultimo.next()
    proximo_formato = proximo.blockFormat() if proximo.isValid() else None
    proximo_char = proximo.charFormat() if proximo.isValid() else None
    proximo_em_tabela = (proximo.isValid() and QTextCursor(proximo).currentTable() is not None)
    editar = QTextCursor(doc)
    editar.beginEditBlock()
    try:
        editar.setPosition(inicio)
        editar.setPosition(fim, QTextCursor.MoveMode.KeepAnchor)
        editar.removeSelectedText()  # fica um paragrafo vazio, o do primeiro
        editar.setPosition(inicio)
        editor.setTextCursor(editar)
        tabela = ed_tabelas.inserir_tabela(editor, len(linhas), n_colunas)  # o limite ja' foi conferido
        for r, linha in enumerate(linhas):
            for c, (fragmento, formato_bloco, formato_char) in enumerate(linha):
                cel = tabela.cellAt(r, c)
                cur = cel.firstCursorPosition()
                inicio_da_celula = cur.position()
                cur.insertFragment(fragmento)
                primeiro = QTextCursor(doc)
                primeiro.setPosition(inicio_da_celula)
                primeiro.setBlockFormat(formato_bloco)
                primeiro.setBlockCharFormat(formato_char)
        # o paragrafo vazio que sobra depois da tabela some quando ha' texto logo a seguir
        if proximo_formato is not None and not proximo_em_tabela:
            depois = doc.findBlock(tabela.lastPosition() + 1)
            if depois.isValid() and depois.text() == "" and depois.next().isValid():
                c = QTextCursor(depois)
                c.deleteChar()
                c.setBlockFormat(proximo_formato)
                c.setBlockCharFormat(proximo_char)
    finally:
        editar.endEditBlock()
    editor.setTextCursor(tabela.cellAt(0, 0).firstCursorPosition())
    return None


def _ler_trecho(doc, bloco, a: int, b: int) -> tuple:
    cur = QTextCursor(doc)
    cur.setPosition(a)
    cur.setPosition(b, QTextCursor.MoveMode.KeepAnchor)
    return QTextDocumentFragment(cur), bloco.blockFormat(), bloco.charFormat()


# -- tabela em texto -------------------------------------------------------------------------------

def _tem_tabela_dentro(tabela) -> bool:
    return any(hasattr(f, "cellAt") for f in tabela.childFrames())


def problema_de_tabela_em_texto(editor, separador: str) -> str | None:
    """Por que a tabela do cursor nao vira texto; None se vira."""
    if separador not in SEPARADORES_DA_CONVERSAO:
        return "Escolha como separar o texto."
    ctx = tl._contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, cursor, (r, n_r, _c, _n_c) = ctx
    if cursor.hasComplexSelection() and n_r < tabela.rows():
        return ("Só dá para converter a tabela inteira. Ponha o cursor na tabela, ou selecione "
                "todas as linhas.")
    if ed_tabelas._controle(editor):
        return ("Não é possível converter com o controle de alterações ligado. Desligue o controle "
                "e tente de novo.")
    if _tem_tabela_dentro(tabela):
        return "A tabela tem outra tabela dentro de uma célula. Converta primeiro a de dentro."
    for linha in range(tabela.rows()):
        for coluna in range(tabela.columns()):
            dado = tl._dado_da_celula(tabela.cellAt(linha, coluna))
            marcas = str(dado.get("extras") or "") + str(dado.get("extras_linha") or "")
            if any(m in marcas for m in tl._MARCAS_DE_REVISAO):
                return ("Há linhas com alterações controladas pendentes. Aceite ou rejeite as "
                        "alterações antes de converter.")
    return None


def tabela_em_texto(editor, separador: str) -> str | None:
    """Converte a tabela do cursor em paragrafos. None se fez; senao o motivo da recusa."""
    problema = problema_de_tabela_em_texto(editor, separador)
    if problema is not None:
        return problema
    tabela, cursor, _faixa = tl._contexto(editor)
    doc = cursor.document()
    caractere = _caractere(separador)
    # cada linha: as celulas proprias (a continuacao de uma mesclada nao entra), com o conteudo
    linhas: list[list[tuple]] = []
    for r in range(tabela.rows()):
        linha = []
        for c in range(tabela.columns()):
            cel = tabela.cellAt(r, c)
            if cel.row() != r or cel.column() != c:
                continue
            ini = cel.firstCursorPosition()
            bloco = ini.block()
            fim = cel.lastCursorPosition().position()
            cur = QTextCursor(doc)
            cur.setPosition(ini.position())
            cur.setPosition(fim, QTextCursor.MoveMode.KeepAnchor)
            linha.append((QTextDocumentFragment(cur), bloco.blockFormat(), bloco.charFormat()))
        linhas.append(linha)
    depois = doc.findBlock(tabela.lastPosition() + 1)
    formato_depois = depois.blockFormat()
    char_depois = depois.charFormat()
    formato_depois.clearProperty(para_qt.PROP_ESTRUTURAL)
    cursor.beginEditBlock()
    try:
        # o cursor fica dentro da tabela: o excluir_tabela usa o do editor
        editor.setTextCursor(tabela.cellAt(0, 0).firstCursorPosition())
        ed_tabelas.excluir_tabela(editor)
        c = editor.textCursor()
        primeiro_bloco_n = c.blockNumber()
        for linha in linhas:
            for k, (fragmento, formato_bloco, formato_char) in enumerate(linha):
                if k > 0:
                    if caractere is not None:
                        c.insertText(caractere)
                    else:
                        c.insertBlock(formato_depois, char_depois)
                inicio = c.position()
                c.insertFragment(fragmento)
                if k == 0 or caractere is None:
                    primeiro = QTextCursor(doc)
                    primeiro.setPosition(inicio)
                    primeiro.setBlockFormat(formato_bloco)
                    primeiro.setBlockCharFormat(formato_char)
            c.insertBlock(formato_depois, char_depois)
    finally:
        cursor.endEditBlock()
    final = QTextCursor(doc.findBlockByNumber(primeiro_bloco_n))
    editor.setTextCursor(final)
    return None


def separador_provavel(editor) -> tuple[str, int]:
    """(separador, colunas) que o dialogo de texto em tabela oferece: a tabulacao se a selecao a
    tem; o ponto e virgula ou a virgula se todo paragrafo tem; senao cada paragrafo e' uma celula."""
    cursor = editor.textCursor()
    if not cursor.hasSelection():
        return "tabulacao", 2
    textos = [b.text() for b in ed_classificar._blocos_da_selecao(cursor)[:ed_tabelas.LINHAS_MAXIMAS]]
    cheios = [t for t in textos if t.strip()]
    for nome in ("tabulacao", "ponto_e_virgula", "virgula"):
        ch = SEPARADORES[nome]
        if nome == "tabulacao" and any(ch in t for t in textos):
            return nome, max(t.count(ch) for t in textos) + 1
        if nome != "tabulacao" and cheios and all(ch in t for t in cheios):
            return nome, max(t.count(ch) for t in cheios) + 1
    return "paragrafo", 2
