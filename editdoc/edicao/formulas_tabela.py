"""Formula de tabela (0.1.48): inserir e editar o campo `=` e dar a ele o resultado do F9.

A conta e' de `modelo/formulas_tabela.py` (sem Qt). Aqui o texto das celulas vira a grade, o campo
entra na celula (as marcas de inicio e fim com o resultado em cache entre elas, como todo campo
complexo: `= SUM(ABOVE) \\# "0,00"` no arquivo) e o F9 (`edicao/campos_calculados.trocas`) chama
`resultado` para cada campo `=` do documento, com a grade da tabela em que ele esta'. Uma formula
fora de tabela fica como veio (o Word tambem nao calcula).
"""

from __future__ import annotations

from PySide6.QtGui import QTextCharFormat, QTextCursor

from editdoc.edicao import sumario as ed_sumario
from editdoc.edicao import tabelas as ed_tabelas
from editdoc.modelo import formulas_tabela as mod
from editdoc.modelo.documento import CARACTERE_OBJETO, Campo, MarcaCampo
from editdoc.ponte_qt import links as pq_links
from editdoc.ponte_qt import marcas as pq_marcas


def _texto_da_celula(celula) -> str:
    cur = celula.firstCursorPosition()
    cur.setPosition(celula.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    texto = cur.selectedText().replace(CARACTERE_OBJETO, "")
    for ch in (" ", " ", " "):
        texto = texto.replace(ch, " ")
    return texto


def grade_da_tabela(tabela) -> mod.Grade:
    """O texto de cada celula; None onde a celula e' a continuacao de uma mesclada."""
    celulas = []
    for r in range(tabela.rows()):
        linha = []
        for c in range(tabela.columns()):
            cel = tabela.cellAt(r, c)
            linha.append(_texto_da_celula(cel) if cel.row() == r and cel.column() == c else None)
        celulas.append(linha)
    return mod.Grade(celulas)


def _celula_em(doc, pos: int):
    """(tabela, linha, coluna) da celula que tem a posicao; None se esta' fora de tabela."""
    cur = QTextCursor(doc)
    cur.setPosition(pos)
    tabela = cur.currentTable()
    if tabela is None:
        return None
    cel = tabela.cellAt(cur)
    return tabela, cel.row(), cel.column()


def resultado(doc, pos: int, campo: Campo, memoria: dict | None = None) -> str | None:
    """O texto que o campo `=` que comeca em `pos` mostra agora; None se nao e' formula calculavel
    ou se esta' fora de tabela. `memoria`: a grade de cada tabela, para nao ler de novo a cada campo
    do mesmo F9."""
    if not mod.eh_formula(campo.instrucao()) or any(not isinstance(p, str) for p in campo.codigo):
        return None  # campo dentro do codigo: so' o Word sabe
    achada = _celula_em(doc, pos)
    if achada is None:
        return None
    tabela, linha, coluna = achada
    if memoria is None:
        grade = grade_da_tabela(tabela)
    else:
        chave = tabela.firstPosition()
        grade = memoria.get(chave)
        if grade is None:
            grade = memoria[chave] = grade_da_tabela(tabela)
    return mod.avaliar(campo.instrucao(), grade, linha, coluna)


# -- inserir e editar ------------------------------------------------------------------------------

def _formula_em(doc, pos: int):
    """(inicio, fim, campo) da formula `=` que contem a posicao; None se nao ha'."""
    achada = None
    for ini, fim, campo in ed_sumario.campos(doc):
        if ini <= pos <= fim + 1 and mod.eh_formula(campo.instrucao()):
            achada = (ini, fim, campo)  # o de dentro, se um campo contiver o outro
    return achada


def formula_do_cursor(editor) -> tuple[str, str] | None:
    """(formula com `=`, quadro) do campo `=` onde o cursor esta'; None se o cursor nao esta' numa."""
    cursor = editor.textCursor()
    achada = _formula_em(cursor.document(), cursor.position())
    if achada is None:
        return None
    partes = mod.partir_instrucao(achada[2].instrucao())
    if partes is None:
        return None
    return "=" + partes[0], partes[1] or ""


def sugestao(editor) -> str:
    """A formula que o dialogo oferece: a do campo do cursor, ou a soma da coluna (ou da linha)."""
    atual = formula_do_cursor(editor)
    if atual is not None:
        return atual[0]
    cursor = editor.textCursor()
    achada = _celula_em(cursor.document(), cursor.position())
    if achada is None:
        return "=SUM(ABOVE)"
    tabela, linha, coluna = achada
    return mod.sugerir(grade_da_tabela(tabela), linha, coluna)


def previa(editor, formula: str, quadro: str | None) -> str:
    """O resultado que a formula daria na celula do cursor (para o dialogo); "" se nao calcula."""
    if mod.problema_da_formula(formula, quadro) is not None:
        return ""
    cursor = editor.textCursor()
    achada = _celula_em(cursor.document(), cursor.position())
    if achada is None:
        return ""
    tabela, linha, coluna = achada
    return mod.avaliar(mod.instrucao_da_formula(formula, quadro), grade_da_tabela(tabela),
                       linha, coluna) or ""


def problema_de_inserir(editor, formula: str, quadro: str | None = None) -> str | None:
    """Por que a formula nao entra no cursor; None se entra."""
    cursor = editor.textCursor()
    if cursor.currentTable() is None:
        return "A fórmula só pode ser inserida numa célula de tabela."
    if cursor.hasComplexSelection():
        return "Selecione uma célula só, ou ponha o cursor na célula da fórmula."
    if ed_tabelas._controle(editor):
        return ("Não é possível inserir a fórmula com o controle de alterações ligado. Desligue o "
                "controle e tente de novo.")
    problema = mod.problema_da_formula(formula, quadro)
    if problema is not None:
        return problema
    achada = _celula_em(cursor.document(), cursor.position())
    if achada is not None:
        tabela, linha, coluna = achada
        if mod.avaliar(mod.instrucao_da_formula(formula, quadro), grade_da_tabela(tabela),
                       linha, coluna) is None:
            return "A fórmula usa uma função ou um nome que o EditDoc não calcula."
    return None


def inserir(editor, formula: str, quadro: str | None = None) -> str | None:
    """Poe o campo `=` no cursor (ou troca o do cursor, se o cursor esta' num) com o resultado de
    agora em cache. Um passo de desfazer. None se fez; senao o motivo da recusa."""
    problema = problema_de_inserir(editor, formula, quadro)
    if problema is not None:
        return problema
    cursor = editor.textCursor()
    doc = cursor.document()
    achada = _formula_em(doc, cursor.position())
    instrucao = mod.instrucao_da_formula(formula, quadro)
    c = QTextCursor(doc)
    c.beginEditBlock()
    try:
        if achada is not None:
            ini, fim, _campo = achada
            base = pq_links.formato_em(doc, ini + 1) if fim > ini + 1 else None
            vizinho = ed_sumario.formato_limpo(
                base if base is not None else pq_links.formato_em(doc, ini) or QTextCharFormat())
            c.setPosition(ini)
            c.setPosition(fim + 1, QTextCursor.MoveMode.KeepAnchor)
            c.removeSelectedText()
        else:
            c.setPosition(cursor.selectionStart())
            if cursor.hasSelection():
                c.setPosition(cursor.selectionEnd(), QTextCursor.MoveMode.KeepAnchor)
                vizinho = ed_sumario.formato_limpo(c.charFormat())
                c.removeSelectedText()
            else:
                vizinho = ed_sumario.formato_limpo(c.charFormat())
        pos = c.position()
        pq_marcas.inserir(c, MarcaCampo("inicio", Campo(codigo=(instrucao,))), vizinho)
        c.insertText("0", vizinho)  # o resultado de verdade entra abaixo, com a grade de agora
        pq_marcas.inserir(c, MarcaCampo("fim"), vizinho)
        fim_do_campo = c.position()
        texto = _calcular_no(doc, pos, instrucao)
        if texto is not None:
            c.setPosition(pos + 1)
            c.setPosition(fim_do_campo - 1, QTextCursor.MoveMode.KeepAnchor)
            c.insertText(texto, vizinho)
    finally:
        c.endEditBlock()
    final = QTextCursor(doc)
    final.setPosition(pos)
    # depois da marca de fim (que pode ter mudado de lugar com o texto novo)
    for ini, fim, campo in ed_sumario.campos(doc):
        if ini == pos:
            final.setPosition(fim + 1)
            break
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    return None


def _calcular_no(doc, pos: int, instrucao: str) -> str | None:
    achada = _celula_em(doc, pos)
    if achada is None:
        return None
    tabela, linha, coluna = achada
    return mod.avaliar(instrucao, grade_da_tabela(tabela), linha, coluna)
