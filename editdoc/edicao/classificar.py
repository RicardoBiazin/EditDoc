"""Classificar (0.1.48): as linhas de uma tabela e os paragrafos de uma selecao, como no Word.

Quem decide a ordem e' `modelo/classificar.py` (chaves, numero, data, estavel); aqui o texto e' lido
do documento, comparado pelo QCollator do pt-BR (a ordem de dicionario do sistema: acento depois da
letra pura, "ç" junto do "c") e as linhas ou os paragrafos mudam de lugar num passo de desfazer.

- Tabela: a linha anda inteira (conteudo, formato do paragrafo, fundo, bordas, altura e o w:trPr
  dela). A linha de cabecalho (a que repete no alto, `w:tblHeader`) e a primeira, se o dialogo disser
  que a lista tem cabecalho, ficam. Recusa, com o motivo, a tabela com celula mesclada nas linhas que
  seriam movidas (a celula mesclada nao tem lugar certo ao mudar de linha), o controle de alteracoes
  ligado e a linha com revisao pendente.
- Paragrafos: cada paragrafo da selecao troca de lugar com o conteudo e o formato dele (runs, lista,
  alinhamento, estilo). Recusa a selecao que atravessa tabela, o paragrafo com quebra de secao ou
  nota, com marca de campo, marcador ou comentario que ficaria partido, e com revisao pendente.
  Campos: "Paragrafos" e "Campo N" (o texto entre os separadores do paragrafo: tabulacao, ponto e
  virgula ou virgula).
"""

from __future__ import annotations

from PySide6.QtCore import QCollator, QLocale, Qt
from PySide6.QtGui import QTextBlock, QTextCursor, QTextDocumentFragment

from editdoc.edicao import tabelas as ed_tabelas
from editdoc.edicao import tabelas_layout as tl
from editdoc.modelo import classificar as mod
from editdoc.modelo.classificar import Chave, Opcoes
from editdoc.modelo.documento import CARACTERE_OBJETO, MarcaCampo, MarcaComentario, Marcador
from editdoc.ponte_qt import marcas as pq_marcas
from editdoc.ponte_qt import notas as pq_notas
from editdoc.ponte_qt import para_qt
from editdoc.ponte_qt import revisoes as pq_revisoes
from editdoc.ponte_qt import secoes as pq_secoes

__all__ = ["Chave", "Opcoes", "classificar_paragrafos", "classificar_tabela", "comparar_texto",
           "contar_campos", "padrao_da_tabela", "problema_dos_paragrafos", "problema_da_tabela"]

_COLETORES: dict[bool, QCollator] = {}


def _coletor(ignora_caixa: bool) -> QCollator:
    c = _COLETORES.get(ignora_caixa)
    if c is None:
        c = QCollator(QLocale("pt_BR"))
        c.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive if ignora_caixa
                             else Qt.CaseSensitivity.CaseSensitive)
        _COLETORES[ignora_caixa] = c
    return c


def comparar_texto(a: str, b: str, ignora_caixa: bool = True) -> int:
    """-1, 0 ou 1 na ordem de dicionario do pt-BR (QCollator; ICU quando o Qt tem)."""
    r = _coletor(ignora_caixa).compare(a, b)
    return (r > 0) - (r < 0)


def _limpo(texto: str) -> str:
    """Texto de uma celula ou paragrafo sem marcas, objetos e quebras de linha."""
    texto = texto.replace(CARACTERE_OBJETO, "")
    for ch in (" ", " ", " "):
        texto = texto.replace(ch, " ")
    return texto


def _texto_da_celula(celula) -> str:
    cur = celula.firstCursorPosition()
    cur.setPosition(celula.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    return _limpo(cur.selectedText())


# -- tabela --------------------------------------------------------------------------------------

def padrao_da_tabela(editor) -> tuple[int, int, bool, bool] | None:
    """(coluna do cursor, colunas, a tabela tem linha de cabecalho, ha' selecao de varias linhas) que
    o dialogo oferece; None fora de tabela."""
    ctx = tl._contexto(editor)
    if ctx is None:
        return None
    tabela, _cursor, (_r, n_r, c, _n_c) = ctx
    return c, tabela.columns(), tabela.format().headerRowCount() > 0, n_r > 1


def cabecalhos_da_tabela(editor) -> list[str]:
    """O texto de cada coluna na primeira linha (para o dialogo mostrar "Nome (Coluna 1)")."""
    ctx = tl._contexto(editor)
    if ctx is None:
        return []
    tabela = ctx[0]
    saida = []
    for c in range(tabela.columns()):
        cel = tabela.cellAt(0, c)
        saida.append(_texto_da_celula(cel).strip()[:40] if cel.column() == c else "")
    return saida


def problema_da_tabela(editor, opcoes: Opcoes, cabecalho: bool = False,
                       so_selecao: bool = False) -> str | None:
    """Por que nao da' para classificar a tabela do cursor; None se da'."""
    ctx = tl._contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, _cursor, faixa = ctx
    problema = mod.problema_das_opcoes(opcoes, tabela.columns())
    if problema is not None:
        return problema
    if ed_tabelas._controle(editor):
        return ("Não é possível classificar com o controle de alterações ligado: as linhas mudariam "
                "de lugar sem marca de revisão. Desligue o controle e tente de novo.")
    inicio, fim = tl._linhas_a_ordenar(tabela, faixa, cabecalho, so_selecao)
    if fim - inicio < 2:
        return "Há menos de duas linhas para classificar."
    if fim - inicio > mod.LINHAS_MAXIMAS:
        return f"A classificação vai até {mod.LINHAS_MAXIMAS} linhas."
    for r in range(inicio, fim):
        for c in range(tabela.columns()):
            cel = tabela.cellAt(r, c)
            if cel.row() != r or cel.rowSpan() > 1:
                return ("Não é possível classificar uma tabela com células mescladas na vertical. "
                        "Divida as células mescladas e tente de novo.")
            if cel.columnSpan() > 1:
                return ("Não é possível classificar linhas com células mescladas na horizontal. "
                        "Divida as células mescladas e tente de novo.")
            dado = tl._dado_da_celula(cel)
            marcas = str(dado.get("extras") or "") + str(dado.get("extras_linha") or "")
            if any(m in marcas for m in tl._MARCAS_DE_REVISAO):
                return ("Há linhas com alterações controladas pendentes. Aceite ou rejeite as "
                        "alterações antes de classificar.")
    return None


def classificar_tabela(editor, opcoes: Opcoes, cabecalho: bool = False,
                       so_selecao: bool = False) -> str | None:
    """Classifica as linhas da tabela do cursor. None se fez (ou se ja' estava na ordem); senao o
    motivo da recusa, sem mudar nada. Um passo de desfazer."""
    problema = problema_da_tabela(editor, opcoes, cabecalho, so_selecao)
    if problema is not None:
        return problema
    tabela, cursor, faixa = tl._contexto(editor)
    inicio, fim = tl._linhas_a_ordenar(tabela, faixa, cabecalho, so_selecao)
    linhas = list(range(inicio, fim))
    colunas = tabela.columns()
    textos = [[_texto_da_celula(tabela.cellAt(r, c)) for c in range(colunas)] for r in linhas]
    nova = [linhas[i] for i in mod.ordem(textos, opcoes, comparar_texto)]
    if nova == linhas:
        return None
    # tudo o que vai mudar de lugar, lido antes de mexer: a celula guardada ficaria invalida
    guardado = {}
    for r in linhas:
        for c in range(colunas):
            cel = tabela.cellAt(r, c)
            cur = cel.firstCursorPosition()
            bloco = cur.block()
            cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
            guardado[(r, c)] = (QTextDocumentFragment(cur), bloco.blockFormat(), bloco.charFormat(),
                                cel.format().toTableCellFormat())
    cursor.beginEditBlock()
    try:
        for destino, origem in zip(linhas, nova):
            if destino == origem:
                continue
            for c in range(colunas):
                _trocar_celula(tabela, destino, c, guardado[(origem, c)])
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(faixa[0], faixa[2]).firstCursorPosition())
    return None


def _trocar_celula(tabela, r: int, c: int, origem: tuple) -> None:
    """Poe na celula (r, c) o conteudo e o formato guardados de outra celula. O JSON da celula vai
    inteiro: a altura e o w:trPr da linha andam com ela."""
    fragmento, formato_bloco, formato_char, formato_celula = origem
    cel = tabela.cellAt(r, c)
    cur = cel.firstCursorPosition()
    inicio = cur.position()
    cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    cur.removeSelectedText()
    cur.insertFragment(fragmento)
    # o primeiro paragrafo da celula nao leva o formato do fragmento: poe o de origem
    primeiro = QTextCursor(tabela.document())
    primeiro.setPosition(inicio)
    primeiro.setBlockFormat(formato_bloco)
    primeiro.setBlockCharFormat(formato_char)
    tabela.cellAt(r, c).setFormat(formato_celula)


# -- paragrafos ----------------------------------------------------------------------------------

def _blocos_da_selecao(cursor: QTextCursor) -> list[QTextBlock]:
    """Os paragrafos tocados pela selecao. A selecao que termina no comeco de um paragrafo nao o
    inclui (quem seleciona de cima para baixo ate' o comeco do seguinte nao o escolheu)."""
    doc = cursor.document()
    a, b = cursor.selectionStart(), cursor.selectionEnd()
    primeiro = doc.findBlock(a)
    ultimo = doc.findBlock(b)
    if b > a and ultimo.position() == b and ultimo.blockNumber() > primeiro.blockNumber():
        ultimo = ultimo.previous()
    blocos = []
    bloco = primeiro
    while bloco.isValid() and bloco.blockNumber() <= ultimo.blockNumber():
        blocos.append(bloco)
        bloco = bloco.next()
    return blocos


def _lugar_do_bloco(bloco: QTextBlock):
    """Onde o paragrafo esta': None no corpo, ou (tabela, linha, coluna) na celula."""
    cur = QTextCursor(bloco)
    tabela = cur.currentTable()
    if tabela is None:
        return None
    cel = tabela.cellAt(cur)
    return (tabela.firstPosition(), cel.row(), cel.column())


def _marcas_do_bloco(bloco: QTextBlock, a: int | None = None, b: int | None = None) -> list:
    """As marcas (campo, marcador, comentario...) do paragrafo, na ordem; com `a` e `b`, so' as das
    posicoes [a, b) do documento. Nota e quebra de secao entram como o inteiro do tipo do objeto."""
    saida = []
    it = bloco.begin()
    while not it.atEnd():
        frag = it.fragment()
        if frag.isValid():
            fmt = frag.charFormat()
            eh_marca = pq_marcas.eh_marca(fmt)
            if eh_marca or fmt.objectType() in (pq_notas.TIPO_NOTA, pq_secoes.TIPO_QUEBRA):
                marca = pq_marcas.marca_de(fmt) if eh_marca else fmt.objectType()
                for i, ch in enumerate(frag.text()):
                    pos = frag.position() + i
                    if ch == CARACTERE_OBJETO and (a is None or a <= pos < b):
                        saida.append(marca)
        it += 1
    return saida


def _marcas_ficam_inteiras(marcas: list) -> bool:
    """Cada campo, marcador e comentario abre e fecha dentro do mesmo paragrafo."""
    campos = 0
    saldo: dict = {}
    for m in marcas:
        if isinstance(m, int) or m is None:
            return False  # nota, quebra de secao ou marca que o EditDoc nao conhece
        if isinstance(m, MarcaCampo):
            campos += 1 if m.tipo == "inicio" else -1
            if campos < 0:
                return False
        elif isinstance(m, Marcador):
            saldo[("m", m.nome)] = saldo.get(("m", m.nome), 0) + (1 if m.tipo == "inicio" else -1)
        elif isinstance(m, MarcaComentario):
            chave = ("c", m.id)
            if m.tipo == "inicio":
                saldo[chave] = saldo.get(chave, 0) + 1
            elif m.tipo == "fim":
                saldo[chave] = saldo.get(chave, 0) - 1
        else:
            return False  # controle de conteudo, movimento de revisao...
    return campos == 0 and all(v == 0 for v in saldo.values())


def contar_campos(editor, separador: str | None) -> int:
    """Quantos campos o maior paragrafo da selecao tem com esse separador (o "Campo N" do dialogo)."""
    cursor = editor.textCursor()
    if not cursor.hasSelection():
        return 1
    mais = 1
    for bloco in _blocos_da_selecao(cursor)[:mod.LINHAS_MAXIMAS]:
        mais = max(mais, len(mod.campos_do_texto(bloco.text(), separador)))
    return min(mais, 99)


def problema_dos_paragrafos(editor, opcoes: Opcoes, separador: str | None = None) -> str | None:
    """Por que nao da' para classificar os paragrafos da selecao; None se da'."""
    cursor = editor.textCursor()
    if not cursor.hasSelection():
        return "Selecione os parágrafos que serão classificados."
    if cursor.hasComplexSelection():
        return "A seleção de células não pode ser classificada como parágrafos. Use Classificar na tabela."
    blocos = _blocos_da_selecao(cursor)
    if len(blocos) < 2:
        return "Há menos de dois parágrafos para classificar."
    if len(blocos) > mod.LINHAS_MAXIMAS:
        return f"A classificação vai até {mod.LINHAS_MAXIMAS} parágrafos."
    if ed_tabelas._controle(editor):
        return ("Não é possível classificar com o controle de alterações ligado: os parágrafos "
                "mudariam de lugar sem marca de revisão. Desligue o controle e tente de novo.")
    problema = mod.problema_das_opcoes(opcoes, contar_campos(editor, separador) + 1)
    if problema is not None:
        return problema
    lugar = _lugar_do_bloco(blocos[0])
    for bloco in blocos:
        if _lugar_do_bloco(bloco) != lugar:
            return ("A seleção atravessa uma tabela. Classifique só os parágrafos de fora da tabela, "
                    "ou os de uma única célula.")
        if pq_revisoes.bloco_revisado(bloco):
            return ("Há parágrafos com alterações controladas pendentes. Aceite ou rejeite as "
                    "alterações antes de classificar.")
        if not _marcas_ficam_inteiras(_marcas_do_bloco(bloco)):
            return ("Há parágrafos com nota, quebra de seção, campo, marcador ou comentário que "
                    "ficaria partido ao mudar de lugar. Tire-os da seleção e tente de novo.")
    return None


def classificar_paragrafos(editor, opcoes: Opcoes, separador: str | None = None) -> str | None:
    """Classifica os paragrafos da selecao. `separador`: o caractere que parte o paragrafo em campos
    (tabulacao, ponto e virgula ou virgula); a chave de campo 0 e' o paragrafo inteiro, a de campo N
    e' o N-esimo campo. None se fez; senao o motivo da recusa. Um passo de desfazer."""
    problema = problema_dos_paragrafos(editor, opcoes, separador)
    if problema is not None:
        return problema
    cursor = editor.textCursor()
    doc = cursor.document()
    blocos = _blocos_da_selecao(cursor)
    n = len(blocos)
    primeiro_n = blocos[0].blockNumber()
    linhas = []
    for b in blocos:
        texto = _limpo(b.text())
        linhas.append([texto] + mod.campos_do_texto(texto, separador))
    nova = mod.ordem(linhas, opcoes, comparar_texto)
    if nova == list(range(n)):
        return None
    guardado = []
    for b in blocos:
        sel = QTextCursor(b)
        sel.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
        guardado.append((QTextDocumentFragment(sel), b.blockFormat(), b.charFormat()))
    cursor.beginEditBlock()
    try:
        for destino, origem in enumerate(nova):
            if destino == origem:
                continue
            fragmento, formato_bloco, formato_char = guardado[origem]
            bloco = doc.findBlockByNumber(primeiro_n + destino)
            cur = QTextCursor(bloco)
            cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
            cur.removeSelectedText()
            cur.insertFragment(fragmento)
            cur = QTextCursor(doc.findBlockByNumber(primeiro_n + destino))
            cur.setBlockFormat(formato_bloco)
            cur.setBlockCharFormat(formato_char)
    finally:
        cursor.endEditBlock()
    # a selecao continua sobre os mesmos paragrafos, agora na ordem nova
    fim = QTextCursor(doc.findBlockByNumber(primeiro_n + n - 1))
    fim.movePosition(QTextCursor.MoveOperation.EndOfBlock)
    nova_sel = QTextCursor(doc.findBlockByNumber(primeiro_n))
    nova_sel.setPosition(fim.position(), QTextCursor.MoveMode.KeepAnchor)
    editor.setTextCursor(nova_sel)
    return None
