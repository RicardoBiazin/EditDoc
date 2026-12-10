"""Contar palavras (0.1.42): paginas, palavras, caracteres, paragrafos e linhas do documento ou da
selecao, como o Word.

- Sem selecao, o corpo; com a opcao `incluir`, tambem o texto das notas de rodape e de fim e das
  caixas de texto (o padrao do Word). Cabecalho e rodape nao entram.
- Com selecao (no corpo ou numa parte editada), so' o texto selecionado; as paginas sao as que a
  selecao atravessa e as linhas, as linhas do layout que ela toca.
- Linhas: as do layout (`QTextLayout.lineCount`), o paragrafo vazio vale uma. Paragrafos: todos os
  blocos, tambem os vazios e os das celulas, como o Word.
"""

from __future__ import annotations

from PySide6.QtGui import QTextDocument

from editdoc import log_interno
from editdoc.formato_docx import caixas as fx_caixas
from editdoc.modelo.estatisticas import Estatisticas, montar
from editdoc.ponte_qt import notas as pq_notas
from editdoc.ponte_qt import opacos as pq_opacos
from editdoc.ponte_qt.links import formato_em

log = log_interno.obter(__name__)


def _corpo(editor) -> QTextDocument:
    corpo = getattr(editor, "documento_corpo", None)
    return corpo() if callable(corpo) else editor.document()


def textos_das_notas(editor) -> list[str]:
    """O texto de cada nota de rodape e de fim (o do documento da nota, se ele existe: e' o que
    se esta' editando)."""
    doc = _corpo(editor)
    layout = getattr(editor, "layout_pag", None)
    saida: list[str] = []
    try:
        for nota in pq_notas.catalogo(doc).todas():
            nq = layout.notas.nota_qt(nota.tipo, nota.id) if layout is not None else None
            saida.append(nq.doc.toPlainText() if nq is not None else nota.texto())
    except Exception:  # noqa: BLE001 - nota que nao le' nao derruba a contagem
        log.exception("notas na contagem de palavras")
    return saida


def textos_das_caixas(editor) -> list[str]:
    """O texto de cada caixa de texto do corpo."""
    doc = _corpo(editor)
    saida: list[str] = []
    for pos in pq_opacos.posicoes_de_opacos(doc):
        fmt = formato_em(doc, pos)
        if fmt is None or not pq_opacos.eh_opaco(fmt):
            continue
        texto = fx_caixas.texto_da_caixa(pq_opacos.objeto_de(fmt))
        if texto:
            saida.append(texto)
    return saida


def _linhas_do_bloco(bloco, ini: int | None = None, fim: int | None = None) -> int:
    """Linhas do layout do bloco (as que tocam [ini, fim), se dados); o bloco vazio vale uma."""
    lay = bloco.layout()
    total = 0 if lay is None else lay.lineCount()
    if total == 0:
        return 1
    if ini is None or fim is None:
        return total
    base = bloco.position()
    quantas = 0
    for k in range(total):
        linha = lay.lineAt(k)
        a = base + linha.textStart()
        b = a + linha.textLength()
        if a < fim and b > ini or (ini == fim and a <= ini <= b):
            quantas += 1
    return max(1, quantas)


def contar(editor, incluir: bool = True,
           texto_do_corpo: str | None = None) -> tuple[Estatisticas, bool]:
    """(estatisticas, da_selecao). `texto_do_corpo`: o texto que a janela conta no modo das
    revisoes (padrao: o texto do corpo)."""
    cursor = editor.textCursor()
    if cursor.hasSelection():
        return _da_selecao(editor, cursor), True
    return contar_corpo(editor, incluir, texto_do_corpo), False


def contar_corpo(editor, incluir: bool = True, texto_do_corpo: str | None = None) -> Estatisticas:
    """As estatisticas do corpo inteiro, sem olhar a selecao (o que NUMWORDS e NUMCHARS mostram)."""
    doc = _corpo(editor)
    textos = [texto_do_corpo if texto_do_corpo is not None else doc.toPlainText()]
    if incluir:
        textos += textos_das_notas(editor) + textos_das_caixas(editor)
    linhas = 0
    bloco = doc.begin()
    while bloco.isValid():
        linhas += _linhas_do_bloco(bloco)
        bloco = bloco.next()
    paginas = editor.total_de_paginas() if hasattr(editor, "total_de_paginas") else 1
    return montar(textos, paginas, doc.blockCount(), linhas)


def _da_selecao(editor, cursor) -> Estatisticas:
    doc = editor.document()
    ini, fim = cursor.selectionStart(), cursor.selectionEnd()
    primeiro, ultimo = doc.findBlock(ini), doc.findBlock(fim)
    linhas = 0
    bloco = primeiro
    while bloco.isValid():
        linhas += _linhas_do_bloco(bloco, ini, fim)
        if bloco == ultimo:
            break
        bloco = bloco.next()
    paginas = 1
    layout = getattr(editor, "layout_pag", None)
    if layout is not None and doc is layout.doc:
        try:
            paginas = layout.pagina_do_cursor(fim) - layout.pagina_do_cursor(ini) + 1
        except Exception:  # noqa: BLE001 - sem layout, uma pagina
            paginas = 1
    return montar([cursor.selectedText()], max(1, paginas),
                  ultimo.blockNumber() - primeiro.blockNumber() + 1, linhas)
