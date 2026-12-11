"""Cor da pagina no QTextDocument (0.1.48): onde o `w:background` fica.

O texto do `w:background` (forma canonica, `formato_docx/fundo_pagina.py`) mora numa propriedade do
formato do quadro raiz, como o catalogo de estilos: trocar o formato do quadro raiz dentro de um
`beginEditBlock` entra no desfazer do Qt, entao "Cor da pagina" desfaz como qualquer edicao.
`clear()` apaga a propriedade; quem preenche o documento a poe de volta (`iniciar`).

A cor so' e' PINTADA na tela (`interface/vista_paginas.py`); o PDF e a impressao nunca a recebem.
"""

from __future__ import annotations

from PySide6.QtGui import QTextDocument, QTextFormat

from editdoc.formato_docx import fundo_pagina as fx

#: Quadro raiz: o texto do w:background.
PROP_FUNDO = QTextFormat.Property.UserProperty.value + 811


def fundo_de(doc: QTextDocument) -> str | None:
    """O w:background do documento, ou None."""
    valor = doc.rootFrame().frameFormat().property(PROP_FUNDO)
    return valor if isinstance(valor, str) and valor else None


def definir(doc: QTextDocument, texto: str | None) -> None:
    """Poe (ou tira, com None) o fundo. Dentro de um beginEditBlock, fica no mesmo passo."""
    quadro = doc.rootFrame()
    ff = quadro.frameFormat()
    atual = ff.property(PROP_FUNDO)
    if (atual if isinstance(atual, str) and atual else None) == (texto or None):
        return
    if texto:
        ff.setProperty(PROP_FUNDO, texto)
    else:
        ff.clearProperty(PROP_FUNDO)
    quadro.setFrameFormat(ff)


def iniciar(doc: QTextDocument, texto: str | None) -> None:
    """Ao abrir: o fundo do arquivo (nao entra no desfazer: quem abre limpa as pilhas)."""
    definir(doc, texto)


def cor_da_folha(doc: QTextDocument) -> str | None:
    """"RRGGBB" que pinta a folha na tela, ou None (folha branca)."""
    return fx.cor_hex(fundo_de(doc))
