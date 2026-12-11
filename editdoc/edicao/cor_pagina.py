"""Design > Cor da Pagina (0.1.48): o `w:background` do documento.

Um passo de desfazer (o fundo mora no formato do quadro raiz, `ponte_qt/fundo_pagina.py`). A cor e'
so' da tela: o PDF e a impressao nao a pintam, como o Word com a opcao de imprimir cores de fundo
desligada. Um fundo com gradiente, textura ou padrao (filho VML) e' preservado como veio; escolher
uma cor lisa o troca (quem chama pergunta antes, com `tem_fundo_complexo`).
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QTextCursor

from editdoc.edicao import estilos as ed_estilos
from editdoc.edicao import temas as ed_temas
from editdoc.formato_docx import fundo_pagina as fx
from editdoc.modelo import temas as mod
from editdoc.ponte_qt import fundo_pagina as pq_fundo


@dataclass(frozen=True)
class Atual:
    cor: str | None  # "RRGGBB" que pinta (None = sem cor)
    tema: str | None  # themeColor, se a cor e' do tema
    complexo: bool  # gradiente, textura ou padrao (so' preservado)


def atual(editor) -> Atual:
    texto = pq_fundo.fundo_de(ed_estilos._corpo(editor))
    return Atual(fx.cor_hex(texto), fx.tema_do_fundo(texto), fx.complexo(texto))


def tem_fundo_complexo(editor) -> bool:
    return atual(editor).complexo


def _gravar(editor, texto: str | None) -> bool:
    corpo = ed_estilos._corpo(editor)
    if pq_fundo.fundo_de(corpo) == (texto or None):
        return False
    cursor = QTextCursor(corpo)
    cursor.beginEditBlock()
    pq_fundo.definir(corpo, texto)
    cursor.endEditBlock()
    limpar = getattr(editor, "_limpar_cache", None)
    if limpar is not None:
        limpar()
    viewport = getattr(editor, "viewport", None)
    if viewport is not None:
        viewport().update()
    return True


def aplicar_cor(editor, cor_hex: str) -> tuple[bool, str]:
    """Cor lisa "RRGGBB". Devolve (mudou, mensagem)."""
    texto = fx.criar(cor=cor_hex)
    if texto is None:
        return False, "Cor inválida."
    return (True, "Cor da página aplicada.") if _gravar(editor, texto) \
        else (False, "A página já tem esta cor.")


def aplicar_cor_do_tema(editor, slot: str, tint: str | None = None,
                        shade: str | None = None) -> tuple[bool, str]:
    """Cor do tema (um slot de `modelo.temas.SLOTS`): grava tambem o `w:themeColor`, e a cor
    acompanha o esquema quando ele muda."""
    cores = ed_temas.cores_para_a_pagina(editor)
    texto = fx.criar(tema=slot, cores=cores, tint=tint, shade=shade)
    if texto is None:
        return False, "Cor inválida."
    return (True, "Cor da página aplicada.") if _gravar(editor, texto) \
        else (False, "A página já tem esta cor.")


def remover(editor) -> tuple[bool, str]:
    """Sem cor: tira o `w:background` (e o gradiente ou a textura, se havia)."""
    return (True, "Cor da página removida.") if _gravar(editor, None) \
        else (False, "A página já está sem cor.")


def paleta_do_tema(editor) -> list[tuple[str, str, str]]:
    """(slot, nome, "RRGGBB") das dez cores do tema (a paleta do menu), na ordem do Word."""
    cores = ed_temas.cores_para_a_pagina(editor)
    ordem = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
             "accent6")
    return [(s, mod.NOMES_DOS_SLOTS[s], cores[s]) for s in ordem]
