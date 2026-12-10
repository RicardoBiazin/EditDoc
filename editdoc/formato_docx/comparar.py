"""Comparar documentos (0.1.43): o que o modelo precisa saber do XML das linhas de tabela.

Sem Qt. A linha inserida ou excluida de uma tabela e' um `w:ins` ou `w:del` dentro do `w:trPr`
(`Linha.extras`, em forma canonica); o resto da comparacao esta' em `modelo/comparar.py` e nao
mexe em XML.
"""

from __future__ import annotations

from editdoc.formato_docx import revisoes as fx_rev
from editdoc.modelo.documento import Linha, Revisao


def marcar_linha(linha: Linha, rev: Revisao) -> None:
    """Marca a linha como inserida (`rev.tipo == "ins"`) ou excluida (`"del"`), no lugar."""
    linha.extras = fx_rev.com_marca(linha.extras, "trPr", rev)


def linha_excluida(linha: Linha) -> bool:
    """A linha tem a marca de exclusao (w:del no w:trPr)?"""
    texto = linha.extras or ""
    return "<w:del " in texto or "<w:del>" in texto or "<w:del/>" in texto


def limpar_linha(linha: Linha) -> None:
    """Tira as marcas de linha inserida e excluida (aceitar a linha), no lugar."""
    if linha.extras:
        linha.extras = fx_rev.sem_elementos(linha.extras, ("ins", "del"))
