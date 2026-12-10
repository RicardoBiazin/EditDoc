"""Texto alternativo de imagem, forma, caixa flutuante e tabela (0.1.45), como o Word.

- Imagem na linha: o texto mora na dica (`toolTip`) do formato da imagem e a marca "decorativa" na
  propriedade `PROP_DECORATIVA`; o escritor grava `wp:docPr descr` (e a extensao `adec:decorative`).
- Objeto preservado (forma, caixa de texto, grafico, imagem flutuante...): o texto e' o `descr` do
  `wp:docPr` dentro do XML guardado (`formato_docx/texto_alternativo.py`); troca-se o objeto do
  caractere por um com o XML novo (`edicao/objetos.trocar`).
- Tabela: `w:tblCaption` (titulo) e `w:tblDescription` (descricao), pelo mesmo caminho das
  Propriedades da tabela (`edicao/tabelas_layout.aplicar_propriedades`).

Cada gravacao e' um passo de desfazer. Quem chama (o painel) cuida da protecao do documento e de
refazer a tela. A tabela nao tem "decorativa" (o Word tambem nao).
"""

from __future__ import annotations

from dataclasses import dataclass, replace

from PySide6.QtGui import QTextCharFormat, QTextCursor, QTextFormat

from editdoc.edicao import objetos as ed_objetos
from editdoc.edicao import tabelas_layout
from editdoc.formato_docx import texto_alternativo as fx_alt
from editdoc.modelo.documento import ROTULOS_OPACOS
from editdoc.ponte_qt import imagens as pq_imagens
from editdoc.ponte_qt import opacos as pq_opacos

#: Tipos de objeto preservado que nao pedem texto alternativo (equacao e marca d'agua).
SEM_TEXTO = ("equacao", "marca_dagua")
TIPOS = ("imagem", "objeto", "tabela")


@dataclass(frozen=True)
class Alvo:
    """O que recebe o texto alternativo: `pos` e' o caractere da imagem ou do objeto, ou a
    primeira posicao da tabela."""
    tipo: str  # "imagem", "objeto" ou "tabela"
    pos: int
    rotulo: str  # "Imagem", "Forma", "Caixa de texto", "Tabela"...
    descricao: str = ""
    titulo: str = ""  # so' a tabela
    decorativa: bool = False

    @property
    def aceita_decorativa(self) -> bool:
        return self.tipo != "tabela"

    @property
    def tem_texto(self) -> bool:
        return bool(self.descricao.strip() or self.titulo.strip() or self.decorativa)


# -- leitura -------------------------------------------------------------------------------

def alvo_em(doc, pos: int) -> Alvo | None:
    """O objeto do caractere `pos` (imagem ou objeto preservado) como alvo, ou None."""
    cf = ed_objetos.formato_em(doc, pos)
    return alvo_do_formato(cf, pos) if cf is not None else None


def alvo_do_formato(cf: QTextCharFormat, pos: int) -> Alvo | None:
    """O alvo de um formato de caractere de objeto (imagem ou opaco), ou None."""
    if cf.isImageFormat():
        fmt = cf.toImageFormat()
        return Alvo("imagem", pos, "Imagem", fmt.toolTip() or "", "", pq_imagens.decorativa(fmt))
    if not pq_opacos.eh_opaco(cf):
        return None
    obj = pq_opacos.objeto_de(cf)
    if obj is None or obj.tipo in SEM_TEXTO:
        return None
    atual = fx_alt.ler(obj.xml)
    if atual is None:
        return None
    return Alvo("objeto", pos, ROTULOS_OPACOS.get(obj.tipo, "Objeto"), atual.descricao, "",
                atual.decorativa)


def tabela_em(doc, pos: int):
    """A QTextTable mais interna que contem `pos`, ou None."""
    c = QTextCursor(doc)
    c.setPosition(max(0, min(pos, doc.characterCount() - 1)))
    return c.currentTable()


def alvo_da_tabela(tabela) -> Alvo:
    dado = tabelas_layout._dado_da_tabela(tabela)
    titulo, descricao = tabelas_layout._texto_alternativo(dado.get("extras"))
    return Alvo("tabela", tabela.firstPosition(), "Tabela", descricao, titulo, False)


def alvo_selecionado(editor) -> Alvo | None:
    """O alvo do comando "Texto alternativo": o objeto selecionado sozinho (imagem, forma, caixa)
    ou, sem objeto selecionado, a tabela onde esta' o cursor."""
    pos = editor.objeto_selecionado()
    if pos is not None:
        alvo = alvo_em(editor.document(), pos)
        if alvo is not None:
            return alvo
    cursor = editor.textCursor()
    if cursor.hasSelection() and cursor.selectionEnd() - cursor.selectionStart() == 1:
        alvo = alvo_em(editor.document(), cursor.selectionStart())
        if alvo is not None:
            return alvo
    tabela = cursor.currentTable()
    return alvo_da_tabela(tabela) if tabela is not None else None


# -- gravacao ------------------------------------------------------------------------------

def _gravar_imagem(doc, pos: int, descricao: str, decorativa: bool) -> int | None:
    cf = ed_objetos.formato_em(doc, pos)
    if cf is None or not cf.isImageFormat():
        return None
    texto = "" if decorativa else fx_alt.limpar(descricao)
    novo = QTextCharFormat(cf)
    if texto:
        novo.setToolTip(texto)
    else:
        novo.clearProperty(QTextFormat.Property.TextToolTip)
    if decorativa:
        novo.setProperty(pq_imagens.PROP_DECORATIVA, True)
    else:
        novo.clearProperty(pq_imagens.PROP_DECORATIVA)
    c = QTextCursor(doc)
    c.setPosition(pos)
    c.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
    c.beginEditBlock()
    c.setCharFormat(novo)
    c.endEditBlock()
    return pos


def _gravar_objeto(doc, pos: int, descricao: str, decorativa: bool) -> int | None:
    obj = ed_objetos.objeto_em(doc, pos)
    if obj is None:
        return None
    atual = fx_alt.ler(obj.xml)
    texto = "" if decorativa else fx_alt.limpar(descricao)
    if atual is not None and atual.descricao == texto and atual.decorativa == decorativa:
        return pos  # nada mudou: nenhum passo de desfazer
    xml = fx_alt.com_texto(obj.xml, descricao, decorativa)
    return ed_objetos.trocar(doc, pos, replace(obj, xml=xml))


def _gravar_tabela(editor, pos: int, descricao: str, titulo: str) -> int | None:
    cursor = QTextCursor(editor.document())
    cursor.setPosition(pos)
    editor.setTextCursor(cursor)
    problema = tabelas_layout.aplicar_propriedades(
        editor, {"titulo": titulo, "descricao": descricao})
    return pos if problema is None else None


def gravar(editor, alvo: Alvo, descricao: str, decorativa: bool = False,
           titulo: str = "") -> int | None:
    """Grava o texto alternativo no alvo, num passo de desfazer. Devolve a posicao do alvo
    depois da troca, ou None se nao gravou."""
    if alvo.tipo == "imagem":
        return _gravar_imagem(editor.document(), alvo.pos, descricao, decorativa)
    if alvo.tipo == "objeto":
        return _gravar_objeto(editor.document(), alvo.pos, descricao, decorativa)
    if alvo.tipo == "tabela":
        return _gravar_tabela(editor, alvo.pos, descricao, titulo)
    return None
