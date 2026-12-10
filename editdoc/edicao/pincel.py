"""Pincel de formatacao (aba Pagina Inicial, grupo Area de transferencia).

`capturar` guarda a formatacao do cursor ou da selecao (a "amostra"); `aplicar` a leva para outro
trecho. A amostra tem duas partes, como no Word:

* caractere: fonte, tamanho, cor, negrito, italico, sublinhado, tachado, sobrescrito e subscrito,
  o estilo de caractere e os extras preservados do arquivo (realce, versalete, espacamento: o
  `w:rPr` guardado em `ponte_qt/propriedades.py`);
* paragrafo: estilo, alinhamento, recuos, espacos, entrelinha, nivel de topico e os extras
  preservados (`w:pPr`: bordas, sombreamento, tabulacoes).

O paragrafo so' entra na amostra quando o cursor esta' sem selecao ou quando a selecao cobre o
texto inteiro do paragrafo (ou mais de um): copiar so' um pedaco de uma frase copia so' o caractere.

Aplicar SUBSTITUI a formatacao do destino pela da amostra (nao soma): o que a amostra nao tem
sai do destino. Ficam como estavam o texto, as imagens e os objetos, os links (com a cor e o
sublinhado de link), as marcas (nota, campo, marcador, comentario), as listas (numero, nivel e
recuo do item) e as alteracoes controladas. O comando inteiro e' UM passo de desfazer.
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QTextBlockFormat, QTextCharFormat, QTextCursor, QTextFormat

from editdoc.ponte_qt import estilos as pq
from editdoc.ponte_qt import paginacao as pq_paginacao
from editdoc.ponte_qt import propriedades as pq_props
from editdoc.ponte_qt.estilos import (PROP_ESTILO_CAR, PROP_LISTA, PROP_NIVEL, PROP_RECUO_DESLOCADO,
                                      PROP_RECUO_REAL, PROPS_QT_BLOCO, PROPS_QT_CARACTERE, TIPO_OPACO)

P = QTextFormat.Property
#: Tudo o que o formato de caractere da amostra leva (o resto do formato nao e' formatacao).
PROPS_DO_CARACTERE = (*PROPS_QT_CARACTERE, *pq_props.PROPS_APARENCIA_CARACTERE,
                      PROP_ESTILO_CAR, pq_props.PROP_RPR_EXTRA)
#: O que um link tem de proprio: a cor e o sublinhado nao saem quando o pincel passa por ele.
_DO_LINK = (P.ForegroundBrush, P.TextUnderlineStyle, P.FontUnderline)
_RECUOS = (P.BlockLeftMargin, P.TextIndent)


@dataclass(frozen=True)
class Amostra:
    """A formatacao copiada: o formato de caractere e, se houver, o de paragrafo."""
    caractere: QTextCharFormat
    bloco: QTextBlockFormat | None

    @property
    def com_paragrafo(self) -> bool:
        return self.bloco is not None


# -- capturar ---------------------------------------------------------------------------

def _so_formatacao(cf: QTextCharFormat) -> QTextCharFormat:
    novo = QTextCharFormat()
    for prop in PROPS_DO_CARACTERE:
        if cf.hasProperty(prop):
            novo.setProperty(prop, cf.property(prop))
    return novo


def _formato_do_primeiro(doc, pos: int) -> QTextCharFormat | None:
    """O formato do caractere que comeca em `pos` (pelo fragmento: o cursor erra no fim de bloco)."""
    bloco = doc.findBlock(pos)
    it = bloco.begin()
    while not it.atEnd():
        frag = it.fragment()
        if frag.isValid() and frag.position() <= pos < frag.position() + frag.length():
            return frag.charFormat()
        it += 1
    return None


def _cobre_o_paragrafo(doc, inicio: int, fim: int) -> bool:
    bloco = doc.findBlock(inicio)
    return inicio <= bloco.position() and fim >= bloco.position() + bloco.length() - 1


def capturar(editor) -> Amostra:
    """A amostra do cursor (sem selecao: o formato de digitacao e o paragrafo) ou da selecao
    (o do primeiro caractere; o paragrafo so' se a selecao o cobre)."""
    doc = editor.document()
    cursor = editor.textCursor()
    if not cursor.hasSelection():
        return Amostra(_so_formatacao(editor.currentCharFormat()),
                       QTextBlockFormat(cursor.blockFormat()))
    inicio, fim = cursor.selectionStart(), cursor.selectionEnd()
    cf = _formato_do_primeiro(doc, inicio)
    if cf is None:  # selecao so' de fim de paragrafo: o formato de digitacao
        cf = editor.currentCharFormat()
    ultimo = doc.findBlock(fim)
    cobre = ultimo.position() != doc.findBlock(inicio).position() or _cobre_o_paragrafo(doc, inicio, fim)
    bloco = QTextBlockFormat(doc.findBlock(inicio).blockFormat()) if cobre else None
    return Amostra(_so_formatacao(cf), bloco)


# -- aplicar ----------------------------------------------------------------------------

def _caractere_novo(cf: QTextCharFormat, amostra: QTextCharFormat) -> QTextCharFormat:
    """O formato do destino com a formatacao da amostra no lugar da dele."""
    novo = QTextCharFormat(cf)
    link = cf.isAnchor()
    for prop in PROPS_DO_CARACTERE:
        if link and prop in _DO_LINK:
            continue
        novo.clearProperty(prop)
    for prop in PROPS_DO_CARACTERE:
        if link and prop in _DO_LINK:
            continue
        if amostra.hasProperty(prop):
            novo.setProperty(prop, amostra.property(prop))
    return novo


def _trechos(bloco, inicio: int, fim: int) -> list[tuple[int, int, QTextCharFormat]]:
    saida = []
    for a, b, cf in pq.trechos_do_bloco(bloco):
        a, b = max(a, inicio), min(b, fim)
        if a < b and not cf.isImageFormat() and cf.objectType() != TIPO_OPACO:
            saida.append((a, b, cf))
    return saida


def _bloco_novo(alvo: QTextBlockFormat, amostra: QTextBlockFormat, estilos) -> QTextBlockFormat:
    """O formato do paragrafo de destino com o da amostra no lugar. Item de lista (de um lado ou
    do outro) mantem o recuo dele: o recuo do item e' o da lista, nao do paragrafo."""
    lista = alvo.hasProperty(PROP_LISTA) or amostra.hasProperty(PROP_LISTA)
    novo = QTextBlockFormat(alvo)
    for prop in PROPS_QT_BLOCO:
        if lista and prop in _RECUOS:
            continue
        novo.clearProperty(prop)
    novo.clearProperty(PROP_NIVEL)
    pq_paginacao.esquecer(novo, antes=True, depois=True, linha=True)
    if not lista:
        novo.clearProperty(PROP_RECUO_REAL)
        novo.clearProperty(PROP_RECUO_DESLOCADO)
    pq_props.tirar_ppr(novo)
    dados = pq.props_de_bloco(amostra)
    if lista:
        dados.pop("recuo_esquerdo_tw", None)
        dados.pop("recuo_primeira_linha_tw", None)
    pq.aplicar_bloco(novo, dados)
    pq.marcar_estilo(novo, pq.estilo_do_bloco(amostra), estilos)
    pq_props.aplicar_ppr(novo, pq_props.extras_de_ppr(amostra),
                         linha_direta="espacamento_linha_pct" in dados)
    return novo


def aplicar(editor, amostra: Amostra, alvo: QTextCursor) -> bool:
    """Leva a amostra para `alvo` (a selecao a formatar). True se algo mudou.

    Texto selecionado recebe o caractere; os paragrafos tocados recebem o paragrafo, se a amostra
    o tem. Um passo de desfazer; com o controle de alteracoes ligado, vira alteracao de formato.
    """
    doc = editor.document()
    inicio, fim = alvo.selectionStart(), alvo.selectionEnd()
    tem_texto = fim > inicio
    if not tem_texto and not amostra.com_paragrafo:
        return False
    estilos = pq.catalogo(doc)
    blocos = []
    bloco = doc.findBlock(inicio)
    ultimo = doc.findBlock(fim)
    while bloco.isValid():
        blocos.append(bloco)
        if bloco == ultimo or bloco.position() >= fim:
            break
        bloco = bloco.next()

    from editdoc.edicao.revisoes import registrando_formatacao
    mudou = False
    editor.setTextCursor(alvo)
    with registrando_formatacao(editor):
        escrita = QTextCursor(doc)
        escrita.beginEditBlock()
        try:
            for bloco in blocos:
                if amostra.com_paragrafo:
                    bf = bloco.blockFormat()
                    nbf = _bloco_novo(bf, amostra.bloco, estilos)
                    if nbf != bf:
                        QTextCursor(bloco).setBlockFormat(nbf)
                        mudou = True
                if bloco.length() <= 1:  # paragrafo vazio: o que se digita nele
                    bcf = bloco.charFormat()
                    ncf = _caractere_novo(bcf, amostra.caractere)
                    if ncf != bcf:
                        QTextCursor(bloco).setBlockCharFormat(ncf)
                        mudou = True
                    continue
                for a, b, cf in _trechos(bloco, inicio, fim):
                    ncf = _caractere_novo(cf, amostra.caractere)
                    if ncf != cf:
                        c = QTextCursor(doc)
                        c.setPosition(a)
                        c.setPosition(b, QTextCursor.MoveMode.KeepAnchor)
                        c.setCharFormat(ncf)
                        mudou = True
        finally:
            escrita.endEditBlock()
    if hasattr(editor, "_depois_de_mover"):
        editor._depois_de_mover()
    return mudou
