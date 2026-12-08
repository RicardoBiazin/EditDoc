"""Localizar e substituir sobre o QTextDocument.

Desde a 0.1.42 a busca e' do proprio EditDoc (`modelo/busca_texto.py`), nao do `find` do Qt:

- expressoes regulares do Python (opcao `regex`), com os limites contra o backtracking
  catastrofico e a mensagem em portugues para a expressao invalida; grupos `\\1` no substituto;
- os caracteres especiais do Word (`^p`, `^t`, `^l`, `^^`, `^#`, `^$`) nos dois campos;
- a busca atravessa paragrafos (`^p`, `\\n`), o que o `find` do Qt nao fazia;
- "Em todo o documento" (opcao `todo`): o corpo, os cabecalhos, os rodapes e as notas;
- palavra inteira e maiusculas/minusculas, como antes.

A busca anda por janelas de blocos com prazo (`Prazo`): documento enorme ou padrao pesado devolve
`LIMITE` com a mensagem, nunca fica pendurado. `substituir_todas` primeiro junta TODOS os
casamentos (sem tocar no documento) e so' depois troca, do fim para o comeco, num unico bloco de
edicao: um passo de desfazer, e o texto novo nunca e' achado de novo (`a` -> `aa` nao entra em
loop). Em "todo o documento" cada parte (corpo, cada cabecalho, rodape ou nota) e' um documento
do Qt com o proprio desfazer: o corpo e' um passo, e cada parte tocada, outro.

Alteracoes controladas (0.1.13): a busca ve o que o modo de exibicao mostra (o trecho que tem
texto escondido no modo, como o excluido em "Sem marcacao", nao e' achado), e substituir com
o controle ligado e' exclusao mais insercao do autor.
"""

from __future__ import annotations

import weakref
from dataclasses import dataclass

from PySide6.QtGui import QTextCharFormat, QTextCursor, QTextDocument
from PySide6.QtWidgets import QTextEdit

from editdoc import log_interno
from editdoc.modelo import busca_texto as bt
from editdoc.modelo.busca_texto import ErroDeBusca, Prazo, TempoEsgotado

log = log_interno.obter(__name__)

ACHOU, NAO_ACHOU, ERRO, LIMITE = "achou", "nao_achou", "erro", "limite"
#: Mais ocorrencias que isto num "Substituir tudo": nao troca nada e pede para refinar.
TROCAS_MAXIMAS = 20_000
#: Prazo (s) de um "Substituir tudo" (a procura de todas as ocorrencias, antes de trocar).
PRAZO_DE_SUBSTITUIR_S = 6.0


@dataclass(frozen=True)
class Opcoes:
    maiusculas: bool = False
    palavra_inteira: bool = False
    #: O texto e' uma expressao regular (Python `re`).
    regex: bool = False
    #: Em todo o documento: corpo, cabecalhos, rodapes e notas (padrao: so' o documento editado).
    todo: bool = False


@dataclass(frozen=True)
class Achado:
    status: str
    mensagem: str = ""
    #: Onde esta' o achado: "corpo", "cabecalho", "rodape" ou "nota".
    parte: str = ""

    def __bool__(self) -> bool:
        return self.status == ACHOU


@dataclass(frozen=True)
class Troca:
    trocas: int
    status: str = ACHOU
    mensagem: str = ""


@dataclass(eq=False)
class ParteDeBusca:
    """Um documento onde se busca. As partes de `Ortografia.partes()` tem os mesmos campos."""
    tipo: str
    doc: object
    ref: object = None
    folha: int = 0


MENSAGEM_DO_LIMITE = ("A busca demorou demais e foi interrompida. Use um texto mais específico "
                      "ou procure só no corpo.")


# -- blocos do documento ---------------------------------------------------------------------

def _celula_de(doc: QTextDocument, bloco):
    """Quem guarda o bloco: None fora de tabela, senao (tabela, linha, coluna)."""
    cursor = QTextCursor(bloco)
    tabela = cursor.currentTable()
    if tabela is None:
        return None
    celula = tabela.cellAt(cursor)
    return (tabela.firstPosition(), celula.row(), celula.column())


def blocos_de(doc: QTextDocument) -> bt.Blocos:
    """Os blocos de `doc` para a busca, em cache enquanto o texto nao muda."""
    achado = getattr(doc, "_busca_blocos", None)
    if achado is not None:
        return achado
    pares = []
    com_tabela = bool(doc.rootFrame().childFrames())
    anterior = None
    bloco = doc.begin()
    while bloco.isValid():
        celula = _celula_de(doc, bloco) if com_tabela else None
        if pares and celula != anterior:
            pares[-1] = (*pares[-1][:2], True)  # o bloco anterior acabou numa celula ou tabela
        pares.append((bloco.position(), bloco.text(), False))
        anterior = celula
        bloco = bloco.next()
    blocos = bt.Blocos(pares)
    doc._busca_blocos = blocos
    if not getattr(doc, "_busca_ligada", False):
        doc._busca_ligada = True
        ref = weakref.ref(doc)  # a ligacao nao pode prender o documento na memoria

        def mudou(*_args) -> None:
            d = ref()
            if d is not None:
                d._busca_blocos = None
        doc.contentsChange.connect(mudou)
    return blocos


def filtro_de(doc: QTextDocument):
    """Recusa o casamento que tem texto escondido no modo das revisoes (None: nada a recusar)."""
    from editdoc.ponte_qt import revisoes as pq_revisoes
    if not pq_revisoes.tem_revisoes(doc):
        return None
    return lambda ini, fim: not pq_revisoes.intervalos_ocultos(doc, ini, fim)


def partes_da_busca(editor, opcoes: Opcoes) -> list:
    """Onde buscar: o documento editado, ou (todo) o corpo, os cabecalhos, os rodapes e as notas."""
    ortografia = getattr(editor, "ortografia", None)
    if opcoes.todo and ortografia is not None:
        try:
            return list(ortografia.partes())
        except Exception:  # noqa: BLE001 - uma nota que nao abre nao derruba a busca
            log.exception("partes da busca")
    return [ParteDeBusca("corpo", editor.document())]


def _ir_para(editor, parte) -> None:
    if parte.doc is editor.document():
        return
    ortografia = getattr(editor, "ortografia", None)
    if ortografia is not None:
        ortografia.ir_para_parte(parte)


def _selecionar(editor, parte, ini: int, fim: int) -> None:
    _ir_para(editor, parte)
    doc = editor.document()
    cursor = QTextCursor(doc)
    limite = doc.characterCount() - 1
    cursor.setPosition(min(max(ini, 0), limite))
    cursor.setPosition(min(max(fim, 0), limite), QTextCursor.MoveMode.KeepAnchor)
    editor.setTextCursor(cursor)


# -- padrao ----------------------------------------------------------------------------------

def _padrao(texto: str, opcoes: Opcoes) -> bt.Padrao:
    return bt.compilar(texto, opcoes.regex, opcoes.maiusculas, opcoes.palavra_inteira)


def validar(texto: str, substituto: str | None, opcoes: Opcoes) -> str | None:
    """A mensagem de tela se o padrao (ou o substituto) nao serve; None se serve."""
    if not texto:
        return None
    try:
        padrao = _padrao(texto, opcoes)
        if substituto:
            bt.compilar_substituto(substituto, padrao)
    except ErroDeBusca as erro:
        return str(erro)
    return None


# -- localizar -------------------------------------------------------------------------------

def localizar(editor: QTextEdit, texto: str, opcoes: Opcoes, para_tras: bool = False) -> bool:
    """Seleciona a proxima ocorrencia (ou a anterior). Volta ao inicio/fim se preciso.

    Devolve False quando o texto nao existe no documento (ou o padrao nao serve: veja
    `localizar_detalhe`, que diz qual dos dois)."""
    return bool(localizar_detalhe(editor, texto, opcoes, para_tras))


def localizar_detalhe(editor, texto: str, opcoes: Opcoes, para_tras: bool = False) -> Achado:
    if not texto:
        return Achado(NAO_ACHOU)
    try:
        padrao = _padrao(texto, opcoes)
    except ErroDeBusca as erro:
        return Achado(ERRO, str(erro))
    try:
        achado = _procurar(editor, padrao, opcoes, para_tras, Prazo())
    except TempoEsgotado:
        return Achado(LIMITE, MENSAGEM_DO_LIMITE)
    except Exception:  # noqa: BLE001 - a busca nunca derruba a janela
        log.exception("localizar")
        return Achado(ERRO, "Não foi possível fazer a busca.")
    if achado is None:
        return Achado(NAO_ACHOU)
    parte, c = achado
    _selecionar(editor, parte, c.ini, c.fim)
    return Achado(ACHOU, parte=parte.tipo)


def _procurar(editor, padrao: bt.Padrao, opcoes: Opcoes, para_tras: bool, prazo: Prazo):
    """(parte, casamento) do proximo (ou do anterior), dando a volta pelas partes."""
    partes = partes_da_busca(editor, opcoes)
    atual = editor.document()
    i = next((k for k, p in enumerate(partes) if p.doc is atual), 0)
    cursor = editor.textCursor()
    n = len(partes)
    if para_tras:
        limite = cursor.selectionStart()
        passos = [(i, limite)] + [((i - k) % n, None) for k in range(1, n)] + [(i, None)]
    else:
        limite = cursor.selectionEnd()
        passos = [(i, limite)] + [((i + k) % n, 0) for k in range(1, n)] + [(i, 0)]
    for k, pos in passos:
        parte = partes[k]
        doc = parte.doc
        blocos = blocos_de(doc)
        filtro = filtro_de(doc)
        if para_tras:
            achou = bt.atras(padrao, blocos, doc.characterCount() if pos is None else pos,
                             prazo, filtro)
        else:
            achou = bt.adiante(padrao, blocos, pos, prazo, filtro)
        if achou is not None:
            return parte, achou
    return None


# -- substituir ------------------------------------------------------------------------------

def _inserir(cursor: QTextCursor, texto: str, formato: QTextCharFormat | None) -> None:
    """Insere `texto`; o `\\n` e' fim de paragrafo (o `^p` do substituto)."""
    if "\n" not in texto:
        cursor.insertText(texto, formato) if formato is not None else cursor.insertText(texto)
        return
    primeiro = True
    for parte in texto.split("\n"):
        if not primeiro:
            cursor.insertBlock()
        if parte:
            cursor.insertText(parte, formato) if formato is not None else cursor.insertText(parte)
        primeiro = False


def _trocar(editor, cursor: QTextCursor, substituto: str) -> None:
    """Troca a selecao do cursor pelo substituto (0.1.13: com o controle de alteracoes ligado,
    a selecao vira exclusao e o substituto, insercao do autor)."""
    from editdoc.edicao import revisoes as ed_revisoes
    if not ed_revisoes.controle_ligado(editor):
        if "\n" in substituto:
            formato = QTextCharFormat(cursor.charFormat())
            cursor.removeSelectedText()
            _inserir(cursor, substituto, formato)
        else:
            cursor.insertText(substituto)
        return
    formato = QTextCharFormat(cursor.charFormat())
    ed_revisoes.apagar_intervalo(editor, cursor.document(), cursor.selectionStart(),
                                 cursor.selectionEnd())
    # O cursor acompanha o documento: o fim da selecao e' o fim do trecho (excluido ou nao).
    cursor.setPosition(min(cursor.selectionEnd(), cursor.document().characterCount() - 1))
    ajuste = ed_revisoes.formato_para_digitar(editor, formato)
    _inserir(cursor, substituto, ajuste if ajuste is not None else formato)


def substituir_atual(editor: QTextEdit, texto: str, substituto: str,
                     opcoes: Opcoes) -> bool:
    """Troca a selecao, se ela for uma ocorrencia, e vai para a proxima.

    Se a selecao nao e' uma ocorrencia, so' localiza. Devolve False se nao
    havia mais nada a localizar."""
    return bool(substituir_atual_detalhe(editor, texto, substituto, opcoes))


def substituir_atual_detalhe(editor, texto: str, substituto: str, opcoes: Opcoes) -> Achado:
    if not texto:
        return Achado(NAO_ACHOU)
    try:
        padrao = _padrao(texto, opcoes)
        partes_do_substituto = bt.compilar_substituto(substituto, padrao)
    except ErroDeBusca as erro:
        return Achado(ERRO, str(erro))
    cursor = editor.textCursor()
    if cursor.hasSelection():
        try:
            doc = editor.document()
            c = bt.adiante(padrao, blocos_de(doc), cursor.selectionStart(), Prazo(),
                           filtro_de(doc))
        except TempoEsgotado:
            return Achado(LIMITE, MENSAGEM_DO_LIMITE)
        if c is not None and (c.ini, c.fim) == (cursor.selectionStart(), cursor.selectionEnd()):
            cursor.beginEditBlock()
            _trocar(editor, cursor, bt.expandir(partes_do_substituto, c.m))
            cursor.endEditBlock()
            editor.setTextCursor(cursor)
    return localizar_detalhe(editor, texto, opcoes)


def substituir_todas(editor: QTextEdit, texto: str, substituto: str,
                     opcoes: Opcoes) -> int:
    """Troca todas as ocorrencias num unico passo de desfazer. Devolve quantas trocou
    (0 se o padrao nao serve ou passou dos limites: veja `substituir_todas_detalhe`)."""
    return substituir_todas_detalhe(editor, texto, substituto, opcoes).trocas


def substituir_todas_detalhe(editor, texto: str, substituto: str, opcoes: Opcoes) -> Troca:
    if not texto:
        return Troca(0)
    try:
        padrao = _padrao(texto, opcoes)
        partes_do_substituto = bt.compilar_substituto(substituto, padrao)
    except ErroDeBusca as erro:
        return Troca(0, ERRO, str(erro))
    prazo = Prazo(PRAZO_DE_SUBSTITUIR_S)
    achados: list[tuple[object, list[bt.Casamento]]] = []
    total = 0
    try:
        for parte in partes_da_busca(editor, opcoes):
            doc = parte.doc
            lista = []
            for c in bt.todos(padrao, blocos_de(doc), filtro=filtro_de(doc), prazo=prazo):
                lista.append(c)
                total += 1
                if total > TROCAS_MAXIMAS:
                    return Troca(0, LIMITE, f"Há mais de {TROCAS_MAXIMAS:,} ocorrências: nada foi "
                                 "substituído. Use um texto mais específico.".replace(",", "."))
            if lista:
                achados.append((parte, lista))
    except TempoEsgotado:
        return Troca(0, LIMITE, "A busca demorou demais e foi interrompida: nada foi "
                     "substituído. Use um texto mais específico.")
    except Exception:  # noqa: BLE001 - a busca nunca derruba a janela
        log.exception("substituir tudo")
        return Troca(0, ERRO, "Não foi possível fazer a substituição.")
    if not achados:
        return Troca(0)
    ortografia = getattr(editor, "ortografia", None)
    origem = None
    if ortografia is not None and any(p.doc is not editor.document() for p, _l in achados):
        origem = ortografia.origem_da_edicao()
    try:
        for parte, lista in achados:
            _ir_para(editor, parte)
            _aplicar(editor, parte.doc, lista, partes_do_substituto)
    finally:
        if origem is not None:
            ortografia.voltar_a_origem(origem)
    return Troca(total)


def _aplicar(editor, doc: QTextDocument, lista: list, partes_do_substituto: list) -> None:
    """Troca os casamentos de `doc` do ultimo para o primeiro, num bloco de edicao."""
    bloco = QTextCursor(doc)
    bloco.beginEditBlock()
    try:
        for c in reversed(lista):
            cursor = QTextCursor(doc)
            cursor.setPosition(c.ini)
            cursor.setPosition(c.fim, QTextCursor.MoveMode.KeepAnchor)
            _trocar(editor, cursor, bt.expandir(partes_do_substituto, c.m))
    finally:
        bloco.endEditBlock()
