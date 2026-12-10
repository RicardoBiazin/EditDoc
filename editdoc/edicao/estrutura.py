"""Estrutura de tópicos pelo painel de navegacao (0.1.45): promover, rebaixar e mover secoes.

Decisao (documentada no CHANGELOG): a "Estrutura de topicos" do Word esconde o texto abaixo dos
titulos com `QTextBlock.setVisible(False)`. O EditDoc NAO faz isso na visao paginada: o layout
das folhas (LayoutPaginado) mede cada bloco, e um bloco escondido some da conta das paginas, das
notas, dos flutuantes e da regua de quebras, e muda o arquivo que sai (o Qt nao distingue
"escondido na visao" de "formato do bloco"). Em vez disso, o recolher e o expandir sao do PAINEL
de navegacao (so' a arvore muda, o documento nao), e as acoes que mudam o documento sao estas:

- `promover` e `rebaixar`: o titulo (e os subtitulos dele) passa para o estilo "Titulo n-1" ou
  "Titulo n+1". Um passo de desfazer. So' vale para titulo com estilo "Titulo 1" a "Titulo 9";
  titulo que tem so' o nivel de estrutura no paragrafo (outlineLvl direto) e' recusado.
- `mover_secao`: a secao (o titulo e tudo ate' o proximo titulo do mesmo nivel ou acima) vai para
  antes de outro bloco, ou para o fim. Um passo de desfazer. Recusa, com o motivo, a secao que tem
  tabela, objeto preservado (caixa, forma...), nota, comentario, alteracao controlada ou quebra
  de secao: o texto passa por copia e esses itens tem catalogo proprio, que a copia nao carrega.
  Com o controle de alteracoes ligado a mudanca tambem e' recusada (nao seria rastreada).

Tudo sem mexer em Qt alem de QTextDocument/QTextCursor; a tela so' chama.
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QTextCursor, QTextDocumentFragment

from editdoc.edicao import estilos as ed_estilos
from editdoc.modelo.documento import CARACTERE_OBJETO
from editdoc.modelo.documento import MarcaComentario
from editdoc.modelo.estilos import nivel_de_titulo
from editdoc.ponte_qt import estilos as pq_estilos
from editdoc.ponte_qt import marcas as pq_marcas
from editdoc.ponte_qt import notas as pq_notas
from editdoc.ponte_qt import opacos as pq_opacos
from editdoc.ponte_qt import revisoes as pq_revisoes
from editdoc.ponte_qt import secoes as pq_secoes

#: Nivel mais fundo de titulo que o Word tem (Titulo 9).
NIVEL_MAXIMO = 8
Selecionar = QTextCursor.MoveMode.KeepAnchor


@dataclass(frozen=True)
class Titulo:
    nivel: int  # 0 = Titulo 1
    pos: int  # posicao do comeco do bloco
    texto: str
    bloco: int  # numero do bloco


def titulos(doc) -> list[Titulo]:
    """Os titulos do corpo (os mesmos do painel de navegacao: com nivel e com texto)."""
    saida = []
    bloco = doc.firstBlock()
    while bloco.isValid():
        nivel = pq_estilos.nivel_do_bloco(bloco)
        if nivel is not None:
            texto = bloco.text().replace(" ", " ").replace(CARACTERE_OBJETO, "").strip()
            if texto:
                saida.append(Titulo(nivel, bloco.position(), texto, bloco.blockNumber()))
        bloco = bloco.next()
    return saida


def indice_do_titulo(lista: list[Titulo], pos: int) -> int | None:
    for i, t in enumerate(lista):
        if t.pos == pos:
            return i
    return None


def blocos_da_secao(doc, lista: list[Titulo], i: int) -> tuple[int, int]:
    """(primeiro, ultimo) numero de bloco da secao do titulo `lista[i]`: ate' antes do proximo
    titulo de nivel igual ou acima, ou ate' o fim do documento."""
    t = lista[i]
    for seguinte in lista[i + 1:]:
        if seguinte.nivel <= t.nivel:
            return t.bloco, seguinte.bloco - 1
    return t.bloco, doc.blockCount() - 1


def _recusa_de_edicao(editor) -> str | None:
    if getattr(editor, "somente_leitura", False):
        return getattr(editor, "motivo_somente_leitura", "O documento está protegido contra edição.")
    return None


# -- promover e rebaixar ---------------------------------------------------------------------

def _nivel_pelo_estilo(editor, bloco) -> int | None:
    """O nivel do titulo pelo NOME do estilo ("Titulo 3" -> 2), ou None se o estilo nao e' de
    titulo do Word."""
    sid = pq_estilos.estilo_do_bloco(bloco.blockFormat())
    if sid is None:
        return None
    estilo = ed_estilos.catalogo_de(editor).obter(sid)
    return nivel_de_titulo(estilo.nome) if estilo is not None else None


def _mudar_nivel(editor, pos: int, delta: int, com_subtitulos: bool) -> str | None:
    motivo = _recusa_de_edicao(editor)
    if motivo:
        return motivo
    doc = editor.document()
    lista = titulos(doc)
    i = indice_do_titulo(lista, pos)
    if i is None:
        return "Escolha um título."
    primeiro, ultimo = blocos_da_secao(doc, lista, i)
    alvos = [t for t in lista[i:] if t.bloco <= ultimo] if com_subtitulos else [lista[i]]
    novos = []
    for t in alvos:
        bloco = doc.findBlockByNumber(t.bloco)
        atual = _nivel_pelo_estilo(editor, bloco)
        if atual is None or atual != t.nivel:
            return (f"O título “{t.texto[:40]}” não usa o estilo Título 1 a Título 9: mude o "
                    "estilo pela faixa.")
        if not 0 <= atual + delta <= NIVEL_MAXIMO:
            return ("Este título já está no nível mais alto." if delta < 0
                    else "Este título já está no nível mais baixo.")
        if ed_estilos._garantido(editor, f"heading {atual + delta + 1}")[2] is None:
            return f"Este documento não tem o estilo Título {atual + delta + 1}."
        novos.append((t, atual + delta))
    guarda = editor.textCursor()
    guarda_pos, guarda_ancora = guarda.position(), guarda.anchor()
    bloco_cursor = QTextCursor(doc)
    bloco_cursor.beginEditBlock()
    try:
        for t, novo in novos:
            sel = QTextCursor(doc)
            sel.setPosition(t.pos)
            editor.setTextCursor(sel)
            ed_estilos.aplicar_estilo(editor, f"heading {novo + 1}")
    finally:
        bloco_cursor.endEditBlock()
    restaurar = QTextCursor(doc)
    n = doc.characterCount() - 1
    restaurar.setPosition(min(guarda_ancora, n))
    restaurar.setPosition(min(guarda_pos, n), Selecionar)
    editor.setTextCursor(restaurar)
    return None


def promover(editor, pos: int, com_subtitulos: bool = True) -> str | None:
    """Titulo (e subtitulos) um nivel acima: Titulo 3 vira Titulo 2. None se deu certo, ou o
    motivo da recusa."""
    return _mudar_nivel(editor, pos, -1, com_subtitulos)


def rebaixar(editor, pos: int, com_subtitulos: bool = True) -> str | None:
    """Titulo (e subtitulos) um nivel abaixo: Titulo 2 vira Titulo 3."""
    return _mudar_nivel(editor, pos, +1, com_subtitulos)


# -- mover -----------------------------------------------------------------------------------

def motivo_para_mover(editor, primeiro: int, ultimo: int) -> str | None:
    """Por que a secao (blocos primeiro..ultimo) nao pode mudar de lugar, ou None."""
    motivo = _recusa_de_edicao(editor)
    if motivo:
        return motivo
    from editdoc.edicao import revisoes as ed_revisoes
    if ed_revisoes.controle_ligado(editor):
        return ("Desligue o controle de alterações para mover seções: o movimento não seria "
                "marcado como alteração.")
    doc = editor.document()
    for n in range(primeiro, ultimo + 1):
        bloco = doc.findBlockByNumber(n)
        if QTextCursor(bloco).currentTable() is not None:
            return "A seção tem uma tabela: o EditDoc ainda não move seções com tabela."
        if pq_revisoes.bloco_revisado(bloco):
            return "A seção tem alterações controladas: aceite ou rejeite antes de mover."
        it = bloco.begin()
        while not it.atEnd():
            frag = it.fragment()
            it += 1
            if not frag.isValid():
                continue
            cf = frag.charFormat()
            if pq_opacos.eh_opaco(cf):
                return ("A seção tem objetos preservados (caixa de texto, forma, gráfico...): "
                        "o EditDoc ainda não os move junto com a seção.")
            if pq_notas.eh_nota(cf):
                return "A seção tem notas de rodapé ou de fim: o EditDoc ainda não as move."
            if pq_secoes.eh_quebra(cf):
                return "A seção tem uma quebra de seção de página."
            if pq_revisoes.tem_revisao(cf):
                return "A seção tem alterações controladas: aceite ou rejeite antes de mover."
            if pq_marcas.eh_marcador(cf) and isinstance(pq_marcas.marca_de(cf), MarcaComentario):
                return "A seção tem comentários: o EditDoc ainda não os move com a seção."
    return None


def _destino_acima(lista: list[Titulo], i: int) -> tuple[int | None, str | None]:
    t = lista[i]
    for j in range(i - 1, -1, -1):
        if lista[j].nivel < t.nivel:
            return None, "Este título já é o primeiro dentro da seção acima."
        if lista[j].nivel == t.nivel:
            return lista[j].bloco, None
    return None, "Este título já é o primeiro do documento."


def _destino_abaixo(doc, lista: list[Titulo], i: int) -> tuple[int | None, str | None]:
    """O bloco antes do qual a secao entra para descer uma posicao (blockCount = o fim)."""
    _p, ultimo = blocos_da_secao(doc, lista, i)
    seguinte = next((k for k, t in enumerate(lista) if t.bloco == ultimo + 1), None)
    if seguinte is None:
        return None, "Este título já é o último do documento."
    if lista[seguinte].nivel < lista[i].nivel:
        return None, "Este título já é o último dentro da seção."
    _p2, fim_do_vizinho = blocos_da_secao(doc, lista, seguinte)
    return fim_do_vizinho + 1, None


def mover_secao(editor, pos: int, para_cima: bool) -> str | None:
    """Sobe ou desce a secao do titulo em `pos` uma posicao entre as irmas. None se deu certo."""
    doc = editor.document()
    lista = titulos(doc)
    i = indice_do_titulo(lista, pos)
    if i is None:
        return "Escolha um título."
    destino, motivo = (_destino_acima(lista, i) if para_cima else _destino_abaixo(doc, lista, i))
    if destino is None:
        return motivo
    return mover_secao_para(editor, pos, destino)


def mover_secao_para(editor, pos: int, destino: int) -> str | None:
    """Poe a secao do titulo em `pos` antes do bloco numero `destino` (`blockCount()` = no fim).
    None se deu certo, ou o motivo da recusa. Um passo de desfazer."""
    doc = editor.document()
    lista = titulos(doc)
    i = indice_do_titulo(lista, pos)
    if i is None:
        return "Escolha um título."
    primeiro, ultimo = blocos_da_secao(doc, lista, i)
    total = doc.blockCount()
    if not 0 <= destino <= total:
        return "Destino inválido."
    if primeiro <= destino <= ultimo + 1:
        return None if destino in (primeiro, ultimo + 1) else \
            "Uma seção não pode ser movida para dentro dela mesma."
    motivo = motivo_para_mover(editor, primeiro, ultimo)
    if motivo:
        return motivo
    novo_bloco = _mover_blocos(doc, primeiro, ultimo, destino)
    cursor = QTextCursor(doc.findBlockByNumber(novo_bloco))
    editor.setTextCursor(cursor)
    if hasattr(editor, "_limpar_cache"):
        editor._limpar_cache()
    if hasattr(editor, "_depois_de_mover"):
        editor._depois_de_mover()
    return None


def _ordem_final(n: int, i0: int, i1: int, d: int) -> list[int]:
    """O indice original do bloco que fica em cada lugar depois de mover [i0, i1] para antes de d."""
    if d <= i0:
        return [*range(0, d), *range(i0, i1 + 1), *range(d, i0), *range(i1 + 1, n)]
    return [*range(0, i0), *range(i1 + 1, d), *range(i0, i1 + 1), *range(d, n)]


def _mover_blocos(doc, i0: int, i1: int, d: int) -> int:
    """Move os blocos [i0, i1] para antes do bloco `d`, num passo de desfazer. Insere a copia, tira
    o original e regrava o formato dos blocos que a fusao do Qt pode ter mexido (os movidos e os
    vizinhos). Devolve o numero do bloco onde o primeiro bloco movido ficou."""
    n = doc.blockCount()
    k = i1 - i0 + 1
    guardados = {}
    for i in {*range(i0, i1 + 1), i0 - 1, i1 + 1, d - 1, d}:
        b = doc.findBlockByNumber(i) if 0 <= i < n else None
        if b is not None and b.isValid():
            guardados[i] = (b.blockFormat(), b.charFormat())
    c = QTextCursor(doc)
    c.beginEditBlock()
    try:
        b0, b1 = doc.findBlockByNumber(i0), doc.findBlockByNumber(i1)
        origem = QTextCursor(doc)
        origem.setPosition(b0.position())
        origem.setPosition(b1.position() + b1.length() - 1, Selecionar)
        fragmento = QTextDocumentFragment(origem)
        entrada = QTextCursor(doc)
        if d > 0:
            antes = doc.findBlockByNumber(d - 1)
            entrada.setPosition(antes.position() + antes.length() - 1)
            entrada.insertBlock()
            entrada.insertFragment(fragmento)
        else:
            entrada.setPosition(0)
            entrada.insertFragment(fragmento)
            entrada.insertBlock()
        o0, o1 = (i0 + k, i1 + k) if d <= i0 else (i0, i1)
        c0, c1 = doc.findBlockByNumber(o0), doc.findBlockByNumber(o1)
        fim = c1.position() + c1.length() - 1
        saida = QTextCursor(doc)
        if o0 > 0:
            anterior = doc.findBlockByNumber(o0 - 1)
            saida.setPosition(anterior.position() + anterior.length() - 1)
            saida.setPosition(fim, Selecionar)
            saida.removeSelectedText()
        else:
            saida.setPosition(0)
            saida.setPosition(fim, Selecionar)
            saida.removeSelectedText()
            saida.deleteChar()
        for j, original in enumerate(_ordem_final(n, i0, i1, d)):
            if original in guardados:
                bloco = doc.findBlockByNumber(j)
                alvo = QTextCursor(bloco)
                alvo.setBlockFormat(guardados[original][0])
                alvo.setBlockCharFormat(guardados[original][1])
    finally:
        c.endEditBlock()
    return _ordem_final(n, i0, i1, d).index(i0)
