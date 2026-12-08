"""Ir para (Ctrl+G, 0.1.42): leva o cursor a uma pagina, um paragrafo, uma linha, um titulo, uma nota
de rodape ou de fim, um comentario, um marcador ou uma tabela.

Todos contam a partir de 1, na ordem do texto, e aceitam `+n` e `-n` (relativo ao cursor), como o
Word. `ir_para` devolve None quando foi, ou a mensagem de tela (pt-BR) quando nao pode: numero fora
do intervalo, nome que nao existe. Titulo e marcador tambem aceitam o texto/nome (a lista do
dialogo vem de `itens`).

Pagina: o topo da folha n (a primeira linha dela); paragrafo: o bloco n do corpo (todos, como em
Contar palavras); linha: a n-esima linha do layout; nota e comentario: a n-esima referencia no texto.
"""

from __future__ import annotations

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QTextCursor, QTextTable

from editdoc.edicao import comentarios as ed_comentarios
from editdoc.edicao import referencias as ed_referencias
from editdoc.interface.navegacao import titulos_de
from editdoc.ponte_qt import comentarios as pq_comentarios
from editdoc.ponte_qt import marcas as pq_marcas
from editdoc.ponte_qt import notas as pq_notas

#: (id, rotulo) na ordem do dialogo.
TIPOS = (("pagina", "Página"), ("paragrafo", "Parágrafo"), ("linha", "Linha"),
         ("titulo", "Título"), ("nota_rodape", "Nota de rodapé"), ("nota_fim", "Nota de fim"),
         ("comentario", "Comentário"), ("marcador", "Marcador"), ("tabela", "Tabela"))
ROTULOS = dict(TIPOS)
#: Tipos cujo destino se escolhe numa lista (o dialogo mostra uma caixa de selecao).
COM_LISTA = ("titulo", "marcador")


def _corpo(editor):
    corpo = getattr(editor, "documento_corpo", None)
    return corpo() if callable(corpo) else editor.document()


def _tabelas(doc) -> list[QTextTable]:
    achadas: list[QTextTable] = []
    pilha = list(doc.rootFrame().childFrames())
    while pilha:
        quadro = pilha.pop()
        if isinstance(quadro, QTextTable):
            achadas.append(quadro)
        pilha.extend(quadro.childFrames())
    return sorted(achadas, key=lambda t: t.firstPosition())


def _linhas_do_documento(doc) -> list[int]:
    """A posicao do comeco de cada linha do layout, na ordem (o bloco vazio vale uma)."""
    saida: list[int] = []
    bloco = doc.begin()
    while bloco.isValid():
        lay = bloco.layout()
        if lay is None or lay.lineCount() == 0:
            saida.append(bloco.position())
        else:
            saida.extend(bloco.position() + lay.lineAt(k).textStart()
                         for k in range(lay.lineCount()))
        bloco = bloco.next()
    return saida


def _referencias_de_notas(doc, tipo: str) -> list[int]:
    return [p for p, m in pq_notas.referencias(doc) if m.tipo == tipo]


def itens(editor, tipo: str) -> list[str] | None:
    """Os destinos que se escolhem numa lista (titulos e marcadores); None nos outros tipos."""
    doc = _corpo(editor)
    if tipo == "titulo":
        return [texto for _nivel, _pos, texto in titulos_de(doc)]
    if tipo == "marcador":
        return ed_referencias.marcadores_visiveis(doc)
    return None


def total(editor, tipo: str) -> int:
    """Quantos destinos do tipo o documento tem."""
    doc = _corpo(editor)
    if tipo == "pagina":
        return editor.total_de_paginas() if hasattr(editor, "total_de_paginas") else 1
    if tipo == "paragrafo":
        return doc.blockCount()
    if tipo == "linha":
        return len(_linhas_do_documento(doc))
    if tipo == "titulo":
        return len(titulos_de(doc))
    if tipo in ("nota_rodape", "nota_fim"):
        return len(_referencias_de_notas(doc, "rodape" if tipo == "nota_rodape" else "fim"))
    if tipo == "comentario":
        return len(ed_comentarios.ancorados(editor))
    if tipo == "marcador":
        return len(ed_referencias.marcadores_visiveis(doc))
    if tipo == "tabela":
        return len(_tabelas(doc))
    return 0


def _atual(editor, tipo: str) -> int:
    """O numero (a partir de 1) do destino do cursor, para o `+n` e o `-n`; 0 se antes de todos."""
    doc = _corpo(editor)
    pos = editor.textCursor().selectionStart() if editor.document() is doc else 0
    if tipo == "pagina":
        return editor.pagina_atual() + 1
    if tipo == "paragrafo":
        return doc.findBlock(pos).blockNumber() + 1
    if tipo == "linha":
        comecos = _linhas_do_documento(doc)
        return sum(1 for c in comecos if c <= pos)
    if tipo == "titulo":
        return sum(1 for _n, p, _t in titulos_de(doc) if p <= pos)
    if tipo in ("nota_rodape", "nota_fim"):
        refs = _referencias_de_notas(doc, "rodape" if tipo == "nota_rodape" else "fim")
        return sum(1 for p in refs if p < pos or p == pos)
    if tipo == "comentario":
        marcas = pq_comentarios.posicoes(doc)
        ordem = ed_comentarios.ancorados(editor)
        chave = lambda i: marcas[i].get("inicio", marcas[i].get("referencia", 0))  # noqa: E731
        return sum(1 for i in ordem if chave(i) <= pos)
    if tipo == "tabela":
        return sum(1 for t in _tabelas(doc) if t.firstPosition() <= pos)
    return 0


def _numero(texto: str, atual: int, maximo: int, rotulo: str) -> tuple[int | None, str]:
    """(numero absoluto, mensagem). Aceita `n`, `+n` e `-n`."""
    texto = texto.strip()
    if not texto:
        return None, f"Digite o número: {rotulo} de 1 a {maximo}."
    relativo = texto[0] in "+-"
    try:
        valor = int(texto)
    except ValueError:
        return None, f"“{texto}” não é um número."
    alvo = atual + valor if relativo else valor
    if maximo <= 0:
        return None, f"O documento não tem {rotulo.lower()}."
    if alvo < 1 or alvo > maximo:
        return None, f"{rotulo}: digite um número de 1 a {maximo}."
    return alvo, ""


def _ir(editor, pos: int) -> None:
    editor.ir_para_posicao(pos)


def ir_para(editor, tipo: str, valor: str) -> str | None:
    """Vai ao destino. None se foi; senao a mensagem de tela."""
    if tipo not in ROTULOS:
        return "Escolha o que procurar."
    rotulo = ROTULOS[tipo]
    doc = _corpo(editor)
    valor = (valor or "").strip()
    if tipo == "marcador":
        return _ir_marcador(editor, doc, valor)
    if tipo == "titulo" and valor and not valor.lstrip("+-").isdigit():
        for _nivel, pos, texto in titulos_de(doc):
            if texto.casefold() == valor.casefold():
                _ir(editor, pos)
                return None
        return f"Não há um título chamado “{valor}”."
    n, mensagem = _numero(valor, _atual(editor, tipo), total(editor, tipo), rotulo)
    if n is None:
        return mensagem
    if tipo == "pagina":
        _ir(editor, _posicao_da_pagina(editor, n - 1))
    elif tipo == "paragrafo":
        _ir(editor, doc.findBlockByNumber(n - 1).position())
    elif tipo == "linha":
        _ir(editor, _linhas_do_documento(doc)[n - 1])
    elif tipo == "titulo":
        _ir(editor, titulos_de(doc)[n - 1][1])
    elif tipo in ("nota_rodape", "nota_fim"):
        refs = _referencias_de_notas(doc, "rodape" if tipo == "nota_rodape" else "fim")
        alvo = refs[n - 1]
        editor.ir_para_posicao(alvo + 1)  # sai da parte editada, rola e poe o cursor la'
        cursor = QTextCursor(doc)
        cursor.setPosition(alvo)
        cursor.setPosition(alvo + 1, QTextCursor.MoveMode.KeepAnchor)
        editor.setTextCursor(cursor)
    elif tipo == "comentario":
        ident = ed_comentarios.ancorados(editor)[n - 1]
        ed_comentarios.selecionar(editor, ident)
        editor.ir_para_posicao(editor.textCursor().selectionStart())  # rola ate' o trecho
        ed_comentarios.selecionar(editor, ident)
    elif tipo == "tabela":
        _ir(editor, _tabelas(doc)[n - 1].firstPosition())
    return None


def _ir_marcador(editor, doc, nome: str) -> str | None:
    nomes = ed_referencias.marcadores_visiveis(doc)
    if not nomes:
        return "O documento não tem marcadores."
    if not nome:
        return "Escolha o marcador."
    if nome not in nomes:
        achado = [n for n in nomes if n.casefold() == nome.casefold()]
        if not achado:
            return f"Não há um marcador chamado “{nome}”."
        nome = achado[0]
    for pos, m in pq_marcas.posicoes_de_marcadores(doc, nome):
        if m.tipo == "inicio":
            _ir(editor, pos + 1)
            return None
    return f"O marcador “{nome}” não está no texto."


def _posicao_da_pagina(editor, indice: int) -> int:
    """A primeira posicao do corpo na folha `indice` (a partir de 0)."""
    layout = editor.layout_pag
    doc = layout.doc
    ultimo = max(0, doc.characterCount() - 1)
    if indice <= 0:
        return 0
    y = layout.mapa.topo_da_folha(indice)
    pos = doc.documentLayout().hitTest(QPointF(0.0, y + 1.0), Qt.HitTestAccuracy.FuzzyHit)
    return min(max(pos, 0), ultimo)
