"""Agrupar, desagrupar, alinhar e distribuir objetos flutuantes (Formas 2).

O XML do grupo e' de `formato_docx/grupos.py` (sem Qt); as contas de alinhar e distribuir sao
funcoes puras de retangulos (`novas_posicoes`). Aqui se faz o que mexe no documento do Qt: a
troca dos caracteres dos objetos num passo so' de desfazer (como `edicao/objetos.trocar`).

- Agrupar: os objetos escolhidos viram um grupo no lugar do primeiro (na ordem do documento) e os
  outros caracteres saem. A ordem dentro do grupo e' a de empilhamento (`relativeHeight`).
- Desagrupar: o grupo vira os objetos que tinha, soltos, no mesmo lugar da folha.
- Alinhar e distribuir: cada objeto muda de lugar pelo `objetos.mover` (sem reancorar: o objeto
  nao muda de paragrafo), tudo num bloco de edicao so'.

Quem chama passa `rect_de(pos)`: (pagina, (x, y, largura, altura)) do objeto, em twips da folha
(o `PainelDocumento.objeto_na_folha`). Todos os objetos tem de estar na mesma folha. Nada muda se
algo recusa: `GrupoRecusado` (agrupar e desagrupar) ou `AlinhamentoRecusado` (alinhar) levam a
mensagem para o usuario.
"""

from __future__ import annotations

import re

from PySide6.QtGui import QTextCursor

from editdoc.edicao import objetos as ed_objetos
from editdoc.formato_docx import grupos, posicao
from editdoc.modelo.unidades import EMU_POR_TWIP
from editdoc.ponte_qt import opacos as pq_opacos

GrupoRecusado = grupos.GrupoRecusado

#: Modos de alinhar e distribuir, e a que se alinha.
MODOS = ("esquerda", "centro", "direita", "topo", "meio", "base", "distribuir_h", "distribuir_v")
REFERENCIAS = ("selecao", "pagina", "margem")
#: Objetos de uma vez no alinhamento (o teto dos hostis: milhares de formas).
MAXIMO_DE_OBJETOS = 2000

_ID = re.compile(rb"<[A-Za-z0-9_]*:?(?:docPr|cNvPr)\b[^>]*?\sid=\"(\d{1,10})\"")


class AlinhamentoRecusado(ValueError):
    """O alinhamento nao pode ser feito. A mensagem e' para o usuario."""


# -- contas ---------------------------------------------------------------------------------

def novas_posicoes(rects: list, modo: str, ref: tuple | None = None) -> list:
    """O canto (x, y) novo de cada retangulo `(x, y, w, h)` para `modo` (de `MODOS`). `ref`:
    (x, y, w, h) a que se alinha; None = o retangulo que envolve a selecao. Distribuir nao usa o
    objeto como referencia: com `ref=None` a distribuicao vai do canto esquerdo (ou de cima) do
    primeiro ao direito (ou de baixo) do ultimo, e pede tres objetos; com `ref` pede dois."""
    if modo not in MODOS:
        raise AlinhamentoRecusado("Alinhamento desconhecido.")
    n = len(rects)
    if n == 0:
        return []
    if ref is None:
        ref = (min(r[0] for r in rects), min(r[1] for r in rects),
               max(r[0] + r[2] for r in rects) - min(r[0] for r in rects),
               max(r[1] + r[3] for r in rects) - min(r[1] for r in rects))
    rx, ry, rw, rh = ref
    saida = [(r[0], r[1]) for r in rects]
    if modo in ("esquerda", "centro", "direita"):
        for i, (x, y, w, h) in enumerate(rects):
            nx = {"esquerda": rx, "centro": rx + (rw - w) / 2.0, "direita": rx + rw - w}[modo]
            saida[i] = (nx, y)
    elif modo in ("topo", "meio", "base"):
        for i, (x, y, w, h) in enumerate(rects):
            ny = {"topo": ry, "meio": ry + (rh - h) / 2.0, "base": ry + rh - h}[modo]
            saida[i] = (x, ny)
    else:
        horizontal = modo == "distribuir_h"
        ordem = sorted(range(n), key=lambda i: (rects[i][0] if horizontal else rects[i][1], i))
        tamanhos = [rects[i][2] if horizontal else rects[i][3] for i in ordem]
        inicio = rx if horizontal else ry
        extensao = rw if horizontal else rh
        if n < 2:
            return saida
        vao = (extensao - sum(tamanhos)) / (n - 1)
        atual = inicio
        for i, t in zip(ordem, tamanhos):
            x, y = saida[i]
            saida[i] = (atual, y) if horizontal else (x, atual)
            atual += t + vao
    return saida


# -- documento ------------------------------------------------------------------------------

def _objeto(doc, pos: int):
    obj = ed_objetos.objeto_em(doc, pos)
    if obj is None:
        raise GrupoRecusado("Um dos objetos não existe mais. Selecione de novo.")
    return obj


def proximo_id(docs) -> int:
    """Um `wp:docPr id` maior que os que os objetos dos documentos ja' usam (o escritor ainda
    renumera o que repetir)."""
    maior = 0
    for doc in docs:
        for p in pq_opacos.posicoes_de_opacos(doc):
            obj = ed_objetos.objeto_em(doc, p)
            if obj is not None:
                for m in _ID.finditer(obj.xml):
                    maior = max(maior, int(m.group(1)))
    return min(maior + 1, 2 ** 31 - 2)


def _emu(rect: tuple) -> tuple:
    return tuple(v * EMU_POR_TWIP for v in rect)


def agrupar(doc, posicoes: list, rect_de, docs=()) -> int:
    """Agrupa os objetos de `posicoes` (caracteres do `doc`). Devolve a posicao do grupo.
    Um passo de desfazer. GrupoRecusado se nao puder."""
    posicoes = sorted(set(posicoes))
    if len(posicoes) < 2:
        raise GrupoRecusado("Escolha dois objetos ou mais para agrupar.")
    if len(posicoes) > grupos.MAXIMO_DE_MEMBROS:
        raise GrupoRecusado(f"Há objetos demais para agrupar de uma vez (o máximo é "
                            f"{grupos.MAXIMO_DE_MEMBROS}).")
    itens = []
    paginas = set()
    for pos in posicoes:
        obj = _objeto(doc, pos)
        motivo = grupos.pode_agrupar(obj)
        if motivo:
            raise GrupoRecusado(motivo)
        achado = rect_de(pos)
        if achado is None:
            raise GrupoRecusado("Só objetos que flutuam na página se agrupam.")
        paginas.add(achado[0])
        itens.append((pos, obj, achado[1]))
    if len(paginas) != 1:
        raise GrupoRecusado("Os objetos precisam estar na mesma página para agrupar.")
    # De baixo para cima: o relativeHeight, e a ordem do documento quando empata.
    itens.sort(key=lambda t: (posicao.z_de(t[1].xml) or 0, t[0]))
    ident = proximo_id(docs or (doc,))
    grupo = grupos.agrupar([(obj, _emu(r)) for _p, obj, r in itens], ident=ident)
    primeiro = posicoes[0]
    c = QTextCursor(doc)
    c.beginEditBlock()
    try:
        final = ed_objetos.trocar(doc, primeiro, grupo)
        for pos in reversed(posicoes[1:]):
            c.setPosition(pos)
            c.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
            c.removeSelectedText()
    finally:
        c.endEditBlock()
    return final


def desagrupar(doc, pos: int, rect_de, docs=()) -> list:
    """Solta os objetos do grupo em `pos`. Devolve as posicoes deles. Um passo de desfazer.
    GrupoRecusado se o grupo nao se separa sem perda."""
    obj = _objeto(doc, pos)
    motivo = grupos.pode_desagrupar(obj)
    if motivo:
        raise GrupoRecusado(motivo)
    achado = rect_de(pos)
    if achado is None:
        raise GrupoRecusado("Só grupos que flutuam na página se desagrupam.")
    filhos = grupos.desagrupar(obj, _emu(achado[1]), ident=proximo_id(docs or (doc,)))
    cf = ed_objetos.formato_em(doc, pos)
    base = ed_objetos._base_sem_objeto(cf) if cf is not None else None
    c = QTextCursor(doc)
    c.beginEditBlock()
    try:
        ed_objetos.trocar(doc, pos, filhos[0])
        for i, filho in enumerate(filhos[1:], start=1):
            c.setPosition(pos + i)
            ed_objetos._inserir(c, filho, base)
    finally:
        c.endEditBlock()
    return [pos + i for i in range(len(filhos))]


def alinhar(doc, g, layout, posicoes: list, modo: str, rect_de, pagina_tw: tuple | None,
            margem_tw: tuple | None, a: str = "selecao") -> int:
    """Alinha ou distribui os objetos de `posicoes` (`modo` de `MODOS`, `a`: de `REFERENCIAS`).
    `pagina_tw` e `margem_tw`: (x, y, largura, altura) da folha e da area do texto, em twips. Devolve
    quantos objetos mudaram de lugar. Um passo de desfazer. AlinhamentoRecusado se nao puder."""
    if a not in REFERENCIAS:
        raise AlinhamentoRecusado("Alinhamento desconhecido.")
    posicoes = sorted(set(posicoes))
    if not posicoes:
        raise AlinhamentoRecusado("Selecione um objeto que flutua na página.")
    if len(posicoes) > MAXIMO_DE_OBJETOS:
        raise AlinhamentoRecusado(f"Há objetos demais ({len(posicoes)}) para alinhar de uma vez.")
    distribuir = modo.startswith("distribuir")
    minimo = (3 if a == "selecao" else 2) if distribuir else (2 if a == "selecao" else 1)
    if len(posicoes) < minimo:
        raise AlinhamentoRecusado(
            f"Escolha {minimo} objetos ou mais (Ctrl+clique) para isto"
            + ("." if distribuir or a != "selecao" else ", ou alinhe à página ou à margem."))
    rects = []
    paginas = set()
    for pos in posicoes:
        est = ed_objetos.estado_em(doc, pos)
        achado = rect_de(pos)
        if est is None or est.na_linha or achado is None:
            raise AlinhamentoRecusado("Só objetos que flutuam na página se alinham.")
        paginas.add(achado[0])
        rects.append(tuple(achado[1]))
    if len(paginas) != 1:
        raise AlinhamentoRecusado("Os objetos precisam estar na mesma página.")
    pagina = next(iter(paginas))
    ref = {"selecao": None, "pagina": pagina_tw, "margem": margem_tw}[a]
    if a != "selecao" and ref is None:
        raise AlinhamentoRecusado("Não achei a página para alinhar.")
    novas = novas_posicoes(rects, modo, ref)
    mexidos = 0
    c = QTextCursor(doc)
    c.beginEditBlock()
    try:
        for pos, (x0, y0, _w, _h), (x1, y1) in zip(posicoes, rects, novas):
            if abs(x1 - x0) < 0.5 and abs(y1 - y0) < 0.5:
                continue
            if ed_objetos.mover(doc, g, pos, pagina, x1, y1, layout=layout,
                                reancorar=False) is not None:
                mexidos += 1
    finally:
        c.endEditBlock()
    return mexidos


__all__ = ["GrupoRecusado", "AlinhamentoRecusado", "MODOS", "REFERENCIAS", "novas_posicoes",
           "proximo_id", "agrupar", "desagrupar", "alinhar"]
