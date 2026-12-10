"""Formas e caixas de texto: inserir, formatar e ordenar (0.1.45).

O XML do objeto e' de `formato_docx/formas.py` (sem Qt); aqui se faz o que mexe no documento do
Qt: a conta do id e da ordem z, a troca do objeto no caractere num passo so' de desfazer (como a
0.1.5 e a 0.1.9: `edicao/objetos.trocar`) e a ordem de empilhamento.

- Inserir: quem chama (o `PainelDocumento.inserir_forma`) poe o caractere no cursor com o formato
  do texto de antes; aqui se fabrica o objeto com um `relativeHeight` que nao repete e um nome
  numerado.
- Formatar: o dialogo devolve so' o que mudou (`formato_docx/formas.aplicar`); o objeto novo
  substitui o do caractere. Nada muda se o XML sai igual.
- Ordenar: Trazer para a frente (o maior `relativeHeight` dos documentos + 1) e Enviar para tras
  (o menor - 1, nunca abaixo de zero). Vale entre os objetos que flutuam; a quebra "Atras do texto"
  continua sendo outra coisa (a camada do texto).
"""

from __future__ import annotations

from editdoc.edicao import objetos as ed_objetos
from editdoc.formato_docx import formas, posicao
from editdoc.ponte_qt import opacos as pq_opacos


def _objetos_dos(docs):
    for doc in docs:
        for p in pq_opacos.posicoes_de_opacos(doc):
            obj = ed_objetos.objeto_em(doc, p)
            if obj is not None:
                yield obj


def proximo_numero(docs) -> int:
    """O numero do nome da forma nova ("Retangulo 3"): uma a mais que as formas e caixas que ja'
    existem nos documentos do arquivo."""
    return 1 + sum(1 for o in _objetos_dos(docs) if o.tipo in ("forma", "caixa_de_texto"))


def novo_objeto(chave: str, docs, **opcoes):
    """O objeto novo de `chave` (ver `formas.TIPOS`), com a ordem z acima de todos os do arquivo."""
    return formas.criar(chave, ident=proximo_numero(docs), z=ed_objetos.z_novo(docs), **opcoes)


def objeto_em(doc, pos: int):
    return ed_objetos.objeto_em(doc, pos)


def formato_em(doc, pos: int):
    """O `formas.Formato` do objeto em `pos`, ou None se nao e' formatavel."""
    return formas.formato_de(ed_objetos.objeto_em(doc, pos))


def formatar(doc, pos: int, escolha: dict) -> int | None:
    """Aplica `escolha` (o que o dialogo devolveu) ao objeto em `pos`. Um passo de desfazer.
    Devolve a posicao do caractere, ou None se o objeto nao e' formatavel. `FormaRecusada` se o
    valor nao serve."""
    obj = ed_objetos.objeto_em(doc, pos)
    if obj is None or not formas.formatavel(obj):
        return None
    if not escolha:
        return pos
    novo = formas.objeto_com(obj, escolha)
    if novo.xml == obj.xml:
        return pos
    return ed_objetos.trocar(doc, pos, novo)


def z_da_ordem(docs, pos_doc, pos: int, frente: bool) -> int | None:
    """O `relativeHeight` que poe o objeto de `pos_doc`/`pos` na frente de todos (ou atras de todos
    os que flutuam). None se ja' esta' la' ou se o objeto nao flutua."""
    atual = None
    obj = ed_objetos.objeto_em(pos_doc, pos)
    if obj is not None:
        atual = posicao.z_de(obj.xml)
    if atual is None:
        return None
    zs = [z for z in (posicao.z_de(o.xml) for o in _objetos_dos(docs)) if z is not None]
    if not zs:
        return None
    if frente:
        if atual >= max(zs) and zs.count(atual) == 1:
            return None
        return min(max(zs) + 1, 2 ** 32 - 1)
    if atual <= min(zs) and zs.count(atual) == 1:
        return None
    return max(min(zs) - 1, 0)


__all__ = ["proximo_numero", "novo_objeto", "objeto_em", "formato_em", "formatar", "z_da_ordem"]
