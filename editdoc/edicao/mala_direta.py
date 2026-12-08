"""Mala direta: Inserir campo de mesclagem no cursor e ler os campos do documento.

O campo e' o MERGEFIELD com MERGEFORMAT que o Word grava, com o resultado «Nome» (texto editavel
entre as marcas de inicio e fim, como qualquer campo do EditDoc). Campo vindo do Word, com texto
antes, texto depois, caixa ou outro formato, volta como veio: nada aqui reescreve campo existente.
NEXT, NEXTIF, SKIPIF, IF e SET tambem ficam como campos preservados.

So' o texto do corpo recebe o campo: no cabecalho, no rodape e nas notas nao (o valor mudaria por
registro, e cabecalho e rodape sao de documento, nao de registro). A mesclagem em si e' de
`modelo/mesclagem.py`; a janela esta' em `interface/mala_direta_janela.py`.
"""

from __future__ import annotations

from PySide6.QtGui import QTextCursor

from editdoc.edicao import sumario as ed_sumario
from editdoc.modelo import mala_direta as mod
from editdoc.modelo.documento import Campo, MarcaCampo
from editdoc.ponte_qt import marcas as pq_marcas


def _recado(editor, texto: str) -> None:
    ed_sumario._recado(editor, texto)


def campos(doc) -> list[tuple[int, int, mod.Mesclagem]]:
    """(inicio, fim, Mesclagem) de cada MERGEFIELD do documento, na ordem do texto."""
    saida = []
    for ini, fim, campo in ed_sumario.campos(doc):
        if mod.eh_mergefield(campo.instrucao()):
            pedido = mod.ler_mergefield(campo.instrucao())
            if pedido is not None:
                saida.append((ini, fim, pedido))
    return saida


def nomes(doc) -> list[str]:
    """Os nomes dos campos de mesclagem do documento, na ordem e sem repetir."""
    vistos: set[str] = set()
    saida = []
    for _ini, _fim, pedido in campos(doc):
        chave = mod.chave_do_campo(pedido.nome)
        if chave not in vistos:
            vistos.add(chave)
            saida.append(pedido.nome)
    return saida


def inserir_campo(editor, nome: str) -> bool:
    """Insere o campo de mesclagem `nome` depois da selecao (ou no cursor), com a formatacao do
    texto vizinho. Um passo de desfazer. False (com o motivo) se nao pode."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "O campo de mesclagem só pode ser inserido no texto do documento (não no "
                        "cabeçalho, no rodapé nem numa nota).")
        return False
    nome = mod.sanear_nome(nome).replace('"', " ").replace("\\", " ")
    nome = " ".join(nome.split())
    if not nome:
        _recado(editor, "Escolha o campo da fonte de dados.")
        return False
    doc = editor.documento_corpo()
    posicao = editor.textCursor().selectionEnd()
    c = QTextCursor(doc)
    c.setPosition(posicao)
    c.beginEditBlock()
    vizinho = ed_sumario.formato_limpo(c.charFormat())
    campo = Campo(codigo=(mod.instrucao_mergefield(nome),))
    pq_marcas.inserir(c, MarcaCampo("inicio", campo), vizinho)
    c.insertText(mod.resultado_na_tela(nome), vizinho)
    pq_marcas.inserir(c, MarcaCampo("fim"), vizinho)
    c.endEditBlock()
    final = QTextCursor(doc)
    final.setPosition(c.position())
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    _recado(editor, f"Campo de mesclagem inserido: {nome}.")
    return True
