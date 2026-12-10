"""O que cada modo de protecao deixa fazer (0.1.43). Sem Qt e sem lxml.

Modos (de `formato_docx/protecao.py`, mais "final" do `_MarkAsFinal`):

- "leitura": nada muda no documento. Navegar, copiar, localizar, ver, imprimir, exportar e
  salvar uma COPIA ficam.
- "comentarios": como a leitura, mais comentarios (novo, responder, editar, resolver, excluir).
  O texto do documento continua intocado.
- "alteracoes": tudo pode, com o controle de alteracoes sempre ligado: nao se desliga, e aceitar
  ou rejeitar revisao fica de fora (como no Word com a protecao ligada).
- "formulario": o EditDoc ainda nao preenche formulario protegido (campos e controles de
  conteudo): trata como leitura, e o aviso diz isso.
- "final": o `_MarkAsFinal`; como a leitura.

A trava e' sobre ids de comando (`interface/comandos.py`): `permitido(modo, id)`. Tudo que nao esta'
na lista de leitura e' edicao e fica recusado: um comando novo nasce travado, nunca liberado por
esquecimento.
"""

from __future__ import annotations

#: Comandos que nao mudam o documento e valem em qualquer modo travado.
LEITURA = frozenset({
    # arquivo: abrir outros, salvar, copia, exportar, imprimir, informacoes
    "novo", "abrir", "salvar", "salvar_como", "fechar", "imprimir", "visualizar_impressao",
    "exportar_pdf", "exportar_odt", "exportar_rtf", "exportar_html", "exportar_md", "exportar_txt", "objetos_preservados", "opcoes", "recuperar",
    "novo_de_modelo", "salvar_como_modelo", "informacoes", "marcar_como_final",
    # ler e procurar
    "copiar", "selecionar_tudo", "localizar", "ir_para", "contar_palavras",
    # exibir
    "ampliar", "reduzir", "zoom_100", "zoom_pagina", "zoom_varias", "zoom_largura",
    "mostrar_regua", "painel_navegacao", "painel_estilos", "marcas_formatacao",
    "estrutura_topicos", "verificar_acessibilidade",
    # revisao: so' ver e navegar
    "mostrar_comentarios", "comentario_anterior", "comentario_proximo", "modo_simples",
    "modo_todas", "modo_sem", "modo_original", "imprimir_marcacoes", "revisao_anterior",
    "revisao_proxima", "painel_revisoes", "proxima_nota", "nota_anterior",
    # mala direta: a fonte, a previa e o resultado (um documento NOVO) nao mudam este
    "mala_fonte", "mala_previa", "mala_primeiro", "mala_anterior", "mala_proximo",
    "mala_ultimo", "mala_ir", "mala_mesclar", "mala_pdf",
})
#: Mais o que o modo "comentarios" deixa.
COMENTARIOS = frozenset({
    "novo_comentario", "responder_comentario", "editar_comentario", "resolver_comentario",
    "excluir_comentario", "excluir_todos_comentarios",
})
#: O que o modo "alteracoes" recusa: desligar o controle e resolver as revisoes dos outros.
SO_COM_ALTERACOES_RECUSADAS = frozenset({
    "controlar_alteracoes", "aceitar_revisao", "aceitar_todas", "aceitar_do_autor",
    "rejeitar_revisao", "rejeitar_todas", "rejeitar_do_autor",
})

MODOS = ("leitura", "comentarios", "alteracoes", "formulario", "final")

#: Nome do modo no aviso ("Documento protegido contra edição: <nome>").
NOMES = {
    "leitura": "somente leitura",
    "comentarios": "somente comentários",
    "alteracoes": "somente alterações controladas",
    "formulario": "preenchimento de formulário",
    "final": "marcado como final",
}


def texto_so_leitura(modo: str) -> bool:
    """O modo impede mexer no texto (o painel fica em somente leitura)."""
    return modo in ("leitura", "comentarios", "formulario", "final")


def permitido(modo: str | None, id_: str) -> bool:
    """O comando `id_` pode rodar no modo? `None` (sem protecao) permite tudo."""
    if modo is None:
        return True
    if modo == "alteracoes":
        return id_ not in SO_COM_ALTERACOES_RECUSADAS
    if id_ in LEITURA:
        return True
    return modo == "comentarios" and id_ in COMENTARIOS


def aviso(modo: str, com_senha: bool = False) -> str:
    """O texto da faixa: o modo e o que o EditDoc faz com ele."""
    base = f"Documento protegido contra edição: {NOMES[modo]}."
    if modo == "final":
        return ("Este documento foi marcado como final. Ele abre só para leitura, para "
                "desencorajar a edição.")
    if modo == "formulario":
        base += (" O EditDoc ainda não preenche formulários protegidos, então o documento abre "
                 "só para leitura.")
    elif modo == "alteracoes":
        base += " O controle de alterações fica ligado e não pode ser desligado."
    elif modo == "comentarios":
        base += " Só é possível comentar."
    if com_senha:
        base += " A proteção tem senha, que o EditDoc não verifica."
    return base


#: O texto do dialogo "Editar mesmo assim" (a proteção do Word não é criptografia).
CONFIRMAR_LIBERAR = (
    "A proteção contra edição do Word não é criptografia: ela só pede ao programa que não deixe "
    "editar, e o EditDoc não verifica a senha. Se você continuar, o documento pode ser editado "
    "e, ao salvar, a proteção (com o hash da senha) é removida do arquivo.\n\n"
    "Para manter a proteção, não salve neste arquivo: copiar ou imprimir não a remove. "
    "Editar mesmo assim?")
CONFIRMAR_LIBERAR_FINAL = (
    "Marcar como final só desencoraja a edição, não impede. Se você continuar, o documento pode "
    "ser editado e, ao salvar, a marca de final é removida. Editar mesmo assim?")
