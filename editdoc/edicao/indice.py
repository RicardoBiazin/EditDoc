"""Indice remissivo (Referencias > Indice): marcar entrada (XE), inserir o indice (INDEX) e atualizar.

Marcar entrada: o campo `XE "Principal:Sub" \\b \\i \\t "Consulte X"` entra depois da selecao (ou no
cursor), com as marcas de inicio e fim no formato de texto oculto (`w:vanish`, como o Word) e sem
resultado. O texto de depois da marca nao herda o `w:vanish` (`ponte_qt/propriedades.sem_oculto`).

Inserir: o campo `INDEX \\h "A" \\z "1046"` entra no cursor, em paragrafos proprios (o texto antes e
depois do cursor fica nos paragrafos de fora): a letra do grupo (estilo "index heading"), as
entradas em ordem alfabetica (estilo "index N", N e' o nivel da subentrada), cada uma com os numeros
de pagina em que o XE esta', pelo mesmo layout do sumario (secoes com numeracao propria, formato do
numero). O fim do campo fica num paragrafo proprio, como o Word grava.

Atualizar: o resultado do campo (entre as marcas de inicio e fim) e' refeito a partir dos XE de
agora; o codigo do campo fica como estava. O indice com uma opcao que o EditDoc nao entende
(`modelo/indice.reconstruivel`) fica como veio. Os numeros sao texto, nao campos: o indice e' escrito
com as paginas de antes e conferido depois do layout refeito (o indice empurra o texto), em ate'
`RODADAS` correcoes, cada uma num passo ANOTADO (`ed_sumario.anotar`): um Ctrl+Z desfaz tudo junto.
Ao salvar, o Word usa o `INDEX` que ja' esta' no arquivo ate' o usuario atualizar la'.

So' o texto do corpo entra: o XE de cabecalho, rodape e nota fica de fora. Nada roda sozinho (so' o
F9, `edicao/referencias.atualizar_campos`).
"""

from __future__ import annotations

from PySide6.QtGui import QTextBlockFormat, QTextCharFormat, QTextCursor

from editdoc.edicao import sumario as ed_sumario
from editdoc.modelo import indice as mod
from editdoc.modelo.documento import MarcaCampo, Paragrafo, Run
from editdoc.ponte_qt import estilos as pq_estilos
from editdoc.ponte_qt import marcas as pq_marcas
from editdoc.ponte_qt import propriedades as pq_props

#: Correcoes da pagina depois do layout refeito: o indice empurra o texto e, raramente, a pagina
#: nova muda a largura da linha ou joga uma entrada para outra folha.
RODADAS = 3
ESTILO_CABECALHO = "index heading"


def _recado(editor, texto: str) -> None:
    ed_sumario._recado(editor, texto)


# -- leitura do documento -------------------------------------------------------------------------

def entradas(doc) -> list[tuple[int, int, mod.Xe]]:
    """(inicio, fim, Xe) de cada campo XE com texto, na ordem do documento."""
    saida = []
    for ini, fim, campo in ed_sumario.campos(doc):
        if mod.eh_xe(campo):
            xe = mod.ler_xe(campo.instrucao())
            if xe is not None:
                saida.append((ini, fim, xe))
    return saida


def indices(doc) -> list[tuple[int, int, object]]:
    """(inicio, fim, Campo) de cada campo INDEX, na ordem do documento."""
    return [c for c in ed_sumario.campos(doc) if mod.eh_indice(c[2])]


def indice_do_cursor(doc, pos: int):
    """O indice que contem `pos`; None se o cursor esta' fora de todos."""
    return next((c for c in indices(doc) if c[0] <= pos <= c[1] + 1), None)


def texto_selecionado(editor) -> str:
    """O texto da selecao (um paragrafo so'), limpo, para a entrada do dialogo; "" sem selecao."""
    c = editor.textCursor()
    if not c.hasSelection():
        return ""
    doc = editor.documento_corpo() if hasattr(editor, "documento_corpo") else c.document()
    if doc.findBlock(c.selectionStart()) != doc.findBlock(c.selectionEnd()):
        return ""
    return mod.limpar_texto(c.selectedText())


def marcas(editor, doc, fora: tuple[int, int] | None = None) -> list[mod.Marca]:
    """Os XE do corpo com a pagina de cada um (a do campo ou, com `\\r`, a do trecho do marcador).
    `fora`: o intervalo do proprio indice (os XE dentro dele nao contam)."""
    saida = []
    intervalos = None
    for ini, _fim, xe in entradas(doc):
        if fora is not None and fora[0] <= ini <= fora[1]:
            continue
        pagina, pagina_fim = ed_sumario.pagina_de(editor, ini), ""
        if xe.marcador:
            if intervalos is None:
                intervalos = ed_sumario.intervalos_de_marcadores(doc)
            achado = intervalos.get(xe.marcador)
            if achado is not None:
                pagina = ed_sumario.pagina_de(editor, achado[0] + 1)
                pagina_fim = ed_sumario.pagina_de(editor, achado[1])
        saida.append(mod.Marca(xe, pagina, pagina_fim))
    return saida


def linhas_do_indice(editor, doc, instrucao: str, fora: tuple[int, int] | None = None) -> list:
    """As linhas que o indice de `instrucao` tem agora."""
    return mod.montar_linhas(marcas(editor, doc, fora), mod.opcoes_da_instrucao(instrucao))


# -- marcar entrada -------------------------------------------------------------------------------

def _formato_da_marca(cursor: QTextCursor) -> QTextCharFormat:
    """O formato das marcas do XE: o texto do vizinho sem objeto nem formatacao propria, oculto."""
    cf = ed_sumario.formato_limpo(cursor.charFormat())
    pq_props.tirar_rpr(cf)
    oculto = pq_props.rpr_com_oculto(None, True)
    cf.setProperty(pq_props.PROP_RPR_EXTRA, oculto)
    return cf


def marcar(editor, principal: str, sub: str = "", negrito: bool = False, italico: bool = False,
           consulte: str = "") -> bool:
    """Marca a entrada do indice depois da selecao (ou no cursor). Um passo de desfazer. False
    (com o motivo) se nao pode."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "A entrada do índice só pode ser marcada no texto do documento (não no "
                        "cabeçalho, no rodapé nem numa nota).")
        return False
    principal = mod.limpar_texto(principal)
    if not principal:
        _recado(editor, "Escreva o texto da entrada do índice.")
        return False
    doc = editor.documento_corpo()
    pos = editor.textCursor().selectionEnd()
    instrucao = mod.instrucao_xe(principal, sub, negrito, italico, consulte)
    c = QTextCursor(doc)
    c.setPosition(pos)
    c.beginEditBlock()
    cf = _formato_da_marca(c)
    pq_marcas.inserir(c, MarcaCampo("inicio", mod.campo_xe(instrucao)), cf)
    pq_marcas.inserir(c, MarcaCampo("fim"), cf)
    c.endEditBlock()
    final = QTextCursor(doc)
    final.setPosition(c.position())
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    xe = mod.ler_xe(instrucao)
    nome = ": ".join(xe.niveis) if xe is not None else principal
    _recado(editor, f"Entrada do índice marcada: {nome}.")
    return True


# -- escrita --------------------------------------------------------------------------------------

def _estilos(doc, linhas: list) -> tuple[dict, str | None, str | None]:
    """(nivel -> id do estilo "index N", id do titulo do grupo, id do Normal), criando os que
    faltam. A troca do catalogo entra no bloco de edicao aberto."""
    niveis = mod.niveis_usados(linhas)
    nomes = [f"index {n}" for n in niveis]
    if any(x.nivel == 0 for x in linhas):
        nomes.append(ESTILO_CABECALHO)
    ids = ed_sumario.garantir_nomes(doc, nomes)
    return ({n: ids[f"index {n}"] for n in niveis}, ids.get(ESTILO_CABECALHO),
            pq_estilos.catalogo(doc).id_padrao())


def _paragrafos(doc, linhas: list):
    ids, cabecalho, normal = _estilos(doc, linhas)
    return mod.paragrafos_do_indice(linhas, ids, cabecalho, normal)


def _trocar_resultado(editor, ini: int, fim: int, linhas: list) -> int:
    """Refaz o resultado do campo em [ini, fim] com `linhas` (dentro do bloco de edicao aberto
    pelo chamador). Devolve a posicao da marca de inicio de depois."""
    doc = editor.documento_corpo()
    bloco_ini, bloco_fim = doc.findBlock(ini), doc.findBlock(fim)
    separado = bloco_ini.blockNumber() != bloco_fim.blockNumber()
    formato_fim = QTextBlockFormat(bloco_fim.blockFormat())
    paragrafos = _paragrafos(doc, linhas)
    res = pq_estilos.Resolvedor(pq_estilos.catalogo(doc))
    c = QTextCursor(doc)
    c.setPosition(ini + 1)
    c.setPosition(fim, QTextCursor.MoveMode.KeepAnchor)
    c.removeSelectedText()
    inicio = c.position() - 1
    ed_sumario._escrever(c, paragrafos, res)
    if separado:
        # O fim do campo volta ao paragrafo proprio, com o formato que ele tinha.
        c.insertBlock(formato_fim)
    return inicio


def _estabilizar(editor, k: int, usadas: list) -> list:
    """Confere as paginas do indice `k` depois do layout refeito e corrige (em passos anotados) ate'
    nao mudar mais. Devolve as linhas finais."""
    doc = editor.documento_corpo()
    for _ in range(RODADAS):
        ed_sumario._preparar(editor)
        ini, fim, campo = indices(doc)[k]
        novas = linhas_do_indice(editor, doc, campo.instrucao(), (ini, fim))
        if novas == usadas:
            break
        c = QTextCursor(doc)
        c.beginEditBlock()
        _trocar_resultado(editor, ini, fim, novas)
        c.endEditBlock()
        ed_sumario.anotar(editor, doc)
        usadas = novas
    return usadas


def inserir(editor, cabecalho: bool = True) -> bool:
    """Insere o indice remissivo no cursor, com as entradas marcadas de agora. Um passo de
    desfazer. `cabecalho`: a letra de cada grupo. False (com o motivo) se nao pode."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "O índice só pode ser inserido no texto do documento (não no cabeçalho, "
                        "no rodapé nem numa nota).")
        return False
    doc = editor.documento_corpo()
    pos = editor.textCursor().selectionStart()
    dentro = indice_do_cursor(doc, pos)
    if dentro is not None and dentro[0] <= pos <= dentro[1]:
        _recado(editor, "O cursor está dentro de um índice. Use \"Atualizar índice\".")
        return False
    ed_sumario._preparar(editor)
    instrucao = mod.instrucao_do_indice(cabecalho)
    linhas = linhas_do_indice(editor, doc, instrucao)
    c = QTextCursor(doc)
    c.setPosition(pos)
    c.beginEditBlock()
    res = pq_estilos.Resolvedor(pq_estilos.catalogo(doc))
    paragrafos = _paragrafos(doc, linhas)
    paragrafos[0].runs.insert(0, Run(marca=mod.marca_de_inicio(instrucao)))
    paragrafos.append(Paragrafo(runs=[Run(marca=MarcaCampo("fim"))]))
    # Paragrafos proprios: o texto antes e depois do cursor fica de fora do indice.
    bloco = c.block()
    antes = pos > bloco.position()
    depois = pos < bloco.position() + bloco.length() - 1
    if depois:
        c.insertBlock()
        c.setPosition(pos)
    if antes:
        c.insertBlock()
    inicio = c.position()
    ed_sumario._escrever(c, paragrafos, res)
    c.endEditBlock()
    todos = indices(doc)
    k = next((i for i, x in enumerate(todos) if x[0] >= inicio), len(todos) - 1)
    linhas = _estabilizar(editor, k, linhas)
    final = QTextCursor(doc)
    achado = indices(doc)[k]
    final.setPosition(achado[1] + 1)
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    n = mod.quantas_entradas(linhas)
    _recado(editor, f"Índice inserido com {n} {'entrada' if n == 1 else 'entradas'}.")
    return True


# -- atualizar ------------------------------------------------------------------------------------

def _textos_atuais(doc, ini: int, fim: int) -> list[str]:
    """O texto de cada paragrafo do resultado do campo (sem as marcas), como esta' no documento."""
    primeiro, ultimo = doc.findBlock(ini).blockNumber(), doc.findBlock(fim).blockNumber()
    saida = []
    bloco = doc.findBlockByNumber(primeiro)
    while bloco.isValid() and bloco.blockNumber() <= ultimo:
        saida.append(bloco.text().replace("￼", ""))
        bloco = bloco.next()
    if len(saida) > 1 and saida[-1] == "":
        saida.pop()  # o paragrafo so' com o fim do campo
    return saida


def _textos_novos(doc, linhas: list) -> list[str]:
    ids = {n: None for n in mod.niveis_usados(linhas)}
    return ["".join(r.texto for r in p.runs)
            for p in mod.paragrafos_do_indice(linhas, ids, None, None)]


def atualizar(editor, so_se_mudou: bool = False, juntar: bool = False, todos: bool = False) -> tuple:
    """Refaz o resultado do indice do cursor (ou, fora de todos, o primeiro; com `todos`, todos).
    Devolve (quantos indices mudaram, entradas do ultimo). `so_se_mudou`: o indice cujo texto ja'
    esta' certo nao e' tocado (o F9); `juntar`: o passo entra no passo de desfazer anterior (um
    passo anotado). Nao diz nada na barra de status: quem chama diz."""
    doc = editor.documento_corpo()
    pos = editor.textCursor().position()
    lista = indices(doc)
    achado = next((i for i, c in enumerate(lista) if c[0] <= pos <= c[1] + 1), None)
    if todos:
        alvos = list(range(len(lista)))
    elif achado is not None:
        alvos = [achado]
    else:
        alvos = [0] if lista else []
    if not alvos:
        return 0, 0
    ed_sumario._preparar(editor)
    mudaram, entradas_total = 0, 0
    for k in reversed(alvos):  # de baixo para cima: as posicoes de cima nao mudam
        ini, fim, campo = indices(doc)[k]
        if mod.reconstruivel(campo.instrucao()):
            continue
        linhas = linhas_do_indice(editor, doc, campo.instrucao(), (ini, fim))
        if so_se_mudou and _textos_atuais(doc, ini, fim) == _textos_novos(doc, linhas):
            continue
        c = QTextCursor(doc)
        c.beginEditBlock()
        _trocar_resultado(editor, ini, fim, linhas)
        c.endEditBlock()
        if juntar:
            ed_sumario.anotar(editor, doc)
        mudaram += 1
        entradas_total = mod.quantas_entradas(_estabilizar(editor, k, linhas))
    if mudaram:
        ed_sumario._depois(editor)
    return mudaram, entradas_total


def atualizar_indice(editor) -> bool:
    """Referencias > Atualizar Indice: o indice do cursor (ou o primeiro; um passo de desfazer)."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "Volte ao texto do documento para atualizar o índice.")
        return False
    doc = editor.documento_corpo()
    lista = indices(doc)
    if not lista:
        _recado(editor, "O documento não tem índice remissivo. Use Referências > Inserir Índice.")
        return False
    pos = editor.textCursor().position()
    achado = next((c for c in lista if c[0] <= pos <= c[1] + 1), lista[0])
    motivo = mod.reconstruivel(achado[2].instrucao())
    if motivo:
        _recado(editor, motivo)
        return False
    mudaram, n = atualizar(editor)
    _recado(editor, f"Índice atualizado: {n} {'entrada' if n == 1 else 'entradas'}.")
    return mudaram > 0
