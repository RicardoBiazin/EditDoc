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

campos2: "Marcar tudo" (`marcar_tudo`) poe o XE depois de cada ocorrencia do texto no corpo (sem caixa
e sem acento se pedido, so' palavra inteira se pedido, no maximo `MARCAR_TUDO_MAXIMO`), num passo de
desfazer, sem repetir a marca que ja' esta' la'. O INDEX com `\\r \\p \\f \\b \\e \\l \\g \\k` e' refeito
(`modelo/indice.Opcoes`); o tipo (`\\f`) vale para o XE e para o INDEX.
"""

from __future__ import annotations

from PySide6.QtGui import QTextBlockFormat, QTextCharFormat, QTextCursor

from editdoc.edicao import sumario as ed_sumario
from editdoc.modelo import indice as mod
from editdoc.modelo.documento import MarcaCampo, Paragrafo, Run
from editdoc.ponte_qt import estilos as pq_estilos
from editdoc.ponte_qt import marcas as pq_marcas

#: Correcoes da pagina depois do layout refeito: o indice empurra o texto e, raramente, a pagina
#: nova muda a largura da linha ou joga uma entrada para outra folha.
RODADAS = 3
ESTILO_CABECALHO = "index heading"
#: "Marcar tudo": mais ocorrencias do que isso e o resto fica sem marca (a barra de status avisa).
MARCAR_TUDO_MAXIMO = 1000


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


def marcas(editor, doc, fora: tuple[int, int] | None = None,
           limite: tuple[int, int] | None = None) -> list[mod.Marca]:
    """Os XE do corpo com a pagina de cada um (a do campo ou, com `\\r`, a do trecho do marcador).
    `fora`: o intervalo do proprio indice (os XE dentro dele nao contam); `limite`: so' os XE
    dentro desse intervalo (o `\\b` do INDEX)."""
    saida = []
    intervalos = None
    for ini, _fim, xe in entradas(doc):
        if fora is not None and fora[0] <= ini <= fora[1]:
            continue
        if limite is not None and not (limite[0] <= ini <= limite[1]):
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
    opcoes = mod.opcoes_da_instrucao(instrucao)
    limite = None
    if opcoes.marcador:  # \b: so' o trecho do marcador; marcador que nao existe: nenhuma entrada
        limite = ed_sumario.intervalos_de_marcadores(doc).get(opcoes.marcador, (1, 0))
    return mod.montar_linhas(marcas(editor, doc, fora, limite), opcoes)


# -- marcar entrada -------------------------------------------------------------------------------

def _formato_da_marca(cursor: QTextCursor) -> QTextCharFormat:
    """O formato das marcas do XE: o texto do vizinho sem objeto nem formatacao propria, oculto."""
    return ed_sumario.formato_de_marca_oculta(cursor)


def marcar(editor, principal: str, sub: str = "", negrito: bool = False, italico: bool = False,
           consulte: str = "", tipo: str = "") -> bool:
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
    instrucao = mod.instrucao_xe(principal, sub, negrito, italico, consulte, tipo)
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


# -- marcar tudo ----------------------------------------------------------------------------------

def _normal(texto: str, sem_caixa: bool, sem_acentos: bool) -> tuple[str, list[int]]:
    """O texto sem caixa e/ou sem acento e, para cada caractere dele, o indice no texto de origem
    (a caixa e o acento podem mudar o numero de caracteres)."""
    saida: list[str] = []
    mapa: list[int] = []
    for i, c in enumerate(texto):
        d = mod.sem_acento(c) if sem_acentos else c
        if sem_caixa:
            d = d.casefold()
        saida.append(d)
        mapa.extend([i] * len(d))
    return "".join(saida), mapa


def achar_ocorrencias(texto: str, procurado: str, sem_caixa: bool = False,
                      sem_acentos: bool = False, palavra: bool = False) -> list[tuple[int, int]]:
    """[(inicio, fim)] de cada ocorrencia de `procurado` em `texto`, sem se sobrepor. `palavra`:
    nao pode ter letra ou digito colado nas pontas."""
    alvo, _m = _normal(procurado, sem_caixa, sem_acentos)
    if not alvo:
        return []
    base, mapa = _normal(texto, sem_caixa, sem_acentos)
    saida: list[tuple[int, int]] = []
    k = 0
    while True:
        k = base.find(alvo, k)
        if k < 0:
            break
        ini, fim = mapa[k], mapa[k + len(alvo) - 1] + 1
        proximo = k + len(alvo)
        if k and mapa[k - 1] == ini:
            k += 1  # comeca no meio de um caractere que mudou de tamanho
            continue
        if palavra:
            antes = texto[ini - 1] if ini else ""
            depois = texto[fim] if fim < len(texto) else ""
            if (antes and (antes.isalnum() or antes == "_")) \
                    or (depois and (depois.isalnum() or depois == "_")):
                k += 1
                continue
        saida.append((ini, fim))
        k = proximo
    return saida


def _campos_com_texto(doc) -> list[tuple[int, int]]:
    """Os intervalos dos campos mais externos com resultado (sumario, indice, REF...): o texto de
    dentro e' resultado, nao texto do autor."""
    saida: list[tuple[int, int]] = []
    for ini, fim, campo in ed_sumario.campos(doc):
        if campo.tipo() in ("XE", "TC"):
            continue
        if saida and ini <= saida[-1][1]:
            saida[-1] = (saida[-1][0], max(saida[-1][1], fim))
        else:
            saida.append((ini, fim))
    return saida


def ocorrencias_no_corpo(doc, procurado: str, sem_caixa: bool = False, sem_acentos: bool = False,
                         palavra: bool = False) -> list[int]:
    """As posicoes (no fim de cada ocorrencia) onde o texto aparece no corpo, fora dos resultados de
    campos e de cada paragrafo so' dentro dele (nao atravessa o fim do paragrafo, a celula nem um
    objeto)."""
    fechados = _campos_com_texto(doc)
    saida: list[int] = []
    bloco = doc.begin()
    while bloco.isValid():
        texto = bloco.text()
        if texto:
            for _ini, fim in achar_ocorrencias(texto, procurado, sem_caixa, sem_acentos, palavra):
                pos = bloco.position() + fim
                if not any(a < pos <= b for a, b in fechados):
                    saida.append(pos)
        bloco = bloco.next()
    return saida


def marcar_tudo(editor, procurado: str, principal: str, sub: str = "", negrito: bool = False,
                italico: bool = False, consulte: str = "", tipo: str = "",
                sem_caixa: bool = False, sem_acentos: bool = False,
                palavra: bool = False) -> int:
    """Marca a entrada depois de cada ocorrencia de `procurado` no corpo (o texto, com a caixa e o
    acento pedidos). Um passo de desfazer. A ocorrencia que ja' tem o mesmo XE logo depois fica como
    esta'. Devolve quantas marcas entraram (0, com o motivo na barra de status, se nenhuma)."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "A entrada do índice só pode ser marcada no texto do documento (não no "
                        "cabeçalho, no rodapé nem numa nota).")
        return 0
    principal = mod.limpar_texto(principal)
    procurado = mod.limpar_texto(procurado) or principal
    if not principal:
        _recado(editor, "Escreva o texto da entrada do índice.")
        return 0
    doc = editor.documento_corpo()
    instrucao = mod.instrucao_xe(principal, sub, negrito, italico, consulte, tipo)
    novo = mod.ler_xe(instrucao)
    ja = {ini: (fim, xe) for ini, fim, xe in entradas(doc)}

    def marcada(pos: int) -> bool:
        while pos in ja:
            fim, xe = ja[pos]
            if xe == novo:
                return True
            pos = fim + 1
        return False

    todas = [p for p in ocorrencias_no_corpo(doc, procurado, sem_caixa, sem_acentos, palavra)
             if not marcada(p)]
    achadas = len(todas)
    if not achadas:
        _recado(editor, f"Nenhuma ocorrência nova de \"{procurado}\" para marcar.")
        return 0
    todas = todas[:MARCAR_TUDO_MAXIMO]
    fim_da_selecao = editor.textCursor().selectionEnd()
    c = QTextCursor(doc)
    c.beginEditBlock()
    for pos in reversed(todas):  # de tras para frente: as posicoes de antes nao mudam
        c.setPosition(pos)
        cf = _formato_da_marca(c)
        pq_marcas.inserir(c, MarcaCampo("inicio", mod.campo_xe(instrucao)), cf)
        pq_marcas.inserir(c, MarcaCampo("fim"), cf)
    c.endEditBlock()
    final = QTextCursor(doc)
    final.setPosition(fim_da_selecao + 2 * sum(1 for p in todas if p <= fim_da_selecao))
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    xe = mod.ler_xe(instrucao)
    nome = ": ".join(xe.niveis) if xe is not None else principal
    n = len(todas)
    resto = f" Só as primeiras {MARCAR_TUDO_MAXIMO} foram marcadas." if achadas > n else ""
    _recado(editor, f"Entrada do índice marcada em {n} {'lugar' if n == 1 else 'lugares'}: "
                    f"{nome}.{resto}")
    return n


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


def _paragrafos(doc, linhas: list, opcoes: mod.Opcoes | None = None):
    ids, cabecalho, normal = _estilos(doc, linhas)
    return mod.paragrafos_do_indice(linhas, ids, cabecalho, normal, opcoes)


def _trocar_resultado(editor, ini: int, fim: int, linhas: list,
                      opcoes: mod.Opcoes | None = None) -> int:
    """Refaz o resultado do campo em [ini, fim] com `linhas` (dentro do bloco de edicao aberto
    pelo chamador). Devolve a posicao da marca de inicio de depois."""
    doc = editor.documento_corpo()
    bloco_ini, bloco_fim = doc.findBlock(ini), doc.findBlock(fim)
    separado = bloco_ini.blockNumber() != bloco_fim.blockNumber()
    formato_fim = QTextBlockFormat(bloco_fim.blockFormat())
    paragrafos = _paragrafos(doc, linhas, opcoes)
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
        _trocar_resultado(editor, ini, fim, novas, mod.opcoes_da_instrucao(campo.instrucao()))
        c.endEditBlock()
        ed_sumario.anotar(editor, doc)
        usadas = novas
    return usadas


def inserir(editor, cabecalho: bool = True, tipo: str = "", em_linha: bool = False) -> bool:
    """Insere o indice remissivo no cursor, com as entradas marcadas de agora. Um passo de
    desfazer. `cabecalho`: a letra de cada grupo; `tipo`: so' o XE desse tipo (`\\f`); `em_linha`:
    as subentradas na linha da entrada (`\\r`). False (com o motivo) se nao pode."""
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
    instrucao = mod.instrucao_do_indice(cabecalho, tipo, em_linha)
    linhas = linhas_do_indice(editor, doc, instrucao)
    c = QTextCursor(doc)
    c.setPosition(pos)
    c.beginEditBlock()
    res = pq_estilos.Resolvedor(pq_estilos.catalogo(doc))
    paragrafos = _paragrafos(doc, linhas, mod.opcoes_da_instrucao(instrucao))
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


def _textos_novos(doc, linhas: list, opcoes: mod.Opcoes | None = None) -> list[str]:
    ids = {n: None for n in mod.niveis_usados(linhas)}
    return ["".join(r.texto for r in p.runs)
            for p in mod.paragrafos_do_indice(linhas, ids, None, None, opcoes)]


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
        opcoes = mod.opcoes_da_instrucao(campo.instrucao())
        if so_se_mudou and _textos_atuais(doc, ini, fim) == _textos_novos(doc, linhas, opcoes):
            continue
        c = QTextCursor(doc)
        c.beginEditBlock()
        _trocar_resultado(editor, ini, fim, linhas, opcoes)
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
