"""Citacoes e bibliografia (Referencias): inserir e editar a citacao, inserir e atualizar a bibliografia.

Citacao: o campo `CITATION Tag \\l 1046` (com `\\p` paginas, `\\n` sem autor, `\\y` sem ano, `\\f`
prefixo, `\\s` sufixo, `\\m` outra fonte) entra no cursor, com as marcas de inicio e fim e o
resultado em cache, formatado pelo estilo do catalogo (`modelo/citacoes.py`). Um passo de desfazer: o
campo e a atualizacao do resto das citacoes (a letra do ano de duas fontes do mesmo autor e a
ordem do estilo numerico mudam com a citacao nova) vao no mesmo bloco de edicao. Editar a citacao
troca a instrucao e o resultado, num passo.

Bibliografia: o campo `BIBLIOGRAPHY \\l 1046`, em paragrafos proprios como o indice remissivo, com as
fontes CITADAS no documento (como o Word), no estilo "Bibliography" (Bibliografia): ABNT e APA em
ordem alfabetica de autor, numerico na ordem da primeira citacao. Atualizar refaz o resultado
(`atualizar_bibliografia`); o F9 chama a mesma funcao por `edicao/referencias.atualizar_campos`, e o
resultado das citacoes passa por `edicao/campos_calculados` (`resolvedor`): nao ha' F9 paralelo.
Bibliografia com opcao que o EditDoc nao entende, ou documento com estilo de citacao que o EditDoc
nao formata (Chicago...), fica como veio.

As fontes ficam no `Catalogo` que a janela poe no editor (`definir_fontes`); gravar ao arquivo e'
da janela (`formato_docx/citacoes.aplicar`). So' o texto do corpo recebe citacao e bibliografia.
"""

from __future__ import annotations

from PySide6.QtGui import QTextBlockFormat, QTextCursor

from editdoc.edicao import sumario as ed_sumario
from editdoc.modelo import citacoes as mod
from editdoc.modelo.documento import CARACTERE_OBJETO, MarcaCampo, Paragrafo, Run
from editdoc.ponte_qt import estilos as pq_estilos
from editdoc.ponte_qt import links as pq_links
from editdoc.ponte_qt import marcas as pq_marcas

ESTILO_TITULO = "heading 1"


def _recado(editor, texto: str) -> None:
    ed_sumario._recado(editor, texto)


# -- o catalogo no editor -------------------------------------------------------------------------

def fontes_do_editor(editor) -> mod.Catalogo:
    """O catalogo de fontes do editor (vazio, com o estilo ABNT, se a janela nao pos nenhum)."""
    catalogo = getattr(editor, "_fontes_citacao", None)
    if catalogo is None:
        catalogo = mod.Catalogo()
        editor._fontes_citacao = catalogo
    return catalogo


def definir_fontes(editor, catalogo: mod.Catalogo) -> None:
    editor._fontes_citacao = catalogo


# -- leitura do documento -------------------------------------------------------------------------

def citacoes(doc) -> list[tuple[int, int, object, mod.Citacao | None]]:
    """(inicio, fim, Campo, Citacao) de cada campo CITATION, na ordem do documento. A citacao e'
    None se a instrucao tem opcao que o EditDoc nao entende."""
    saida = []
    for ini, fim, campo in ed_sumario.campos(doc):
        if mod.eh_citacao(campo):
            saida.append((ini, fim, campo, mod.ler_citacao(campo.instrucao())))
    return saida


def bibliografias(doc) -> list[tuple[int, int, object]]:
    """(inicio, fim, Campo) de cada campo BIBLIOGRAPHY, na ordem do documento."""
    return [c for c in ed_sumario.campos(doc) if mod.eh_bibliografia(c[2])]


def citacao_do_cursor(doc, pos: int):
    """A citacao que contem `pos` (a mais de dentro); None se o cursor esta' fora de todas."""
    achadas = [c for c in citacoes(doc) if c[0] <= pos <= c[1] + 1]
    return achadas[-1] if achadas else None


def _tags_na_ordem(editor, doc) -> list[str]:
    """As tags citadas, na ordem do documento (a tag do campo trocada pela da fonte, se a fonte
    existe com outra caixa)."""
    mapa = {f.tag.casefold(): f.tag for f in fontes_do_editor(editor).fontes}
    ordem = []
    for _i, _f, _c, cit in citacoes(doc):
        if cit is not None:
            ordem += [mapa.get(t.casefold(), t) for t in cit.tags]
    return ordem


def _contexto(editor, doc) -> tuple:
    """(fontes por tag, numeros, anos, citadas) do documento de agora."""
    catalogo = fontes_do_editor(editor)
    mapa = catalogo.mapa()
    numeros = mod.numeros_de_citacao(_tags_na_ordem(editor, doc))
    citadas = [mapa[t] for t in numeros if t in mapa]
    return mapa, numeros, mod.anos_unicos(citadas), citadas


def resolvedor(editor):
    """A funcao `Campo -> texto` que o F9 usa para os campos CITATION (`edicao/campos_calculados`).
    Calcula o contexto (ordem das citacoes, letras do ano) so' na primeira vez que alguem pede."""
    memoria: dict = {}

    def calcular(campo) -> str | None:
        catalogo = fontes_do_editor(editor)
        if catalogo.estilo not in mod.ESTILOS or not catalogo.fontes:
            return None
        if "c" not in memoria:
            memoria["c"] = _contexto(editor, editor.documento_corpo())
        mapa, numeros, anos, _citadas = memoria["c"]
        cit = mod.ler_citacao(campo.instrucao())
        if cit is None:
            return None
        return mod.texto_da_citacao(cit, mapa, catalogo.estilo, numeros, anos)

    return calcular


def _simples(plano: str, ini: int, fim: int) -> bool:
    meio = plano[ini + 1:fim]
    return CARACTERE_OBJETO not in meio and "\n" not in meio and " " not in meio


def _trocas_das_citacoes(editor, doc) -> list[tuple[int, int, str]]:
    """[(inicio, fim, texto novo)] das citacoes cujo resultado difere do de agora."""
    calcular = resolvedor(editor)
    plano = doc.toPlainText()
    saida = []
    for ini, fim, campo, cit in citacoes(doc):
        if cit is None or campo.travado or not _simples(plano, ini, fim):
            continue
        novo = calcular(campo)
        if novo is not None and novo != plano[ini + 1:fim]:
            saida.append((ini, fim, novo))
    return saida


# -- citacao --------------------------------------------------------------------------------------

def _validar_tags(editor, tags) -> str:
    catalogo = fontes_do_editor(editor)
    if catalogo.estilo not in mod.ESTILOS:
        return ("O estilo de citação deste documento não é um dos que o EditDoc formata. Escolha "
                "ABNT, APA ou Numérico em \"Estilo de citação\".")
    if not tags:
        return "Escolha a fonte da citação."
    for tag in tags:
        if catalogo.por_tag(tag) is None:
            return f"A fonte \"{tag}\" não existe. Cadastre-a em Gerenciar fontes."
    return ""


def _citacao(editor, tags, pagina: str, sem_autor: bool, sem_ano: bool, prefixo: str,
             sufixo: str) -> mod.Citacao:
    catalogo = fontes_do_editor(editor)
    certas = tuple(catalogo.por_tag(t).tag for t in tags)
    unica = len(certas) == 1
    return mod.Citacao(certas, mod.limpar(pagina, 200) if unica else "", sem_autor, sem_ano, False,
                       mod.limpar(prefixo, 200), mod.limpar(sufixo, 200))


def inserir_citacao(editor, tags, pagina: str = "", sem_autor: bool = False,
                    sem_ano: bool = False, prefixo: str = "", sufixo: str = "") -> bool:
    """Insere a citacao no cursor. Um passo de desfazer. False (com o motivo na barra de status) se
    nao pode."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "A citação só pode ser inserida no texto do documento (não no cabeçalho, "
                        "no rodapé nem numa nota).")
        return False
    tags = list(tags)
    motivo = _validar_tags(editor, tags)
    if motivo:
        _recado(editor, motivo)
        return False
    doc = editor.documento_corpo()
    cit = _citacao(editor, tags, pagina, sem_autor, sem_ano, prefixo, sufixo)
    posicao = editor.textCursor().selectionEnd()
    dentro = citacao_do_cursor(doc, posicao)
    if dentro is not None and dentro[0] < posicao <= dentro[1]:
        _recado(editor, "O cursor está dentro de uma citação. Use \"Editar citação\".")
        return False
    c = QTextCursor(doc)
    c.setPosition(posicao)
    c.beginEditBlock()
    vizinho = ed_sumario.formato_limpo(c.charFormat())
    # O resultado de agora: o catalogo, com a citacao nova contada na ordem do documento.
    pq_marcas.inserir(c, MarcaCampo("inicio", mod.campo_citacao(cit)), vizinho)
    c.insertText("?", vizinho)
    pq_marcas.inserir(c, MarcaCampo("fim"), vizinho)
    final = QTextCursor(doc)
    final.setPosition(c.position())
    trocas = _trocas_das_citacoes(editor, doc)
    if trocas:
        ed_sumario.trocar_resultados(doc, trocas)
    c.endEditBlock()
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    texto = next((doc.toPlainText()[i + 1:f] for i, f, _c, _x in citacoes(doc)
                  if i < final.position() <= f + 1), "")
    _recado(editor, f"Citação inserida: {texto}")
    return True


def editar_citacao(editor, tags, pagina: str = "", sem_autor: bool = False, sem_ano: bool = False,
                   prefixo: str = "", sufixo: str = "") -> bool:
    """Troca a fonte, a pagina e as opcoes da citacao em que o cursor esta'. Um passo de desfazer."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "Volte ao texto do documento para editar a citação.")
        return False
    doc = editor.documento_corpo()
    achada = citacao_do_cursor(doc, editor.textCursor().position())
    if achada is None:
        _recado(editor, "O cursor não está numa citação.")
        return False
    tags = list(tags)
    motivo = _validar_tags(editor, tags)
    if motivo:
        _recado(editor, motivo)
        return False
    ini, fim, campo, _antiga = achada
    nova = _citacao(editor, tags, pagina, sem_autor, sem_ano, prefixo, sufixo)
    c = QTextCursor(doc)
    c.setPosition(ini)
    c.beginEditBlock()
    atual = pq_links.formato_em(doc, ini)
    marca = pq_marcas.marca_de(atual) if atual is not None else None
    base = ed_sumario.formato_limpo(atual) if atual is not None else None
    c.setPosition(ini)
    c.setPosition(ini + 1, QTextCursor.MoveMode.KeepAnchor)
    novo_campo = mod.campo_citacao(nova)
    par = marca.par if isinstance(marca, MarcaCampo) else 0
    c.removeSelectedText()
    pq_marcas.inserir(c, MarcaCampo("inicio", novo_campo, par=par), base)
    trocas = _trocas_das_citacoes(editor, doc)  # a editada e as que a letra do ano ou a ordem mudam
    if trocas:
        ed_sumario.trocar_resultados(doc, trocas)
    c.endEditBlock()
    ed_sumario._depois(editor)
    _recado(editor, "Citação atualizada.")
    return True


# -- estilo ---------------------------------------------------------------------------------------

def definir_estilo(editor, estilo: str) -> bool:
    """Muda o estilo de citacao do documento e refaz o resultado das citacoes e da bibliografia, num
    passo de desfazer (o catalogo guarda o estilo novo: Ctrl+Z desfaz o texto, e F9 o refaz)."""
    if estilo not in mod.ESTILOS:
        return False
    catalogo = fontes_do_editor(editor)
    mudou = catalogo.definir_estilo(estilo)
    if not mudou:
        return False
    if ed_sumario._no_corpo(editor):
        doc = editor.documento_corpo()
        c = QTextCursor(doc)
        c.beginEditBlock()
        trocas = _trocas_das_citacoes(editor, doc)
        if trocas:
            ed_sumario.trocar_resultados(doc, trocas)
        c.endEditBlock()
        atualizar_bibliografia(editor, so_se_mudou=True, juntar=bool(trocas), todos=True)
        ed_sumario._depois(editor)
    _recado(editor, f"Estilo de citação: {mod.NOMES_DE_ESTILO[estilo]}. As citações e a "
                    "bibliografia foram atualizadas.")
    return True


# -- bibliografia ---------------------------------------------------------------------------------

def referencias_do_documento(editor, doc) -> list[mod.Referencia]:
    """As entradas da bibliografia de agora: as fontes citadas, no estilo do catalogo."""
    catalogo = fontes_do_editor(editor)
    _mapa, numeros, _anos, citadas = _contexto(editor, doc)
    return mod.referencias(citadas, catalogo.estilo, numeros)


def _estilo_da_lista(doc) -> str | None:
    return ed_sumario.garantir_nomes(doc, [mod.ESTILO_BIBLIOGRAFIA])[mod.ESTILO_BIBLIOGRAFIA]


def paragrafos_da_bibliografia(refs: list[mod.Referencia], estilo: str | None) -> list[Paragrafo]:
    """Um paragrafo por referencia; sem nenhuma, o aviso."""
    if not refs:
        return [Paragrafo(runs=[Run(texto=mod.SEM_FONTES, italico=True)], estilo=estilo)]
    saida = []
    for ref in refs:
        runs = [Run(texto=texto, negrito=True if formato == "negrito" else None,
                    italico=True if formato == "italico" else None)
                for texto, formato in ref.partes]
        saida.append(Paragrafo(runs=runs, estilo=estilo))
    return saida


def _textos_atuais(doc, ini: int, fim: int) -> list[str]:
    primeiro, ultimo = doc.findBlock(ini).blockNumber(), doc.findBlock(fim).blockNumber()
    saida = []
    bloco = doc.findBlockByNumber(primeiro)
    while bloco.isValid() and bloco.blockNumber() <= ultimo:
        saida.append(bloco.text().replace(CARACTERE_OBJETO, ""))
        bloco = bloco.next()
    if len(saida) > 1 and saida[-1] == "":
        saida.pop()  # o paragrafo so' com o fim do campo
    return saida


def _textos_novos(paragrafos: list[Paragrafo]) -> list[str]:
    return ["".join(r.texto for r in p.runs) for p in paragrafos]


def _trocar_resultado(editor, ini: int, fim: int, paragrafos: list[Paragrafo]) -> int:
    """Refaz o resultado do campo em [ini, fim] (dentro do bloco de edicao do chamador). Devolve a
    posicao da marca de inicio de depois."""
    doc = editor.documento_corpo()
    bloco_ini, bloco_fim = doc.findBlock(ini), doc.findBlock(fim)
    separado = bloco_ini.blockNumber() != bloco_fim.blockNumber()
    formato_fim = QTextBlockFormat(bloco_fim.blockFormat())
    res = pq_estilos.Resolvedor(pq_estilos.catalogo(doc))
    c = QTextCursor(doc)
    c.setPosition(ini + 1)
    c.setPosition(fim, QTextCursor.MoveMode.KeepAnchor)
    c.removeSelectedText()
    inicio = c.position() - 1
    ed_sumario._escrever(c, paragrafos, res)
    if separado:
        c.insertBlock(formato_fim)  # o fim do campo volta ao paragrafo proprio
    return inicio


def inserir_bibliografia(editor, com_titulo: bool = False) -> bool:
    """Insere a bibliografia no cursor (com o titulo "Referências" em Titulo 1, se pedido). Um passo
    de desfazer. False (com o motivo) se nao pode."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "A bibliografia só pode ser inserida no texto do documento (não no "
                        "cabeçalho, no rodapé nem numa nota).")
        return False
    catalogo = fontes_do_editor(editor)
    if catalogo.estilo not in mod.ESTILOS:
        _recado(editor, "O estilo de citação deste documento não é um dos que o EditDoc formata. "
                        "Escolha ABNT, APA ou Numérico em \"Estilo de citação\".")
        return False
    doc = editor.documento_corpo()
    pos = editor.textCursor().selectionStart()
    for ini, fim, _campo in bibliografias(doc):
        if ini <= pos <= fim:
            _recado(editor, "O cursor está dentro de uma bibliografia. Use \"Atualizar "
                            "bibliografia\".")
            return False
    refs = referencias_do_documento(editor, doc)
    c = QTextCursor(doc)
    c.setPosition(pos)
    c.beginEditBlock()
    res = pq_estilos.Resolvedor(pq_estilos.catalogo(doc))
    paragrafos = paragrafos_da_bibliografia(refs, _estilo_da_lista(doc))
    paragrafos[0].runs.insert(0, Run(marca=MarcaCampo("inicio", mod.campo_bibliografia())))
    paragrafos.append(Paragrafo(runs=[Run(marca=MarcaCampo("fim"))]))
    if com_titulo:
        titulo = ed_sumario.garantir_nomes(doc, [ESTILO_TITULO])[ESTILO_TITULO]
        paragrafos.insert(0, Paragrafo(runs=[Run(texto=mod.TITULO_DA_BIBLIOGRAFIA)], estilo=titulo))
    # Paragrafos proprios: o texto antes e depois do cursor fica de fora da bibliografia.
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
    achado = next((b for b in bibliografias(doc) if b[0] >= inicio), None)
    final = QTextCursor(doc)
    final.setPosition((achado[1] + 1) if achado else c.position())
    editor.setTextCursor(final)
    ed_sumario._depois(editor)
    n = len(refs)
    _recado(editor, f"Bibliografia inserida com {n} {'referência' if n == 1 else 'referências'}."
            if n else "Bibliografia inserida, sem fontes citadas ainda.")
    return True


def atualizar_bibliografia(editor, so_se_mudou: bool = False, juntar: bool = False,
                           todos: bool = False) -> int:
    """Refaz o resultado da bibliografia do cursor (ou, fora de todas, a primeira; com `todos`,
    todas). Devolve quantas mudaram. `so_se_mudou`: a que ja' esta' certa nao e' tocada (o F9);
    `juntar`: o passo entra no passo de desfazer anterior. Nao diz nada na barra de status."""
    if not ed_sumario._no_corpo(editor):
        return 0
    catalogo = fontes_do_editor(editor)
    if catalogo.estilo not in mod.ESTILOS:
        return 0
    doc = editor.documento_corpo()
    lista = bibliografias(doc)
    if not lista:
        return 0
    pos = editor.textCursor().position()
    achado = next((i for i, c in enumerate(lista) if c[0] <= pos <= c[1] + 1), None)
    if todos:
        alvos = list(range(len(lista)))
    else:
        alvos = [achado if achado is not None else 0]
    mudaram = 0
    refs = None
    for k in reversed(alvos):  # de baixo para cima: as posicoes de cima nao mudam
        ini, fim, campo = bibliografias(doc)[k]
        if mod.reconstruivel_bibliografia(campo.instrucao()):
            continue
        if refs is None:
            refs = referencias_do_documento(editor, doc)
        paragrafos = paragrafos_da_bibliografia(refs, _estilo_da_lista(doc))
        if so_se_mudou and _textos_atuais(doc, ini, fim) == _textos_novos(paragrafos):
            continue
        c = QTextCursor(doc)
        c.beginEditBlock()
        _trocar_resultado(editor, ini, fim, paragrafos)
        c.endEditBlock()
        if juntar:
            ed_sumario.anotar(editor, doc)
        mudaram += 1
    if mudaram:
        ed_sumario._depois(editor)
    return mudaram


def atualizar_bibliografia_do_cursor(editor) -> bool:
    """Referencias > Atualizar Bibliografia: a do cursor (ou a primeira). Um passo de desfazer."""
    if not ed_sumario._no_corpo(editor):
        _recado(editor, "Volte ao texto do documento para atualizar a bibliografia.")
        return False
    doc = editor.documento_corpo()
    lista = bibliografias(doc)
    if not lista:
        _recado(editor, "O documento não tem bibliografia. Use Referências > Bibliografia.")
        return False
    catalogo = fontes_do_editor(editor)
    if catalogo.estilo not in mod.ESTILOS:
        _recado(editor, "O estilo de citação deste documento não é um dos que o EditDoc formata. "
                        "Escolha ABNT, APA ou Numérico em \"Estilo de citação\".")
        return False
    pos = editor.textCursor().position()
    achada = next((c for c in lista if c[0] <= pos <= c[1] + 1), lista[0])
    motivo = mod.reconstruivel_bibliografia(achada[2].instrucao())
    if motivo:
        _recado(editor, motivo)
        return False
    # As citacoes primeiro (a letra do ano e a ordem numerica entram na lista), no mesmo passo.
    trocas = _trocas_das_citacoes(editor, doc)
    if trocas:
        c = QTextCursor(doc)
        c.beginEditBlock()
        ed_sumario.trocar_resultados(doc, trocas)
        c.endEditBlock()
    n = atualizar_bibliografia(editor, juntar=bool(trocas))
    refs = len(referencias_do_documento(editor, doc))
    _recado(editor, f"Bibliografia atualizada: {refs} {'referência' if refs == 1 else 'referências'}.")
    return n > 0 or bool(trocas)
