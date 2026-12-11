"""F9 e os campos calculados (campos2): DATE, TIME, NUMWORDS, NUMCHARS, NUMPAGES, PAGE, SECTIONPAGES,
IF e COMPARE (`modelo/campos_calculados.py` diz o que cada um calcula e o que deixa como veio) e, desde
a 0.1.48, a formula de tabela `=` (`edicao/formulas_tabela.py`: a grade da tabela do campo).

No corpo, o resultado de cada campo (o texto entre as marcas) e' trocado junto dos REF e SEQ de
`edicao/referencias.atualizar_campos`, no mesmo passo de desfazer. So' entra o campo com o resultado
em texto simples, num paragrafo so' (sem objeto, sem outro campo, sem quebra de paragrafo), e que nao
esta' travado (`fldLock`): o resto fica como veio.

No cabecalho e no rodape, PAGE, NUMPAGES e SECTIONPAGES que vieram do arquivo como campo comum (um
resultado fixo igual em toda pagina) viram o campo de pagina do EditDoc, que muda a cada pagina; DATE,
TIME, NUMWORDS e NUMCHARS levam o resultado de agora. Cada cabecalho e rodape e' um documento a parte:
a mudanca fica no desfazer dele (ao editar o cabecalho, Ctrl+Z), nao no do corpo.
"""

from __future__ import annotations

from datetime import datetime

from PySide6.QtGui import QTextCharFormat, QTextCursor

from editdoc.edicao import estatisticas as ed_estatisticas
from editdoc.edicao import formulas_tabela as ed_formulas
from editdoc.edicao import sumario as ed_sumario
from editdoc.modelo import campos as mod_campos
from editdoc.modelo import campos_calculados as mod
from editdoc.modelo import formulas_tabela as mod_formulas
from editdoc.modelo.documento import CARACTERE_OBJETO
from editdoc.ponte_qt import campos as pq_campos
from editdoc.ponte_qt import links as pq_links

#: O relogio do EditDoc. Os testes trocam esta funcao para fixar a hora.
agora = datetime.now


def contexto(editor) -> mod.Contexto:
    """Palavras e caracteres da contagem do EditDoc (corpo, notas e caixas de texto; a selecao nao
    conta) e o valor de pagina do layout, cada um so' quando algum campo pede."""
    memoria: dict = {}

    def contagem():
        if "e" not in memoria:
            memoria["e"] = ed_estatisticas.contar_corpo(editor)
        return memoria["e"]

    def valor_de_pagina(instrucao: str, posicao: int) -> str:
        layout = editor.layout_pag
        folha = max(0, layout.pagina_do_cursor(posicao))
        return layout.contexto_campos.valor(instrucao, folha)

    from editdoc.edicao import citacoes as ed_citacoes  # CITATION: o texto vem das fontes
    return mod.Contexto(agora, lambda: contagem().palavras,
                        lambda: contagem().caracteres_sem_espacos, valor_de_pagina,
                        ed_citacoes.resolvedor(editor))


def _simples(plano: str, ini: int, fim: int) -> bool:
    """O resultado do campo e' so' texto num paragrafo so'."""
    meio = plano[ini + 1:fim]
    return CARACTERE_OBJETO not in meio and "\n" not in meio and " " not in meio


def trocas(doc, ctx: mod.Contexto, paginas: bool = True) -> list[tuple[int, int, str]]:
    """[(inicio, fim, texto novo)] dos campos calculaveis do documento cujo resultado difere do de
    agora. `paginas`: inclui PAGE, NUMPAGES e SECTIONPAGES. O F9 nao inclui: no corpo eles sao campo
    vivo (o layout pinta) e, trocados por texto, o arquivo gravado os leria de volta como campo
    vivo; no cabecalho e no rodape viram campo de pagina (`converter_paginas`)."""
    saida: list[tuple[int, int, str]] = []
    plano = None
    grades: dict = {}  # a grade de cada tabela, lida uma vez por passada (formulas de tabela)
    for ini, fim, campo in ed_sumario.campos(doc):
        tipo = campo.tipo()
        formula = mod_formulas.eh_formula(campo.instrucao())
        if (tipo not in mod.TIPOS and not formula) or campo.travado:
            continue
        if not paginas and tipo in ("PAGE", "NUMPAGES", "SECTIONPAGES"):
            continue
        if plano is None:
            plano = doc.toPlainText()
        if not _simples(plano, ini, fim):
            continue
        novo = (ed_formulas.resultado(doc, ini, campo, grades) if formula
                else mod.resultado(campo, ini, ctx))
        if novo is None or novo == plano[ini + 1:fim]:
            continue
        saida.append((ini, fim, novo))
    return saida


# -- cabecalho e rodape ---------------------------------------------------------------------------

def _paginas_comuns(doc) -> list[tuple[int, int, str, str]]:
    """(inicio, fim, instrucao, resultado) de cada PAGE, NUMPAGES e SECTIONPAGES que e' campo comum."""
    plano = doc.toPlainText()
    saida = []
    for ini, fim, campo in ed_sumario.campos(doc):
        if campo.tipo() not in ("PAGE", "NUMPAGES", "SECTIONPAGES") or campo.travado:
            continue
        if any(not isinstance(p, str) for p in campo.codigo) or not _simples(plano, ini, fim):
            continue
        normal = mod_campos.normalizar_instrucao(campo.instrucao())
        if mod_campos.tipo_do_campo(normal) is None:
            continue
        saida.append((ini, fim, normal, plano[ini + 1:fim] or "1"))
    return saida


def converter_paginas(doc) -> int:
    """Troca cada PAGE, NUMPAGES e SECTIONPAGES comum do documento (um cabecalho ou rodape) pelo
    campo de pagina do EditDoc. Um bloco de edicao; devolve quantos."""
    alvos = _paginas_comuns(doc)
    if not alvos:
        return 0
    c = QTextCursor(doc)
    c.beginEditBlock()
    for ini, fim, normal, resultado in reversed(alvos):
        vizinho = pq_links.formato_em(doc, ini + 1) if fim > ini + 1 else None
        base = ed_sumario.formato_limpo(vizinho if vizinho is not None
                                        else pq_links.formato_em(doc, ini) or QTextCharFormat())
        c.setPosition(ini)
        c.setPosition(fim + 1, QTextCursor.MoveMode.KeepAnchor)
        c.removeSelectedText()
        pq_campos.inserir_campo(c, normal, resultado, base)
    c.endEditBlock()
    return len(alvos)


def atualizar_faixas(editor, ctx: mod.Contexto) -> tuple[int, int]:
    """(campos de pagina convertidos, campos com resultado novo) em todos os cabecalhos e rodapes.
    Cada documento num bloco de edicao dele."""
    layout = getattr(editor, "layout_pag", None)
    faixas = getattr(layout, "faixas", None)
    if faixas is None:
        return 0, 0
    convertidos = trocados = 0
    for faixa in faixas.todas():
        doc = faixa.doc
        convertidos += converter_paginas(doc)
        lista = trocas(doc, ctx, paginas=False)
        if lista:
            c = QTextCursor(doc)
            c.beginEditBlock()
            ed_sumario.trocar_resultados(doc, lista)
            c.endEditBlock()
            trocados += len(lista)
    return convertidos, trocados
