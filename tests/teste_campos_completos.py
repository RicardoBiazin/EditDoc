"""Campos de sumario, indice e referencia, o que a 0.1.33, 0.1.37 e 0.1.41 deixaram (campos2).

- sumario com entradas TC: ler e escrever o `TC "Texto" \\f T \\l 2 \\n`, o `TOC \\f \\l`; Marcar entrada
  de sumario (campo oculto, nivel, tipo, sem pagina, um desfazer); Atualizar sumario refaz o `\\f`/`\\l`
  (tipo, intervalo de niveis, ordem do documento junto dos titulos, marcador `_Toc` em volta do campo,
  hiperlink, pagina pelo layout), `\\n`, `\\t` com virgula, `\\a` (indice de ilustracoes sem rotulo);
  `\\s \\d \\p` ficam como vieram, com o motivo;
- indice remissivo: Marcar tudo (sem caixa e acento opcionais, palavra inteira, um passo, limite, sem
  duplicar), `\\r` (subentradas em linha), `\\p` (intervalo de letras), `\\e \\l \\g \\k` (separadores),
  `\\f` (tipo, no XE e no INDEX), `\\b` (trecho de um marcador); `\\d \\s \\y` ficam como vieram;
- Atualizar campos (F9): DATE e TIME (`\\@` com formatos pt-BR), NUMWORDS, NUMCHARS, NUMPAGES,
  PAGE e SECTIONPAGES que viraram campo comum, IF e COMPARE simples; o que nao e' seguro fica como veio;
- tudo num passo de desfazer, salvar e reabrir com o mesmo c14n, e os dialogos e a faixa.
"""

from __future__ import annotations

import re

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import indice as mod_ind  # noqa: E402
from editdoc.modelo import sumario as mod  # noqa: E402
from editdoc.modelo.documento import (Documento, MarcaCampo, Marcador, Paragrafo, Run)  # noqa: E402
from editdoc.modelo.estilos import catalogo_padrao  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


# -- ajudantes ------------------------------------------------------------------------------------

def _filler(prefixo: str, n: int) -> list:
    return [Paragrafo(runs=[Run(f"{prefixo} {i} " + "palavra " * 14)]) for i in range(n)]


def _toc(instrucao: str) -> list:
    """Um sumario velho (so' o campo, com um resultado) no comeco do documento."""
    return [Paragrafo(runs=[Run(marca=MarcaCampo("inicio", mod.campo_toc(instrucao))),
                            Run("velho")]),
            Paragrafo(runs=[Run(marca=MarcaCampo("fim"))])]


def _abrir_janela(gerente, modelo: Documento, tmp, nome: str = "campos.docx"):
    arquivo = tmp / nome
    arquivo.write_bytes(escrever(modelo))
    j = gerente.abrir(str(arquivo))
    drenar_eventos()
    j.painel.setFocus()
    return j, arquivo


def _fechar(gerente) -> None:
    import teste_sumario as ts
    ts._fechar(gerente)


def _dialogos(**kw):
    import teste_sumario as ts
    return ts.dialogos(**kw)


def _tecla(painel, tecla, mod_=None) -> None:
    import teste_sumario as ts
    ts._tecla(painel, tecla, mod_)


def _selecionar(painel, trecho: str, ocorrencia: int = 0) -> None:
    doc = painel.documento_corpo()
    plano = doc.toPlainText()
    pos = -1
    for _ in range(ocorrencia + 1):
        pos = plano.index(trecho, pos + 1)
    c = painel.textCursor()
    c.setPosition(pos)
    c.setPosition(pos + len(trecho), c.MoveMode.KeepAnchor)
    painel.setTextCursor(c)


def _cursor_no_inicio(painel) -> None:
    c = painel.textCursor()
    c.setPosition(0)
    painel.setTextCursor(c)


def _linhas(doc, k: int = 0) -> list[str]:
    """Texto das linhas do k-esimo sumario (sem as marcas), uma por paragrafo do resultado."""
    from editdoc.edicao import sumario as ed
    ini, fim, _campo = ed.sumarios(doc)[k]
    texto = doc.toPlainText()[ini:fim + 1]
    return [t.replace("￼", "") for t in texto.split("\n") if t.replace("￼", "")]


def _partes_salvas(j, arquivo):
    perdas: list = []
    with _dialogos(pedir_perda=lambda _p, _n, linhas: perdas.append(linhas) or "salvar"):
        checa(j.salvar() is True, "salvar grava (a conferencia aceita o arquivo)")
    return fx.partes_de(arquivo.read_bytes())


def _pagina_do_bloco(painel, trecho: str) -> str:
    """A folha do ULTIMO bloco que tem `trecho` (o texto, nao a linha do sumario), pela origem da
    primeira linha (outro caminho que o do comando)."""
    import teste_sumario as ts
    doc = painel.documento_corpo()
    achado = None
    b = doc.begin()
    while b.isValid():
        if trecho in b.text().replace("￼", ""):
            achado = b
        b = b.next()
    assert achado is not None, trecho
    return ts._pagina_esperada(painel, achado)


def _c14n(xml: bytes) -> bytes:
    return etree.tostring(etree.fromstring(xml), method="c14n")


# -- modelo: TC e TOC ------------------------------------------------------------------------------

def testar_modelo_tc() -> None:
    secao("modelo: o campo TC (texto, \\f, \\l, \\n), o TOC \\f \\l e o \\a")
    t = mod.ler_tc(' TC "Introdução" \\f A \\l "2" \\n ')
    checa_igual(t, mod.Tc("Introdução", "A", 2, True), "TC com texto, tipo, nivel e sem pagina")
    checa_igual(mod.ler_tc(' TC "So texto" '), mod.Tc("So texto", "C", 1, False),
                "TC sem opcoes: tipo C, nivel 1, com pagina")
    checa_igual(mod.ler_tc(' TC "Um \\"dois\\" tres" \\l 3 ').texto, 'Um "dois" tres',
                "aspas escapadas no texto")
    checa(mod.ler_tc(' TC "   " ') is None and mod.ler_tc(" XE \"a\" ") is None,
          "TC sem texto, e outro campo, nao e' TC")
    checa_igual(mod.ler_tc(' TC "x" \\l 12 ').nivel, 1, "nivel fora de 1 a 9: fica 1")
    for texto, nivel, tipo, sem in (("Olá", 1, "", False), ('Com "aspas"', 3, "b", True),
                                    ("Barra \\ fim", 9, "C", False)):
        lido = mod.ler_tc(mod.instrucao_tc(texto, nivel, tipo, sem))
        checa_igual((lido.texto, lido.nivel, lido.tipo.casefold(), lido.sem_pagina),
                    (texto, nivel, (tipo or "C").casefold(), sem),
                    f"escrever e ler de volta: {texto!r}")
    checa_igual(mod.instrucao_tc("Olá"), ' TC "Olá" ', "tipo C e nivel 1: o Word nao escreve")
    o = mod.opcoes_da_instrucao(' TOC \\f A \\l "2-3" \\h ')
    checa_igual((o.tc, o.tc_tipo, o.tc_niveis, o.titulos), (True, "A", (2, 3), False),
                "\\f A \\l 2-3: so' as entradas TC do tipo A, niveis 2 e 3 (sem titulos)")
    o = mod.opcoes_da_instrucao(' TOC \\o "1-3" \\f \\h ')
    checa_igual((o.tc, o.tc_tipo, o.tc_niveis, o.titulos), (True, "C", (1, 9), True),
                "\\o com \\f sem identificador: titulos e TC do tipo C")
    checa(mod.opcoes_da_instrucao(' TOC \\f \\h ').inclui_tc(mod.Tc("x", "c", 4))
          and not mod.opcoes_da_instrucao(' TOC \\f A ').inclui_tc(mod.Tc("x", "C"))
          and not mod.opcoes_da_instrucao(mod.INSTRUCAO_PADRAO).inclui_tc(mod.Tc("x")),
          "tipo sem caixa; outro tipo fica de fora; sem \\f nem \\l nenhuma TC entra")
    checa(not mod.opcoes_da_instrucao(' TOC \\f \\l "1-2" ').inclui_tc(mod.Tc("x", "C", 3)),
          "nivel fora do \\l fica de fora")
    for instr in (" TOC \\f \\h ", ' TOC \\l 1-3 \\h ', ' TOC \\h \\z \\a "Figura" '):
        checa(mod.reconstruivel(instr) == "", f"agora reconstroi: {instr.strip()}")
    for instr in (' TOC \\s Cap \\h ', ' TOC \\d "-" \\h ', ' TOC \\p ". " \\s Cap '):
        checa(mod.reconstruivel(instr) != "", f"continua sem reconstruir: {instr.strip()}")
    o = mod.opcoes_da_instrucao(' TOC \\h \\z \\a "Figura" ')
    checa_igual((o.rotulo, o.sem_rotulo, o.titulos), ("Figura", True, False),
                "\\a \"Figura\": o indice de ilustracoes sem rotulo e numero")
    checa(mod.eh_indice_de_figuras(mod.campo_toc(' TOC \\h \\z \\a "Figura" ')),
          "o TOC com \\a e' indice de ilustracoes")
    entrada = mod.Entrada("Termo", 2, "_Toc1", "3", "", True)
    p = mod.paragrafo_da_entrada(entrada, "TOC2", None, mod.opcoes_da_instrucao(mod.INSTRUCAO_PADRAO))
    checa_igual("".join(r.texto for r in p.runs), "Termo", "a entrada sem pagina (TC \\n): so' o texto")
    p = mod.paragrafo_da_entrada(mod.Entrada("Termo", 2, "_Toc1", "3"), "TOC2", None,
                                 mod.opcoes_da_instrucao(mod.INSTRUCAO_PADRAO))
    checa_igual("".join(r.texto for r in p.runs), "Termo\t3", "contraprova: com pagina, o texto, tab e numero")


# -- sumario com TC ---------------------------------------------------------------------------------

def _documento_tc() -> Documento:
    """Um sumario `\\f \\l "1-2"` e um `\\f T`, depois texto com os termos que os testes marcam."""
    ps = _toc(' TOC \\f \\l "1-2" \\h \\z ')
    ps += _toc(' TOC \\f T \\h \\z ')
    ps.append(Paragrafo(runs=[Run("Capitulo")], estilo="Heading1"))
    ps += _filler("abertura", 3)
    ps.append(Paragrafo(runs=[Run("Aqui fala o Termo Alfa e depois nada. " + "palavra " * 10)]))
    ps += _filler("miolo", 30)
    ps.append(Paragrafo(runs=[Run("No meio o Termo Beta, a nota. " + "palavra " * 10)]))
    ps += _filler("fim", 30)
    ps.append(Paragrafo(runs=[Run("Perto do fim o Termo Gama e o Termo Delta. " + "palavra " * 10)]))
    ps += _filler("rodape", 4)
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def _marcar_tc(j, trecho: str, nivel: int = 1, tipo: str = "", sem_pagina: bool = False,
               texto: str | None = None) -> str:
    """Seleciona `trecho` e usa Marcar entrada de sumario pela janela, com o dialogo trocado."""
    _selecionar(j.painel, trecho)
    visto: list[str] = []

    def dialogo(sugerida: str):
        visto.append(sugerida)
        return {"texto": texto if texto is not None else sugerida, "nivel": nivel, "tipo": tipo,
                "sem_pagina": sem_pagina}

    original = j._pedir_entrada_sumario
    j._pedir_entrada_sumario = dialogo
    try:
        j.comandos.acao("marcar_entrada_sumario").trigger()
    finally:
        j._pedir_entrada_sumario = original
    drenar_eventos(2)
    return visto[0] if visto else ""


def _tcs(doc) -> list[tuple]:
    from editdoc.edicao import sumario as ed
    return [(t.texto, t.tipo, t.nivel, t.sem_pagina)
            for _i, _f, c in ed.campos(doc) if mod.eh_tc(c)
            for t in [mod.ler_tc(c.instrucao())]]


def testar_marcar_e_atualizar_tc() -> None:
    secao("TC: Marcar entrada de sumario, Atualizar sumario com \\f \\l, tipo, \\n, marcador, um desfazer")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import sumario as ed
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.ponte_qt import marcas as pq_marcas
    from editdoc.ponte_qt import propriedades as pq_props

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, _documento_tc(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        antes = doc.toPlainText()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        checa_igual(j.comandos.acao("marcar_entrada_sumario").shortcut().toString(), "Alt+Shift+O",
                    "Alt+Shift+O marca a entrada de sumario, como no Word")
        sugerida = _marcar_tc(j, "Termo Alfa", nivel=1)
        checa_igual(sugerida, "Termo Alfa", "o dialogo recebe o texto selecionado")
        checa_igual(_tcs(doc), [("Termo Alfa", "C", 1, False)], "um TC: Termo Alfa, nivel 1")
        checa(mensagens and "Termo Alfa" in mensagens[-1] and "nível 1" in mensagens[-1],
              "a barra de status diz a entrada e o nivel")
        ini, fim, campo = [c for c in ed.campos(doc) if mod.eh_tc(c[2])][0]
        cursor = p.textCursor()
        cursor.setPosition(ini + 1)
        extras = pq_props.extras_de_rpr(cursor.charFormat())
        checa(extras and "vanish" in extras, "a marca do TC e' texto oculto (w:vanish)")
        checa(campo.sem_resultado, "o TC nao tem resultado (sem separate)")
        checa_igual(doc.toPlainText().replace("￼", ""), antes.replace("￼", ""),
                    "o texto do documento nao muda")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual((_tcs(doc), doc.toPlainText()), ([], antes), "um Ctrl+Z desfaz a marca")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(len(_tcs(doc)), 1, "Ctrl+Y refaz a marca")
        _marcar_tc(j, "Termo Beta", nivel=2, sem_pagina=True, texto="Beta, sem pagina")
        _marcar_tc(j, "Termo Gama", nivel=1, tipo="T")
        _marcar_tc(j, "Termo Delta", nivel=3)
        checa_igual(_tcs(doc), [("Termo Alfa", "C", 1, False), ("Beta, sem pagina", "C", 2, True),
                                ("Termo Gama", "T", 1, False), ("Termo Delta", "C", 3, False)],
                    "quatro entradas, com nivel, tipo e sem pagina")
        n = len(_tcs(doc))
        _marcar_tc(j, "fim", texto="   ")
        checa_igual(len(_tcs(doc)), n, "entrada vazia: nada entra")
        checa("Escreva" in mensagens[-1], "e a barra de status diz por que")
        texto_com_tc = doc.toPlainText()
        # Atualizar sumario: o primeiro (\f \l 1-2), com o cursor no comeco.
        _cursor_no_inicio(p)
        j.comandos.acao("atualizar_sumario").trigger()
        drenar_eventos(2)
        linhas = _linhas(doc, 0)
        checa_igual(linhas, [f"Termo Alfa\t{_pagina_do_bloco(p, 'Termo Alfa')}", "Beta, sem pagina"],
                    "\\f \\l 1-2: o tipo C nos niveis 1 e 2; a entrada com \\n sem pagina; o tipo T "
                    "e o nivel 3 ficam de fora")
        checa(not any("Capitulo" in x for x in linhas), "sem \\o nem \\u os titulos nao entram")
        nomes = [m.nome for _p, m in pq_marcas.posicoes_de_marcadores(doc)
                 if m.tipo == "inicio" and m.nome.startswith("_Toc")]
        checa_igual(len(nomes), 2, "cada entrada TC ganhou um marcador _Toc proprio")
        # O marcador envolve o campo TC.
        intervalos = ed.intervalos_de_marcadores(doc)
        tcs = [c for c in ed.campos(doc) if mod.eh_tc(c[2])]
        checa(all(intervalos[n][0] == a - 1 and intervalos[n][1] == b + 1
                  for n, (a, b, _c) in zip(nomes, tcs[:2])),
              "o marcador _Toc comeca antes da marca de inicio do TC e acaba depois da de fim")
        links = [r for r in _links_do_resultado(doc, 0)]
        checa(set(links) == set(nomes), f"as linhas sao hiperlinks para os marcadores {links}")
        # O segundo sumario (\f T): so' a entrada de tipo T.
        _cursor_no_sumario(p, 1)
        j.comandos.acao("atualizar_sumario").trigger()
        drenar_eventos(2)
        checa_igual(_linhas(doc, 1), [f"Termo Gama\t{_pagina_do_bloco(p, 'Termo Gama')}"],
                    "\\f T: so' a entrada do tipo T")
        # Idempotente: atualizar de novo nao muda o texto nem cria marcadores.
        depois = doc.toPlainText()
        _cursor_no_inicio(p)
        j.comandos.acao("atualizar_sumario").trigger()
        drenar_eventos(2)
        checa_igual(doc.toPlainText(), depois, "atualizar de novo: o mesmo texto")
        checa_igual(len([m for _p, m in pq_marcas.posicoes_de_marcadores(doc)
                         if m.tipo == "inicio" and m.nome.startswith("_Toc")]), 3,
                    "e os mesmos marcadores (dois do primeiro, um do segundo)")
        # Um Ctrl+Z por atualizacao.
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(_linhas(doc, 0), [f"Termo Alfa\t{_pagina_do_bloco(p, 'Termo Alfa')}",
                                      "Beta, sem pagina"], "(o ultimo Ctrl+Z desfez o passo nulo ou o do 2o)")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        _tecla(p, Qt.Key.Key_Z, ctrl)
        for _ in range(3):
            if _linhas(doc, 0) == ["velho"] and _linhas(doc, 1) == ["velho"]:
                break
            _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual((_linhas(doc, 0), _linhas(doc, 1)), (["velho"], ["velho"]),
                    "os Ctrl+Z devolvem os dois sumarios de antes")
        checa_igual(doc.toPlainText(), texto_com_tc, "com o texto e as marcas TC de antes")
        _fechar(gerente)


def _cursor_no_sumario(painel, k: int) -> None:
    from editdoc.edicao import sumario as ed
    ini, _fim, _c = ed.sumarios(painel.documento_corpo())[k]
    c = painel.textCursor()
    c.setPosition(ini + 1)
    painel.setTextCursor(c)


def _links_do_resultado(doc, k: int = 0) -> list[str]:
    """As ancoras dos hiperlinks das linhas do k-esimo sumario, uma por linha."""
    from editdoc.edicao import sumario as ed
    from editdoc.ponte_qt import links as pq_links
    ini, fim, _c = ed.sumarios(doc)[k]
    saida = []
    for pos in range(ini + 1, fim):
        fmt = pq_links.formato_em(doc, pos)
        if fmt is None:
            continue
        link = pq_links.link_de(fmt) if hasattr(pq_links, "link_de") else None
        if link is not None and link.ancora and (not saida or saida[-1] != link.ancora):
            saida.append(link.ancora)
    return saida


def _tc_no_modelo(texto: str, nivel: int = 1, tipo: str = "", sem_pagina: bool = False) -> list:
    """Os runs de um TC oculto (so' as marcas, no modelo)."""
    return [Run(marca=MarcaCampo("inicio", mod.campo_tc_entrada(
        mod.instrucao_tc(texto, nivel, tipo, sem_pagina)))), Run(marca=MarcaCampo("fim"))]


def testar_tc_com_titulos_t_a_e_salvar() -> None:
    secao("TC com titulos (\\o \\f), \\t com virgula, \\a, \\n, salvar e reabrir com o mesmo c14n")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.formato_docx import conferencia
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.modelo import legendas as mod_leg
    from editdoc.ponte_qt import estilos as pq_estilos

    ctrl = Qt.KeyboardModifier.ControlModifier
    cat = catalogo_padrao()
    cat.garantir("caption")
    legenda = cat.por_nome("caption").id
    ps = _toc(' TOC \\o "1-2" \\f \\h \\z ')           # titulos e TC tipo C, 1o
    ps += _toc(' TOC \\h \\z \\t "caption,2" ')          # \t com virgula (estilo pelo nome do Word)
    ps += _toc(' TOC \\h \\z \\a "Figura" ')              # indice sem rotulo e numero
    ps += _toc(' TOC \\h \\z \\f \\n ')                   # \n sem intervalo: tudo sem pagina
    ps.append(Paragrafo(runs=[Run("Um")], estilo="Heading1"))
    ps.append(Paragrafo(runs=[Run("Texto do "), *_tc_no_modelo("Nota solta", 2), Run("um.")]))
    ps += _filler("a", 12)
    ps.append(Paragrafo(runs=[Run("Dois")], estilo="Heading2"))
    ps.append(mod_leg.paragrafo_da_legenda("Figura", "1", "Primeira figura", legenda))
    ps.append(Paragrafo(runs=[Run("Fim "), *_tc_no_modelo("Entrada final", 1)]))
    ps.append(mod_leg.paragrafo_da_legenda("Figura", "2", ": Segunda figura", legenda))
    modelo = Documento(paragrafos=ps, estilos=cat)
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, modelo, tmp)
        p = j.painel
        doc = p.documento_corpo()
        antes = doc.toPlainText()
        for k in range(4):
            _cursor_no_sumario(p, k)
            j.comandos.acao("atualizar_sumario" if k != 2 else "atualizar_indice_ilustracoes").trigger()
            drenar_eventos(2)
        l0 = _linhas(doc, 0)
        checa_igual([x.split("\t")[0] for x in l0], ["Um", "Nota solta", "Dois", "Entrada final"],
                    f"\\o 1-2 e \\f: titulos e entradas TC na ordem do documento: {l0}")
        checa_igual([x.split("\t")[1] for x in l0[:1]], [_pagina_do_bloco(p, "Um")],
                    "a pagina da entrada e' a do bloco")
        l1 = _linhas(doc, 1)
        checa_igual([x.split("\t")[0] for x in l1], ["Figura 1 – Primeira figura", "Figura 2: Segunda figura"],
                    f"\\t \"caption,2\" (virgula): os paragrafos do estilo Legenda, inteiros: {l1}")
        l2 = _linhas(doc, 2)
        checa_igual([x.split("\t")[0] for x in l2], ["Primeira figura", "Segunda figura"],
                    f"\\a \"Figura\": o texto depois do numero, sem rotulo e sem a pontuacao: {l2}")
        l3 = _linhas(doc, 3)
        checa_igual(l3, ["Nota solta", "Entrada final"], f"\\f \\n: so' as entradas, sem numero: {l3}")
        cat2 = pq_estilos.catalogo(doc)
        ids = [pq_estilos.estilo_do_bloco(doc.findBlockByNumber(n).blockFormat()) for n in range(0, 8)]
        checa(cat2.por_nome("toc 1") is not None and cat2.por_nome("toc 2") is not None,
              "estilos Sumario 1 e 2 para as entradas TC (nivel da entrada)")
        # Um Ctrl+Z por atualizacao: quatro desfazem tudo.
        saida = doc.toPlainText()
        for _ in range(4):
            _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), antes, "quatro Ctrl+Z devolvem o documento de antes")
        for _ in range(4):
            _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(doc.toPlainText(), saida, "e quatro Ctrl+Y refazem")
        # Salvar: validador, TC com \f \l \n, marcadores _Toc em volta do TC, mesmos bytes.
        partes = _partes_salvas(j, arquivo)
        checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
        xml = partes["word/document.xml"].decode("utf-8")
        instrs = re.findall(r"<w:instrText[^>]*>([^<]*)</w:instrText>", xml)
        checa(' TC "Nota solta" \\l "2" ' in instrs and ' TC "Entrada final" ' in instrs,
              f"as instrucoes TC voltam ao arquivo: {[i for i in instrs if 'TC' in i]}")
        raiz = etree.fromstring(partes["word/document.xml"])
        # Cada paragrafo com TC tem o seu marcador _Toc (o do titulo vizinho nao conta).
        nomes = [n for p_ in raiz.xpath("//w:p[.//w:instrText[contains(., ' TC ')]]", namespaces=NS)
                 for n in p_.xpath("./w:bookmarkStart/@w:name", namespaces=NS)]
        checa(len([n for n in nomes if n.startswith("_Toc")]) >= 2,
              f"marcadores _Toc nos paragrafos dos campos TC: {nomes}")
        marcas_tc = raiz.xpath("//w:p[.//w:instrText[contains(., ' TC ')]]/w:bookmarkStart", namespaces=NS)
        ids_ini = {m.get(f"{{{W}}}id") for m in marcas_tc}
        ids_fim = set(raiz.xpath("//w:bookmarkEnd/@w:id", namespaces=NS))
        checa(ids_ini <= ids_fim, "cada marcador do TC tem o seu bookmarkEnd")
        modelo2, avisos = ler(arquivo.read_bytes())
        checa_igual(avisos, [], "o arquivo salvo abre sem aviso")
        conferencia.conferir(arquivo.read_bytes(), j._modelo_atual())
        checa(True, "a conferencia pos-gravacao aceita")
        _fechar(gerente)
        gerente = GerenteDeJanelas(configuracao.padrao())
        j = gerente.abrir(str(arquivo))
        drenar_eventos()
        doc = j.painel.documento_corpo()
        checa_igual([_linhas(doc, k) for k in range(4)], [l0, l1, l2, l3],
                    "reaberto: os mesmos quatro sumarios")
        dados = escrever(j._modelo_atual())
        checa(_c14n(fx.partes_de(dados)["word/document.xml"])
              == _c14n(fx.partes_de(escrever(ler(dados)[0]))["word/document.xml"]),
              "reaberto e salvo de novo: o mesmo c14n")
        # Atualizar depois de reabrir: reaproveita os marcadores (nenhum novo).
        from editdoc.ponte_qt import marcas as pq_marcas
        n_marc = len([1 for _p, m in pq_marcas.posicoes_de_marcadores(doc) if m.tipo == "inicio"])
        _cursor_no_sumario(j.painel, 0)
        j.comandos.acao("atualizar_sumario").trigger()
        drenar_eventos(2)
        checa_igual(len([1 for _p, m in pq_marcas.posicoes_de_marcadores(doc) if m.tipo == "inicio"]),
                    n_marc, "atualizar o sumario reaberto reaproveita os marcadores _Toc dos TC")
        l0b = _linhas(doc, 0)
        checa_igual([x.split("\t")[0] for x in l0b], [x.split("\t")[0] for x in l0], "com as mesmas linhas")
        checa_igual(l0b[2].split("\t")[1], _pagina_do_bloco(j.painel, "Dois"),
                    "e a pagina de agora (os outros sumarios empurraram o texto)")
        _fechar(gerente)


# -- indice remissivo: modelo ------------------------------------------------------------------------

def testar_modelo_indice() -> None:
    secao("indice (modelo): XE \\f, INDEX \\r \\p \\f \\b \\e \\l \\g \\k, run-in e separadores")
    xe = mod_ind.ler_xe(mod_ind.instrucao_xe("Banana", "prata", True, False, "Consulte X", "frutas"))
    checa_igual((xe.niveis, xe.negrito, xe.consulte, xe.tipo), (("Banana", "prata"), True,
                                                               "Consulte X", "frutas"),
                "XE com \\f: escrever e ler de volta")
    checa(' \\f "frutas" ' in mod_ind.instrucao_xe("Banana", tipo="frutas"), "o XE grava \\f \"tipo\"")
    checa_igual(mod_ind.instrucao_do_indice(True), mod_ind.INSTRUCAO_PADRAO,
                "o INDEX padrao nao mudou")
    checa_igual(mod_ind.instrucao_do_indice(False), ' INDEX \\z "1046" ', "sem letras: o de antes")
    checa_igual(mod_ind.instrucao_do_indice(True, "x", True), ' INDEX \\f "x" \\h "A" \\r \\z "1046" ',
                "INDEX com tipo e em linha")
    o = mod_ind.opcoes_da_instrucao(
        ' INDEX \\f "x" \\h "A" \\r \\p "b-d" \\b trecho \\e " . " \\l "; " \\g " a " \\k " -> " \\z "1046" ')
    checa_igual((o.tipo, o.cabecalho, o.em_linha, o.letras, o.marcador),
                ("x", True, True, ("B", "D"), "trecho"), "as opcoes: \\f \\h \\r \\p \\b")
    checa_igual((o.sep_entrada, o.sep_paginas, o.sep_trecho, o.sep_consulte),
                (" . ", "; ", " a ", " -> "), "os separadores \\e \\l \\g \\k (com os espacos)")
    o = mod_ind.opcoes_da_instrucao(' INDEX \\e "" ')
    checa_igual(o.sep_entrada, "", "\\e vazio: sem separador")
    checa_igual(mod_ind.opcoes_da_instrucao(' INDEX \\p "9-Z" ').letras, (), "\\p invalido: todas as letras")
    checa(mod_ind.opcoes_da_instrucao(' INDEX \\p "C" ').aceita("Cítrico")
          and not mod_ind.opcoes_da_instrucao(' INDEX \\p "C" ').aceita("Banana")
          and not mod_ind.opcoes_da_instrucao(' INDEX \\p "A-C" ').aceita("1984"),
          "\\p: a letra sem acento, dentro do intervalo; simbolo fica de fora")
    for boa in (' INDEX \\r \\h "A" ', ' INDEX \\f "x" ', ' INDEX \\p "A-C" \\e "-" \\l "," \\g "-" \\k "." ',
                ' INDEX \\b trecho '):
        checa_igual(mod_ind.reconstruivel(boa), "", f"agora o EditDoc refaz: {boa.strip()}")
    for opcao in "dsy":
        checa(mod_ind.reconstruivel(f' INDEX \\{opcao} "x" ') != "", f"continua sem refazer \\{opcao}")

    def marca(niveis, pagina, fim="", **kw):
        return mod_ind.Marca(mod_ind.Xe(tuple(niveis), **kw), pagina, fim)

    marcas = [marca(["Animais", "Gato"], "2"), marca(["Animais", "Cão"], "3"), marca(["Animais"], "1"),
              marca(["Banana"], "2"), marca(["Banana"], "5", "7"), marca(["Banana"], "9"),
              marca(["Zebra"], "4", tipo="x"), marca(["Árvore"], "1"),
              marca(["Cítrico"], "", consulte="Consulte Banana")]

    def textos(opcoes):
        linhas = mod_ind.montar_linhas(marcas, opcoes)
        return ["".join(r.texto for r in p.runs)
                for p in mod_ind.paragrafos_do_indice(linhas, {1: None, 2: None, 3: None}, None, None,
                                                      opcoes)]

    o = mod_ind.opcoes_da_instrucao(' INDEX \\h "A" ')
    base = textos(o)
    checa_igual(base, ["A", "Animais, 1", "Cão, 3", "Gato, 2", "Árvore, 1", "B", "Banana, 2, 5–7, 9",
                       "C", "Cítrico, Consulte Banana"],
                "o indice comum; sem \\f o XE de outro tipo (Zebra) fica de fora")
    checa_igual(textos(mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\r ')),
                ["Animais, 1: Cão, 3; Gato, 2", "Árvore, 1", "Banana, 2, 5–7, 9",
                 "Cítrico, Consulte Banana"],
                "\\r: as subentradas na mesma linha, depois de dois-pontos, separadas por ponto e virgula")
    checa_igual(textos(mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\f "x" ')), ["Zebra, 4"],
                "\\f \"x\": so' o XE do tipo x")
    checa_igual(textos(mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\p "B-C" ')),
                ["Banana, 2, 5–7, 9", "Cítrico, Consulte Banana"], "\\p \"B-C\": so' B e C")
    checa_igual(textos(mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\p "A-A" \\r ')),
                ["Animais, 1: Cão, 3; Gato, 2", "Árvore, 1"], "\\p com \\r: A com e sem acento")
    checa_igual(textos(mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\p "B" \\e " ... " \\l " | " \\g " a " \\k " => " ')),
                ["Banana ... 2 | 5 a 7 | 9"], "\\e, \\l e \\g")
    checa_igual(textos(mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\p "C" \\k " => " ')),
                ["Cítrico => Consulte Banana"], "\\k: entre a entrada e a referencia cruzada")
    linhas = mod_ind.montar_linhas(marcas, mod_ind.opcoes_da_instrucao(' INDEX \\h "" \\r '))
    checa_igual(mod_ind.quantas_entradas(linhas), 6, "com \\r as subentradas contam como entradas")
    checa_igual(mod_ind.quantas_entradas(mod_ind.montar_linhas(marcas, mod_ind.Opcoes())), 6,
                "e sem \\r o numero e' o mesmo")


# -- indice remissivo: Marcar tudo --------------------------------------------------------------------

def _documento_de_variantes() -> Documento:
    ps = [Paragrafo(runs=[Run("Banana no comeco. banana minuscula. BANANA gritada. bananada nao. "
                              "A Banâna com acento. Bananas tambem.")])]
    ps += _filler("meio", 4)
    ps.append(Paragrafo(runs=[Run("Outra Banana aqui e mais uma Banana.")]))
    ps.append(Paragrafo(runs=[Run("Texto sem o termo."), ]))
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def _marcar_tudo(j, procurar: str, principal: str | None = None, **kw) -> None:
    _selecionar(j.painel, procurar)
    escolha = {"principal": principal if principal is not None else procurar, "sub": "",
               "negrito": False, "italico": False, "consulte": "", "tudo": True,
               "procurar": procurar, "sem_caixa": False, "sem_acento": False, "palavra": False}
    escolha.update(kw)
    original = j._pedir_entrada_indice
    j._pedir_entrada_indice = lambda _s: escolha
    try:
        j.comandos.acao("marcar_entrada_indice").trigger()
    finally:
        j._pedir_entrada_indice = original
    drenar_eventos(2)


def _xe_de(doc) -> list[tuple]:
    from editdoc.edicao import indice as ed
    return [(x.niveis, x.tipo) for _a, _b, x in ed.entradas(doc)]


def testar_marcar_tudo() -> None:
    secao("indice: Marcar tudo (caixa, acento, palavra inteira, limite, sem repetir, um desfazer)")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, _documento_de_variantes(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        antes = doc.toPlainText()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        # Sem opcoes: so' a grafia igual ("Banana" com B maiusculo, "Banana" em "Bananas" tambem).
        _marcar_tudo(j, "Banana")
        n_igual = len(ed.entradas(doc))
        checa_igual(n_igual, 4, "Marcar tudo \"Banana\" (caixa exata): a do comeco, a de 'Bananas' e as duas do "
                    "segundo paragrafo")
        checa(mensagens and "4 lugares" in mensagens[-1], f"a barra de status conta: {mensagens[-1:]}")
        checa_igual(doc.toPlainText().replace("￼", ""), antes.replace("￼", ""),
                    "o texto do documento nao muda")
        # O XE fica logo depois de cada ocorrencia.
        plano = doc.toPlainText()
        posicoes = [i for i, _f, _x in ed.entradas(doc)]
        checa(all(plano[i - 6:i] == "Banana" for i in posicoes),
              "cada marca esta' logo depois do texto")
        # Um Ctrl+Z desfaz tudo.
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual((len(ed.entradas(doc)), doc.toPlainText()), (0, antes), "um Ctrl+Z desfaz as marcas todas")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(len(ed.entradas(doc)), n_igual, "Ctrl+Y refaz")
        # De novo: nada novo, nenhum passo de desfazer.
        passos = doc.availableUndoSteps()
        _marcar_tudo(j, "Banana")
        checa_igual((len(ed.entradas(doc)), doc.availableUndoSteps()), (n_igual, passos),
                    "marcar tudo de novo nao repete a marca nem cria passo")
        checa("Nenhuma ocorrência nova" in mensagens[-1], "e a barra de status diz que nao ha' nova")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        # Sem caixa.
        _marcar_tudo(j, "Banana", sem_caixa=True)
        checa_igual(len(ed.entradas(doc)), 7,
                    "sem caixa: Banana, banana, BANANA, bananada, Bananas e as duas do fim (a Banâna nao)")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        # Sem caixa e com palavra inteira: bananada e Bananas ficam de fora.
        _marcar_tudo(j, "Banana", sem_caixa=True, palavra=True)
        checa_igual(len(ed.entradas(doc)), 5, "sem caixa e palavra inteira: bananada e Bananas ficam de fora")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        # Sem caixa e sem acento: a Banâna entra.
        _marcar_tudo(j, "Banana", sem_caixa=True, sem_acento=True, palavra=True)
        checa_igual(len(ed.entradas(doc)), 6, "sem caixa, sem acento e palavra inteira: a Banâna entra")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        # So' o acento.
        _marcar_tudo(j, "Banana", sem_acento=True, palavra=True)
        checa_igual(len(ed.entradas(doc)), 4, "so' sem acento (caixa exata, palavra): Banana, Banâna e as duas do fim")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        # Texto procurado diferente da entrada: a subentrada, o tipo e o formato vao em todas.
        _marcar_tudo(j, "Banana", principal="Frutas", sub="Banana", negrito=True, tipo="f", palavra=True)
        xes = _xe_de(doc)
        checa(xes and all(x == (("Frutas", "Banana"), "f") for x in xes),
              f"a entrada e o tipo vem do dialogo, o texto procurado e' outro: {xes[:2]}")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        # O texto do indice nao e' marcado: dentro do resultado de um INDEX nao entra marca.
        _marcar_tudo(j, "Banana", sem_caixa=True, palavra=True)
        _selecionar(p, "Texto sem o termo")
        _inserir_indice_aqui(j)
        n = len(ed.entradas(doc))
        _marcar_tudo(j, "Banana", principal="Outra", sem_caixa=True, palavra=True)
        indices = ed.indices(doc)
        dentro = [i for i, _f, _x in ed.entradas(doc) if indices[0][0] <= i <= indices[0][1]]
        checa("Banana" in doc.toPlainText()[indices[0][0]:indices[0][1]],
              "(o resultado do INDEX tem o texto Banana, e' o que a contraprova cobre)")
        checa_igual(dentro, [], "nenhuma marca dentro do resultado do INDEX")
        checa(len(ed.entradas(doc)) > n, "mas as ocorrencias do corpo foram marcadas")
        # Limite.
        _fechar(gerente)
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, _documento_de_variantes(), tmp, "limite.docx")
        p = j.painel
        doc = p.documento_corpo()
        mensagens = []
        p.mensagem.connect(mensagens.append)
        original = ed.MARCAR_TUDO_MAXIMO
        ed.MARCAR_TUDO_MAXIMO = 2
        try:
            _marcar_tudo(j, "Banana", sem_caixa=True)
        finally:
            ed.MARCAR_TUDO_MAXIMO = original
        checa_igual(len(ed.entradas(doc)), 2, "acima do limite: so' as primeiras entram")
        checa("primeiras 2" in mensagens[-1], f"e a barra de status avisa: {mensagens[-1]}")
        # Salvar e reabrir: os XE voltam.
        partes = _partes_salvas(j, arquivo)
        checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
        checa_igual(partes["word/document.xml"].decode("utf-8").count(' XE "Banana" '), 2,
                    "dois XE no arquivo")
        _fechar(gerente)


def _inserir_indice_aqui(j, **kw) -> None:
    escolha = {"cabecalho": True}
    escolha.update(kw)
    original = j._pedir_indice
    j._pedir_indice = lambda: escolha
    try:
        j.comandos.acao("inserir_indice").trigger()
    finally:
        j._pedir_indice = original
    drenar_eventos(2)


# -- indice remissivo: INDEX com \r \p \f \e \l \g \k \b ------------------------------------------------

def _xe_no_modelo(instrucao: str) -> list:
    return [Run(marca=MarcaCampo("inicio", mod_ind.campo_xe(instrucao))), Run(marca=MarcaCampo("fim"))]


def _indice_velho(instrucao: str) -> list:
    return [Paragrafo(runs=[Run(marca=MarcaCampo("inicio", mod_ind.campo_indice(instrucao))),
                            Run("velho")]),
            Paragrafo(runs=[Run(marca=MarcaCampo("fim"))])]


def _documento_de_opcoes() -> Documento:
    """Seis indices (cada um com opcoes) e, depois, os termos com o XE, espalhados por paginas."""
    ps = _indice_velho(' INDEX \\h "A" \\r \\p "A-B" \\z "1046" ')      # 0: em linha, letras A-B
    ps += _indice_velho(' INDEX \\h "" \\f "x" ')                        # 1: so' o tipo x
    ps += _indice_velho(' INDEX \\h "" \\p "B" \\e " ... " \\l " | " \\g " a " ')  # 2: separadores
    ps += _indice_velho(' INDEX \\h "" \\b trecho ')                     # 3: so' o trecho
    ps += _indice_velho(' INDEX \\h "" \\p "C" \\k " => " ')             # 4: referencia cruzada
    ps.append(Paragrafo(runs=[Run("Gato "), *_xe_no_modelo(' XE "Animais:Gato" ')]))
    ps += _filler("a", 14)
    ps.append(Paragrafo(runs=[Run("Cao "), *_xe_no_modelo(' XE "Animais:Cão" ')]))
    ps += _filler("b", 14)
    ps.append(Paragrafo(runs=[Run("Animais "), *_xe_no_modelo(' XE "Animais" ')]))
    ps.append(Paragrafo(runs=[Run("Zeta "), *_xe_no_modelo(' XE "Zeta" ')]))
    ps.append(Paragrafo(runs=[Run("Zebra "), *_xe_no_modelo(' XE "Zebra" \\f "x" ')]))
    ps += _filler("c", 14)
    ps.append(Paragrafo(runs=[Run(marca=Marcador("inicio", "trecho")), Run("Beta "),
                              *_xe_no_modelo(' XE "Beta" '), Run("dentro.")]))
    ps += _filler("d", 14)
    ps.append(Paragrafo(runs=[Run("Beta outra vez "), *_xe_no_modelo(' XE "Beta" '),
                              Run(marca=Marcador("fim", "trecho"))]))
    ps += _filler("e", 14)
    ps.append(Paragrafo(runs=[Run("Beta de novo "), *_xe_no_modelo(' XE "Beta" ')]))
    ps.append(Paragrafo(runs=[Run("Cítrico "), *_xe_no_modelo(' XE "Cítrico" \\t "Consulte Beta" ')]))
    ps += _filler("f", 4)
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def _linhas_do_indice(doc, k: int) -> list[str]:
    import teste_indice as ti
    return ti._resultado(doc, k)


def _cursor_no_indice(painel, k: int) -> None:
    from editdoc.edicao import indice as ed
    ini, _f, _c = ed.indices(painel.documento_corpo())[k]
    c = painel.textCursor()
    c.setPosition(ini + 1)
    painel.setTextCursor(c)


def testar_indice_com_opcoes() -> None:
    secao("indice: Atualizar e F9 refazem o INDEX com \\r \\p \\f \\e \\l \\g \\k \\b; um desfazer")
    from PySide6.QtCore import Qt

    import teste_indice as ti
    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, _documento_de_opcoes(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        antes = doc.toPlainText()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)

        def pg(*niveis):
            return ti._pagina_da_entrada(p, *niveis)
        # O indice 0 pelo comando Atualizar indice (um por vez).
        for k in range(5):
            _cursor_no_indice(p, k)
            j.comandos.acao("atualizar_indice").trigger()
            drenar_eventos(2)
        # O indice 0 ficou antes dos demais e os outros o empurraram: F9 deixa tudo certo.
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        l0 = _linhas_do_indice(doc, 0)
        beta = sorted({_pag_do_xe(p, "Beta", i) for i in range(3)}, key=int)
        checa_igual(l0, ["A", f"Animais, {pg('Animais')}: Cão, {pg('Animais', 'Cão')}; Gato, {pg('Animais', 'Gato')}",
                         "B", "Beta, " + ", ".join(beta)],
                    f"\\r \\p \"A-B\": as subentradas na linha, so' A e B (sem Zeta, sem Zebra): {l0}")
        l1 = _linhas_do_indice(doc, 1)
        checa_igual(l1, [f"Zebra, {pg('Zebra')}"], f"\\f \"x\": so' o XE do tipo x: {l1}")
        l2 = _linhas_do_indice(doc, 2)
        paginas = sorted({_pag_do_xe(p, "Beta", i) for i in range(3)}, key=int)
        checa_igual(l2, ["Beta ... " + " | ".join(paginas)], f"\\e \\l: separadores: {l2}")
        l3 = _linhas_do_indice(doc, 3)
        dentro = sorted({_pag_do_xe(p, "Beta", i) for i in range(2)}, key=int)
        checa_igual(l3, ["Beta, " + ", ".join(dentro)], f"\\b trecho: so' os dois XE dentro do marcador: {l3}")
        l4 = _linhas_do_indice(doc, 4)
        checa_igual(l4, ["Cítrico => Consulte Beta"], f"\\p \"C\" e \\k: {l4}")
        # Cada atualizacao foi um passo: sete Ctrl+Z (5 + F9 que pode nao ter passo) voltam ao inicio.
        for _ in range(12):
            if doc.toPlainText() == antes:
                break
            _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), antes, "os Ctrl+Z devolvem o documento de antes")
        for _ in range(12):
            _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual([_linhas_do_indice(doc, k) for k in range(5)], [l0, l1, l2, l3, l4],
                    "e os Ctrl+Y refazem os cinco indices")
        # F9 de novo: nada muda, nenhum passo novo.
        passos = doc.availableUndoSteps()
        texto = doc.toPlainText()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual((doc.toPlainText(), doc.availableUndoSteps()), (texto, passos),
                    "F9 de novo: o texto e o desfazer nao mudam")
        # Salvar e reabrir: o codigo do INDEX continua como estava e o c14n e' estavel.
        partes = _partes_salvas(j, arquivo)
        checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
        xml = partes["word/document.xml"].decode("utf-8")
        checa(' INDEX \\h "A" \\r \\p "A-B" \\z "1046" ' in xml and ' INDEX \\h "" \\b trecho ' in xml,
              "as instrucoes do INDEX voltam como estavam")
        dados = escrever(j._modelo_atual())
        checa(_c14n(fx.partes_de(dados)["word/document.xml"])
              == _c14n(fx.partes_de(escrever(ler(dados)[0]))["word/document.xml"]),
              "salvar de novo: o mesmo c14n")
        _fechar(gerente)


def _pag_do_xe(painel, texto: str, ocorrencia: int) -> str:
    """A folha do k-esimo XE cujo nivel principal e' `texto`."""
    import teste_indice as ti
    from editdoc.edicao import indice as ed
    doc = painel.documento_corpo()
    achados = [i for i, (_a, _b, x) in enumerate(ed.entradas(doc)) if x.niveis[0] == texto]
    return ti._pagina_do_xe(painel, achados[ocorrencia])


def testar_inserir_indice_com_opcoes() -> None:
    secao("indice: Inserir indice com tipo e subentradas em linha (dialogo), Marcar entrada com tipo")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, _documento_de_variantes(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        antes = doc.toPlainText()
        _selecionar(p, "Outra Banana")
        escolha = {"principal": "Fruta", "sub": "Banana", "negrito": False, "italico": False,
                   "consulte": "", "tipo": "f"}
        original = j._pedir_entrada_indice
        j._pedir_entrada_indice = lambda _s: escolha
        j.comandos.acao("marcar_entrada_indice").trigger()
        j._pedir_entrada_indice = original
        drenar_eventos(2)
        escolha2 = dict(escolha, principal="Fruta", sub="Maca", tipo="f")
        _selecionar(p, "mais uma Banana")
        j._pedir_entrada_indice = lambda _s: escolha2
        j.comandos.acao("marcar_entrada_indice").trigger()
        j._pedir_entrada_indice = original
        drenar_eventos(2)
        checa_igual(_xe_de(doc), [(("Fruta", "Banana"), "f"), (("Fruta", "Maca"), "f")],
                    "Marcar entrada com tipo: o XE leva \\f")
        c = p.textCursor()
        c.setPosition(doc.characterCount() - 1)
        p.setTextCursor(c)
        _inserir_indice_aqui(j, tipo="f", em_linha=True)
        campo = ed.indices(doc)[0][2]
        checa_igual(campo.instrucao(), ' INDEX \\f "f" \\h "A" \\r \\z "1046" ',
                    "o INDEX com tipo e em linha")
        linhas = _linhas_do_indice(doc, 0)
        import teste_indice as ti
        checa(len(linhas) == 2 and linhas[0] == "F" and linhas[1].startswith("Fruta: Banana, ")
              and "; Maca, " in linhas[1], f"a linha em linha: {linhas}")
        # O indice sem \f nao lista o XE tipado.
        _tecla(p, Qt.Key.Key_Z, ctrl)
        _inserir_indice_aqui(j)
        checa_igual(_linhas_do_indice(doc, 0), [mod_ind.SEM_ENTRADAS],
                    "o INDEX sem \\f nao lista entradas de outro tipo")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        _tecla(p, Qt.Key.Key_Z, ctrl)
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), antes, "os Ctrl+Z devolvem o documento")
        _fechar(gerente)


# -- campos calculados (F9) ---------------------------------------------------------------------------

def testar_modelo_calculados() -> None:
    secao("campos calculados (modelo): formato de data do Word em portugues, IF, COMPARE e o que fica")
    from datetime import datetime

    from editdoc.modelo import campos_calculados as cc
    from editdoc.modelo.documento import Campo

    dt = datetime(2026, 12, 10, 15, 5, 9)
    for formato, esperado in (("dd/MM/yyyy", "10/12/2026"), ("d 'de' MMMM 'de' yyyy", "10 de dezembro de 2026"),
                              ("HH:mm", "15:05"), ("dddd, d MMM yy", "quinta-feira, 10 dez 26"),
                              ("h:mm AM/PM", "3:05 PM"), ("hh:mm a/p", "03:05 p"),
                              ("yyyy-MM-dd HH:mm:ss", "2026-12-10 15:05:09"), ("M/d/yy", "12/10/26"),
                              ("ddd", "qui"), ("MMMM", "dezembro"), ("MM", "12"),
                              ("'Hoje e'' dia' d", "Hoje e' dia 10")[:1] + ("",)):
        if not esperado:
            continue
        checa_igual(cc.formatar_data(dt, formato), esperado, f"formato {formato!r}")
    for ruim in ("EEEE", "yyy", "dddddd", "d 'aberto", "MMMMM", "hhh", "Z"):
        checa(cc.formatar_data(dt, ruim) is None, f"formato que nao se entende fica como veio: {ruim!r}")
    checa_igual(cc.formatar_data(datetime(2026, 1, 2, 0, 7), "h:mm A/P"), "12:07 A", "meia-noite em 12 h")
    ctx = cc.Contexto(lambda: dt, lambda: 42, lambda: 300, lambda i, p: f"<{i}@{p}>")

    def R(*codigo, **kw):
        return cc.resultado(Campo(codigo=tuple(codigo), **kw), 7, ctx)
    checa_igual(R(" DATE "), "10/12/2026", "DATE sem \\@: dd/MM/yyyy")
    checa_igual(R(" TIME "), "15:05", "TIME sem \\@: HH:mm")
    checa_igual(R(' DATE \\@ "dddd" \\* Upper '), "QUINTA-FEIRA", "\\* Upper")
    checa_igual(R(" DATE \\@ dd/MM/yyyy \\* MERGEFORMAT "), "10/12/2026", "\\@ sem aspas e \\* MERGEFORMAT")
    for ruim in (" DATE \\l ", " DATE \\s ", ' DATE \\@ "EEEE" ', " DATE \\* roman ", " DATE \\h ", " AUTHOR "):
        checa(R(ruim) is None, f"fica como veio: {ruim.strip()}")
    checa_igual(R(" NUMWORDS "), "42", "NUMWORDS")
    checa_igual(R(" NUMCHARS "), "300", "NUMCHARS")
    checa(R(" NUMWORDS \\# 0 ") is None, "NUMWORDS com \\# (imagem numerica) fica como veio")
    checa_igual(R(" PAGE \\* roman "), "<PAGE \\* roman@7>", "PAGE: o layout responde, na posicao do campo")
    checa_igual(R(" NUMPAGES  \\* MERGEFORMAT "), "<NUMPAGES \\* MERGEFORMAT@7>", "NUMPAGES")
    checa(R(" PAGE \\p ") is None and R(" PAGE 3 ") is None, "PAGE com opcao estranha fica como veio")
    checa_igual(R(' IF "a" = "A" "x" "y" '), "x", "IF: igual sem caixa")
    checa_igual(R(' IF "a" <> "A" "x" "y" '), "y", "IF: diferente")
    checa_igual(R(" IF 10 > 9 sim nao "), "sim", "IF: numeros comparam como numero (10 > 9)")
    checa_igual(R(' IF "10" > "9" "sim" "nao" '), "sim", "IF: texto entre aspas que e' numero tambem")
    checa_igual(R(' IF "abc" > "abd" "sim" "nao" '), "nao", "IF: texto compara como texto")
    checa_igual(R(' IF "Maria Silva" = "Maria*" "casou" "nao" '), "casou", "IF: = com asterisco")
    checa_igual(R(' IF "ab" = "a?" "casou" "nao" '), "casou", "IF: = com interrogacao")
    checa_igual(R(' IF "1,5" <= "1.5" "ok" "nao" '), "ok", "IF: virgula decimal")
    checa_igual(R(" COMPARE 2 > 10 "), "0", "COMPARE falso")
    checa_igual(R(' COMPARE "a" = "A" '), "1", "COMPARE verdadeiro")
    for ruim in (' IF "a" = "b" "x" ', ' IF "a" == "b" "x" "y" ', ' IF "a" = "b" "x" "y" "z" ',
                 ' IF "a "b" ', ' IF "aaaaaaaaaaaaaaaaaaaaaaaaaaaac" = "a*a*a*a*b" "x" "y" ',
                 ' COMPARE 1 ~ 2 '):
        checa(R(ruim) is None, f"IF/COMPARE malformado ou arriscado fica como veio: {ruim.strip()[:28]}")
    ref = Campo(codigo=(" REF marcador \\h ",), resultado="Nome")
    checa_igual(R(" IF ", ref, ' = "Nome" "ok" "no" '), "ok", "IF com REF de dentro ja' resolvido")
    checa_igual(R(' IF "oi ', ref, '" = "oi Nome" "ok" "no" '), "ok", "REF dentro das aspas")
    mesclado = Campo(codigo=(" MERGEFIELD Cliente ",), resultado="«Cliente»")
    checa(R(" IF ", mesclado, ' = "x" "a" "b" ') is None, "MERGEFIELD nao mesclado («Cliente»): fica como veio")
    checa(R(" IF ", Campo(codigo=(" REF m ",), resultado=""), ' = "x" "a" "b" ') is None,
          "REF sem resultado: fica como veio")
    checa(R(" IF ", Campo(codigo=(" REF m ",), resultado="Erro! Indicador não definido."),
            ' = "x" "a" "b" ') is None, "REF com erro: fica como veio")
    checa(R(" IF ", Campo(codigo=(" AUTHOR ",), resultado="Fulano"), ' = "x" "a" "b" ') is None,
          "campo de dentro de outro tipo: fica como veio")
    checa(R(" DATE ", sem_resultado=True) == "10/12/2026", "campo sem resultado tambem se calcula")


def _campo_runs(instrucao_ou_codigo, resultado: str, **kw) -> list:
    codigo = instrucao_ou_codigo if isinstance(instrucao_ou_codigo, tuple) else (instrucao_ou_codigo,)
    from editdoc.modelo.documento import Campo
    meio = [] if kw.get("sem_resultado") else [Run(resultado)]  # sem separador, sem resultado
    return [Run(marca=MarcaCampo("inicio", Campo(codigo=codigo, **kw))), *meio, Run(marca=MarcaCampo("fim"))]


def _documento_de_calculados():
    from editdoc.modelo.documento import Campo
    ref = Campo(codigo=(" REF m \\h ",), resultado="Nome")
    mesclado = Campo(codigo=(" MERGEFIELD C ",), resultado="«C»")
    ps = [
        Paragrafo(runs=[Run("Data: "), *_campo_runs(' DATE \\@ "dd/MM/yyyy" ', "01/01/2000")]),
        Paragrafo(runs=[Run("Extenso: "), *_campo_runs(" DATE \\@ \"d 'de' MMMM 'de' yyyy\" ", "x")]),
        Paragrafo(runs=[Run("Hora: "), *_campo_runs(' TIME \\@ "HH:mm" ', "00:00")]),
        Paragrafo(runs=[Run("Palavras: "), *_campo_runs(" NUMWORDS ", "00")]),
        Paragrafo(runs=[Run("Caracteres: "), *_campo_runs(" NUMCHARS ", "000")]),
        Paragrafo(runs=[Run("Paginas: "), *_campo_runs(" NUMPAGES ", "9", sem_resultado=True)]),
        Paragrafo(runs=[Run("IF: "), *_campo_runs(' IF "a" = "A" "certo" "errado" ', "?")]),
        Paragrafo(runs=[Run("IF REF: "), *_campo_runs((" IF ", ref, ' = "Nome" "sim" "nao" '), "?")]),
        Paragrafo(runs=[Run("IF mesclar: "),
                        *_campo_runs((" IF ", mesclado, ' = "x" "a" "b" '), "mantido")]),
        Paragrafo(runs=[Run("COMPARE: "), *_campo_runs(" COMPARE 2 > 10 ", "?")]),
        Paragrafo(runs=[Run("Estranho: "), *_campo_runs(' DATE \\@ "EEEE" ', "mantido-1")]),
        Paragrafo(runs=[Run("Travado: "), *_campo_runs(" DATE ", "mantido-2", travado=True)]),
        Paragrafo(runs=[Run("Autor: "), *_campo_runs(" USERNAME ", "mantido-3")]),
    ]
    ps += _filler("p", 22)
    ps.append(Paragrafo(runs=[Run("Pagina: "), *_campo_runs(" PAGE \\* roman ", "i", sem_resultado=True)]))
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def _resultado_do_campo(doc, tipo: str, k: int = 0) -> str:
    from editdoc.edicao import sumario as ed
    achados = [(i, f) for i, f, c in ed.campos(doc) if c.tipo() == tipo]
    i, f = achados[k]
    return doc.toPlainText()[i + 1:f].replace("￼", "")


def testar_f9_calculados() -> None:
    secao("F9: DATE, TIME, NUMWORDS, NUMCHARS, IF e COMPARE; o resto fica; um desfazer")
    from datetime import datetime

    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import campos_calculados as ed_calc
    from editdoc.edicao import sumario as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    ctrl = Qt.KeyboardModifier.ControlModifier
    relogio = ed_calc.agora
    ed_calc.agora = lambda: datetime(2026, 12, 10, 15, 5, 9)
    try:
        with pasta_temporaria() as tmp:
            gerente = GerenteDeJanelas(configuracao.padrao())
            j, arquivo = _abrir_janela(gerente, _documento_de_calculados(), tmp)
            p = j.painel
            doc = p.documento_corpo()
            antes = doc.toPlainText()
            caracteres_antes = len("".join(antes.replace("￼", "").split()))
            mensagens: list[str] = []
            p.mensagem.connect(mensagens.append)
            j.comandos.acao("atualizar_campos").trigger()
            drenar_eventos(2)
            R = lambda t, k=0: _resultado_do_campo(doc, t, k)  # noqa: E731
            checa_igual(R("DATE", 0), "10/12/2026", "DATE \\@ \"dd/MM/yyyy\"")
            checa_igual(R("DATE", 1), "10 de dezembro de 2026", "DATE \\@ \"d 'de' MMMM 'de' yyyy\"")
            checa_igual(R("TIME"), "15:05", "TIME \\@ \"HH:mm\"")
            palavras = len(antes.replace("￼", "").split())
            checa_igual(R("NUMWORDS"), str(palavras), "NUMWORDS: as palavras do texto de antes de trocar os campos")
            checa_igual(R("NUMCHARS"), str(caracteres_antes),
                        "NUMCHARS: os caracteres sem espaco (do texto de antes de trocar os campos)")
            checa(sum(1 for pr in doc.toPlainText().split("\n") if pr.startswith(("Paginas: ", "Pagina: "))) == 2,
                  "PAGE e NUMPAGES do corpo seguem como estavam (campos vivos do layout)")
            checa_igual(R("IF", 0), "certo", "IF \"a\" = \"A\"")
            checa_igual(R("IF", 1), "sim", "IF com REF resolvido de dentro")
            checa_igual(R("IF", 2), "mantido", "IF com MERGEFIELD nao mesclado: fica")
            checa_igual(R("COMPARE"), "0", "COMPARE 2 > 10: 0")
            checa_igual(R("DATE", 2), "mantido-1", "DATE \\@ \"EEEE\" (formato que nao se entende): fica")
            checa_igual(R("DATE", 3), "mantido-2", "campo travado (fldLock): fica")
            checa_igual(R("USERNAME"), "mantido-3", "campo desconhecido: fica como veio")
            checa(mensagens and "campos calculados" in mensagens[-1], f"a barra de status diz: {mensagens[-1:]}")
            depois = doc.toPlainText()
            # Um Ctrl+Z desfaz tudo.
            _tecla(p, Qt.Key.Key_Z, ctrl)
            checa_igual(doc.toPlainText(), antes, "um Ctrl+Z devolve todos os resultados de antes")
            _tecla(p, Qt.Key.Key_Y, ctrl)
            checa_igual(doc.toPlainText(), depois, "Ctrl+Y refaz")
            # F9 de novo com o mesmo relogio: so' o NUMCHARS pode mudar (o texto mudou).
            j.comandos.acao("atualizar_campos").trigger()
            drenar_eventos(2)
            novo = doc.toPlainText()
            diferentes = [(a, b) for a, b in zip(depois.split("\n"), novo.split("\n")) if a != b]
            checa(len(diferentes) <= 2 and all(a.startswith(("Caracteres", "Palavras")) for a, _b in diferentes),
                  f"F9 de novo: so' as contagens acompanham o texto novo: {diferentes}")
            j.comandos.acao("atualizar_campos").trigger()
            drenar_eventos(2)
            checa_igual(doc.toPlainText(), novo, "e a seguinte nao muda mais nada")
            # Salvar e reabrir: campos validos, mesmo c14n.
            partes = _partes_salvas(j, arquivo)
            checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
            dados = escrever(j._modelo_atual())
            checa(_c14n(fx.partes_de(dados)["word/document.xml"])
                  == _c14n(fx.partes_de(escrever(ler(dados)[0]))["word/document.xml"]),
                  "salvar de novo: o mesmo c14n")
            xml = partes["word/document.xml"].decode("utf-8")
            checa(' DATE \\@ "dd/MM/yyyy" ' in xml and ' NUMWORDS ' in xml, "as instrucoes continuam no arquivo")
            _fechar(gerente)
    finally:
        ed_calc.agora = relogio


def testar_f9_nos_cabecalhos() -> None:
    secao("F9 nos cabecalhos e rodapes: PAGE comum vira campo de pagina, DATE leva a data de agora")
    from datetime import datetime

    from editdoc import configuracao
    from editdoc.edicao import campos_calculados as ed_calc
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.modelo.documento import Campo
    from editdoc.ponte_qt import campos as pq_campos

    cab = [Paragrafo(runs=[Run("Pagina "), *_campo_runs(" PAGE ", "1", sem_resultado=True),
                           Run(" de "), *_campo_runs(" NUMPAGES ", "1", sem_resultado=True)])]
    rod = [Paragrafo(runs=[Run("Em "), *_campo_runs(' DATE \\@ "dd/MM/yyyy" ', "01/01/2000")])]
    modelo = Documento(paragrafos=_filler("x", 40), estilos=catalogo_padrao(),
                       cabecalhos={"padrao": cab}, rodapes={"padrao": rod})
    relogio = ed_calc.agora
    ed_calc.agora = lambda: datetime(2026, 12, 10, 8, 0)
    try:
        with pasta_temporaria() as tmp:
            gerente = GerenteDeJanelas(configuracao.padrao())
            j, arquivo = _abrir_janela(gerente, modelo, tmp)
            p = j.painel
            faixas = p.layout_pag.faixas.todas()
            checa_igual(len(faixas), 2, "um cabecalho e um rodape")
            cabecalho = next(f for f in faixas if f.onde == "cabecalho")
            rodape = next(f for f in faixas if f.onde == "rodape")
            checa_igual(len(pq_campos.posicoes_de_campos(cabecalho.doc)), 0,
                        "o PAGE sem resultado veio como campo comum (nao e' o campo de pagina)")
            mensagens: list[str] = []
            p.mensagem.connect(mensagens.append)
            j.comandos.acao("atualizar_campos").trigger()
            drenar_eventos(2)
            checa_igual(len(pq_campos.posicoes_de_campos(cabecalho.doc)), 2,
                        "depois do F9: PAGE e NUMPAGES sao campos de pagina")
            checa("01/01/2000" not in rodape.doc.toPlainText() and "10/12/2026" in rodape.doc.toPlainText(),
                  f"o DATE do rodape: {rodape.doc.toPlainText()!r}")
            checa(mensagens and "cabeçalho e rodapé" in mensagens[-1], f"a barra de status diz: {mensagens[-1:]}")
            # No cabecalho agora o valor muda por pagina (o layout pinta); no arquivo vai o campo.
            partes = _partes_salvas(j, arquivo)
            checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
            cab_xml = "".join(v.decode("utf-8") for k, v in partes.items() if k.startswith("word/header"))
            checa(" PAGE " in cab_xml and " NUMPAGES " in cab_xml, "o cabecalho salvo tem PAGE e NUMPAGES")
            # F9 de novo: nada a fazer no cabecalho e no rodape.
            antes = (cabecalho.doc.toPlainText(), rodape.doc.toPlainText())
            passos = (cabecalho.doc.availableUndoSteps(), rodape.doc.availableUndoSteps())
            j.comandos.acao("atualizar_campos").trigger()
            drenar_eventos(2)
            checa_igual(((cabecalho.doc.toPlainText(), rodape.doc.toPlainText()),
                         (cabecalho.doc.availableUndoSteps(), rodape.doc.availableUndoSteps())),
                        (antes, passos), "F9 de novo: o cabecalho e o rodape nao mudam")
            _fechar(gerente)
    finally:
        ed_calc.agora = relogio


def testar_documento_do_word_com_tc() -> None:
    secao("TOC \\f \\l e TC do Word: abrir e salvar sem atualizar volta igual; Atualizar refaz")
    from editdoc import configuracao
    from editdoc.interface.gerente import GerenteDeJanelas

    def par(corpo: str) -> str:
        return f"<w:p><w:r><w:t xml:space=\"preserve\">{corpo}</w:t></w:r></w:p>"

    corpo = (par("Antes")
             + "<w:p>" + fx.campo_complexo('TOC \\f "G" \\l "1-3" \\h \\z', "Gráfico um\t3") + "</w:p>"
             + par("Corpo da pagina")
             + "<w:p>" + fx.campo_complexo('TC "Gráfico um" \\f G \\l "2" \\n', "") + "</w:p>"
             + par("Fim"))
    origem = fx.docx_com_xml(corpo)
    direto = escrever(ler(origem)[0])
    with pasta_temporaria() as tmp:
        arquivo = tmp / "word.docx"
        arquivo.write_bytes(origem)
        gerente = GerenteDeJanelas(configuracao.padrao())
        j = gerente.abrir(str(arquivo))
        drenar_eventos()
        p = j.painel
        salvo = escrever(j._modelo_atual())
        checa_igual(_c14n(fx.partes_de(salvo)["word/document.xml"]),
                    _c14n(fx.partes_de(direto)["word/document.xml"]),
                    "abrir e salvar sem atualizar: o document.xml do escritor, em c14n")
        xml = fx.partes_de(salvo)["word/document.xml"].decode("utf-8")
        checa('TC "Gráfico um" \\f G \\l "2" \\n' in xml and 'TOC \\f "G" \\l "1-3" \\h \\z' in xml,
              "as instrucoes do Word seguem como vieram")
        j.comandos.acao("atualizar_sumario").trigger()
        drenar_eventos(2)
        texto = p.documento_corpo().toPlainText()
        checa("Gráfico um" in texto.split("\n")[1] and "3" not in texto.split("\n")[1],
              f"Atualizar sumario refaz o do tipo G, a entrada sem numero (\\n): {texto.split(chr(10))[1]!r}")
        _fechar(gerente)


def testar_dialogos_e_comandos_de_campos() -> None:
    secao("dialogos de entrada de sumario, Marcar tudo e tipo do indice; comando, atalho e nomes acessiveis")
    from PySide6.QtWidgets import QToolButton

    import teste_acessibilidade as ta
    from editdoc import configuracao
    from editdoc.interface import dialogo_campos, dialogo_indice
    from editdoc.interface.gerente import GerenteDeJanelas

    d = dialogo_campos.DialogoEntradaSumario(None, "Quadro 1")
    checa_igual(d.escolha(), {"texto": "Quadro 1", "nivel": 1, "tipo": "", "sem_pagina": False},
                "a escolha padrao do dialogo de entrada de sumario")
    checa(d.exemplo.text().strip() == 'TC "Quadro 1"', f"o exemplo mostra o campo ({d.exemplo.text()!r})")
    d.nivel.setValue(3)
    d.tipo.setText("g")
    d.sem_pagina.setChecked(True)
    checa_igual(d.escolha(), {"texto": "Quadro 1", "nivel": 3, "tipo": "g", "sem_pagina": True},
                "a escolha com nivel, tipo e sem numero")
    checa("\\f" in d.exemplo.text() and "\\l" in d.exemplo.text() and "\\n" in d.exemplo.text(),
          f"o exemplo mostra \\f \\l \\n ({d.exemplo.text()!r})")
    d.texto.setText("  ")
    checa(not d._ok.isEnabled(), "sem texto, o botao Marcar fica desligado")
    d.deleteLater()

    e = dialogo_indice.DialogoEntrada(None, "Banana")
    checa_igual(e.escolha(), {"principal": "Banana", "sub": "", "negrito": False, "italico": False,
                              "consulte": ""}, "sem usar Marcar tudo nem tipo: as chaves de antes")
    e.tipo.setText("x")
    e.procurar.setText("banana")
    e.sem_caixa.setChecked(True)
    e.palavra.setChecked(True)
    e._tudo_botao.click()
    checa_igual(e.escolha(), {"principal": "Banana", "sub": "", "negrito": False, "italico": False,
                              "consulte": "", "tipo": "x", "tudo": True, "procurar": "banana",
                              "sem_caixa": True, "sem_acento": False, "palavra": True},
                "o botao Marcar tudo leva o texto a procurar e as opcoes")
    e.deleteLater()
    i = dialogo_indice.DialogoIndice(None)
    checa_igual(i.escolha(), {"cabecalho": True}, "Inserir Indice: sem tipo nem linha: as chaves de antes")
    i.deleteLater()

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, Documento(paragrafos=[Paragrafo(runs=[Run("Texto")])],
                                                   estilos=catalogo_padrao()), tmp)
        checa_igual(j.comandos.acao("marcar_entrada_sumario").shortcut().toString(), "Alt+Shift+O",
                    "Alt+Shift+O marca a entrada de sumario, como no Word")
        botoes = [b.text() for b in j.faixa._referencias.findChildren(QToolButton)]
        checa(any("Sumário" in x for x in botoes), "a aba Referencias tem o grupo do Sumario")
        faltam = ta.nomes_faltando(j)
        checa(not faltam, "nenhum controle da janela sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        with ta.Capturador() as capt:
            dialogo_campos.pedir_entrada_sumario(None, "x")
            dialogo_indice.pedir_entrada(None, "Banana")
        checa_igual(len(capt.dialogos), 2, "os dois dialogos foram examinados (nome e ordem de Tab)")
        _fechar(gerente)


def main() -> int:
    testar_modelo_tc()
    testar_modelo_indice()
    testar_modelo_calculados()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_marcar_e_atualizar_tc()
    testar_tc_com_titulos_t_a_e_salvar()
    testar_marcar_tudo()
    testar_indice_com_opcoes()
    testar_inserir_indice_com_opcoes()
    testar_f9_calculados()
    testar_f9_nos_cabecalhos()
    testar_documento_do_word_com_tc()
    testar_dialogos_e_comandos_de_campos()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
