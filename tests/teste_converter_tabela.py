"""Converter texto em tabela e tabela em texto (0.1.48).

- texto em tabela: por tabulacao, ponto e virgula, virgula e paragrafo (com o numero de colunas); o texto
  de fora fica, o formato dos runs e do paragrafo vai para a celula, campo inteiro vai junto, a tabela
  no fim do documento, antes de outra tabela e seguida de texto; recusas com motivo (ja' na tabela, sem
  selecao, campo partido ao meio, limite de celulas, controle de alteracoes);
- tabela em texto: os quatro separadores, celula de varios paragrafos, celula mesclada, formato
  de volta; recusa a tabela com outra dentro, a selecao de so' algumas linhas e o controle ligado;
- ida e volta (texto -> tabela -> texto) devolve o texto de antes, num sorteio;
- um passo de desfazer cada um, o arquivo volta igual (c14n) e passa no validador de ordem, e a janela
  (dialogos trocados por registros).
"""

from __future__ import annotations

import random

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao
import fixtures_docx as fx

QT = preparar_qt()

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo.documento import (Campo, Celula, Documento, Linha, MarcaCampo, Paragrafo,  # noqa: E402
                                      Run, Tabela, normalizar)
from teste_classificar import _montar, _selecionar_blocos, _tabela_de, _textos_dos_blocos  # noqa: E402


def _p(texto: str, **kw) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)] if texto else [], **kw)


def _tabelas(qdoc) -> list:
    return [f for f in qdoc.rootFrame().childFrames() if hasattr(f, "cellAt")]


def _celulas(tabela) -> list[list[str]]:
    from editdoc.edicao.classificar import _texto_da_celula
    return [[_texto_da_celula(tabela.cellAt(r, c)) for c in range(tabela.columns())]
            for r in range(tabela.rows())]


def _confere_arquivo(qdoc, rotulo: str):
    from lxml import etree

    from editdoc.ponte_qt import de_qt
    doc = de_qt.extrair(qdoc)
    dados = fx.bytes_de(doc)
    lido, _a = ler(dados)
    partes = fx.partes_de(dados)
    checa(normalizar(doc).paragrafos == normalizar(lido).paragrafos, f"{rotulo}: o arquivo volta igual ao da tela")
    checa_igual(ordem.validar(partes), [], f"{rotulo}: o validador de ordem nao acusa nada")
    p2 = fx.partes_de(fx.bytes_de(lido))
    checa(etree.tostring(etree.fromstring(partes["word/document.xml"]), method="c14n")
          == etree.tostring(etree.fromstring(p2["word/document.xml"]), method="c14n"),
          f"{rotulo}: salvar, reabrir e salvar de novo da' o mesmo document.xml (c14n)")
    return doc


def testar_texto_em_tabela() -> None:
    secao("texto em tabela: separadores, formato, campos, vizinhos e recusas")
    from PySide6.QtGui import QTextCursor

    from editdoc.edicao import converter_tabela as ct
    from editdoc.ponte_qt import de_qt

    qdoc, ed = _montar([_p("Antes"),
                        Paragrafo(runs=[Run("Ana", negrito=True), Run("\t10")], alinhamento="centro"),
                        _p("Bia\t9"), _p("Caio\t"), _p("Depois")])
    _selecionar_blocos(ed, qdoc, 1, 3)
    checa_igual(ct.separador_provavel(ed), ("tabulacao", 2), "a selecao tem tabulacao: o dialogo oferece ela e 2 colunas")
    qdoc2, ed2 = _montar([_p("a\tb"), _p("c\td\te\tf"), _p("g")])
    _selecionar_blocos(ed2, qdoc2, 0, 2)
    checa_igual(ct.separador_provavel(ed2), ("tabulacao", 4), "colunas = a linha mais larga (3 tabulacoes + 1)")
    qdoc2, ed2 = _montar([_p("a;b"), _p("c;d;e"), _p("f;g")])
    _selecionar_blocos(ed2, qdoc2, 0, 2)
    checa_igual(ct.separador_provavel(ed2), ("ponto_e_virgula", 3), "ponto e virgula em todo paragrafo cheio: 3 colunas")
    checa_igual(ct.problema_de_texto_em_tabela(ed, "tabulacao"), None, "pode converter")
    checa_igual(ct.texto_em_tabela(ed, "tabulacao"), None, "por tabulacao")
    tabs = _tabelas(qdoc)
    checa_igual(len(tabs), 1, "uma tabela nova")
    checa_igual(_celulas(tabs[0]), [["Ana", "10"], ["Bia", "9"], ["Caio", ""]], "3 linhas, 2 colunas")
    m = de_qt.extrair(qdoc).paragrafos
    checa_igual([type(x).__name__ for x in m], ["Paragrafo", "Tabela", "Paragrafo"],
                "no modelo: o texto de antes, a tabela e o de depois (sem paragrafo vazio sobrando)")
    checa_igual((m[0].runs[0].texto, m[2].runs[0].texto), ("Antes", "Depois"), "o texto de fora ficou")
    cel = m[1].linhas[0].celulas[0].blocos[0]
    checa(cel.runs[0].negrito and cel.alinhamento == "centro", "o negrito e o alinhamento do paragrafo foram para a celula")
    checa(tabs[0].format().columnWidthConstraints() and len(tabs[0].format().columnWidthConstraints()) == 2,
          "colunas iguais (a grade)")
    _confere_arquivo(qdoc, "texto em tabela")
    # o cursor vai para a primeira celula
    checa(ed.textCursor().currentTable() is not None, "o cursor ficou na tabela")

    for nome, sep, texto, esperado in (
            ("ponto e virgula", "ponto_e_virgula", ["a;b;c", "d;e;f"], [["a", "b", "c"], ["d", "e", "f"]]),
            ("virgula", "virgula", ["a,b", "c,d,e"], [["a", "b", ""], ["c", "d", "e"]]),
            ("tabulacao e linhas de larguras diferentes", "tabulacao", ["a\tb\tc", "", "d"],
             [["a", "b", "c"], ["", "", ""], ["d", "", ""]])):
        qdoc, ed = _montar([_p(t) for t in texto] + [_p("fim")])
        _selecionar_blocos(ed, qdoc, 0, len(texto) - 1)
        checa_igual(ct.texto_em_tabela(ed, sep), None, f"{nome}: converte")
        checa_igual(_celulas(_tabelas(qdoc)[0]), esperado, f"{nome}: as celulas")
        checa_igual(_textos_dos_blocos(qdoc)[-1], "fim", f"{nome}: o paragrafo seguinte esta' la'")
    # paragrafo: cada paragrafo e' uma celula, 3 colunas, enche linha por linha
    qdoc, ed = _montar([_p(x) for x in "abcdefg"])
    _selecionar_blocos(ed, qdoc, 0, 6)
    checa_igual(ct.separador_provavel(ed), ("paragrafo", 2), "sem separador na selecao: cada paragrafo e' uma celula")
    checa_igual(ct.texto_em_tabela(ed, "paragrafo", 3), None, "paragrafos em 3 colunas")
    checa_igual(_celulas(_tabelas(qdoc)[0]), [["a", "b", "c"], ["d", "e", "f"], ["g", "", ""]],
                "enche linha por linha; a ultima fica incompleta")

    # no fim do documento: o paragrafo final continua depois da tabela
    qdoc, ed = _montar([_p("a\tb"), _p("c\td")])
    _selecionar_blocos(ed, qdoc, 0, 1)
    checa_igual(ct.texto_em_tabela(ed, "tabulacao"), None, "selecao ate' o fim do documento")
    m = de_qt.extrair(qdoc).paragrafos
    checa(type(m[-1]).__name__ == "Paragrafo" and type(m[0]).__name__ == "Tabela",
          f"a tabela e' seguida de um paragrafo ({[type(x).__name__ for x in m]})")
    _confere_arquivo(qdoc, "tabela no fim")
    # a selecao que termina no comeco do paragrafo seguinte nao o leva
    qdoc, ed = _montar([_p("a\tb"), _p("c\td"), _p("e\tf")])
    cur = QTextCursor(qdoc.findBlockByNumber(0))
    cur.setPosition(qdoc.findBlockByNumber(2).position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    ct.texto_em_tabela(ed, "tabulacao")
    checa_igual(_celulas(_tabelas(qdoc)[0]), [["a", "b"], ["c", "d"]], "terminar no comeco do seguinte: ele nao entra")
    checa_igual(_textos_dos_blocos(qdoc)[-1], "e\tf", "e continua como paragrafo")
    # uma tabela logo depois: o paragrafo entre as duas fica (senao elas se fundem no arquivo)
    qdoc, ed = _montar([_p("a\tb"), _tabela_de([["x"]])])
    _selecionar_blocos(ed, qdoc, 0, 0)
    checa_igual(ct.texto_em_tabela(ed, "tabulacao"), None, "uma linha so', seguida de outra tabela")
    m = de_qt.extrair(qdoc).paragrafos
    checa_igual([type(x).__name__ for x in m][:3], ["Tabela", "Paragrafo", "Tabela"],
                "um paragrafo separa as duas tabelas")
    _confere_arquivo(qdoc, "duas tabelas")

    # campo inteiro dentro do texto vai junto; campo partido recusa
    campo = Campo(codigo=(" DATE ",))
    qdoc, ed = _montar([Paragrafo(runs=[Run("a\t"), Run(marca=MarcaCampo("inicio", campo)), Run("hoje"),
                                        Run(marca=MarcaCampo("fim"))])])
    _selecionar_blocos(ed, qdoc, 0, 0)
    checa_igual(ct.texto_em_tabela(ed, "tabulacao"), None, "campo inteiro numa celula: converte")
    mt = de_qt.extrair(qdoc).paragrafos[0]
    checa(mt.linhas[0].celulas[1].blocos[0].runs[0].marca is not None, "a marca do campo foi para a celula")
    _confere_arquivo(qdoc, "campo na celula")
    qdoc, ed = _montar([Paragrafo(runs=[Run("a"), Run(marca=MarcaCampo("inicio", Campo(codigo=(" X ",)))),
                                        Run("1\t2"), Run(marca=MarcaCampo("fim"))])])
    _selecionar_blocos(ed, qdoc, 0, 0)
    antes = qdoc.toPlainText()
    motivo = ct.texto_em_tabela(ed, "tabulacao")
    checa(motivo is not None and "partiria" in motivo, f"a tabulacao dentro do campo o partiria: recusa ({motivo})")
    checa_igual(qdoc.toPlainText(), antes, "a recusa nao mexeu em nada")
    checa_igual(ct.problema_de_texto_em_tabela(ed, "paragrafo", 1), None, "como paragrafo o campo cabe inteiro")

    # recusas
    qdoc, ed = _montar([_p("a"), _p("b")])
    ed.setTextCursor(QTextCursor(qdoc))
    checa("Selecione" in (ct.texto_em_tabela(ed, "tabulacao") or ""), "sem selecao: recusa")
    _selecionar_blocos(ed, qdoc, 0, 1)
    checa("Escolha" in (ct.texto_em_tabela(ed, "xyz") or ""), "separador desconhecido: recusa")
    checa("1 a" in (ct.texto_em_tabela(ed, "paragrafo", 0) or ""), "zero colunas: recusa")
    checa("1 a 63" in (ct.texto_em_tabela(ed, "paragrafo", 64) or ""), "colunas demais: recusa")
    qdoc, ed = _montar([_tabela_de([["x", "y"], ["z", "w"]])])
    tab = _tabelas(qdoc)[0]
    cur = tab.cellAt(0, 0).firstCursorPosition()
    cur.setPosition(tab.cellAt(0, 0).lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    checa("já está em uma tabela" in (ct.texto_em_tabela(ed, "tabulacao") or ""), "texto de uma tabela: recusa")
    qdoc, ed = _montar([_p("\t".join("c%d" % i for i in range(63)))] + [_p("x")] * 100)
    _selecionar_blocos(ed, qdoc, 0, 100)
    checa("limite" in (ct.texto_em_tabela(ed, "tabulacao") or ""), "mais de 5000 celulas: recusa com o limite")
    from editdoc.edicao import tabelas
    qdoc, ed = _montar([_p("a\tb"), _p("c\td")])
    _selecionar_blocos(ed, qdoc, 0, 1)
    original = tabelas._controle
    try:
        tabelas._controle = lambda editor: True
        checa("controle de alterações" in (ct.texto_em_tabela(ed, "tabulacao") or ""), "controle ligado: recusa")
    finally:
        tabelas._controle = original
    checa_igual(len(_tabelas(qdoc)), 0, "nenhuma recusa deixou tabela")


def testar_tabela_em_texto() -> None:
    secao("tabela em texto: separadores, varios paragrafos, mesclada, formato, recusas")
    from PySide6.QtGui import QTextCursor

    from editdoc.edicao import converter_tabela as ct
    from editdoc.edicao import tabelas
    from editdoc.ponte_qt import de_qt

    def doc_base():
        modelo = Tabela(colunas_tw=[2000, 2000, 2000], layout_fixo=True, linhas=[
            Linha(celulas=[Celula(blocos=[Paragrafo(runs=[Run("Nome", negrito=True)], alinhamento="centro")]),
                           Celula(blocos=[_p("Valor")]), Celula(blocos=[_p("Obs")])]),
            Linha(celulas=[Celula(blocos=[_p("Ana")]), Celula(blocos=[_p("10")]),
                           Celula(blocos=[_p("linha 1"), Paragrafo(runs=[Run("linha 2", italico=True)])])]),
            Linha(celulas=[Celula(blocos=[_p("Bia")]), Celula(blocos=[_p("")]), Celula(blocos=[_p("x")])])])
        qdoc, ed = _montar([_p("Antes"), modelo, _p("Depois")])
        tab = _tabelas(qdoc)[0]
        ed.setTextCursor(tab.cellAt(1, 1).firstCursorPosition())
        return qdoc, ed

    qdoc, ed = doc_base()
    checa_igual(ct.problema_de_tabela_em_texto(ed, "tabulacao"), None, "tabela comum: pode")
    checa_igual(ct.tabela_em_texto(ed, "tabulacao"), None, "por tabulacao")
    checa_igual(_textos_dos_blocos(qdoc), ["Antes", "Nome\tValor\tObs", "Ana\t10\tlinha 1", "linha 2",
                                           "Bia\t\tx", "Depois"],
                "uma linha por paragrafo; a celula de dois paragrafos continua em dois")
    checa_igual(len(_tabelas(qdoc)), 0, "a tabela saiu")
    m = de_qt.extrair(qdoc).paragrafos
    checa(m[1].runs[0].negrito and m[1].alinhamento == "centro",
          "o negrito e o alinhamento da primeira celula foram para o paragrafo da linha")
    checa(m[3].runs[0].italico, "o italico do segundo paragrafo da celula ficou")
    checa_igual([x.runs[0].texto for x in (m[0], m[-1])], ["Antes", "Depois"], "o texto de fora ficou")
    _confere_arquivo(qdoc, "tabela em texto")

    for nome, sep, linha1 in (("ponto e virgula", "ponto_e_virgula", "Nome;Valor;Obs"),
                              ("virgula", "virgula", "Nome,Valor,Obs")):
        qdoc, ed = doc_base()
        ct.tabela_em_texto(ed, sep)
        checa_igual(_textos_dos_blocos(qdoc)[1], linha1, f"{nome}: a primeira linha")
    qdoc, ed = doc_base()
    checa_igual(ct.tabela_em_texto(ed, "paragrafo"), None, "paragrafo: cada celula e' um paragrafo")
    checa_igual(_textos_dos_blocos(qdoc), ["Antes", "Nome", "Valor", "Obs", "Ana", "10", "linha 1", "linha 2", "Bia", "",
                                           "x", "Depois"], "uma celula por paragrafo (a vazia tambem)")
    # selecao de todas as linhas serve; a de algumas, nao
    qdoc, ed = doc_base()
    tab = _tabelas(qdoc)[0]
    cur = tab.cellAt(0, 0).firstCursorPosition()
    cur.setPosition(tab.cellAt(2, 2).lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    checa_igual(ct.problema_de_tabela_em_texto(ed, "tabulacao"), None, "todas as linhas selecionadas: pode")
    cur = tab.cellAt(0, 0).firstCursorPosition()
    cur.setPosition(tab.cellAt(1, 2).lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    checa("tabela inteira" in (ct.tabela_em_texto(ed, "tabulacao") or ""), "so' algumas linhas: recusa")
    checa_igual(len(_tabelas(qdoc)), 1, "a recusa deixou a tabela")
    # celula mesclada entra uma vez
    qdoc, ed = _montar([_tabela_de([["a", "b", "c"], ["d", "e", "f"]])])
    tab = _tabelas(qdoc)[0]
    cur = tab.cellAt(0, 0).firstCursorPosition()
    cur.setPosition(tab.cellAt(0, 1).lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    tabelas.mesclar_celulas(ed)
    ed.setTextCursor(tab.cellAt(1, 0).firstCursorPosition())
    checa_igual(ct.tabela_em_texto(ed, "tabulacao"), None, "tabela com celula mesclada")
    linhas = [t for t in _textos_dos_blocos(qdoc) if t]
    checa(linhas[1] == "d\te\tf" and linhas[0].count("\t") == 1 and linhas[0].endswith("c"),
          f"a mesclada entra uma vez: 2 celulas na primeira linha ({linhas})")
    # tabela dentro de tabela
    interna = _tabela_de([["i"]])
    externa = Tabela(colunas_tw=[4000], layout_fixo=True,
                     linhas=[Linha(celulas=[Celula(blocos=[_p("fora"), interna, _p("")])])])
    qdoc, ed = _montar([externa])
    tab = _tabelas(qdoc)[0]
    ed.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    checa("outra tabela" in (ct.tabela_em_texto(ed, "tabulacao") or ""), "tabela com tabela dentro: recusa")
    qdoc, ed = _montar([_p("so' texto")])
    checa("não está em uma tabela" in (ct.tabela_em_texto(ed, "tabulacao") or ""), "fora de tabela: recusa")
    qdoc, ed = doc_base()
    original = tabelas._controle
    try:
        tabelas._controle = lambda editor: True
        checa("controle de alterações" in (ct.tabela_em_texto(ed, "tabulacao") or ""), "controle ligado: recusa")
    finally:
        tabelas._controle = original
    checa_igual(len(_tabelas(qdoc)), 1, "a recusa deixou a tabela")
    # tabela no inicio e no fim do documento
    qdoc, ed = _montar([_tabela_de([["a", "b"], ["c", "d"]])])
    tab = _tabelas(qdoc)[0]
    ed.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
    checa_igual(ct.tabela_em_texto(ed, "tabulacao"), None, "tabela sozinha no documento")
    checa_igual([t for t in _textos_dos_blocos(qdoc) if t], ["a\tb", "c\td"], "as linhas")
    _confere_arquivo(qdoc, "tabela sozinha em texto")


def testar_ida_e_volta() -> None:
    secao("ida e volta: texto -> tabela -> texto devolve o de antes (sorteio)")
    from editdoc.edicao import converter_tabela as ct
    rng = random.Random(8)
    palavras = ["Ana", "Bia", "10", "9.5", "x y", "Édson", "", "z"]
    defeitos, feitos = [], 0
    for caso in range(40):
        n_l, n_c = rng.randint(1, 6), rng.randint(1, 4)
        sep, ch = rng.choice([("tabulacao", "\t"), ("ponto_e_virgula", ";"), ("virgula", ",")])
        textos = [ch.join(rng.choice(palavras) for _ in range(n_c)) for _ in range(n_l)]
        if not textos[-1]:
            textos[-1] = "fim"  # a selecao que termina num paragrafo vazio nao o leva (ver _blocos_da_selecao)
        qdoc, ed = _montar([_p("antes")] + [_p(t) for t in textos] + [_p("depois")])
        _selecionar_blocos(ed, qdoc, 1, n_l)
        motivo = ct.texto_em_tabela(ed, sep)
        if motivo is not None:
            defeitos.append(f"caso {caso}: ida recusada ({motivo})")
            continue
        tabs = _tabelas(qdoc)
        if len(tabs) != 1 or (tabs[0].rows(), tabs[0].columns()) != (n_l, n_c):
            defeitos.append(f"caso {caso}: tabela de {tabs[0].rows()}x{tabs[0].columns()} em vez de {n_l}x{n_c}")
            continue
        ed.setTextCursor(tabs[0].cellAt(0, 0).firstCursorPosition())
        motivo = ct.tabela_em_texto(ed, sep)
        if motivo is not None:
            defeitos.append(f"caso {caso}: volta recusada ({motivo})")
            continue
        feitos += 1
        obtido = [t for t in _textos_dos_blocos(qdoc)]
        previsto = ["antes"] + textos + ["depois"]
        # o paragrafo vazio estrutural, se sobrar, nao conta
        if [t for t in obtido if t or t in previsto] != previsto and obtido != previsto:
            defeitos.append(f"caso {caso}: {obtido} != {previsto}")
        elif caso % 8 == 0:
            from editdoc.ponte_qt import de_qt
            doc = de_qt.extrair(qdoc)
            lido, _a = ler(fx.bytes_de(doc))
            if normalizar(doc).paragrafos != normalizar(lido).paragrafos:
                defeitos.append(f"caso {caso}: o arquivo nao volta igual")
    for d in defeitos[:5]:
        checa(False, d)
    checa(not defeitos, f"{feitos} ida e volta sorteadas devolvem o texto de antes")
    checa(feitos >= 35, f"o sorteio exercitou pelo menos 35 casos ({feitos})")
    # contraprova: a volta com outro separador NAO devolve o de antes (a verificacao pode falhar)
    qdoc, ed = _montar([_p("a\tb"), _p("c\td")])
    _selecionar_blocos(ed, qdoc, 0, 1)
    ct.texto_em_tabela(ed, "tabulacao")
    ed.setTextCursor(_tabelas(qdoc)[0].cellAt(0, 0).firstCursorPosition())
    ct.tabela_em_texto(ed, "virgula")
    checa([t for t in _textos_dos_blocos(qdoc) if t][:2] != ["a\tb", "c\td"],
          "contraprova: com outro separador o texto de antes nao volta")


def testar_janela() -> None:
    secao("janela: comandos, dialogos trocados por registros, um Ctrl+Z, tecla e aviso")
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QTextCursor
    from PySide6.QtTest import QTest

    from editdoc import configuracao
    from editdoc.interface import dialogos_modais
    from editdoc.interface.dialogo_dados_tabela import DialogoTabelaEmTexto, DialogoTextoEmTabela
    from editdoc.interface.janela_principal import JanelaPrincipal

    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1100, 800)
    janela.show()
    drenar_eventos()
    painel = janela.painel
    c = janela.comandos
    painel.setPlainText("a\t1\nb\t2\nc\t3")
    painel.document().setModified(False)
    cur = QTextCursor(painel.document())
    cur.select(QTextCursor.SelectionType.Document)
    painel.setTextCursor(cur)
    pedidos = []
    original = dialogos_modais.pedir_texto_em_tabela
    try:
        dialogos_modais.pedir_texto_em_tabela = lambda pai, sep, col: (pedidos.append((sep, col)) or ("tabulacao", 2))
        c.acao("converter_texto_em_tabela").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_texto_em_tabela = original
    checa_igual(pedidos, [("tabulacao", 2)], "o dialogo abre com a tabulacao e 2 colunas, lidas da selecao")
    tabs = _tabelas(painel.documento_corpo())
    checa(len(tabs) == 1 and _celulas(tabs[0]) == [["a", "1"], ["b", "2"], ["c", "3"]], "o comando converteu")
    QTest.keyClick(painel, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    drenar_eventos(2)
    checa_igual(len(_tabelas(painel.documento_corpo())), 0, "um Ctrl+Z desfaz a conversao inteira")
    checa_igual(painel.toPlainText(), "a\t1\nb\t2\nc\t3", "e o texto volta como era")
    QTest.keyClick(painel, Qt.Key.Key_Y, Qt.KeyboardModifier.ControlModifier)
    drenar_eventos(2)
    tab = _tabelas(painel.documento_corpo())[0]
    checa_igual(_celulas(tab), [["a", "1"], ["b", "2"], ["c", "3"]], "Ctrl+Y refaz")

    # tabela em texto pelo comando, na aba Layout da Tabela
    painel.setTextCursor(tab.cellAt(1, 0).firstCursorPosition())
    drenar_eventos(2)
    checa(c.acao("converter_tabela_em_texto").isEnabled(), "na tabela, Converter em texto fica habilitado")
    original = dialogos_modais.pedir_tabela_em_texto
    try:
        dialogos_modais.pedir_tabela_em_texto = lambda pai: "ponto_e_virgula"
        c.acao("converter_tabela_em_texto").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_tabela_em_texto = original
    checa_igual([t for t in painel.toPlainText().split("\n") if t], ["a;1", "b;2", "c;3"], "converteu em texto")
    checa_igual(len(_tabelas(painel.documento_corpo())), 0, "sem tabela")
    painel.undo()
    checa_igual(len(_tabelas(painel.documento_corpo())), 1, "um Ctrl+Z traz a tabela de volta")
    tab = _tabelas(painel.documento_corpo())[0]
    # a recusa vira aviso
    avisos = []
    original_aviso = dialogos_modais.avisar
    original_t = dialogos_modais.pedir_tabela_em_texto
    try:
        from editdoc.edicao import tabelas
        original_ctl = tabelas._controle
        tabelas._controle = lambda editor: True
        painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        drenar_eventos(2)
        dialogos_modais.avisar = lambda pai, titulo, texto: avisos.append((titulo, texto))
        dialogos_modais.pedir_tabela_em_texto = lambda pai: "tabulacao"
        painel.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        c.acao("converter_tabela_em_texto").trigger()
        drenar_eventos()
    finally:
        tabelas._controle = original_ctl
        dialogos_modais.avisar = original_aviso
        dialogos_modais.pedir_tabela_em_texto = original_t
    checa(len(avisos) == 1 and avisos[0][0] == "Converter em texto" and "controle" in avisos[0][1],
          f"a recusa vira aviso com o motivo ({avisos})")

    # dialogos
    d = DialogoTextoEmTabela(None, "paragrafo", 3)
    checa_igual(d.escolha(), ("paragrafo", 3), "texto em tabela: paragrafo e 3 colunas")
    checa(d.colunas.isEnabled(), "as colunas so' valem com paragrafo")
    d.separador.setCurrentIndex(d.separador.findData("virgula"))
    checa(not d.colunas.isEnabled() and d.escolha()[0] == "virgula", "com virgula, as colunas vem do texto")
    checa_igual(DialogoTabelaEmTexto(None).escolha(), "tabulacao", "tabela em texto: tabulacao por padrao")


def main() -> int:
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_texto_em_tabela()
    testar_tabela_em_texto()
    testar_ida_e_volta()
    testar_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
