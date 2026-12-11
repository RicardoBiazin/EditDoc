"""Formulas de tabela (0.1.48): o campo `=` do Word, com o avaliador proprio e o F9 de sempre.

- o avaliador puro (`modelo/formulas_tabela.py`): SUM, AVERAGE, MIN, MAX, COUNT, PRODUCT com ABOVE, LEFT,
  celulas e faixas, as quatro contas e `^`, o numero no quadro `\\# "0,00"` com virgula decimal, e os
  erros do Word como texto (`!Erro de sintaxe`, `!Divisão por zero`, `!Referência de célula inválida`)
  em vez de excecao; o que o EditDoc nao calcula devolve None e o campo fica como veio;
- o fuzz: mil e quinhentas entradas torcidas (parenteses sem fim, aninhamento enorme, lixo, numeros
  gigantes) nunca levantam e nunca demoram; e um oraculo de expressoes sorteadas, calculado em Python
  por outro caminho (arvore), tem de bater com o parser;
- no documento: inserir pelo comando, o campo `fldChar`/`instrText` no .docx com o resultado em cache,
  a ida e volta (c14n), o validador de ordem, o F9 (tecla) que recalcula e um Ctrl+Z que desfaz, editar
  a formula do cursor, formula do Word que o EditDoc nao entende fica como veio, e as recusas.
"""

from __future__ import annotations

import random
import re
import time

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular, resumir,
                       secao)

QT = preparar_qt()

from editdoc.modelo import formulas_tabela as mf  # noqa: E402
from editdoc.modelo.documento import (Campo, Celula, Documento, Linha, MarcaCampo, Paragrafo,  # noqa: E402
                                      Run, Tabela)

GRADE = mf.Grade([
    ["Item", "Qtd", "Preço", "Total"],
    ["Caneta", "2", "1,50", ""],
    ["Lápis", "3", "R$ 2,00", ""],
    ["Caderno", "1", "12,90", ""],
    ["", "", "", ""],
    ["Soma", "", "", ""],
    ["Mesclada", None, "5", "(3)"],
])


def _av(instrucao: str, r: int, c: int):
    return mf.avaliar(instrucao, GRADE, r, c)


# -- avaliador puro ---------------------------------------------------------------------------

def testar_avaliador() -> None:
    secao("avaliador: funcoes, posicoes, contas, quadros e os erros do Word")
    casos = [
        # (instrucao, linha, coluna, esperado)
        ("= SUM(ABOVE)", 4, 1, "6"),
        ("=SUM(ABOVE)", 4, 1, "6"),  # sem espaco depois do =
        ("= SUM(LEFT)", 3, 3, "13,9"),
        ("= SUM(ABOVE) \\# \"0,00\"", 4, 2, "16,40"),
        ("= SUM(ABOVE) \\# \"#.##0,00\"", 4, 2, "16,40"),
        ("= SUM(ABOVE)", 5, 1, "0"),  # a linha vazia logo acima encerra a soma
        ("= SUM(LEFT)", 1, 3, "3,5"),
        ("= SUM(RIGHT)", 1, 1, "1,5"),
        ("= SUM(BELOW)", 0, 1, "6"),
        ("= AVERAGE(ABOVE)", 4, 1, "2"),
        ("= MIN(ABOVE)", 4, 2, "1,5"),
        ("= MAX(ABOVE)", 4, 2, "12,9"),
        ("= COUNT(ABOVE)", 4, 2, "3"),
        ("= PRODUCT(ABOVE)", 4, 1, "6"),
        ("= SUM(B2:B4)", 5, 3, "6"),
        ("= SUM(B2:C4)", 5, 3, "22,4"),
        ("= B2*C2", 1, 3, "3"),
        ("= B2*C2+B3*C3", 3, 3, "9"),
        ("= (B2+B3)*2", 5, 3, "10"),
        ("= C4/B4", 5, 3, "12,9"),
        ("= 2^10", 5, 3, "1024"),
        ("= 2^3^2", 5, 3, "512"),
        ("= -2^2", 5, 3, "-4"),
        ("= 10-4-3", 5, 3, "3"),
        ("= 7/2", 5, 3, "3,5"),
        ("= 10%", 5, 3, "0,1"),
        ("= 1,5+1,5", 5, 3, "3"),
        ("= SUM(B2;B3)", 5, 3, "5"),
        ("= SUM(B2,B3)", 5, 3, "5"),
        ("= SUM(1;2;3)", 5, 3, "6"),
        ("= SUM(ABOVE;LEFT)", 5, 1, "0"),
        ("= SUM(B2:B4)/COUNT(B2:B4)", 5, 3, "2"),
        ("= ABS(-4)", 5, 3, "4"),
        ("= INT(3,7)", 5, 3, "3"),
        ("= SIGN(-9)", 5, 3, "-1"),
        ("= MOD(7;3)", 5, 3, "1"),
        ("= ROUND(2,345;2)", 5, 3, "2,35"),
        ("= ROUND(1234;-2)", 5, 3, "1200"),
        ("= IF(B2>1;10;20)", 5, 3, "10"),
        ("= B2=2", 5, 3, "1"),
        ("= B2<>2", 5, 3, "0"),
        ("= A2", 5, 3, "0"),  # celula de texto vale 0 numa conta
        ("= SUM(A2:A4)", 5, 3, "0"),
        ("= 1/3", 5, 3, "0,3333333333"),
        ("= 0,1+0,2", 5, 3, "0,3"),  # sem ruido de ponto flutuante
        # o numero da celula mesclada (None) e celulas com parentese e moeda
        ("= SUM(LEFT)", 6, 3, "5"),
        ("= C7*2", 5, 3, "10"),
        # quadros
        ("= 1234,5 \\# \"0\"", 5, 3, "1235"),
        ("= 1234,5 \\# \"0,00\"", 5, 3, "1234,50"),
        ("= 1234,5 \\# \"#.##0,00\"", 5, 3, "1.234,50"),
        ("= 1234567,891 \\# \"#.##0,00\"", 5, 3, "1.234.567,89"),
        ("= 0,5 \\# \"0,00\"", 5, 3, "0,50"),
        ("= 5 \\# \"000\"", 5, 3, "005"),
        ("= 0,456 \\# \"0%\"", 5, 3, "0%"),
        ("= 45,6 \\# \"0,0%\"", 5, 3, "45,6%"),
        ("= 1234,5 \\# \"R$ #.##0,00\"", 5, 3, "R$ 1.234,50"),
        ("= -1234,5 \\# \"R$ #.##0,00\"", 5, 3, "-R$ 1.234,50"),
        ("= -5 \\# \"R$ #.##0,00;(R$ #.##0,00)\"", 5, 3, "(R$ 5,00)"),
        ("= 5 \\# \"R$ #.##0,00;(R$ #.##0,00)\"", 5, 3, "R$ 5,00"),
        ("= 0 \\# \"0,00;-0,00;'zero'\"", 5, 3, "zero"),
        ("= 2,675 \\# \"0,00\"", 5, 3, "2,68"),  # arredonda para cima na metade, sem ruido binario
        ("= -0,001 \\# \"0,00\"", 5, 3, "0,00"),  # arredondou para zero: sem sinal
        ("= 7 \\# \"0 'itens'\"", 5, 3, "7 itens"),
        ("= 7 \\# \"texto fixo\"", 5, 3, "texto fixo"),
        ("= SUM(ABOVE) \\* MERGEFORMAT", 4, 1, "6"),
        ("= SUM(ABOVE) \\# \"0,0\" \\* CHARFORMAT", 4, 1, "6,0"),
        # erros do Word, como texto
        ("= 1/0", 5, 3, "!Divisão por zero"),
        ("= B2/(B2-2)", 5, 3, "!Divisão por zero"),
        ("= AVERAGE(A5:D5)", 5, 3, "!Divisão por zero"),
        ("= MOD(5;0)", 5, 3, "!Divisão por zero"),
        ("= 0^-1", 5, 3, "!Divisão por zero"),
        ("= SUM(", 5, 3, "!Erro de sintaxe"),
        ("= SUM(1;", 5, 3, "!Erro de sintaxe"),
        ("= 1+", 5, 3, "!Erro de sintaxe"),
        ("= +*2", 5, 3, "!Erro de sintaxe"),
        ("= (1+2", 5, 3, "!Erro de sintaxe"),
        ("= 1+2)", 5, 3, "!Erro de sintaxe"),
        ("= 1 2", 5, 3, "!Erro de sintaxe"),
        ("=", 5, 3, "!Erro de sintaxe"),
        ("= ABOVE", 5, 3, "!Erro de sintaxe"),  # a direcao so' vale dentro de funcao
        ("= ABOVE+1", 5, 3, "!Erro de sintaxe"),
        ("= B2:B3", 5, 3, "!Erro de sintaxe"),
        ("= SUM(B2:)", 5, 3, "!Erro de sintaxe"),
        ("= ABS(1;2)", 5, 3, "!Erro de sintaxe"),
        ("= 1 # 2", 5, 3, "!Erro de sintaxe"),
        ("= 9^9^9^9", 5, 3, "!Erro de sintaxe"),
        ("= (-8)^0,5", 5, 3, "!Erro de sintaxe"),
        ("= 99999999999*99999999999", 5, 3, "!Erro de sintaxe"),
        ("= Z9", 5, 3, "!Referência de célula inválida"),
        ("= A99", 5, 3, "!Referência de célula inválida"),
        ("= SUM(A1:Z1)", 5, 3, "!Referência de célula inválida"),
        ("= A0", 5, 3, "!Referência de célula inválida"),
        # o que o EditDoc nao calcula: None, e o campo fica como veio
        ("= Total*2", 5, 3, None),
        ("= FOO(1)", 5, 3, None),
        ("= AND(1;0)", 5, 3, None),
        ("= 1+1 \\x", 5, 3, None),
        ("= 1+1 \\* Upper", 5, 3, None),
        ("= 1+1 \\# ", 5, 3, None),
        ("SUM(ABOVE)", 5, 3, None),  # nao e' formula (sem =)
        (" SUM(ABOVE) ", 5, 3, None),
        ("PAGE", 5, 3, None),
    ]
    falhas = 0
    for instrucao, r, c, esperado in casos:
        obtido = _av(instrucao, r, c)
        if obtido != esperado:
            falhas += 1
        checa_igual(obtido, esperado, f"{instrucao!r} em ({r},{c})")
    checa(falhas == 0, "todos os casos da tabela batem")
    # a formula nao entra na propria soma
    checa_igual(mf.avaliar("= SUM(B2:B4)", GRADE, 2, 1), "3", "a celula da propria formula fica fora da faixa")
    # contraprova: uma conta errada de proposito e' acusada
    checa(_av("= SUM(ABOVE)", 4, 1) != "7", "contraprova: SUM(ABOVE) nao da' 7")
    checa(_av("= 1/0", 5, 3) != "0", "contraprova: dividir por zero nao da' 0")
    # a sugestao do dialogo
    checa_igual(mf.sugerir(GRADE, 4, 1), "=SUM(ABOVE)", "sugestao: numero acima, soma a coluna")
    checa_igual(mf.sugerir(GRADE, 1, 3), "=SUM(LEFT)", "sugestao: nada acima, numero a esquerda, soma a linha")
    # instrucao gravada
    checa_igual(mf.instrucao_da_formula("=SUM(ABOVE)", "0,00"), ' = SUM(ABOVE) \\# "0,00" ',
                "instrucao: com espaco depois do = e o quadro entre aspas")
    checa_igual(mf.instrucao_da_formula("SUM(LEFT)", ""), " = SUM(LEFT) ", "instrucao sem quadro")
    checa_igual(mf.partir_instrucao(' = SUM(ABOVE) \\# "0,00" '), ("SUM(ABOVE)", "0,00"), "partir a instrucao")
    checa(mf.problema_da_formula("") is not None and mf.problema_da_formula("=") is not None,
          "formula vazia: recusa")
    checa(mf.problema_da_formula("=" + "1+" * 400 + "1") is not None, "formula comprida demais: recusa")
    checa(mf.problema_da_formula("=SUM(ABOVE)", "0,00") is None, "formula boa: serve")


def _arvore(rng: random.Random, fundo: int = 0):
    """Expressao sorteada: ('n', valor) ou (op, a, b); o texto sai por `_texto`."""
    if fundo > 3 or rng.random() < 0.3:
        return ("n", rng.choice([0, 1, 2, 3, 5, 10, 0.5, 2.5, 7]))
    return (rng.choice("+-*/"), _arvore(rng, fundo + 1), _arvore(rng, fundo + 1))


def _texto(a) -> str:
    if a[0] == "n":
        v = a[1]
        return str(v).replace(".", ",")
    return f"({_texto(a[1])}{a[0]}{_texto(a[2])})"


def _calcula(a):
    """O valor da arvore, por outro caminho que o parser (recursao direta); None = divisao por zero."""
    if a[0] == "n":
        return float(a[1])
    x, y = _calcula(a[1]), _calcula(a[2])
    if x is None or y is None:
        return None
    if a[0] == "+":
        return x + y
    if a[0] == "-":
        return x - y
    if a[0] == "*":
        return x * y
    return None if y == 0 else x / y


def testar_fuzz() -> None:
    secao("fuzz: nunca levanta, nunca demora; o oraculo de expressoes sorteadas bate")
    rng = random.Random(2026)
    pedacos = ["1", "2,5", "0", "99999999999", "A1", "B2", "C3", "Z99", "SUM", "AVERAGE", "MIN", "(", ")", "(",
               ")", ";", ",", ":", "+", "-", "*", "/", "^", "%", "=", "<", ">", "<>", "ABOVE", "LEFT", "RIGHT",
               "BELOW", "IF", "ROUND", "MOD", "\\#", "\\*", "\"0,00\"", "'x'", " ", "  ", "\\", "\"", "#", "@",
               "é", "\x00", " ", "9" * 30, ".", "e", "E+5", "abc"]
    validas = ["= SUM(ABOVE)", "= SUM(ABOVE) \\# \"0,00\"", "= B2*C2+B3", "= AVERAGE(B2:C4)", "= ROUND(2,345;2)",
               "= IF(B2>1;10;20)", "= (1+2)*3/4^2"]
    t0 = time.perf_counter()
    piores = 0.0
    erros = []
    for i in range(1500):
        modo = rng.randrange(3)
        if modo == 0:
            texto = "=" + "".join(rng.choice(pedacos) for _ in range(rng.randint(0, 25)))
        elif modo == 1:
            base = list(rng.choice(validas))
            for _ in range(rng.randint(1, 4)):  # estraga: apaga, duplica ou troca um caractere
                if not base:
                    break
                k = rng.randrange(len(base))
                acao = rng.randrange(3)
                if acao == 0:
                    del base[k]
                elif acao == 1:
                    base.insert(k, base[k])
                else:
                    base[k] = rng.choice("()+-*/^;:\\\"# 9A")
            texto = "".join(base)
        else:
            texto = "".join(chr(rng.randint(0, 0x2FF)) for _ in range(rng.randint(0, 40)))
        t1 = time.perf_counter()
        try:
            r = mf.avaliar(texto, GRADE, rng.randrange(7), rng.randrange(4))
            if r is not None and not isinstance(r, str):
                erros.append(f"{texto!r}: devolveu {type(r).__name__}")
        except BaseException as exc:  # noqa: BLE001 - o teste quer saber qual foi
            erros.append(f"{texto!r}: levantou {type(exc).__name__}: {exc}")
        piores = max(piores, time.perf_counter() - t1)
    for e in erros[:5]:
        checa(False, e)
    checa(not erros, "1500 entradas torcidas: nenhuma levanta e todas devolvem texto ou None")
    checa(piores < 0.5, f"a pior entrada levou {piores * 1000:.0f} ms (limite 500 ms)")
    # entradas patologicas
    for rotulo, texto in (("parenteses sem fim", "=" + "(" * 5000), ("parenteses demais fechados", "=" + "(" * 300 + "1" + ")" * 300),
                          ("sinais em fila", "=" + "-" * 3000 + "1"), ("chamadas aninhadas", "=" + "SUM(" * 200 + "1" + ")" * 200),
                          ("potencias em fila", "=" + "2^" * 300 + "2"), ("numero gigante", "=" + "9" * 5000),
                          ("faixa enorme", "= SUM(A1:ZZZ99999)"), ("so' espaco", "=" + " " * 1000),
                          ("quadro enorme", "= 1 \\# \"" + "0" * 2000 + "\"")):
        t1 = time.perf_counter()
        try:
            r = mf.avaliar(texto, GRADE, 5, 3)
            ok = r is None or isinstance(r, str)
        except BaseException as exc:  # noqa: BLE001
            ok = False
            r = repr(exc)
        checa(ok and time.perf_counter() - t1 < 0.5, f"{rotulo}: sem excecao e rapido ({str(r)[:30]!r})")
    checa_igual(_av("= " + "(" * 30 + "1" + ")" * 30, 5, 3), "1", "30 parenteses de profundidade ainda calculam")
    checa_igual(_av("= " + "(" * 60 + "1" + ")" * 60, 5, 3), "!Erro de sintaxe", "60 parenteses passam do limite: erro, nao excecao")

    # oraculo: arvores sorteadas
    defeitos = []
    for i in range(400):
        arv = _arvore(rng)
        esperado = _calcula(arv)
        texto = _texto(arv)
        obtido = _av("= " + texto, 5, 3)
        if esperado is None:
            if obtido != "!Divisão por zero":
                defeitos.append(f"{texto}: devia dividir por zero, deu {obtido!r}")
        elif abs(esperado) > 1e15:
            continue
        else:
            quer = mf.formatar_geral(esperado)
            if obtido != quer:
                defeitos.append(f"{texto}: {obtido!r} != {quer!r}")
    for d in defeitos[:5]:
        checa(False, d)
    checa(not defeitos, "400 expressoes sorteadas: o parser e a arvore em Python dao o mesmo resultado")
    # contraprova do oraculo: uma arvore trocada tem de divergir
    arv = ("+", ("n", 1), ("n", 2))
    checa(_calcula(arv) != _calcula(("-", ("n", 1), ("n", 2))), "contraprova: + e - divergem no oraculo")


# -- no documento ------------------------------------------------------------------------------

def _celula(texto: str = "", runs=None) -> Celula:
    return Celula(blocos=[Paragrafo(runs=runs if runs is not None else ([Run(texto)] if texto else []))])


def _campo_na_celula(instrucao: str, resultado: str) -> Celula:
    return _celula(runs=[Run(marca=MarcaCampo("inicio", Campo(codigo=(instrucao,)))), Run(resultado),
                         Run(marca=MarcaCampo("fim"))])


def _documento(total_instrucao=" = SUM(ABOVE) \\# \"0,00\" ", resultado="0,00", extra=None) -> Documento:
    linhas = [Linha(celulas=[_celula("Item"), _celula("Valor")]),
              Linha(celulas=[_celula("a"), _celula("10")]),
              Linha(celulas=[_celula("b"), _celula("2,5")]),
              Linha(celulas=[_celula("Total"), _campo_na_celula(total_instrucao, resultado)])]
    if extra:
        linhas.append(Linha(celulas=[_celula("Obs"), extra]))
    tabela = Tabela(colunas_tw=[3000, 3000], layout_fixo=True, linhas=linhas)
    return Documento(paragrafos=[Paragrafo(runs=[Run("Antes")]), tabela, Paragrafo(runs=[Run("Depois")])])


def _texto_da_celula(tabela, r: int, c: int) -> str:
    from editdoc.edicao.formulas_tabela import _texto_da_celula as t
    return t(tabela.cellAt(r, c))


def _tabela(painel):
    for f in painel.documento_corpo().rootFrame().childFrames():
        if hasattr(f, "cellAt"):
            return f
    return None


def _xml(painel) -> str:
    import fixtures_docx as fx
    from editdoc.ponte_qt import de_qt
    return fx.partes_de(fx.bytes_de(de_qt.extrair(painel.documento_corpo())))["word/document.xml"].decode("utf-8")


def _confere_arquivo(painel, rotulo: str) -> None:
    from lxml import etree

    import fixtures_docx as fx
    from editdoc.formato_docx import ordem
    from editdoc.formato_docx.leitor import ler
    from editdoc.modelo.documento import normalizar
    from editdoc.ponte_qt import de_qt
    doc = de_qt.extrair(painel.documento_corpo())
    dados = fx.bytes_de(doc)
    lido, _a = ler(dados)
    partes = fx.partes_de(dados)
    checa(normalizar(doc).paragrafos == normalizar(lido).paragrafos, f"{rotulo}: o arquivo volta igual ao da tela")
    checa_igual(ordem.validar(partes), [], f"{rotulo}: o validador de ordem nao acusa nada")
    p2 = fx.partes_de(fx.bytes_de(lido))
    checa(etree.tostring(etree.fromstring(partes["word/document.xml"]), method="c14n")
          == etree.tostring(etree.fromstring(p2["word/document.xml"]), method="c14n"),
          f"{rotulo}: salvar, reabrir e salvar de novo da' o mesmo document.xml (c14n)")


def testar_no_documento() -> None:
    secao("no documento: inserir, campo fldChar com resultado em cache, F9, desfazer, editar e recusas")
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QTextCursor
    from PySide6.QtTest import QTest

    from editdoc import configuracao
    from editdoc.edicao import formulas_tabela as ef
    from editdoc.edicao import sumario as es
    from editdoc.formato_docx.escritor import escrever
    from editdoc.interface import dialogos_modais
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        arquivo = tmp / "formulas.docx"
        arquivo.write_bytes(escrever(_documento(extra=_celula(""))))
        j = gerente.abrir(str(arquivo))
        drenar_eventos()
        p = j.painel
        p.setFocus()
        tab = _tabela(p)
        c = j.comandos
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)

        # o campo do arquivo tem a instrucao e o resultado velho; o F9 (a tecla) recalcula
        checa_igual(_texto_da_celula(tab, 3, 1), "0,00", "o arquivo traz o resultado velho (0,00)")
        p.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        QTest.keyClick(p, Qt.Key.Key_F9)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "12,50", "F9: = SUM(ABOVE) \\# \"0,00\" vira 12,50")
        checa(any("campo calculado" in m for m in mensagens), f"o recado do F9 conta o campo calculado ({mensagens})")
        QTest.keyClick(p, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "0,00", "um Ctrl+Z devolve o resultado de antes (F9 e' um passo so')")
        QTest.keyClick(p, Qt.Key.Key_Y, Qt.KeyboardModifier.ControlModifier)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "12,50", "Ctrl+Y refaz")
        # mudar um numero e F9 de novo
        cel = tab.cellAt(1, 1)
        cur = cel.firstCursorPosition()
        cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
        cur.insertText("20")
        QTest.keyClick(p, Qt.Key.Key_F9)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "22,50", "mudou 10 para 20 e F9: 22,50")
        QTest.keyClick(p, Qt.Key.Key_F9)
        drenar_eventos(2)
        checa(mensagens[-1].startswith("Os campos já estavam") or "atualizados" in mensagens[-1],
              f"F9 de novo: nada a atualizar ({mensagens[-1]})")
        xml = _xml(p)
        checa(re.search(r'<w:fldChar w:fldCharType="begin"/>.*?<w:instrText xml:space="preserve"> = SUM\(ABOVE\) \\# "0,00" '
                        r'</w:instrText>.*?<w:fldChar w:fldCharType="separate"/>.*?<w:t>22,50</w:t>.*?'
                        r'<w:fldChar w:fldCharType="end"/>', xml, re.S) is not None,
              "no .docx: begin, instrText (= SUM(ABOVE) \\# \"0,00\"), separate, o resultado em cache e end")
        _confere_arquivo(p, "formula recalculada")

        # inserir pelo comando, numa celula nova
        p.setTextCursor(tab.cellAt(2, 0).firstCursorPosition())
        cel = tab.cellAt(2, 0)
        pedidos = []
        original = dialogos_modais.pedir_formula
        try:
            def falso(pai, formula, quadro, previa):
                pedidos.append((formula, quadro, previa(formula, quadro)))
                return ("=AVERAGE(B2:B3)", "#.##0,00")
            dialogos_modais.pedir_formula = falso
            p.setTextCursor(tab.cellAt(4, 1).firstCursorPosition())  # a celula vazia da ultima linha
            c.acao("formula_tabela").trigger()
            drenar_eventos(2)
        finally:
            dialogos_modais.pedir_formula = original
        checa_igual(len(pedidos), 1, "o comando abre o dialogo da formula")
        checa(pedidos[0][0] == "=SUM(ABOVE)" and pedidos[0][1] == "0,00", f"o dialogo abre com a sugestao ({pedidos[0][:2]})")
        checa_igual(_texto_da_celula(tab, 4, 1), "11,25", "a formula entrou na celula, com o resultado (media de 20 e 2,5)")
        _confere_arquivo(p, "formula inserida")
        antes_undo = _texto_da_celula(tab, 4, 1)
        QTest.keyClick(p, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 4, 1), "", "um Ctrl+Z desfaz a insercao do campo inteiro")
        QTest.keyClick(p, Qt.Key.Key_Y, Qt.KeyboardModifier.ControlModifier)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 4, 1), antes_undo, "e Ctrl+Y refaz")

        # editar a formula do cursor: troca o campo, nao poe outro
        campos_antes = len(es.campos(p.documento_corpo()))
        p.setTextCursor(tab.cellAt(3, 1).firstCursorPosition())
        atual = ef.formula_do_cursor(p)
        checa_igual(atual, ("=SUM(ABOVE)", "0,00"), "o cursor no campo: a formula e o quadro dele")
        checa_igual(ef.inserir(p, "=MAX(ABOVE)", "0"), None, "trocar a formula do campo")
        checa_igual(len(es.campos(p.documento_corpo())), campos_antes, "o campo foi trocado, nao duplicado")
        checa_igual(_texto_da_celula(tab, 3, 1), "20", "MAX(ABOVE) com quadro 0: 20")
        QTest.keyClick(p, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "22,50", "um Ctrl+Z devolve a formula de antes")

        # erros viram o texto do Word, nao excecao nem recusa
        p.setTextCursor(tab.cellAt(3, 1).firstCursorPosition())
        checa_igual(ef.inserir(p, "=B2/0", ""), None, "divisao por zero e' aceita como campo")
        checa_igual(_texto_da_celula(tab, 3, 1), "!Divisão por zero", "e mostra o erro do Word")
        checa_igual(ef.inserir(p, "=SUM(", ""), None, "sintaxe errada tambem")
        checa_igual(_texto_da_celula(tab, 3, 1), "!Erro de sintaxe", "e mostra !Erro de sintaxe")
        # recusas: com motivo, sem mexer
        antes = p.documento_corpo().toPlainText()
        checa("não calcula" in (ef.inserir(p, "=FOO(1)", "") or ""), "funcao desconhecida: recusa")
        checa("Digite" in (ef.inserir(p, "", "") or ""), "formula vazia: recusa")
        checa_igual(p.documento_corpo().toPlainText(), antes, "as recusas nao mexeram no texto")
        p.setTextCursor(QTextCursor(p.documento_corpo()))
        checa("só pode ser inserida" in (ef.inserir(p, "=1+1", "") or ""), "fora de tabela: recusa")
        from editdoc.edicao import tabelas
        original_ctl = tabelas._controle
        try:
            tabelas._controle = lambda editor: True
            p.setTextCursor(tab.cellAt(1, 0).firstCursorPosition())
            checa("controle de alterações" in (ef.inserir(p, "=1+1", "") or ""), "controle de alteracoes ligado: recusa")
        finally:
            tabelas._controle = original_ctl
        for acao in ("formula_tabela",):
            p.setTextCursor(QTextCursor(p.documento_corpo()))
            drenar_eventos(2)
            checa(not c.acao(acao).isEnabled(), f"fora da tabela, {acao} fica desabilitado")
        _fechar(gerente)

        # documento do Word: formula que o EditDoc nao calcula fica como veio no F9
        modelo = _documento(" = Total*2 ", "42", extra=_campo_na_celula(" = SUM(LEFT) \\# \"0,0\" ", "9"))
        arquivo2 = tmp / "word.docx"
        arquivo2.write_bytes(escrever(modelo))
        j = gerente.abrir(str(arquivo2))
        drenar_eventos()
        p = j.painel
        tab = _tabela(p)
        p.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        QTest.keyClick(p, Qt.Key.Key_F9)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "42", "= Total*2 (marcador): o resultado do Word fica como veio")
        checa_igual(_texto_da_celula(tab, 4, 1), "0,0", "a outra formula da mesma tabela calcula: SUM(LEFT) sem numero")
        _fechar(gerente)

        # campo travado (fldLock) e formula fora de tabela ficam como vieram
        trava = Documento(paragrafos=[
            Paragrafo(runs=[Run("x "), Run(marca=MarcaCampo("inicio", Campo(codigo=(" = 1+1 ",)))), Run("9"),
                            Run(marca=MarcaCampo("fim"))]),
            _documento().paragrafos[1]])
        trava.paragrafos[1].linhas[3].celulas[1].blocos[0].runs[0] = Run(marca=MarcaCampo(
            "inicio", Campo(codigo=(" = SUM(ABOVE) ",), travado=True)))
        arquivo3 = tmp / "trava.docx"
        arquivo3.write_bytes(escrever(trava))
        j = gerente.abrir(str(arquivo3))
        drenar_eventos()
        p = j.painel
        tab = _tabela(p)
        p.setTextCursor(tab.cellAt(0, 0).firstCursorPosition())
        QTest.keyClick(p, Qt.Key.Key_F9)
        drenar_eventos(2)
        checa_igual(_texto_da_celula(tab, 3, 1), "0,00", "campo travado (fldLock): o F9 nao mexe")
        checa(p.documento_corpo().toPlainText().split("\n")[0].replace("￼", "").strip() == "x 9",
              "formula fora de tabela: o F9 nao mexe (o Word tambem nao calcula)")
        _fechar(gerente)


def _fechar(gerente) -> None:
    import teste_sumario as ts
    ts._fechar(gerente)


def testar_dialogo() -> None:
    secao("dialogo da formula")
    from editdoc.interface.dialogo_dados_tabela import DialogoFormula
    d = DialogoFormula(None, "=SUM(ABOVE)", "0,00", lambda f, q: f"{f}|{q}")
    checa_igual(d.escolha(), ("=SUM(ABOVE)", "0,00"), "o padrao volta como veio")
    checa_igual(d.resultado.text(), "=SUM(ABOVE)|0,00", "a previa e' pedida na abertura")
    d.formula.setText("=MAX(LEFT)")
    d.quadro.setCurrentIndex(d.quadro.findData(""))
    checa_igual(d.escolha(), ("=MAX(LEFT)", ""), "formula nova, sem formato")
    checa_igual(d.resultado.text(), "=MAX(LEFT)|", "a previa acompanha o que se digita")
    d.quadro.setEditText("0,0 'kg'")
    checa_igual(d.escolha()[1], "0,0 'kg'", "formato digitado a mao")


def main() -> int:
    testar_avaliador()
    testar_fuzz()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_no_documento()
    testar_dialogo()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
