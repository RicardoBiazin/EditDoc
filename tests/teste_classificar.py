"""Classificar (0.1.48): linhas de tabela e paragrafos, ate' tres chaves, texto, numero e data.

- a parte pura (`modelo/classificar.py`): numero, data, campos, ordem de varias chaves comparada com um
  oraculo que classifica em passadas (de outra forma), estabilidade, vazios, e a contraprova do oraculo;
- a ordem do pt-BR (QCollator): acento, cedilha, caixa;
- tabela: a linha anda inteira (formato, altura, fundo), o cabecalho (tblHeader e a primeira linha) fica,
  so' a selecao, tres chaves, data, ida e volta do .docx (c14n) e o validador de ordem, um desfazer;
  recusa com motivo: vMerge, hMerge, controle de alteracoes, revisao pendente, chave inexistente;
- paragrafos: runs e formato andam, campos pela tabulacao e pelo ponto e virgula, lista, uma celula,
  recusa de selecao que atravessa tabela, de nota, de campo partido e de varias coisas, um desfazer;
- o dialogo e a janela (dialogos trocados por registros).
"""

from __future__ import annotations

import random
from functools import cmp_to_key

from ajudantes import checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao
import fixtures_docx as fx

QT = preparar_qt()

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import classificar as mc  # noqa: E402
from editdoc.modelo.classificar import Chave, Opcoes  # noqa: E402
from editdoc.modelo.documento import (Campo, Celula, Documento, Linha, MarcaCampo, Paragrafo,  # noqa: E402
                                      Run, Tabela, normalizar)


# -- ajudantes ------------------------------------------------------------------------------

class _EditorFalso:
    def __init__(self, qdoc) -> None:
        from PySide6.QtGui import QTextCursor
        self._doc = qdoc
        self._cursor = QTextCursor(qdoc)

    def document(self):
        return self._doc

    def textCursor(self):  # noqa: N802
        from PySide6.QtGui import QTextCursor
        return QTextCursor(self._cursor)

    def setTextCursor(self, cursor) -> None:  # noqa: N802
        from PySide6.QtGui import QTextCursor
        self._cursor = QTextCursor(cursor)

    def configuracao_pagina(self):
        from editdoc.modelo.pagina import Pagina
        return Pagina()


def _montar(paragrafos):
    from PySide6.QtGui import QTextDocument

    from editdoc.ponte_qt import para_qt
    qdoc = QTextDocument()
    para_qt.preencher(qdoc, Documento(paragrafos=list(paragrafos)))
    return qdoc, _EditorFalso(qdoc)


def _tabela_de(textos, altura=None, **kw) -> Tabela:
    """`textos[r][c]`; `altura`: r -> twips."""
    colunas = len(textos[0])
    linhas = []
    for r, linha in enumerate(textos):
        lin = Linha(celulas=[Celula(blocos=[Paragrafo(runs=[Run(t)] if t else [])]) for t in linha])
        if altura and r in altura:
            lin.altura_tw = altura[r]
        linhas.append(lin)
    return Tabela(colunas_tw=[2000] * colunas, layout_fixo=True, linhas=linhas)


def _montar_tabela(modelo: Tabela):
    qdoc, ed = _montar([modelo])
    tabela = qdoc.rootFrame().childFrames()[0]
    ed.setTextCursor(tabela.cellAt(0, 0).firstCursorPosition())
    return qdoc, tabela, ed


def _texto(tabela, r: int, c: int) -> str:
    from editdoc.edicao.classificar import _texto_da_celula
    return _texto_da_celula(tabela.cellAt(r, c))


def _coluna(tabela, c: int) -> list[str]:
    return [_texto(tabela, r, c) for r in range(tabela.rows())]


def _selecionar_celulas(ed, tabela, r0, c0, r1, c1) -> None:
    from PySide6.QtGui import QTextCursor
    cur = tabela.cellAt(r0, c0).firstCursorPosition()
    cur.setPosition(tabela.cellAt(r1, c1).lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)


def _selecionar_blocos(ed, qdoc, n0: int, n1: int) -> None:
    from PySide6.QtGui import QTextCursor
    cur = QTextCursor(qdoc.findBlockByNumber(n0))
    fim = qdoc.findBlockByNumber(n1)
    cur.setPosition(fim.position() + len(fim.text()), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)


def _textos_dos_blocos(qdoc) -> list[str]:
    from editdoc.edicao.classificar import _limpo
    saida = []
    b = qdoc.begin()
    while b.isValid():
        saida.append(_limpo(b.text()))
        b = b.next()
    return saida


def _confere_arquivo(qdoc, rotulo: str):
    """Salva e reabre: mesmo modelo, validador sem queixa, salvar de novo da' o mesmo XML (c14n)."""
    from lxml import etree

    from editdoc.ponte_qt import de_qt
    doc = de_qt.extrair(qdoc)
    dados = fx.bytes_de(doc)
    lido, _avisos = ler(dados)
    partes = fx.partes_de(dados)
    checa(normalizar(doc).paragrafos == normalizar(lido).paragrafos,
          f"{rotulo}: o arquivo gravado volta igual ao da tela")
    checa_igual(ordem.validar(partes), [], f"{rotulo}: o validador de ordem nao acusa nada")
    p2 = fx.partes_de(fx.bytes_de(lido))
    checa(etree.tostring(etree.fromstring(partes["word/document.xml"]), method="c14n")
          == etree.tostring(etree.fromstring(p2["word/document.xml"]), method="c14n"),
          f"{rotulo}: salvar, reabrir e salvar de novo da' o mesmo document.xml (c14n)")
    return doc


# -- parte pura -------------------------------------------------------------------------------

def testar_puras() -> None:
    secao("numero, data e campos (puros)")
    for texto, esperado in (("12", 12.0), ("1.234,56", 1234.56), ("1,5", 1.5), ("1.5", 1.5),
                            ("1.234", 1234.0), ("R$ 10,50", 10.5), ("-3", -3.0), ("(1.200,00)", -1200.0),
                            ("abc", None), ("", None)):
        checa_igual(mc.numero_do_texto(texto), esperado, f"numero_do_texto({texto!r})")
    o = mc.data_do_texto
    base = o("01/01/2024")
    checa(base is not None and o("02/01/2024") > base, "02/01/2024 depois de 01/01/2024")
    checa(o("31/12/2023") < base, "31/12/2023 antes de 01/01/2024")
    checa_igual(o("2024-03-05"), o("05/03/2024"), "ISO e dd/mm/aaaa dao o mesmo instante")
    checa_igual(o("5 de março de 2024"), o("05/03/2024"), "data por extenso")
    checa_igual(o("5 mar 2024"), o("5/3/2024"), "mes abreviado")
    checa_igual(o("05/03/24"), o("05/03/2024"), "ano de dois digitos (24 = 2024)")
    checa(o("05/03/99") < o("05/03/2024"), "ano de dois digitos (99 = 1999)")
    checa(o("05/03/2024 10:30") > o("05/03/2024 09:59"), "a hora desempata")
    checa(o("março de 2024") is not None and o("03/2024") == o("março de 2024"), "mes e ano")
    for ruim in ("31/02/2024", "32/01/2024", "13/13/2024", "abc", "", "99/99/9999", "05/03/2024 25:00"):
        checa(o(ruim) is None, f"data invalida: {ruim!r}")
    checa_igual(mc.campos_do_texto("a\tb\tc", "\t"), ["a", "b", "c"], "campos por tabulacao")
    checa_igual(mc.campos_do_texto("a;b;", ";"), ["a", "b", ""], "o ultimo campo vazio conta")
    checa_igual(mc.campos_do_texto("a\tb", None), ["a\tb"], "sem separador o texto e' um campo so'")
    checa(mc.problema_das_opcoes(Opcoes(()), 3) is not None, "zero chaves: recusa")
    checa(mc.problema_das_opcoes(Opcoes((Chave(),) * 4), 3) is not None, "quatro chaves: recusa")
    checa(mc.problema_das_opcoes(Opcoes((Chave(5),)), 3) is not None, "coluna que nao existe: recusa")
    checa(mc.problema_das_opcoes(Opcoes((Chave(0, "cor"),)), 3) is not None, "tipo desconhecido: recusa")
    checa(mc.problema_das_opcoes(Opcoes((Chave(0), Chave(2, "data"))), 3) is None, "duas chaves boas: serve")


def _oraculo(linhas, opcoes):
    """Classifica em passadas estaveis, da ultima chave para a primeira (outra tecnica que a do
    modulo, que usa uma comparacao so')."""
    idx = list(range(len(linhas)))
    for k in reversed(opcoes.chaves):
        def chave(i, k=k):
            t = linhas[i][k.campo].strip() if k.campo < len(linhas[i]) else ""
            if k.tipo == "numero":
                n = mc.numero_do_texto(t)
                return (0, 0.0) if n is None else (1, n)
            if k.tipo == "data":
                n = mc.data_do_texto(t)
                return (0, 0.0) if n is None else (1, n)
            return cmp_to_key(lambda a, b: mc.comparar_texto_simples(a, b, opcoes.ignora_caixa))(t)
        idx.sort(key=chave, reverse=not k.crescente)
    return idx


def testar_ordem() -> None:
    secao("ordem de varias chaves, estavel, comparada com um oraculo de passadas")
    linhas = [["b", "2"], ["a", "10"], ["b", "1"], ["a", "9"], ["B", "1"]]
    r = mc.ordem(linhas, Opcoes((Chave(0), Chave(1, "numero"))))
    checa_igual([linhas[i] for i in r], [["a", "9"], ["a", "10"], ["b", "1"], ["B", "1"], ["b", "2"]],
                "duas chaves: texto e depois numero (b e B empatam e ficam na ordem de antes)")
    r = mc.ordem(linhas, Opcoes((Chave(0, "texto", False), Chave(1, "numero", False))))
    checa_igual([linhas[i] for i in r], [["b", "2"], ["b", "1"], ["B", "1"], ["a", "10"], ["a", "9"]],
                "as duas decrescentes (o empate continua na ordem de antes)")
    checa_igual(mc.ordem([["x"], ["y"]], Opcoes((Chave(0),))), [0, 1], "ja' na ordem: a identidade")
    checa_igual(mc.ordem([], Opcoes()), [], "sem linhas")
    # vazios e sem numero: primeiro no crescente, ultimo no decrescente
    nums = [["5"], [""], ["abc"], ["-2"]]
    checa_igual([nums[i][0] for i in mc.ordem(nums, Opcoes((Chave(0, "numero"),)))], ["", "abc", "-2", "5"],
                "sem numero primeiro (na ordem de antes), depois -2 e 5")
    checa_igual([nums[i][0] for i in mc.ordem(nums, Opcoes((Chave(0, "numero", False),)))],
                ["5", "-2", "", "abc"], "decrescente: sem numero por ultimo")
    datas = [["10/03/2024"], ["01/01/2025"], ["x"], ["31/12/2023"]]
    checa_igual([datas[i][0] for i in mc.ordem(datas, Opcoes((Chave(0, "data"),)))],
                ["x", "31/12/2023", "10/03/2024", "01/01/2025"], "datas crescentes (sem data primeiro)")
    # campo que a linha nao tem vale vazio
    curto = [["b", "1"], ["a"]]
    checa_igual(mc.ordem(curto, Opcoes((Chave(1),))), [1, 0], "linha sem o campo: vazio vem antes")

    rng = random.Random(11)
    palavras = ["a", "A", "b", "B", "á", "ç", "c", "10", "9", "2,5", "", "z1", "z", "x 3", "05/03/2024",
                "1/1/25", "R$ 7,25", "-3"]
    defeitos = []
    for caso in range(300):
        n_l, n_c = rng.randint(0, 9), rng.randint(1, 4)
        dados = [[rng.choice(palavras) for _ in range(n_c)] for _ in range(n_l)]
        chaves = tuple(Chave(rng.randrange(n_c), rng.choice(mc.TIPOS), rng.random() < 0.5)
                       for _ in range(rng.randint(1, 3)))
        op = Opcoes(chaves, rng.random() < 0.5)
        obtido = mc.ordem(dados, op)
        esperado = _oraculo(dados, op)
        if obtido != esperado:
            defeitos.append(f"caso {caso}: {obtido} != {esperado} ({chaves}, {dados})")
        if sorted(obtido) != list(range(n_l)):
            defeitos.append(f"caso {caso}: nao e' uma permutacao")
    for d in defeitos[:5]:
        checa(False, d)
    checa(not defeitos, "300 sorteios de ate' 3 chaves iguais ao oraculo de passadas")
    # contraprova: um oraculo com o sentido trocado tem de discordar (a verificacao pode falhar)
    dados = [["b"], ["a"], ["c"]]
    errado = _oraculo(dados, Opcoes((Chave(0, "texto", False),)))
    checa(errado != mc.ordem(dados, Opcoes((Chave(0, "texto", True),))),
          "contraprova: o sentido trocado da' outra ordem (o oraculo acusa)")


def testar_collator() -> None:
    secao("ordem do pt-BR (QCollator)")
    from editdoc.edicao.classificar import comparar_texto
    palavras = ["zebra", "Água", "ana", "Ana", "çaco", "casa", "dado", "éter", "ele", "Bola", "abacate"]
    nova = sorted(palavras, key=cmp_to_key(lambda a, b: comparar_texto(a, b, True)))
    checa_igual(nova, ["abacate", "Água", "ana", "Ana", "Bola", "çaco", "casa", "dado", "ele",
                       "éter", "zebra"], "ordem de dicionario: acento junto da letra (çaco < casa: o c decide antes do a)")
    checa_igual(comparar_texto("Ana", "ana", True), 0, "ignorar maiusculas: Ana e ana empatam")
    checa(comparar_texto("ana", "Ana", False) != 0, "diferenciar maiusculas: Ana e ana nao empatam")
    checa(comparar_texto("a", "b") < 0 and comparar_texto("b", "a") > 0, "sinal nos dois sentidos")
    checa(comparar_texto("e", "é") < 0, "a letra pura vem antes da acentuada")


# -- tabela -----------------------------------------------------------------------------------

def testar_tabela() -> None:
    secao("tabela: linha inteira, chaves, cabecalho, selecao, datas e arquivo")
    from editdoc.edicao import classificar as ec
    from editdoc.ponte_qt import de_qt

    textos = [["Nome", "Setor", "Valor", "Data"],
              ["Zeca", "B", "10", "05/03/2024"],
              ["água", "A", "9", "01/01/2025"],
              ["Bia", "B", "1.250,5", "31/12/2023"],
              ["Ana", "A", "-3", "10/03/2024"],
              ["ana", "B", "", ""],
              ["Édson", "A", "7,25", "02/02/2024"]]
    modelo = _tabela_de(textos, altura={2: 700})
    modelo.linhas[2].celulas[0].sombreamento_hex = "FF0000"
    modelo.linhas[2].celulas[0].blocos = [Paragrafo(runs=[Run("água", negrito=True)]),
                                         Paragrafo(runs=[Run("2o")], alinhamento="centro")]
    qdoc, tab, ed = _montar_tabela(modelo)
    op = Opcoes((Chave(0),))
    checa_igual(ec.problema_da_tabela(ed, op, True), None, "tabela comum: pode")
    checa_igual(ec.classificar_tabela(ed, op, cabecalho=True), None, "uma chave, com cabecalho")
    checa_igual(_coluna(tab, 0), ["Nome", "água 2o", "Ana", "ana", "Bia", "Édson", "Zeca"],
                "texto crescente pelo pt-BR; Ana e ana empatam e ficam como estavam")
    checa_igual([_texto(tab, r, 1) for r in range(7)], ["Setor", "A", "A", "B", "B", "A", "B"],
                "a linha anda inteira (o setor foi junto do nome)")
    m = de_qt.extrair(qdoc).paragrafos[0]
    checa_igual([l.altura_tw for l in m.linhas], [None, 700, None, None, None, None, None],
                "a altura da linha de 'água' foi com ela (ficou na posicao 1)")
    checa_igual(m.linhas[1].celulas[0].sombreamento_hex, "FF0000", "o fundo foi com a linha")
    checa(len(m.linhas[1].celulas[0].blocos) == 2 and m.linhas[1].celulas[0].blocos[0].runs[0].negrito
          and m.linhas[1].celulas[0].blocos[1].alinhamento == "centro",
          "os dois paragrafos da celula, o negrito e o alinhamento foram juntos")
    _confere_arquivo(qdoc, "classificar tabela")

    # duas e tres chaves
    qdoc, tab, ed = _montar_tabela(_tabela_de(textos))
    op2 = Opcoes((Chave(1), Chave(2, "numero", False)))
    checa_igual(ec.classificar_tabela(ed, op2, cabecalho=True), None, "setor e depois valor decrescente")
    checa_igual([(_texto(tab, r, 1), _texto(tab, r, 2)) for r in range(1, 7)],
[("A", "9"), ("A", "7,25"), ("A", "-3"), ("B", "1.250,5"), ("B", "10"), ("B", "")],
                "setor crescente e, dentro dele, o valor decrescente (sem numero por ultimo)")
    qdoc, tab, ed = _montar_tabela(_tabela_de(textos))
    op3 = Opcoes((Chave(3, "data"),))
    ec.classificar_tabela(ed, op3, cabecalho=True)
    checa_igual(_coluna(tab, 3), ["Data", "", "31/12/2023", "02/02/2024", "05/03/2024", "10/03/2024", "01/01/2025"], "datas, sem data primeiro")
    checa_igual(_coluna(tab, 0)[1], "ana", "a linha sem data e' a de ana")
    ec.classificar_tabela(ed, Opcoes((Chave(3, "data", False),)), cabecalho=True)
    checa_igual(_coluna(tab, 3)[1], "01/01/2025", "datas decrescentes: a mais nova primeiro")
    qdoc, tab, ed = _montar_tabela(_tabela_de(textos))
    ec.classificar_tabela(ed, Opcoes((Chave(1), Chave(0, "texto", False), Chave(2, "numero"))), True)
    checa_igual(_coluna(tab, 0)[1:], ["Édson", "Ana", "água", "Zeca", "Bia", "ana"],
                "tres chaves: setor, nome decrescente (Ana de B e a de A ficam em seus setores)")
    _confere_arquivo(qdoc, "tres chaves")

    # sem cabecalho a primeira linha entra; o tblHeader tambem fica
    qdoc, tab, ed = _montar_tabela(_tabela_de(textos))
    ec.classificar_tabela(ed, Opcoes((Chave(0),)), cabecalho=False)
    checa_igual(_coluna(tab, 0)[0], "água", "sem cabecalho: 'Nome' foi para o meio")
    qdoc, tab, ed = _montar_tabela(_tabela_de([["d"], ["c"], ["b"], ["a"]]))
    from editdoc.edicao import tabelas_layout as tl
    tl.definir_cabecalho(ed, True)
    ec.classificar_tabela(ed, Opcoes((Chave(0),)))
    checa_igual(_coluna(tab, 0), ["d", "a", "b", "c"], "a linha que repete (w:tblHeader) fica no alto")
    checa_igual(tab.format().headerRowCount(), 1, "e continua marcada como cabecalho")
    _confere_arquivo(qdoc, "com tblHeader")
    # so' a selecao
    qdoc, tab, ed = _montar_tabela(_tabela_de([["e"], ["d"], ["c"], ["b"], ["a"]]))
    _selecionar_celulas(ed, tab, 1, 0, 3, 0)
    checa_igual(ec.classificar_tabela(ed, Opcoes((Chave(0),)), so_selecao=True), None, "so' as linhas 2 a 4")
    checa_igual(_coluna(tab, 0), ["e", "b", "c", "d", "a"], "as de fora ficaram")
    # ja' na ordem: nada muda
    qdoc, tab, ed = _montar_tabela(_tabela_de([["a"], ["b"]]))
    checa_igual(ec.classificar_tabela(ed, Opcoes((Chave(0),))), None, "ja' na ordem")

    # recusas, sem mexer em nada
    from editdoc.edicao import tabelas
    qdoc, tab, ed = _montar_tabela(_tabela_de([["d", "x", "1"], ["c", "y", "2"], ["b", "z", "3"],
                                               ["a", "w", "4"]]))
    _selecionar_celulas(ed, tab, 1, 0, 2, 0)
    tabelas.mesclar_celulas(ed)
    antes = [_coluna(tab, c) for c in range(3)]
    motivo = ec.classificar_tabela(ed, Opcoes((Chave(1),)))
    checa(motivo is not None and "mescladas na vertical" in motivo, f"vMerge: recusa ({motivo})")
    checa_igual([_coluna(tab, c) for c in range(3)], antes, "a recusa nao mexeu em nada")
    qdoc, tab, ed = _montar_tabela(_tabela_de([["d", "x", "1"], ["c", "y", "2"], ["b", "z", "3"]]))
    _selecionar_celulas(ed, tab, 2, 0, 2, 1)
    tabelas.mesclar_celulas(ed)
    checa("na horizontal" in (ec.classificar_tabela(ed, Opcoes((Chave(2),))) or ""), "hMerge: recusa")
    qdoc, tab, ed = _montar_tabela(_tabela_de([["a"], ["b"]]))
    checa("não existe" in (ec.classificar_tabela(ed, Opcoes((Chave(7),))) or ""), "coluna que nao existe: recusa")
    checa("Use de 1 a 3" in (ec.classificar_tabela(ed, Opcoes((Chave(0),) * 4)) or ""), "quatro chaves: recusa")
    qdoc, tab, ed = _montar_tabela(_tabela_de([["a"]]))
    checa("menos de duas" in (ec.classificar_tabela(ed, Opcoes((Chave(0),))) or ""), "uma linha so': recusa")
    ed2 = _EditorFalso(qdoc)
    checa("não está em uma tabela" in (ec.classificar_tabela(ed2, Opcoes((Chave(0),))) or ""),
          "cursor fora da tabela: recusa")
    # revisao pendente na linha
    import json

    from editdoc.ponte_qt import para_qt
    qdoc, tab, ed = _montar_tabela(_tabela_de([["b"], ["a"], ["c"]]))
    cel = tab.cellAt(1, 0)
    dado = para_qt.ler_json(cel.format(), para_qt.PROP_CELULA)
    dado["extras_linha"] = ('<w:trPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                            '<w:ins w:author="x" w:date="2026-01-01T00:00:00Z"/></w:trPr>')
    fmt = cel.format().toTableCellFormat()
    fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado))
    cel.setFormat(fmt)
    checa("pendentes" in (ec.classificar_tabela(ed, Opcoes((Chave(0),))) or ""), "linha com revisao pendente: recusa")
    # controle de alteracoes ligado
    qdoc, tab, ed = _montar_tabela(_tabela_de([["b"], ["a"]]))
    original = tabelas._controle
    try:
        tabelas._controle = lambda editor: True
        checa("controle de alterações" in (ec.classificar_tabela(ed, Opcoes((Chave(0),))) or ""),
              "controle de alteracoes ligado: recusa")
    finally:
        tabelas._controle = original

    # sorteio: o resultado e' o do oraculo, a linha anda inteira e o arquivo volta igual
    rng = random.Random(5)
    defeitos, feitos = [], 0
    for caso in range(50):
        n_l, n_c = rng.randint(3, 8), rng.randint(2, 4)
        dados = [[rng.choice(["a", "A", "b", "á", "10", "9", "2,5", "", "z1", "05/03/2024", "1/1/25", "x 3"])
                  for _ in range(n_c)] for _ in range(n_l)]
        marcado = [[dados[r][c] + f"~{chr(97 + r)}" if c == 0 else dados[r][c] for c in range(n_c)]
                   for r in range(n_l)]
        chaves = tuple(Chave(rng.randrange(1, n_c), rng.choice(mc.TIPOS), rng.random() < 0.5)
                       for _ in range(rng.randint(1, 3)))
        op = Opcoes(chaves, rng.random() < 0.5)
        cab = rng.random() < 0.5
        qdoc, tab, ed = _montar_tabela(_tabela_de(marcado))
        motivo = ec.classificar_tabela(ed, op, cab)
        if motivo is not None:
            defeitos.append(f"caso {caso}: recusou ({motivo})")
            continue
        feitos += 1
        ini = 1 if cab else 0
        previsto = list(range(ini)) + [ini + i for i in _oraculo(marcado[ini:], op)]
        # o oraculo compara sem o QCollator; so' vale para as chaves de numero e data
        if any(k.tipo == "texto" for k in chaves):
            ordem_obtida = [_texto(tab, r, 0) for r in range(n_l)]
            if sorted(o[-1] for o in ordem_obtida) != sorted(f"{chr(97 + r)}" for r in range(n_l)):
                defeitos.append(f"caso {caso}: perdeu ou duplicou linha")
            continue
        obtido = [[_texto(tab, r, c) for c in range(n_c)] for r in range(n_l)]
        if obtido != [marcado[o] for o in previsto]:
            defeitos.append(f"caso {caso}: {obtido} != {[marcado[o] for o in previsto]}")
        elif caso % 5 == 0:
            doc = de_qt.extrair(qdoc)
            lido, _a = ler(fx.bytes_de(doc))
            partes = fx.partes_de(fx.bytes_de(doc))
            if normalizar(doc).paragrafos != normalizar(lido).paragrafos or ordem.validar(partes):
                defeitos.append(f"caso {caso}: o arquivo nao volta igual")
    for d in defeitos[:6]:
        checa(False, d)
    checa(not defeitos, f"{feitos} classificacoes sorteadas coerentes com o oraculo")
    checa(feitos >= 40, f"o sorteio exercitou pelo menos 40 tabelas ({feitos})")


# -- paragrafos -------------------------------------------------------------------------------

def _p(texto: str, **kw) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)], **kw)


def testar_paragrafos() -> None:
    secao("paragrafos: runs, formato, campos, lista, celula e recusas")
    from editdoc.edicao import classificar as ec
    from editdoc.ponte_qt import de_qt

    # runs e formato andam com o paragrafo
    qdoc, ed = _montar([
        Paragrafo(runs=[Run("Zeta ", negrito=True), Run("fim", italico=True)], alinhamento="centro"),
        Paragrafo(runs=[Run("beta")], recuo_esquerdo_tw=720),
        Paragrafo(runs=[Run("Alfa", cor_hex="FF0000")], espaco_antes_tw=240),
        Paragrafo(runs=[Run("depois")]),
    ])
    _selecionar_blocos(ed, qdoc, 0, 2)
    checa_igual(ec.problema_dos_paragrafos(ed, Opcoes((Chave(0),))), None, "tres paragrafos: pode")
    checa_igual(ec.classificar_paragrafos(ed, Opcoes((Chave(0),))), None, "classificar")
    checa_igual(_textos_dos_blocos(qdoc)[:4], ["Alfa", "beta", "Zeta fim", "depois"],
                "ordem de dicionario; o de fora da selecao ficou")
    m = de_qt.extrair(qdoc).paragrafos
    checa(m[0].runs[0].cor_hex == "FF0000" and m[0].espaco_antes_tw == 240, "a cor e o espaco foram com 'Alfa'")
    checa(m[1].recuo_esquerdo_tw == 720, "o recuo foi com 'beta'")
    checa(m[2].alinhamento == "centro" and m[2].runs[0].negrito and m[2].runs[1].italico,
          "o alinhamento, o negrito e o italico foram com 'Zeta'")
    sel = ed.textCursor()
    checa(sel.hasSelection() and sel.selectedText().startswith("Alfa"), "a selecao continua nos paragrafos")
    _confere_arquivo(qdoc, "classificar paragrafos")

    # campos: por tabulacao e por ponto e virgula, tipo numero, decrescente
    qdoc, ed = _montar([_p("Ana\t10"), _p("Bia\t9"), _p("Caio\t100"), _p("Dani\t")])
    _selecionar_blocos(ed, qdoc, 0, 3)
    ec.classificar_paragrafos(ed, Opcoes((Chave(2, "numero", False),)), "\t")
    checa_igual(_textos_dos_blocos(qdoc), ["Caio\t100", "Ana\t10", "Bia\t9", "Dani\t"],
                "campo 2 como numero, decrescente")
    qdoc, ed = _montar([_p("x;3"), _p("y;1"), _p("z;2")])
    _selecionar_blocos(ed, qdoc, 0, 2)
    ec.classificar_paragrafos(ed, Opcoes((Chave(2, "numero"),)), ";")
    checa_igual(_textos_dos_blocos(qdoc)[:3], ["y;1", "z;2", "x;3"], "campo por ponto e virgula")
    qdoc, ed = _montar([_p("b 2"), _p("a 2"), _p("c 1")])
    _selecionar_blocos(ed, qdoc, 0, 2)
    ec.classificar_paragrafos(ed, Opcoes((Chave(0), Chave(0, "texto", False))), None)
    checa_igual(_textos_dos_blocos(qdoc)[:3], ["a 2", "b 2", "c 1"], "duas chaves no mesmo campo")
    # datas nos paragrafos
    qdoc, ed = _montar([_p("10/03/2024 b"), _p("01/01/2024 a"), _p("sem data")])
    _selecionar_blocos(ed, qdoc, 0, 2)
    ec.classificar_paragrafos(ed, Opcoes((Chave(0, "data"),)), None)
    checa_igual(_textos_dos_blocos(qdoc)[:3], ["sem data", "01/01/2024 a", "10/03/2024 b"], "paragrafos por data")

    # lista: os itens andam e continuam na lista
    qdoc, ed = _montar([_p("c", numeracao="numeracao"), _p("a", numeracao="numeracao"),
                        _p("b", numeracao="numeracao")])
    _selecionar_blocos(ed, qdoc, 0, 2)
    checa_igual(ec.classificar_paragrafos(ed, Opcoes((Chave(0),))), None, "itens de lista")
    m = de_qt.extrair(qdoc).paragrafos
    checa(all(p.numeracao is not None for p in m[:3]), "continuam todos como item de lista")
    checa_igual([p.runs[0].texto for p in m[:3]], ["a", "b", "c"], "ordem no modelo")
    checa(len({p.lista for p in m[:3]}) == 1 and m[0].lista, "uma lista so' (mesmo numId)")
    _confere_arquivo(qdoc, "lista classificada")

    # uma celula de tabela
    modelo = Tabela(colunas_tw=[4000], layout_fixo=True, linhas=[Linha(celulas=[Celula(
        blocos=[_p("z"), _p("y"), _p("x")])])])
    qdoc, ed = _montar([modelo])
    tabela = qdoc.rootFrame().childFrames()[0]
    cel = tabela.cellAt(0, 0)
    from PySide6.QtGui import QTextCursor
    cur = cel.firstCursorPosition()
    cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    checa_igual(ec.problema_dos_paragrafos(ed, Opcoes((Chave(0),))), None, "dentro de uma celula: pode")

    # recusas
    qdoc, ed = _montar([_p("b"), _p("a")])
    ed.setTextCursor(QTextCursor(qdoc))
    checa("Selecione" in (ec.classificar_paragrafos(ed, Opcoes()) or ""), "sem selecao: recusa")
    _selecionar_blocos(ed, qdoc, 0, 0)
    checa("menos de dois" in (ec.classificar_paragrafos(ed, Opcoes()) or ""), "um paragrafo so': recusa")
    qdoc, ed = _montar([_p("b"), _p("a")])
    _selecionar_blocos(ed, qdoc, 0, 1)
    checa("não existe" in (ec.classificar_paragrafos(ed, Opcoes((Chave(3),)), "\t") or ""), "campo que nao existe: recusa")
    modelo = _tabela_de([["x"], ["y"]])
    qdoc, ed = _montar([_p("b"), modelo, _p("a")])
    cur = QTextCursor(qdoc)
    cur.movePosition(QTextCursor.MoveOperation.End, QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(cur)
    motivo = ec.classificar_paragrafos(ed, Opcoes())
    checa(motivo is not None and "tabela" in motivo, f"selecao que atravessa a tabela: recusa ({motivo})")
    # campo partido: o campo abre num paragrafo e fecha no outro
    campo = Campo(codigo=(" PAGE ",))
    qdoc, ed = _montar([Paragrafo(runs=[Run("b "), Run(marca=MarcaCampo("inicio", campo)), Run("1")]),
                        Paragrafo(runs=[Run(marca=MarcaCampo("fim")), Run(" a")])])
    _selecionar_blocos(ed, qdoc, 0, 1)
    antes = _textos_dos_blocos(qdoc)
    motivo = ec.classificar_paragrafos(ed, Opcoes())
    checa(motivo is not None and "partido" in motivo, f"campo que atravessa paragrafos: recusa ({motivo})")
    checa_igual(_textos_dos_blocos(qdoc), antes, "a recusa nao mexeu em nada")
    # campo inteiro no paragrafo: pode, e a marca vai junto
    qdoc, ed = _montar([Paragrafo(runs=[Run("z "), Run(marca=MarcaCampo("inicio", Campo(codigo=(" DATE ",)))),
                                        Run("hoje"), Run(marca=MarcaCampo("fim"))]), _p("a")])
    _selecionar_blocos(ed, qdoc, 0, 1)
    checa_igual(ec.classificar_paragrafos(ed, Opcoes()), None, "campo inteiro no paragrafo: classifica")
    m = de_qt.extrair(qdoc).paragrafos
    checa(m[1].runs[1].marca is not None and m[1].runs[1].marca.tipo == "inicio", "a marca do campo foi com o paragrafo")
    _confere_arquivo(qdoc, "campo dentro do paragrafo")
    # controle de alteracoes
    from editdoc.edicao import tabelas
    qdoc, ed = _montar([_p("b"), _p("a")])
    _selecionar_blocos(ed, qdoc, 0, 1)
    original = tabelas._controle
    try:
        tabelas._controle = lambda editor: True
        checa("controle de alterações" in (ec.classificar_paragrafos(ed, Opcoes()) or ""), "controle ligado: recusa")
    finally:
        tabelas._controle = original

    # sorteio contra o oraculo, so' paragrafos de texto simples
    rng = random.Random(3)
    defeitos = []
    for caso in range(40):
        n = rng.randint(2, 8)
        textos = [f"{rng.choice(['a', 'B', 'á', 'c', '10', '9', ''])}\t{rng.choice(['3', '1', '2', '', 'x'])}"
                  for _ in range(n)]
        op = Opcoes((Chave(2, "numero", rng.random() < 0.5), Chave(0)))
        qdoc, ed = _montar([_p(t) for t in textos])
        _selecionar_blocos(ed, qdoc, 0, n - 1)
        motivo = ec.classificar_paragrafos(ed, op, "\t")
        if motivo is not None:
            defeitos.append(f"caso {caso}: recusou ({motivo})")
            continue
        linhas = [[t] + t.split("\t") for t in textos]
        # a segunda chave e' de texto (QCollator): a comparacao simples serve quando nao ha' acento
        previsto = [textos[i] for i in mc.ordem(linhas, op, ec.comparar_texto)]
        if _textos_dos_blocos(qdoc)[:n] != previsto:
            defeitos.append(f"caso {caso}: {_textos_dos_blocos(qdoc)[:n]} != {previsto}")
    for d in defeitos[:5]:
        checa(False, d)
    checa(not defeitos, "40 selecoes sorteadas de paragrafos iguais a ordem do modulo")


# -- desfazer, dialogo e janela -----------------------------------------------------------------

def testar_desfazer_e_janela() -> None:
    secao("um passo de desfazer, dialogo e janela")
    from PySide6.QtGui import QTextCursor

    from editdoc.edicao import classificar as ec
    from editdoc.interface import dialogos_modais
    from editdoc.interface.dialogo_classificar import (DialogoClassificar, Escolha, rotulos_da_tabela,
                                                       rotulos_do_paragrafo)
    from editdoc.interface.janela_principal import JanelaPrincipal

    from editdoc import configuracao
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1100, 800)
    janela.show()
    drenar_eventos()
    painel = janela.painel
    c = janela.comandos

    # paragrafos pela janela
    painel.setPlainText("delta\nalfa\ncharlie\nbravo")
    painel.document().setModified(False)
    cur = QTextCursor(painel.document())
    cur.select(QTextCursor.SelectionType.Document)
    painel.setTextCursor(cur)
    pedidos = []
    original = dialogos_modais.pedir_classificar
    try:
        dialogos_modais.pedir_classificar = lambda pai, rotulos, padrao, tabela, cabecalho=False, selecao=False: (
            pedidos.append((tuple(rotulos[:2]), padrao, tabela))
            or Escolha(Opcoes((Chave(0),)), False, False, "\t"))
        c.acao("classificar_paragrafos").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.pedir_classificar = original
    checa_igual(pedidos, [(("Parágrafos", "Campo 1"), 0, False)], "o dialogo de paragrafos recebe Paragrafos e os campos")
    checa_igual(painel.toPlainText().split("\n"), ["alfa", "bravo", "charlie", "delta"], "classificou pelo comando")
    painel.undo()
    checa_igual(painel.toPlainText().split("\n"), ["delta", "alfa", "charlie", "bravo"], "um Ctrl+Z devolve a ordem")
    painel.redo()
    checa_igual(painel.toPlainText().split("\n"), ["alfa", "bravo", "charlie", "delta"], "refazer classifica de novo")
    painel.undo()

    # sem selecao: aviso com o motivo
    avisos = []
    original_aviso = dialogos_modais.avisar
    try:
        dialogos_modais.avisar = lambda pai, titulo, texto: avisos.append((titulo, texto))
        painel.setTextCursor(QTextCursor(painel.document()))
        c.acao("classificar_paragrafos").trigger()
        drenar_eventos()
    finally:
        dialogos_modais.avisar = original_aviso
    checa(len(avisos) == 1 and avisos[0][0] == "Classificar" and "Selecione" in avisos[0][1], f"sem selecao vira aviso ({avisos})")

    # dialogo
    d = DialogoClassificar(None, rotulos_da_tabela(3, ["Nome", "", "Valor"]), 1, tabela=True, cabecalho=True, selecao=True)
    e = d.escolha()
    checa_igual((e.opcoes.chaves, e.cabecalho, e.so_selecao, e.opcoes.ignora_caixa, e.separador),
                ((Chave(1, "texto", True),), True, True, True, None), "dialogo: o padrao e' a coluna do cursor")
    d.combos[1].setCurrentIndex(d.combos[1].findData(2))
    d.tipos[1].setCurrentIndex(d.tipos[1].findData("data"))
    d.sentidos[1][1].setChecked(True)
    d.combos[2].setCurrentIndex(d.combos[2].findData(0))
    d.ignora_caixa.setChecked(False)
    d.selecao.setChecked(False)
    e = d.escolha()
    checa_igual(e.opcoes.chaves, (Chave(1, "texto", True), Chave(2, "data", False), Chave(0, "texto", True)),
                "dialogo: tres chaves com tipo e sentido")
    checa_igual((e.opcoes.ignora_caixa, e.so_selecao), (False, False), "dialogo: caixa e selecao")
    checa_igual(rotulos_da_tabela(3, ["Nome", "", "Valor"]), ["Nome (Coluna 1)", "Coluna 2", "Valor (Coluna 3)"],
                "rotulos com o cabecalho")
    d = DialogoClassificar(None, rotulos_do_paragrafo(2), 0, tabela=False)
    d.separador.setCurrentIndex(d.separador.findData("ponto_e_virgula"))
    checa_igual(d.escolha().separador, ";", "dialogo de paragrafos: o separador")
    checa_igual(len(d.escolha().opcoes.chaves), 1, "so' a primeira chave vale quando as outras estao em (nenhum)")
    painel.setPlainText("")


def main() -> int:
    if not QT:
        return pular("PySide6 nao instalado")
    testar_puras()
    testar_ordem()
    testar_collator()
    testar_tabela()
    testar_paragrafos()
    testar_desfazer_e_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
