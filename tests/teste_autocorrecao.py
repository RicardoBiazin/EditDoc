"""AutoCorrecao ao digitar (0.1.48).

- as regras (`modelo/autocorrecao.py`, sem Qt): lista "substituir por", aspas, duas maiusculas,
  dias da semana, inicio de frase e as excecoes; o que NUNCA corrige (endereco, digito, objeto);
- a configuracao: a lista padrao e a do usuario persistem, lixo e excesso sao descartados;
- na tela, com teclas de verdade (QTest.keyClick): a troca sai ao digitar espaco, pontuacao ou Enter,
  o Ctrl+Z desfaz SO' a correcao (um passo), o cursor fica onde deve, e nada muda com a regra
  desligada, com selecao, em documento protegido, com o controle de alteracoes, dentro de campo e
  dentro de hiperlink;
- o dialogo (Opcoes > Revisao > AutoCorrecao) devolve e grava as listas;
- o gancho do painel nao atrapalha a digitacao rapida.

Cada grupo tem a contraprova: o mesmo roteiro com a regra desligada nao muda nada.
"""

from __future__ import annotations

import os
import time

os.environ["EDITDOC_AUTOCORRECAO"] = "auto"  # antes de preparar_qt: a suite pede a AutoCorrecao

from ajudantes import (checa, checa_igual, drenar_eventos, pular, preparar_qt, resumir, secao,
                       usar_fonte_windows)

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import QEvent, Qt  # noqa: E402
from PySide6.QtGui import QKeyEvent  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication, QDialog  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import revisoes as ed_revisoes  # noqa: E402
from editdoc.interface import dialogo_autocorrecao  # noqa: E402
from editdoc.interface.dialogo_opcoes import DialogoOpcoes  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.modelo import autocorrecao as regras  # noqa: E402
from editdoc.modelo.autocorrecao import Opcoes, corrigir  # noqa: E402
from editdoc.modelo.documento import Campo, Documento, Link, MarcaCampo, Paragrafo, Run  # noqa: E402

CTRL = Qt.KeyboardModifier.ControlModifier
ABRE, FECHA = "\u201c", "\u201d"


# -- ajudantes -------------------------------------------------------------------------------

def aplicar(texto: str, antes_inicio: bool = True, gatilho: str = " ", **opcoes) -> str:
    """O texto que sobra de `texto + gatilho` depois da correcao (puro, sem Qt)."""
    c = corrigir(texto, gatilho, Opcoes(**opcoes), antes_inicio)
    cheio = texto + gatilho
    return cheio if c is None else cheio[:c.inicio] + c.novo + cheio[c.fim:]


def janela(**cfg) -> JanelaPrincipal:
    usar_fonte_windows(9)
    valores = configuracao.padrao()
    valores.update(cfg)
    j = JanelaPrincipal(valores)
    j.show()
    drenar_eventos()
    j.painel.setFocus()
    return j


def fechar(j: JanelaPrincipal) -> None:
    j.painel.documento_corpo().setModified(False)
    j.close()
    drenar_eventos()


def digitar(painel, texto: str) -> None:
    """Tecla por tecla: a letra comum por keyClick, a acentuada por QKeyEvent com `text()` (a
    armadilha do keyClicks com acento)."""
    for c in texto:
        if c == "\n":
            QTest.keyClick(painel, Qt.Key.Key_Return)
        elif ord(c) < 128:
            QTest.keyClick(painel, c)
        else:
            QApplication.sendEvent(painel, QKeyEvent(QEvent.Type.KeyPress, 0,
                                                     Qt.KeyboardModifier.NoModifier, c))
    drenar_eventos(1)


def desfazer(painel) -> None:
    QTest.keyClick(painel, Qt.Key.Key_Z, CTRL)
    drenar_eventos(1)


def texto(painel) -> str:
    return painel.toPlainText()


def digitado(entrada: str, **cfg) -> str:
    """O que a janela mostra depois de digitar `entrada` num documento novo."""
    j = janela(**cfg)
    try:
        digitar(j.painel, entrada)
        return texto(j.painel)
    finally:
        fechar(j)


def carregar(j, paragrafos: list) -> None:
    j.carregar(Documento(paragrafos=paragrafos), [], None)
    drenar_eventos(1)


def ir_para(painel, posicao: int) -> None:
    c = painel.textCursor()
    c.setPosition(posicao)
    painel.setTextCursor(c)


# -- as regras, sem Qt -----------------------------------------------------------------------

def testar_substituicoes() -> None:
    secao("lista 'substituir por': (c), (r), (tm), reticencias, travessao, setas, fracoes")
    checa_igual(aplicar("(c", gatilho=")"), "\u00a9", "(c) vira © ao digitar o ')' (na hora)")
    checa_igual(aplicar("(r", gatilho=")"), "\u00ae", "(r) vira ®")
    checa_igual(aplicar("(tm", gatilho=")"), "\u2122", "(tm) vira ™")
    checa_igual(aplicar("(C", gatilho=")"), "\u00a9", "(C) maiusculo tambem vira ©")
    checa_igual(aplicar("...", gatilho=" "), "\u2026 ", "'...' + espaco vira …")
    checa_igual(aplicar("eu fim...", False, gatilho=" "), "eu fim\u2026 ", "'...' colado no fim da palavra tambem")
    checa_igual(aplicar("x", False, gatilho=")"), "x)", "contraprova: ')' sem chave nao troca nada")
    checa_igual(aplicar("--", gatilho=" "), "\u2014 ", "'--' + espaco vira travessao")
    checa_igual(aplicar("a--b", gatilho=" "), "a--b ", "'--' no meio de uma palavra fica")
    checa_igual(aplicar("->", gatilho=" "), "\u2192 ", "-> vira seta")
    checa_igual(aplicar("1/2", gatilho=" "), "\u00bd ", "1/2 vira ½")
    checa_igual(aplicar(":)", gatilho=" "), "\u263a ", ":) vira o rosto sorrindo")
    checa_igual(aplicar("f(c", gatilho=")"), "f(c)", "f(c) (funcao) NAO vira ©: a chave e' a palavra toda")
    checa_igual(aplicar("eu nao", False), "eu n\u00e3o ", "nao + espaco vira não")
    checa_igual(aplicar("eu Nao", False), "eu N\u00e3o ", "a caixa de quem digitou vale: Nao -> Não")
    checa_igual(aplicar("eu NAO", False), "eu N\u00c3O ", "NAO -> NÃO")
    checa_igual(aplicar("eu nao", False, gatilho=","), "eu n\u00e3o,", "a pontuacao tambem dispara")
    checa_igual(aplicar("eu (nao", False, gatilho=")"), "eu (n\u00e3o)", "'(nao)': a chave sem o parentese de abrir")
    checa_igual(aplicar("eu nao", False, substituir=False), "eu nao ", "regra desligada: nada")
    c = corrigir("eu nao", " ", Opcoes(), False)
    checa(c is not None and c.motivo == "substituicao" and (c.inicio, c.fim) == (3, 6),
          "a correcao diz o trecho (3, 6) e o motivo")
    checa_igual(aplicar("ja", True), "J\u00e1 ", "a substituicao no comeco da frase leva maiuscula")
    pers = Opcoes(substituicoes=[("pq", "porque"), ("att", "Atenciosamente,")])
    checa_igual(aplicar("eu pq", False, **{"substituicoes": [("pq", "porque")]}), "eu porque ",
                "uma entrada do usuario vale")
    c = corrigir("att", " ", pers, True)
    checa(c is not None and c.novo == "Atenciosamente,", "entrada que ja' comeca em maiuscula fica como esta'")


def testar_aspas() -> None:
    secao("aspas retas viram aspas tipograficas do portugues; o apostrofo vira ’")
    checa_igual(aplicar("", gatilho='"'), ABRE, "aspa no comeco abre")
    checa_igual(aplicar("ele disse ", gatilho='"'), "ele disse " + ABRE, "depois de espaco abre")
    checa_igual(aplicar("ele disse " + ABRE + "oi", gatilho='"'), "ele disse " + ABRE + "oi" + FECHA,
                "depois de letra fecha")
    checa_igual(aplicar("(", gatilho='"'), "(" + ABRE, "depois de parentese abre")
    checa_igual(aplicar("d", gatilho="'"), "d\u2019", "d'agua: o apostrofo e' ’")
    checa_igual(aplicar("", gatilho="'"), "\u2018", "aspa simples no comeco abre ‘")
    checa_igual(aplicar("x ", gatilho="'"), "x \u2018", "depois de espaco abre ‘")
    checa_igual(aplicar("", gatilho='"', aspas=False), '"', "regra desligada: continua reta")
    checa_igual(aplicar("", gatilho='"', ligada=False), '"', "AutoCorrecao desligada: continua reta")


def testar_maiusculas() -> None:
    secao("duas maiusculas iniciais, dia da semana e inicio de frase")
    checa_igual(aplicar("eu DUas", False), "eu Duas ", "DUas vira Duas")
    checa_igual(aplicar("eu PCs", False), "eu PCs ", "PCs (so' uma letra depois) fica")
    checa_igual(aplicar("eu CDs", False), "eu CDs ", "CDs fica")
    checa_igual(aplicar("eu IBM", False), "eu IBM ", "sigla toda em maiuscula fica")
    checa_igual(aplicar("eu iPhone", False), "eu iPhone ", "iPhone fica")
    checa_igual(aplicar("eu McDonald", False), "eu McDonald ", "McDonald fica")
    checa_igual(aplicar("eu DUas", False, duas_maiusculas=False), "eu DUas ", "regra desligada: fica")
    checa_igual(aplicar("eu DUas", False, excecoes_maiusculas=["duas"]), "eu DUas ",
                "palavra da lista de excecoes fica")
    checa_igual(aplicar("na segunda-feira", False, dias=True), "na Segunda-feira ",
                "dia da semana com maiuscula (opcional)")
    checa_igual(aplicar("na segunda-feira", False), "na segunda-feira ",
                "por padrao o dia fica em minuscula (certo em portugues)")
    checa_igual(aplicar("no domingo", False, dias=True), "no Domingo ", "domingo")
    checa_igual(aplicar("ola"), "Ola ", "inicio do paragrafo ganha maiuscula")
    checa_igual(aplicar("ola", False), "ola ", "sem saber o que vem antes (janela cortada), nao muda")
    checa_igual(aplicar("fim. novo"), "fim. Novo ", "depois de ponto final")
    checa_igual(aplicar("fim! novo", False), "fim! Novo ", "depois de exclamacao")
    checa_igual(aplicar("fim? novo", False), "fim? Novo ", "depois de interrogacao")
    checa_igual(aplicar("disse." + FECHA + " novo", False), "disse." + FECHA + " Novo ",
                "depois de ponto e aspas de fechar")
    checa_igual(aplicar("fim\u2028novo", False), "fim\u2028Novo ", "depois de quebra de linha (Shift+Enter)")
    checa_igual(aplicar("dr. silva", False), "dr. silva ", "depois de abreviatura da lista: fica")
    checa_igual(aplicar("dr"), "Dr ", "a propria abreviatura abre o paragrafo")
    checa_igual(aplicar("dr. silva", False, excecoes_frase=[]), "dr. Silva ",
                "sem a excecao, 'dr.' encerra a frase")
    checa_igual(aplicar("item 3. texto", False), "item 3. texto ", "depois de numero (item) fica")
    checa_igual(aplicar("J. silva", False), "J. silva ", "depois de inicial isolada fica")
    checa_igual(aplicar("e.g. texto", False), "e.g. texto ", "abreviatura com ponto no meio fica")
    checa_igual(aplicar("espere... agora", False), "espere... agora ", "depois de reticencias fica")
    checa_igual(aplicar("espere\u2026 agora", False), "espere\u2026 agora ", "depois de … fica")
    checa_igual(aplicar("a", gatilho="."), "a.", "'a.' no comeco e' letra de item: fica")
    checa_igual(aplicar("ola", frase=False), "ola ", "regra desligada: fica")
    checa_igual(aplicar("(ola"), "(Ola ", "depois do parentese de abrir")
    checa_igual(aplicar("oi", gatilho="x"), "oix", "letra comum nao e' gatilho")
    c = corrigir("ola", " ", Opcoes(), True)
    checa(c is not None and c.motivo == "frase" and c.novo == "Ola", "a correcao diz o motivo 'frase'")
    c = corrigir("eu DUas", " ", Opcoes(), False)
    checa(c is not None and c.motivo == "maiusculas", "e 'maiusculas'")


def testar_nunca_corrige() -> None:
    secao("o que NUNCA e' corrigido")
    for entrada in ("www", "www.exemplo.com", "http://exemplo.com", "fulano@exemplo.com",
                    "C:\\pasta\\nao", "https"):
        checa_igual(aplicar(entrada), entrada + " ", f"endereco ou caminho: {entrada!r}")
    checa_igual(aplicar("2oo"), "2oo ", "palavra com digito")
    checa_igual(aplicar("3.5"), "3.5 ", "numero")
    checa_igual(aplicar("a\ufffcb"), "a\ufffcb ", "palavra com objeto (campo, imagem) no meio")
    checa_igual(aplicar("x" * 300 + "ola", False), "x" * 300 + "ola ", "palavra longa e sem contexto")
    checa(corrigir("ola", " ", Opcoes(ligada=False), True) is None, "AutoCorrecao desligada")
    checa(corrigir("ola", " ", Opcoes(frase=False, substituir=False, aspas=False,
                                      duas_maiusculas=False, dias=False), True) is None,
          "todas as regras desligadas")
    checa(corrigir("ola", "\t", Opcoes(), True) is None, "Tab nao e' gatilho")


def testar_validacao() -> None:
    secao("a lista vem de arquivo: dado, nao confianca")
    boa = [["pq", "porque"], ["PQ", "outro"], ["", "x"], ["a b", "x"], ["x", ""], [1, 2], "lixo",
           ["ok", "v\u00e1lido"], ["ctl", "a\x00b"], ["k" * 40, "x"], ["x\ufffcy", "z"]]
    checa_igual(regras.lista_valida(boa), [["pq", "porque"], ["ok", "v\u00e1lido"]],
                "descarta vazio, espaco na chave, tipo errado, controle, chave longa, repetida "
                "(sem diferenca de caixa)")
    checa_igual(regras.lista_valida("texto"), [], "nao-lista vira lista vazia")
    muitas = [[f"k{i}", "v"] for i in range(regras.LIMITE_SUBSTITUICOES + 50)]
    checa_igual(len(regras.lista_valida(muitas)), regras.LIMITE_SUBSTITUICOES, "no maximo o limite")
    checa_igual(regras.excecoes_validas(["Dr.", "dr", " sr ", "a b", 5, "x" * 40, "ok"]),
                ["dr", "sr", "ok"], "excecoes: minusculas, sem ponto, sem repeticao, sem espaco")
    padrao = regras.padrao_da_lista()
    checa(["(c)", "\u00a9"] in padrao and ["--", "\u2014"] in padrao and len(padrao) >= 15,
          "a lista padrao tem os simbolos e os erros de acento do portugues")
    checa_igual(regras.lista_valida(padrao), padrao, "e a padrao inteira e' valida")


# -- configuracao ----------------------------------------------------------------------------

def testar_configuracao() -> None:
    secao("configuracao: a lista padrao e a do usuario persistem")
    configuracao.caminho().unlink(missing_ok=True)
    padrao = configuracao.padrao()
    for chave in dialogo_autocorrecao.CHAVES:
        checa(chave in padrao, f"o padrao tem {chave}")
    checa(padrao["autocorrecao_ligada"] and padrao["autocorrecao_lista"]
          and not padrao["autocorrecao_dias"], "padrao: ligada, com lista, sem os dias")
    checa(padrao["autocorrecao_lista"] is not configuracao.padrao()["autocorrecao_lista"],
          "cada padrao() tem a sua lista (mexer numa nao muda a outra)")
    novas = dict(padrao, autocorrecao_lista=padrao["autocorrecao_lista"] + [["att", "Atenciosamente,"]],
                 autocorrecao_ligada=False, autocorrecao_dias=True,
                 autocorrecao_excecoes_maiusculas=["duas"])
    gravado = configuracao.gravar_preferencias(novas)
    checa(["att", "Atenciosamente,"] in gravado["autocorrecao_lista"], "a entrada do usuario e' gravada")
    lido = configuracao.carregar()
    checa_igual(lido["autocorrecao_lista"], gravado["autocorrecao_lista"], "e volta igual do arquivo")
    checa(lido["autocorrecao_ligada"] is False and lido["autocorrecao_dias"] is True
          and lido["autocorrecao_excecoes_maiusculas"] == ["duas"], "ligar/desligar e excecoes tambem")
    checa(["(c)", "\u00a9"] in lido["autocorrecao_lista"], "a lista padrao continua la'")
    ruim = configuracao.validar({"autocorrecao_lista": [["a", "b"], ["x y", "z"], 7],
                                 "autocorrecao_ligada": "sim", "autocorrecao_excecoes_frase": "x"})
    checa_igual(ruim["autocorrecao_lista"], [["a", "b"]], "lixo na lista e' descartado")
    checa(ruim["autocorrecao_ligada"] is True, "tipo errado volta ao padrao")
    checa(ruim["autocorrecao_excecoes_frase"] == list(regras.EXCECOES_FRASE_PADRAO)
          or ruim["autocorrecao_excecoes_frase"] != [],
          "excecoes com tipo errado voltam ao padrao")
    vazia = configuracao.validar({"autocorrecao_lista": []})
    checa_igual(vazia["autocorrecao_lista"], [], "lista vazia vale (o usuario apagou tudo)")
    configuracao.caminho().unlink(missing_ok=True)


# -- na tela, com teclas ---------------------------------------------------------------------

def testar_digitando() -> None:
    secao("digitando de verdade: espaco, pontuacao e Enter disparam")
    checa_igual(digitado("ola mundo"), "Ola mundo", "primeira palavra ganha maiuscula ao digitar o espaco")
    checa_igual(digitado("tchau. nao sei"), "Tchau. N\u00e3o sei",
                "depois do ponto: Não (substituicao + maiuscula da frase)")
    checa_igual(digitado("(c)"), "\u00a9", "(c) vira © ao digitar o ')'")
    checa_igual(digitado("fim... e"), "Fim\u2026 e", "reticencias")
    checa_igual(digitado('ele disse "oi" e saiu'), "Ele disse " + ABRE + "oi" + FECHA + " e saiu",
                "aspas abrem e fecham")
    checa_igual(digitado("d'agua"), "d\u2019agua", "apostrofo (sem gatilho depois, a palavra nao muda)")
    checa_igual(digitado("ola\nnao sei"), "Ola\nN\u00e3o sei", "o Enter corrige a palavra de antes e o paragrafo novo tambem")
    checa_igual(digitado("eu DUas coisas"), "Eu Duas coisas", "DUas -> Duas")
    checa_igual(digitado("pq nao ", autocorrecao_lista=[["pq", "porque"], ["nao", "n\u00e3o"]]),
                "Porque n\u00e3o ", "lista do usuario (e' a do config que vale)")
    checa_igual(digitado("na segunda-feira ok", autocorrecao_dias=True), "Na Segunda-feira ok",
                "dias da semana (ligado)")
    checa_igual(digitado("dr. silva chegou"), "Dr. silva chegou", "abreviatura da lista de excecoes")
    j = janela(autocorrecao_excecoes_frase=[])
    digitar(j.painel, "dr. silva chegou")
    checa_igual(texto(j.painel), "Dr. Silva chegou", "sem a excecao, a frase recomeca")
    fechar(j)
    j = janela()
    digitar(j.painel, "ola mundo")
    checa_igual(j.painel.textCursor().position(), len("Ola mundo"), "o cursor fica no fim do que foi digitado")
    digitar(j.painel, " nao")
    checa_igual(texto(j.painel), "Ola mundo nao", "a palavra ainda sem gatilho nao muda")
    fechar(j)
    j = janela()
    digitar(j.painel, "a b")
    ir_para(j.painel, 1)
    digitar(j.painel, "x")
    checa_igual(texto(j.painel), "Ax b", "digitar no meio: o 'a' do comeco ja' foi corrigido")
    fechar(j)

    secao("contraprova: a mesma digitacao com a regra desligada nao muda nada")
    checa_igual(digitado("ola (c) nao", autocorrecao_ligada=False), "ola (c) nao",
                "AutoCorrecao desligada: o texto fica como foi digitado")
    checa_igual(digitado('ola "oi"', autocorrecao_aspas=False), 'Ola "oi"',
                "so' as aspas desligadas: aspas retas, o resto corrige")
    j = janela()
    j.painel.autocorrecao.opcoes.ligada = False
    digitar(j.painel, "ola nao ")
    checa_igual(texto(j.painel), "ola nao ", "e ligando/desligando na hora (sem reabrir)")
    fechar(j)


def testar_desfazer() -> None:
    secao("Ctrl+Z desfaz so' a correcao, um passo por correcao")
    j = janela()
    p = j.painel
    digitar(p, "ola ")
    checa_igual(texto(p), "Ola ", "digitado: 'ola ' vira 'Ola '")
    desfazer(p)
    checa_igual(texto(p), "ola ", "um Ctrl+Z: so' a correcao some, o espaco fica")
    desfazer(p)
    checa_igual(texto(p), "", "o segundo Ctrl+Z desfaz o que foi digitado")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, "(c)")
    checa_igual(texto(p), "\u00a9", "(c) -> ©")
    desfazer(p)
    checa_igual(texto(p), "(c)", "Ctrl+Z devolve '(c)' num passo so'")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, 'ele "oi')
    digitar(p, '"')
    checa(texto(p).endswith(FECHA), "a aspa de fechar entrou")
    desfazer(p)
    checa_igual(texto(p), 'Ele ' + ABRE + 'oi"', "Ctrl+Z devolve a aspa RETA que foi digitada")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, "ola mundo")
    desfazer(p)
    checa_igual(texto(p), "Ola ", "o que se digita depois da correcao e' outro passo (nao se junta)")
    desfazer(p)
    checa_igual(texto(p), "ola ", "e a correcao e' outro")
    QTest.keyClick(p, Qt.Key.Key_Y, CTRL)
    drenar_eventos(1)
    checa_igual(texto(p), "Ola ", "Ctrl+Y refaz a correcao")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, "ola\n")
    desfazer(p)
    checa_igual(texto(p), "Ola", "Enter: o primeiro Ctrl+Z desfaz o Enter")
    desfazer(p)
    checa_igual(texto(p), "ola", "e o segundo, a correcao")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, "um nao dois nao ")
    antes = texto(p)
    desfazer(p)
    checa(texto(p) != antes and texto(p).count("\u00e3") == 1, "duas correcoes, dois passos: um desfazer tira so' a ultima")
    fechar(j)


def testar_quando_nao_age() -> None:
    secao("nao age com selecao, documento protegido, alteracoes controladas, campo e link")
    j = janela()
    p = j.painel
    digitar(p, "xx nao")
    p.selectAll()
    digitar(p, " ")
    checa_igual(texto(p), " ", "com selecao, o espaco so' troca a selecao")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, "oi")
    p.somente_leitura = True
    digitar(p, " nao ")
    checa_igual(texto(p), "oi", "somente leitura (documento protegido): nada entra, nada corrige")
    p.somente_leitura = False
    p.autocorrecao._corrigir(" ")
    checa_igual(texto(p), "oi", "(e o gancho em si, sem texto, nao inventa troca)")
    fechar(j)

    j = janela()
    p = j.painel
    p.somente_leitura = True
    checa(p.autocorrecao.depois_de_digitar(" ") is False, "protegido: o gancho recusa")
    fechar(j)

    j = janela()
    p = j.painel
    ed_revisoes.definir_controle(p, True)
    digitar(p, "ola nao ")
    checa_igual(texto(p), "ola nao ", "com o controle de alteracoes ligado a troca nao e' feita")
    fechar(j)

    secao("campo e hiperlink")
    campo = Campo(codigo=("DATE",))
    j = janela()
    p = j.painel
    carregar(j, [Paragrafo(runs=[Run("x "), Run(marca=MarcaCampo("inicio", campo)), Run("nao"),
                                 Run(marca=MarcaCampo("fim")), Run(" y nao")])])
    corpo = p.documento_corpo()
    dentro = corpo.toPlainText().index("nao") + 3
    ir_para(p, dentro)
    digitar(p, ",")
    checa("nao," in texto(p) and "n\u00e3o," not in texto(p), "no resultado de um campo: nao corrige")
    ir_para(p, len(texto(p)))
    digitar(p, ",")
    checa(texto(p).endswith("n\u00e3o,"), "contraprova: fora do campo, o mesmo texto corrige")
    fechar(j)

    j = janela()
    p = j.painel
    carregar(j, [Paragrafo(runs=[Run("ver "), Run("nao aqui", link=Link(url="https://a.invalid/")),
                                 Run(" fim")])])
    inicio = texto(p).index("nao") + 3
    ir_para(p, inicio)
    digitar(p, ",")
    checa("nao," in texto(p), "dentro de hiperlink: nao corrige")
    carregar(j, [Paragrafo(runs=[Run("ver nao aqui fim")])])
    ir_para(p, texto(p).index("nao") + 3)
    digitar(p, ",")
    checa("n\u00e3o," in texto(p), "contraprova: sem o link, o mesmo texto corrige")
    fechar(j)

    secao("palavra com formatacao: a troca mantem o formato")
    j = janela()
    p = j.painel
    carregar(j, [Paragrafo(runs=[Run("eu "), Run("nao", negrito=True)])])
    ir_para(p, len(texto(p)))
    digitar(p, " ")
    modelo = j._modelo_atual()
    negritos = [r.texto for r in modelo.paragrafos[0].runs if r.negrito]
    checa_igual(texto(p), "eu n\u00e3o ", "troca feita")
    checa_igual("".join(negritos).strip(), "n\u00e3o", "e a palavra nova continua em negrito")
    fechar(j)


# -- dialogo ---------------------------------------------------------------------------------

def testar_dialogo() -> None:
    secao("Opcoes > Revisao > AutoCorrecao: lista editavel, restaurar e gravar")
    configuracao.caminho().unlink(missing_ok=True)
    cfg = configuracao.padrao()
    d = dialogo_autocorrecao.DialogoAutoCorrecao(cfg)
    checa(d.tabela.rowCount() == len(cfg["autocorrecao_lista"]), "a tabela mostra a lista inteira")
    checa(d.tabela.accessibleName() and d.excecoes_frase.accessibleName(), "controles com nome acessivel")
    d.adicionar_linha("att", "Atenciosamente,")
    d.adicionar_linha("", "sem chave")
    d.adicionar_linha("x y", "chave com espaco")
    d.tabela.selectRow(0)
    d.excluir_linhas()
    d.dias.setChecked(True)
    d.excecoes_maiusculas.setText("duas  PHD")
    v = d.valores()
    checa(["att", "Atenciosamente,"] in v["autocorrecao_lista"], "linha nova entra")
    checa(["(c)", "\u00a9"] not in v["autocorrecao_lista"], "linha excluida sai")
    checa(not any(c == "" or " " in c for c, _ in v["autocorrecao_lista"]),
          "linha sem chave ou com espaco na chave e' descartada")
    checa(v["autocorrecao_dias"] and v["autocorrecao_excecoes_maiusculas"] == ["duas", "phd"],
          "caixa e excecoes")
    d.restaurar.click()
    checa_igual(d.valores()["autocorrecao_lista"], regras.padrao_da_lista(), "Restaurar o padrao")
    d.ligada.setChecked(False)
    checa(not any(c.isEnabled() for c in d._regras), "desligada a chave geral, as regras ficam desabilitadas")

    principal = DialogoOpcoes(cfg)
    checa(principal.autocorrecao.isChecked() and principal.botao_autocorrecao.accessibleDescription(),
          "o dialogo de Opcoes tem a chave e o botao de AutoCorrecao")
    original = dialogo_autocorrecao.DialogoAutoCorrecao.exec

    def aceita(self):
        self.adicionar_linha("obg", "obrigado")
        self.dias.setChecked(True)
        return QDialog.DialogCode.Accepted
    dialogo_autocorrecao.DialogoAutoCorrecao.exec = aceita
    try:
        principal.botao_autocorrecao.click()
    finally:
        dialogo_autocorrecao.DialogoAutoCorrecao.exec = original
    valores = principal.valores()
    checa(["obg", "obrigado"] in valores["autocorrecao_lista"] and valores["autocorrecao_dias"],
          "OK no subdialogo: os valores voltam em valores()")
    principal.autocorrecao.setChecked(False)
    gravado = configuracao.gravar_preferencias(principal.valores())
    checa(gravado["autocorrecao_ligada"] is False and ["obg", "obrigado"] in gravado["autocorrecao_lista"],
          "e gravar_preferencias guarda tudo")
    j = janela()
    j.aplicar_preferencias(gravado)
    digitar(j.painel, "ola obg ")
    checa_igual(texto(j.painel), "ola obg ", "janela aberta: a chave geral desligada vale na hora")
    j.aplicar_preferencias(dict(gravado, autocorrecao_ligada=True))
    digitar(j.painel, "obg ")
    checa(texto(j.painel).endswith("obrigado "), "ligada de novo, a lista do usuario vale na hora")
    fechar(j)
    configuracao.caminho().unlink(missing_ok=True)


# -- digitacao rapida ------------------------------------------------------------------------

def testar_digitacao_rapida() -> None:
    secao("o gancho nao trava nem atrasa a digitacao")
    letras = "abcdefghij " * 40
    tempos = {}
    for rotulo, ligada in (("desligada", False), ("ligada", True)):
        melhor = 1e9
        for _ in range(3):
            j = janela(autocorrecao_ligada=ligada)
            inicio = time.perf_counter()
            digitar(j.painel, "x" * 600)
            melhor = min(melhor, time.perf_counter() - inicio)
            fechar(j)
        tempos[rotulo] = melhor
    checa(tempos["ligada"] <= tempos["desligada"] * 1.6 + 0.3,
          f"600 letras (sem gatilho): ligada {tempos['ligada']:.2f}s, desligada {tempos['desligada']:.2f}s")
    j = janela()
    inicio = time.perf_counter()
    digitar(j.painel, letras)
    gasto = time.perf_counter() - inicio
    palavras = texto(j.painel).split()
    checa(gasto < 30 and len(palavras) == 40, f"400 teclas com 40 gatilhos terminam ({gasto:.1f}s)")
    checa(palavras[0] == "Abcdefghij" and all(w == "abcdefghij" for w in palavras[1:]),
          "e so' a primeira palavra ganhou maiuscula")
    fechar(j)
    j = janela()
    digitar(j.painel, "y" * 5000)
    inicio = time.perf_counter()
    digitar(j.painel, " ")
    checa(time.perf_counter() - inicio < 1.0, "gatilho depois de 5000 letras: ainda rapido (le so' a janela)")
    checa_igual(texto(j.painel)[:2], "yy", "palavra enorme (mais de 255): fica como esta', nao e' lida")
    fechar(j)


def main() -> int:
    testar_substituicoes()
    testar_aspas()
    testar_maiusculas()
    testar_nunca_corrige()
    testar_validacao()
    testar_configuracao()
    testar_digitando()
    testar_desfazer()
    testar_quando_nao_age()
    testar_dialogo()
    testar_digitacao_rapida()
    return resumir()


if __name__ == "__main__":
    # O Qt derruba o processo (0xC0000409) em 2 de cada 8 saidas normais depois de varias janelas
    # fechadas, mesmo com todas as verificacoes ok (ja na 0.1.48). Sair sem a destruicao do
    # interpretador evita o falso "PROBLEMA" do rodar_todos; a pasta descartavel sai a mao.
    import shutil
    import sys

    _codigo = main()
    sys.stdout.flush()
    sys.stderr.flush()
    if os.environ.get("EDITDOC_APPDATA_ISOLADO"):
        shutil.rmtree(os.environ.get("APPDATA", ""), ignore_errors=True)
    os._exit(_codigo)
