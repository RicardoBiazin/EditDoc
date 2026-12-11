"""Autotexto / Partes Rapidas (0.1.48).

- o modelo e o JSON da galeria (sem Qt): nome, limites, formatacao basica, arquivo hostil;
- o arquivo do usuario: grava inteiro ou nao grava, ilegivel e' galeria vazia;
- na tela, com teclas de verdade: salvar a selecao (runs, negrito, italico, cor, estilo, alinhamento,
  varios paragrafos; imagem fica fora), inserir da galeria, excluir, e digitar o nome + F3;
- um passo de desfazer por insercao; documento protegido recusa; o menu da faixa lista as partes.

Cada grupo tem a contraprova (galeria vazia, nome dentro de outra palavra, protegido).
"""

from __future__ import annotations

import json

from ajudantes import (checa, checa_igual, drenar_eventos, pular, preparar_qt, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QToolButton  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.armazenamento import partes_rapidas as galeria  # noqa: E402
from editdoc.edicao import autotexto as ed  # noqa: E402
from editdoc.edicao import estilos as ed_estilos  # noqa: E402
from editdoc.interface import comandos, partes_rapidas  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.modelo import autotexto as mod  # noqa: E402
from editdoc.modelo import protecao  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run, run_de_imagem  # noqa: E402

CTRL = Qt.KeyboardModifier.ControlModifier


# -- ajudantes -------------------------------------------------------------------------------

def janela() -> JanelaPrincipal:
    usar_fonte_windows(9)
    j = JanelaPrincipal(configuracao.padrao())
    j.show()
    drenar_eventos()
    j.painel.setFocus()
    return j


def fechar(j) -> None:
    j.painel.documento_corpo().setModified(False)
    j.close()
    drenar_eventos()


def carregar(j, paragrafos: list) -> None:
    j.carregar(Documento(paragrafos=paragrafos), [], None)
    drenar_eventos(1)


def digitar(painel, texto: str) -> None:
    for c in texto:
        QTest.keyClick(painel, Qt.Key.Key_Return if c == "\n" else c)
    drenar_eventos(1)


def desfazer(painel) -> None:
    QTest.keyClick(painel, Qt.Key.Key_Z, CTRL)
    drenar_eventos(1)


def f3(painel) -> None:
    QTest.keyClick(painel, Qt.Key.Key_F3)
    drenar_eventos(1)


def texto(painel) -> str:
    return painel.toPlainText()


def fim(painel) -> None:
    c = painel.textCursor()
    c.setPosition(len(texto(painel)))
    painel.setTextCursor(c)


def limpar_galeria() -> None:
    galeria.caminho().unlink(missing_ok=True)


def guardar_nome(nome: str):
    """Troca o dialogo do nome por uma resposta pronta (o modal travaria a suite)."""
    original = partes_rapidas.pedir_nome
    partes_rapidas.pedir_nome = lambda _pai, _sugestao: nome
    return original


def salvar_selecao(j, nome: str) -> bool:
    original = guardar_nome(nome)
    try:
        return j.painel.partes_rapidas.salvar()
    finally:
        partes_rapidas.pedir_nome = original


def parte(nome: str, *paragrafos: str) -> mod.Parte:
    return mod.Parte(nome, tuple(mod.ParagrafoDaParte((mod.Trecho(t),)) for t in paragrafos))


def mensagens(painel) -> list[str]:
    saida: list[str] = []
    painel.mensagem.connect(saida.append)
    return saida


# -- o modelo --------------------------------------------------------------------------------

def testar_modelo() -> None:
    secao("nome, limites e JSON da Parte (sem Qt)")
    checa_igual(mod.nome_valido("  minha   assinatura "), "minha assinatura", "o nome junta os espacos")
    checa(mod.nome_valido("") is None and mod.nome_valido("   ") is None, "nome vazio nao vale")
    checa(mod.nome_valido("a" * 65) is None and mod.nome_valido("a" * 64) == "a" * 64,
          "ate' 64 caracteres")
    checa(mod.nome_valido("a\x00b") is None and mod.nome_valido(5) is None, "controle e tipo errado")
    bonita = mod.Parte("ass", (
        mod.ParagrafoDaParte((mod.Trecho("Atenciosamente, ", negrito=True, cor_hex="FF0000",
                                         tamanho_meio_pt=24, fonte="Arial"),
                              mod.Trecho("Fulano", italico=True, sublinhado=False, tachado=True)),
                             estilo="heading 1", alinhamento="centro"),
        mod.ParagrafoDaParte((mod.Trecho("linha 2"),))))
    volta = mod.lista_de_json(mod.json_da_lista([bonita]))
    checa_igual(volta, [bonita], "ida e volta pelo JSON: runs, cor, tamanho, fonte, estilo, alinhamento")
    checa_igual(bonita.texto(), "Atenciosamente, Fulano\nlinha 2", "o texto da Parte")
    bruto = json.loads(mod.json_da_lista([bonita]))
    checa(set(bruto) == {"versao", "partes"} and "__class__" not in json.dumps(bruto),
          "o arquivo e' JSON puro de dados (versao e partes)")

    secao("arquivo hostil: descarta o que nao vale, nunca levanta")
    for lixo in (b"", b"nao e json", b"\xff\xfe\x00", b"[]", b"{}", b'{"partes": 5}',
                 b'{"partes": [1, "x", null, []]}', b"[" * 100000 + b"]" * 100000,
                 b'{"partes": [{"nome": "x"}]}', b'{"partes": [{"nome": "x", "paragrafos": []}]}',
                 b'{"partes": [{"nome": "x", "paragrafos": [{"trechos": "texto"}]}]}'):
        checa_igual(mod.lista_de_json(lixo), [], f"{lixo[:30]!r}: galeria vazia")
    misto = json.dumps({"partes": [
        {"nome": "boa", "paragrafos": [{"trechos": [{"texto": "ok", "negrito": "sim", "cor": "zz",
                                                     "tamanho": "x", "fonte": 5}]}]},
        {"nome": "Boa", "paragrafos": [{"trechos": [{"texto": "repetida"}]}]},
        {"nome": "ctl", "paragrafos": [{"trechos": [{"texto": "a\x00b"}]}]},
        {"nome": "x" * 80, "paragrafos": [{"trechos": [{"texto": "n"}]}]},
        {"nome": "grande", "paragrafos": [{"trechos": [{"texto": "y" * (mod.LIMITE_CARACTERES + 1)}]}]},
        {"nome": "outra", "paragrafos": [{"trechos": [{"texto": "a"}], "alinhamento": "xx",
                                          "estilo": 7}]}]})
    lido = mod.lista_de_json(misto)
    checa_igual([p.nome for p in lido], ["boa", "outra"],
                "fica so' o que vale: repetida, controle, nome longo e texto enorme saem")
    t = lido[0].paragrafos[0].trechos[0]
    checa(t.negrito is None and t.cor_hex is None and t.tamanho_meio_pt is None and t.fonte is None,
          "campo de tipo errado vira 'sem formatacao', o texto fica")
    checa(lido[1].paragrafos[0].alinhamento is None and lido[1].paragrafos[0].estilo is None,
          "alinhamento e estilo invalidos saem")
    checa_igual(mod.lista_de_json("x" * (mod.LIMITE_ARQUIVO + 1)), [], "arquivo acima do limite")
    cheias = [parte(f"p{i}", "t") for i in range(mod.LIMITE_PARTES)]
    checa(mod.com_parte(cheias, parte("nova", "t")) is None, "galeria cheia recusa uma parte nova")
    checa(mod.com_parte(cheias, parte("P0", "outro")) is not None, "mas troca a de mesmo nome")
    checa_igual(len(mod.lista_de_json(mod.json_da_lista(cheias + [parte("extra", "t")]))),
                mod.LIMITE_PARTES, "e o arquivo com excesso volta cortado no limite")
    checa_igual([p.nome for p in mod.ordenadas([parte("b", "t"), parte("A", "t")])], ["A", "b"],
                "ordem alfabetica sem diferenca de caixa")
    checa_igual([p.nome for p in mod.sem_parte([parte("b", "t"), parte("A", "t")], "a")], ["b"],
                "excluir ignora a caixa")


def testar_arquivo() -> None:
    secao("a galeria no arquivo do usuario: inteira ou nada")
    limpar_galeria()
    checa_igual(galeria.carregar(), [], "sem arquivo: galeria vazia")
    galeria.gravar([parte("a", "um"), parte("b", "dois")])
    checa_igual([p.nome for p in galeria.carregar()], ["a", "b"], "grava e le")
    checa(not galeria.caminho().with_name(galeria.caminho().name + ".novo").exists(),
          "sem sobra do arquivo temporario")
    checa(galeria.caminho().parent == configuracao.caminho().parent,
          "fica na pasta de configuracao do aplicativo")
    galeria.caminho().write_bytes(b"{ isto nao e json")
    checa_igual(galeria.carregar(), [], "arquivo corrompido: galeria vazia, sem erro")
    galeria.caminho().write_bytes(b" " * (mod.LIMITE_ARQUIVO + 10))
    checa_igual(galeria.carregar(), [], "arquivo grande demais: nem e' lido")
    texto_antigo = json.dumps({"versao": 1, "partes": []})
    galeria.caminho().write_text(texto_antigo, encoding="utf-8")
    galeria.gravar([parte("c", "x")])
    checa_igual([p.nome for p in galeria.carregar()], ["c"], "regravar troca o arquivo")
    original = galeria.os.replace

    def falha(*_a):
        raise OSError("disco cheio")
    galeria.os.replace = falha
    try:
        galeria.gravar([parte("d", "y")])
        gravou = True
    except OSError:
        gravou = False
    finally:
        galeria.os.replace = original
    checa(not gravou and [p.nome for p in galeria.carregar()] == ["c"],
          "falha na troca: a galeria de antes fica intacta")
    limpar_galeria()


# -- salvar e inserir ------------------------------------------------------------------------

def montar_origem(j) -> None:
    carregar(j, [
        Paragrafo(runs=[Run("Olá ", italico=True), Run("mundo", negrito=True, cor_hex="FF0000"),
                        Run(" grande", tamanho_meio_pt=40, fonte="Arial")], alinhamento="centro"),
        Paragrafo(runs=[Run("segundo "), run_de_imagem(fx.imagem()), Run("paragrafo")]),
        Paragrafo(runs=[Run("Titulo da parte")])])
    p = j.painel
    c = p.textCursor()
    c.setPosition(texto(p).index("Titulo"))
    p.setTextCursor(c)
    ed_estilos.aplicar_estilo(p, "heading 1")


def testar_salvar() -> None:
    secao("Salvar selecao na galeria: formatacao basica, estilo, varios paragrafos, sem imagem")
    limpar_galeria()
    j = janela()
    p = j.painel
    montar_origem(j)
    avisos = mensagens(p)
    checa(not salvar_selecao(j, "assinatura"), "sem selecao: nao salva")
    checa(any("Selecione" in a for a in avisos), "e diz para selecionar o texto")
    p.selectAll()
    checa(salvar_selecao(j, "  assinatura  "), "com selecao: salva")
    partes = galeria.carregar()
    checa_igual([x.nome for x in partes], ["assinatura"], "uma parte, com o nome limpo")
    parte_ = partes[0]
    checa_igual(len(parte_.paragrafos), 3, "tres paragrafos")
    checa_igual(parte_.paragrafos[1].texto(), "segundo paragrafo", "a imagem ficou de fora")
    checa(parte_.paragrafos[0].alinhamento == "centro", "o alinhamento do paragrafo")
    t = {x.texto: x for x in parte_.paragrafos[0].trechos}
    checa(t["Olá "].italico is True and t["mundo"].negrito is True
          and t["mundo"].cor_hex == "FF0000", "italico, negrito e cor")
    checa(t[" grande"].tamanho_meio_pt == 40 and t[" grande"].fonte == "Arial", "tamanho e fonte")
    checa(parte_.paragrafos[2].estilo is not None and "heading 1" in parte_.paragrafos[2].estilo.lower(),
          "o estilo do paragrafo, pelo nome")
    checa(parte_.paragrafos[0].estilo is None, "paragrafo no estilo padrao: sem estilo")
    texto_json = galeria.caminho().read_text(encoding="utf-8")
    checa("￼" not in texto_json, "nenhum caractere de objeto no arquivo")

    secao("trecho parcial e substituicao")
    c = p.textCursor()
    ini = texto(p).index("mundo")
    c.setPosition(ini)
    c.setPosition(ini + 5, c.MoveMode.KeepAnchor)
    p.setTextCursor(c)
    original = partes_rapidas.confirmar
    partes_rapidas.confirmar = lambda *_a: False
    try:
        checa(not salvar_selecao(j, "ASSINATURA"), "nome repetido: pergunta, e 'nao' nao troca")
        checa_igual(len(galeria.carregar()[0].paragrafos), 3, "a parte antiga continua")
        partes_rapidas.confirmar = lambda *_a: True
        checa(salvar_selecao(j, "ASSINATURA"), "'sim' troca a parte")
    finally:
        partes_rapidas.confirmar = original
    partes = galeria.carregar()
    checa(len(partes) == 1 and partes[0].nome == "ASSINATURA" and partes[0].texto() == "mundo"
          and partes[0].paragrafos[0].trechos[0].negrito is True,
          "a selecao parcial vira so' 'mundo', em negrito")

    secao("recusas")
    c.setPosition(0)
    c.setPosition(2, c.MoveMode.KeepAnchor)
    p.setTextCursor(c)
    avisos.clear()
    original = partes_rapidas.pedir_nome
    partes_rapidas.pedir_nome = lambda *_a: None
    try:
        checa(not p.partes_rapidas.salvar(), "cancelar o nome: nao salva")
    finally:
        partes_rapidas.pedir_nome = original
    checa(not salvar_selecao(j, "x" * 80) and any("Nome" in a or "nome" in a for a in avisos),
          "nome comprido demais: recusa com aviso")
    fechar(j)
    j = janela()
    carregar(j, [Paragrafo(runs=[run_de_imagem(fx.imagem())])])
    j.painel.selectAll()
    avisos = mensagens(j.painel)
    checa(not salvar_selecao(j, "so imagem") and any("não tem texto" in a for a in avisos),
          "so' imagem: nao e' Parte (so' texto)")
    fechar(j)
    limpar_galeria()


def testar_inserir() -> None:
    secao("inserir da galeria: texto, formatacao, estilo, um passo de desfazer")
    limpar_galeria()
    j = janela()
    montar_origem(j)
    j.painel.selectAll()
    salvar_selecao(j, "bloco")
    fechar(j)

    j = janela()
    p = j.painel
    digitar(p, "antes ")
    antes = texto(p)
    checa(p.partes_rapidas.inserir("BLOCO"), "inserir pelo nome (sem diferenca de caixa)")
    checa_igual(texto(p), antes + "Olá mundo grande\nsegundo paragrafo\nTitulo da parte",
                "o primeiro paragrafo entra no do cursor, os outros viram paragrafos")
    modelo = j._modelo_atual()
    runs = {r.texto: r for q in modelo.paragrafos for r in q.runs}
    checa(runs["mundo"].negrito and runs["mundo"].cor_hex == "FF0000", "negrito e cor voltam")
    checa(runs["Olá "].italico, "italico volta")
    checa(any(r.tamanho_meio_pt == 40 for q in modelo.paragrafos for r in q.runs), "tamanho volta")
    checa_igual(len(modelo.paragrafos), 3, "tres paragrafos no documento")
    checa(modelo.paragrafos[2].estilo is not None, "o estilo do ultimo paragrafo volta")
    checa(not any(r.negrito for r in modelo.paragrafos[0].runs if r.texto.startswith("antes")),
          "o texto de antes nao herda o negrito")
    checa_igual(p.textCursor().position(), len(texto(p)), "o cursor fica no fim da Parte")
    desfazer(p)
    checa_igual(texto(p), antes, "UM Ctrl+Z desfaz a insercao inteira")
    QTest.keyClick(p, Qt.Key.Key_Y, CTRL)
    drenar_eventos(1)
    checa(texto(p).endswith("Titulo da parte"), "e Ctrl+Y refaz")
    desfazer(p)

    secao("com selecao: troca a selecao")
    p.selectAll()
    p.partes_rapidas.inserir("bloco")
    checa(texto(p).startswith("Olá mundo") and "antes" not in texto(p), "a selecao some")
    desfazer(p)
    checa_igual(texto(p), antes, "e um Ctrl+Z devolve a selecao")

    secao("parte que nao existe")
    p.partes_rapidas.inserir("inexistente")
    checa_igual(texto(p), antes, "parte que nao existe: nada muda")
    fechar(j)
    limpar_galeria()


def testar_f3() -> None:
    secao("digitar o nome e apertar F3")
    limpar_galeria()
    galeria.gravar([parte("ass", "Atenciosamente,", "Fulano"), parte("casa", "residencia"),
                    parte("minha casa", "lar"), parte("end", "Rua 1")])
    j = janela()
    p = j.painel
    digitar(p, "Obrigado. ass")
    f3(p)
    checa_igual(texto(p), "Obrigado. Atenciosamente,\nFulano", "nome + F3 expande, em dois paragrafos")
    desfazer(p)
    checa_igual(texto(p), "Obrigado. ass", "UM Ctrl+Z devolve o nome digitado")
    checa_igual(p.textCursor().position(), len(texto(p)), "e o cursor fica depois do nome")
    f3(p)
    checa(texto(p).endswith("Fulano"), "F3 de novo expande")

    secao("o nome mais longo ganha; sem diferenca de caixa; so' no comeco da palavra")
    for entrada, esperado in (("quero MINHA casa", "quero lar"), ("a casa", "a residencia"),
                              ("encasa", "encasa"), ("EXPANDE end", "EXPANDE Rua 1"),
                              ("x\ncasa", "x\nresidencia")):
        j2 = janela()
        digitar(j2.painel, entrada)
        f3(j2.painel)
        checa_igual(texto(j2.painel), esperado, f"{entrada!r} + F3")
        fechar(j2)

    secao("contraprovas: sem nome, com selecao, sem galeria")
    j2 = janela()
    avisos = mensagens(j2.painel)
    digitar(j2.painel, "nada aqui")
    f3(j2.painel)
    checa_igual(texto(j2.painel), "nada aqui", "sem nome antes do cursor: nada muda")
    checa(any("Nenhuma Parte" in a for a in avisos), "e a barra de status explica")
    j2.painel.selectAll()
    f3(j2.painel)
    checa_igual(texto(j2.painel), "nada aqui", "com selecao: nada muda")
    fechar(j2)
    limpar_galeria()
    j2 = janela()
    digitar(j2.painel, "ass")
    f3(j2.painel)
    checa_igual(texto(j2.painel), "ass", "galeria vazia: o mesmo nome nao expande")
    fechar(j2)
    fechar(j)


def testar_excluir_e_menu() -> None:
    secao("menu Partes Rapidas da faixa: listar, inserir, excluir")
    limpar_galeria()
    galeria.gravar([parte("zeta", "ultimo"), parte("alfa", "primeiro")])
    j = janela()
    p = j.painel
    botoes = [b for b in j.faixa.findChildren(QToolButton) if b.accessibleName() == "Partes Rápidas"]
    checa_igual(len(botoes), 1, "o botao Partes Rapidas esta' na faixa Inserir")
    menu = botoes[0].menu()
    menu.aboutToShow.emit()
    nomes = [a.text() for a in menu.actions() if a.text() and not a.menu()]
    checa(nomes[-2:] == ["alfa", "zeta"], "as partes, em ordem alfabetica")
    checa("Salvar seleção na galeria..." in nomes and "Expandir Parte Rápida" in nomes,
          "e as duas acoes fixas")
    alfa = next(a for a in menu.actions() if a.text() == "alfa")
    checa("primeiro" in alfa.toolTip(), "a dica mostra o inicio do conteudo")
    alfa.trigger()
    checa_igual(texto(p), "primeiro", "o item do menu insere")
    checa(comandos.Definicao is not None and any(d.id == "partes_expandir" and d.atalhos == ("F3",)
                                                 for d in comandos.DEFINICOES),
          "o comando partes_expandir tem o atalho F3")

    submenu = next(a.menu() for a in menu.actions() if a.menu() is not None)
    original = partes_rapidas.confirmar
    partes_rapidas.confirmar = lambda *_a: False
    try:
        next(a for a in submenu.actions() if a.text() == "zeta").trigger()
        checa_igual([x.nome for x in galeria.carregar()], ["zeta", "alfa"], "excluir: 'nao' mantem")
        partes_rapidas.confirmar = lambda *_a: True
        next(a for a in submenu.actions() if a.text() == "zeta").trigger()
    finally:
        partes_rapidas.confirmar = original
    checa_igual([x.nome for x in galeria.carregar()], ["alfa"], "excluir: 'sim' tira so' ela")
    menu.aboutToShow.emit()
    checa("zeta" not in [a.text() for a in menu.actions()], "e o menu atualiza na proxima abertura")
    checa(not p.partes_rapidas.excluir("naoexiste", perguntar=False), "excluir o que nao existe: False")

    secao("documento protegido")
    p.somente_leitura = True
    menu.aboutToShow.emit()
    alfa = next(a for a in menu.actions() if a.text() == "alfa")
    checa(not alfa.isEnabled(), "protegido: o item de inserir fica desabilitado")
    antes = texto(p)
    checa(not p.partes_rapidas.inserir("alfa") and texto(p) == antes, "e inserir recusa")
    avisos = mensagens(p)
    f3(p)
    checa_igual(texto(p), antes, "F3 nao expande em documento protegido")
    for modo in ("leitura", "comentarios", "formulario", "final"):
        checa(not protecao.permitido(modo, "partes_salvar") and
              not protecao.permitido(modo, "partes_expandir"),
              f"modo {modo}: os comandos das Partes Rapidas estao travados")
    checa(not ({"partes_salvar", "partes_expandir"} & protecao.LEITURA),
          "nenhum entra em protecao.LEITURA (editam o texto)")
    p.somente_leitura = False
    del avisos
    fechar(j)
    limpar_galeria()


def main() -> int:
    testar_modelo()
    testar_arquivo()
    testar_salvar()
    testar_inserir()
    testar_f3()
    testar_excluir_e_menu()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
