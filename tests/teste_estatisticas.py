"""Contar palavras (0.1.42): paginas, palavras, caracteres com e sem espacos, paragrafos e linhas.

- sem Qt (`modelo/estatisticas.py`): a soma de partes (corpo, notas, caixas) sem juntar palavras;
- painel: o corpo, a opcao de incluir notas e caixas de texto, a selecao (palavras, paragrafos,
  linhas, paginas), as paginas de um documento longo;
- janela: o rotulo da barra de status ("Palavras: n" e "Palavras: s de n" com selecao), o clique
  nele e o botao da aba Revisao abrem o dialogo; o dialogo mostra as seis linhas, a opcao muda o
  resultado e a selecao a desliga;
- contraprovas: a contagem muda quando o texto muda; nota e caixa so' entram com a opcao.
"""

from __future__ import annotations

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QTextCursor  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QPushButton, QToolButton  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import estatisticas as ed  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface import dialogos_modais  # noqa: E402
from editdoc.interface.faixa import ABA_REVISAO  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.modelo import estatisticas as mod  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run  # noqa: E402


def _janela(modelo: Documento | None = None):
    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1100, 800)
    janela.show()
    if modelo is not None:
        janela.carregar(modelo, [], None)
    janela.painel.setFocus()
    drenar_eventos()
    janela.painel.viewport().grab()
    return janela


def _fechar(janela) -> None:
    janela.painel.sair_da_faixa()
    janela.painel.documento_corpo().setModified(False)
    janela.close()


def _modelo(textos: list[str], **kw) -> Documento:
    return Documento(paragrafos=[Paragrafo(runs=[Run(t)] if t else []) for t in textos], **kw)


def _selecionar(painel, ini: int, fim: int) -> None:
    c = QTextCursor(painel.document())
    c.setPosition(ini)
    c.setPosition(fim, QTextCursor.MoveMode.KeepAnchor)
    painel.setTextCursor(c)


def testar_modelo() -> None:
    secao("modelo sem Qt: soma de partes, palavras nao se juntam")
    e = mod.montar(["um dois", "tres"], 2, 3, 4)
    checa_igual((e.paginas, e.palavras, e.caracteres, e.caracteres_sem_espacos, e.paragrafos,
                 e.linhas), (2, 3, 11, 10, 3, 4), "cada parte contada e somada")
    juntas = mod.contar("um dois tres").palavras
    checa_igual((juntas, e.palavras), (3, 3), "mesma conta que o texto junto, quando ha' espaco")
    emendadas = mod.montar(["fim", "comeco"], 1, 1, 1)
    checa_igual(emendadas.palavras, 2, "o fim de uma parte nao cola no comeco da outra")
    checa_igual([r for r, _v in e.linhas_do_dialogo()],
                ["Páginas", "Palavras", "Caracteres (sem espaços)", "Caracteres (com espaços)",
                 "Parágrafos", "Linhas"], "as seis linhas do dialogo, na ordem do Word")
    objeto = mod.montar(["a￼b c"], 1, 1, 1)
    checa_igual((objeto.palavras, objeto.caracteres), (2, 4), "o caractere de objeto (U+FFFC) nao conta")


def testar_painel() -> None:
    secao("painel: corpo, linhas, paragrafos, paginas e a selecao")
    janela = _janela(_modelo(["um dois três", "", "quatro cinco"]))
    painel = janela.painel
    e, selecao = ed.contar(painel)
    checa(not selecao, "sem selecao: o documento")
    checa_igual((e.palavras, e.caracteres, e.caracteres_sem_espacos, e.paragrafos),
                (5, 24, 21, 3), "palavras, caracteres com e sem espacos, paragrafos")
    checa_igual(e.linhas, 3, "tres linhas (o paragrafo vazio vale uma)")
    checa_igual(e.paginas, 1, "uma pagina")
    # contraprova: o resultado acompanha o texto
    painel.moveCursor(QTextCursor.MoveOperation.End)
    painel.insertPlainText(" seis")
    e2, _s = ed.contar(painel)
    checa_igual((e2.palavras, e2.caracteres), (6, 29), "digitar muda a contagem")
    # selecao: so' o trecho
    _selecionar(painel, 0, 6)
    e3, selecao = ed.contar(painel)
    checa(selecao, "com selecao: a selecao")
    checa_igual((e3.palavras, e3.caracteres, e3.paragrafos, e3.linhas, e3.paginas),
                (2, 6, 1, 1, 1), "duas palavras (um e dois), seis caracteres, um paragrafo")
    _selecionar(painel, 0, painel.document().characterCount() - 1)
    e4, _s = ed.contar(painel)
    checa_igual((e4.palavras, e4.paragrafos, e4.linhas), (6, 3, 3),
                "selecionar tudo: as mesmas palavras, tres paragrafos, tres linhas")
    _fechar(janela)

    longo = _modelo([f"Parágrafo {i}: " + "texto " * 30 for i in range(150)])
    janela = _janela(longo)
    painel = janela.painel
    e, _s = ed.contar(painel)
    checa(e.paginas == painel.total_de_paginas() and e.paginas >= 3,
          f"documento longo: {e.paginas} paginas, as do painel")
    checa(e.linhas > e.paragrafos, f"linhas ({e.linhas}) passam dos paragrafos ({e.paragrafos}): "
                                   "paragrafos longos quebram em varias linhas")
    ini = painel.document().findBlockByNumber(1).position()
    fim = painel.document().findBlockByNumber(140).position()
    _selecionar(painel, ini, fim)
    e2, _s = ed.contar(painel)
    checa(e2.paginas >= 2, f"a selecao atravessa paginas ({e2.paginas})")
    checa_igual(e2.paragrafos, 140, "e conta os paragrafos tocados")
    _fechar(janela)


def testar_notas_e_caixas() -> None:
    secao("notas de rodape, de fim e caixas de texto: so' com a opcao")
    modelo, _a = ler(fx.docx_com_notas())
    janela = _janela(modelo)
    painel = janela.painel
    sem, _s = ed.contar(painel, incluir=False)
    com, _s = ed.contar(painel, incluir=True)
    checa_igual(sem.palavras, 19, "so' o corpo: 19 palavras")
    checa_igual(com.palavras - sem.palavras, 20,
                "com a opcao entram as 20 palavras das quatro notas de rodape e da de fim")
    checa(com.caracteres > sem.caracteres and com.paragrafos == sem.paragrafos,
          "os caracteres crescem; os paragrafos do corpo nao mudam")
    _fechar(janela)
    docx = fx.docx_com_corpo_de_objetos(
        '<w:p>' + fx.caixa_de_texto() + '</w:p>',
        [("rId60", fx.RT_LINK, "https://exemplo.invalid/x", "External")])
    modelo, _a = ler(docx)
    janela = _janela(modelo)
    painel = janela.painel
    sem, _s = ed.contar(painel, incluir=False)
    com, _s = ed.contar(painel, incluir=True)
    checa_igual(com.palavras - sem.palavras, 7,
                "a caixa de texto (Texto da caixa / Segunda linha com link) soma 7 palavras")
    _fechar(janela)


def testar_janela() -> None:
    secao("barra de status, dialogo e botao da aba Revisao")
    janela = _janela(_modelo(["um dois três", "quatro cinco"]))
    painel = janela.painel
    janela.atualizar_estatisticas()
    botao = janela._rotulo_palavras
    checa(isinstance(botao, QPushButton) and botao.text() == "Palavras: 5",
          "a contagem da barra de status e' um botao: 'Palavras: 5'")
    _selecionar(painel, 0, 6)
    janela.atualizar_estatisticas()
    checa_igual(botao.text(), "Palavras: 2 de 5", "com selecao: 'Palavras: 2 de 5', como o Word")
    _selecionar(painel, 3, 3)
    janela.atualizar_estatisticas()
    checa_igual(botao.text(), "Palavras: 5", "sem selecao: volta ao total")

    abertos = []
    original = dialogos_modais.mostrar_estatisticas

    def falso(pai, calcular):
        dialogo = dialogos_modais.montar_dialogo_estatisticas(pai, calcular)
        abertos.append(dialogo)
    dialogos_modais.mostrar_estatisticas = falso
    try:
        QTest.mouseClick(botao, Qt.MouseButton.LeftButton)
        drenar_eventos()
        checa_igual(len(abertos), 1, "clicar na contagem da barra de status abre o dialogo")
        janela.faixa.abrir_aba(ABA_REVISAO)
        drenar_eventos()
        botoes = [b for b in janela.faixa.findChildren(QToolButton) if b.text() == "Contar palavras"]
        checa(botoes, "a aba Revisao tem o botao 'Contar palavras'")
        if botoes:
            botoes[0].click()
            drenar_eventos()
            checa_igual(len(abertos), 2, "e o botao abre o mesmo dialogo")
        janela.comandos.acao("contar_palavras").trigger()
        drenar_eventos()
        checa_igual(len(abertos), 3, "a acao Contar palavras tambem")
    finally:
        dialogos_modais.mostrar_estatisticas = original
    dialogo = abertos[0]
    estado = dialogo._estado
    valores = {r: v.text() for r, v in estado["valores"].items()}
    checa_igual(list(valores), ["Páginas", "Palavras", "Caracteres (sem espaços)",
                                "Caracteres (com espaços)", "Parágrafos", "Linhas"],
                "o dialogo mostra as seis linhas")
    checa_igual(valores["Palavras"], "5", "palavras: 5")
    checa_igual(valores["Parágrafos"], "2", "paragrafos: 2")
    checa_igual(estado["titulo"].text(), "Contagem do documento", "titulo: documento")
    checa(estado["incluir"].isEnabled(), "a opcao de notas e caixas esta' disponivel")
    # o dialogo da selecao
    _selecionar(painel, 0, 6)
    dlg2 = dialogos_modais.montar_dialogo_estatisticas(janela, janela._calcular_estatisticas)
    est2 = dlg2._estado
    checa_igual(est2["titulo"].text(), "Contagem da seleção", "com selecao: titulo da selecao")
    checa_igual(est2["valores"]["Palavras"].text(), "2", "duas palavras na selecao")
    checa(not est2["incluir"].isEnabled(), "e a opcao de notas e caixas fica desligada")
    dlg2.deleteLater()
    abertos[0].deleteLater()
    _fechar(janela)


def testar_dialogo_com_opcao() -> None:
    secao("dialogo: marcar e desmarcar 'Incluir notas...' muda a contagem")
    modelo, _a = ler(fx.docx_com_notas())
    janela = _janela(modelo)
    dialogo = dialogos_modais.montar_dialogo_estatisticas(janela, janela._calcular_estatisticas)
    estado = dialogo._estado
    com = int(estado["valores"]["Palavras"].text())
    estado["incluir"].setChecked(False)
    sem = int(estado["valores"]["Palavras"].text())
    checa_igual((sem, com), (19, 39), "sem a opcao 19 palavras; com ela, 39")
    estado["incluir"].setChecked(True)
    checa_igual(int(estado["valores"]["Palavras"].text()), 39, "marcar de novo volta a 39")
    dialogo.deleteLater()
    _fechar(janela)


def main() -> int:
    testar_modelo()
    testar_painel()
    testar_notas_e_caixas()
    testar_janela()
    testar_dialogo_com_opcao()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
