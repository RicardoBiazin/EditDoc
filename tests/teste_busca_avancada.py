"""Busca avancada (0.1.42): expressoes regulares, caracteres especiais do Word, realce de todas as
ocorrencias com contador, substituir tudo, busca em cabecalho, rodape e notas, e Ir para (Ctrl+G).

- sem Qt (`modelo/busca_texto.py`): especiais, regex invalida em portugues, formas que travariam o
  `re` recusadas (com a contraprova de que o `re` as aceitaria), substituto com grupos, prazo;
- painel: regex com grupos, `^p` atravessando paragrafo, `^t`, `^l`, `^^`, `^#`, `^$`, substituto
  com `^p`, regex invalida que nunca derruba, substituir tudo num passo de desfazer, com o
  controle de alteracoes ligado;
- realce: contagem "n de N", fatias sem travar, pintura so' na tela (nao na impressao), some ao
  fechar a barra;
- todo o documento: cabecalho, rodape e notas (achar e substituir) e o corpo como padrao;
- Ir para: pagina, paragrafo, linha, titulo, nota, comentario, marcador e tabela; Ctrl+G real.
"""

from __future__ import annotations

import re
import time

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QColor, QImage, QTextCursor  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import busca  # noqa: E402
from editdoc.edicao import revisoes as ed_revisoes  # noqa: E402
from editdoc.edicao.busca import Opcoes  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface import dialogos_modais, ir_para  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.interface.painel_documento import PainelDocumento  # noqa: E402
from editdoc.modelo import busca_texto as bt  # noqa: E402
from editdoc.modelo.documento import (Documento, Marcador, Paragrafo, Run,  # noqa: E402
                                      Tabela, Linha, Celula)

CTRL = Qt.KeyboardModifier.ControlModifier


def novo(texto: str) -> PainelDocumento:
    painel = PainelDocumento("Calibri", 11)
    painel.setPlainText(texto)
    painel.document().clearUndoRedoStacks()
    painel.moveCursor(QTextCursor.MoveOperation.Start)
    return painel


def selecionado(painel) -> str:
    return painel.textCursor().selectedText()


def mensagem(e: Exception) -> str:
    return str(e)


# -- sem Qt -----------------------------------------------------------------------------------

def testar_modelo_especiais() -> None:
    secao("caracteres especiais do Word (sem Qt)")
    bl = bt.Blocos([(0, "um\tdois"), (8, "tres"), (13, "a^b 12 x")])

    def achar(texto, **kw):
        c = bt.adiante(bt.compilar(texto, **kw), bl, 0)
        return None if c is None else (c.ini, c.fim)

    checa_igual(achar("um^tdois"), (0, 7), "^t casa a tabulacao")
    checa_igual(achar("dois^ptres"), (3, 12), "^p casa o fim de paragrafo, atravessando os dois")
    checa_igual(achar("a^^b"), (13, 16), "^^ casa o proprio acento circunflexo")
    checa_igual(achar("^#^#"), (17, 19), "^# casa um algarismo (aqui, dois seguidos)")
    checa_igual(achar("^$^$^$^$"), (3, 7), "^$ casa uma letra por vez: as quatro de 'dois'")
    checa_igual(achar("^x"), None, "acento seguido de letra desconhecida e' texto literal")
    checa_igual(achar("a.b", maiusculas=True), None,
                "no modo simples o ponto e' ponto (nao e' curinga)")
    checa_igual(achar("a.b", regex=True), (13, 16), "no modo regex o ponto casa qualquer um")
    # Contraprova: o separador entre celulas/tabelas nao e' fim de paragrafo.
    lacuna = bt.Blocos([(0, "a"), (5, "b")])
    checa(bt.adiante(bt.compilar("a^pb"), lacuna, 0) is None,
          "^p nao atravessa o fim de celula (posicoes nao contiguas)")
    cont = bt.Blocos([(0, "a"), (2, "b")])
    checa(bt.adiante(bt.compilar("a^pb"), cont, 0) is not None,
          "contraprova: com blocos contiguos o mesmo ^p casa")


def testar_modelo_erros() -> None:
    secao("expressao invalida e formas perigosas viram mensagem, nunca excecao solta")
    for texto, trecho in (("[a", "falta o ]"), ("(", "falta o )"), (")", "sem o ("),
                          ("a**", "quantificadores"), ("*a", "não há o que repetir"),
                          (r"\q", "sequência"), ("(?<=a+)b", "largura fixa")):
        try:
            bt.compilar(texto, regex=True)
            checa(False, f"{texto!r} devia ser recusada")
        except bt.ErroDeBusca as erro:
            checa(trecho in mensagem(erro) and "Expressão regular inválida" in mensagem(erro),
                  f"{texto!r}: {erro}")
    for perigosa in ("(a+)+$", "(.*)*x", "(\\w+\\s*)+$", "(a|b|ab)+c", "(x+x+)+y", "(,(a+)+)*"):
        try:
            bt.compilar(perigosa, regex=True)
            checa(False, f"{perigosa!r} devia ser recusada")
        except bt.ErroDeBusca as erro:
            checa("pode travar" in mensagem(erro) or "complexa" in mensagem(erro),
                  f"{perigosa!r} recusada: {erro}")
    # Contraprova: o `re` aceitaria (e travaria): o que barra e' o filtro do EditDoc.
    checa(re.compile("(a+)+$") is not None, "contraprova: re.compile aceita (a+)+$ sem reclamar")
    for ok in ("(foo|bar)+", r"\d+(,\d+)*", "(ab+)+c", "(a|ab)+c", "[a-z]+@[a-z]+", r"(\d{3})-(\d{4})", "a{2,5}"):
        try:
            bt.compilar(ok, regex=True)
            checa(True, f"{ok!r} e' aceita")
        except bt.ErroDeBusca as erro:
            checa(False, f"{ok!r} devia ser aceita: {erro}")
    try:
        bt.compilar("x" * 501, regex=True)
        checa(False, "padrao de 501 caracteres devia ser recusado")
    except bt.ErroDeBusca as erro:
        checa("500" in mensagem(erro), f"tamanho do padrao limitado: {erro}")
    try:
        bt.compilar("a{5000}", regex=True)
        checa(False, "repeticao enorme devia ser recusada")
    except bt.ErroDeBusca as erro:
        checa("1000" in mensagem(erro), f"{{n,m}} enorme recusado: {erro}")
    try:
        bt.compilar("")
        checa(False, "padrao vazio devia ser recusado")
    except bt.ErroDeBusca:
        checa(True, "padrao vazio e' recusado")


def testar_modelo_substituto() -> None:
    secao("substituto: grupos, \\0, \\n, ^p e grupo que nao existe")
    p = bt.compilar(r"(\w+)@(?P<dom>\w+)", regex=True)
    bl = bt.Blocos([(0, "ana@casa")])
    m = bt.adiante(p, bl, 0).m
    checa_igual(bt.expandir(bt.compilar_substituto(r"\2: \1", p), m), "casa: ana", "\\2 e \\1")
    checa_igual(bt.expandir(bt.compilar_substituto(r"\g<dom>-\0", p), m), "casa-ana@casa",
                "\\g<nome> e \\0 (o trecho todo)")
    checa_igual(bt.expandir(bt.compilar_substituto(r"a\nb\tc\\d", p), m), "a\nb\tc\\d",
                "\\n vira fim de paragrafo, \\t tabulacao, \\\\ uma barra")
    checa_igual(bt.expandir(bt.compilar_substituto("a^pb^tc^ld^^e", p), m),
                "a\nb\tc d^e", "^p, ^t, ^l e ^^ no substituto")
    for ruim in (r"\3", r"\g<nada>"):
        try:
            bt.compilar_substituto(ruim, p)
            checa(False, f"{ruim!r} devia ser recusado")
        except bt.ErroDeBusca as erro:
            checa("grupo" in mensagem(erro), f"{ruim!r}: {erro}")
    simples = bt.compilar("a")
    checa_igual(bt.expandir(bt.compilar_substituto(r"\1 fica", simples), None), r"\1 fica",
                "no modo simples a barra e' barra")


def testar_modelo_prazo() -> None:
    secao("prazo: documento enorme nao trava, devolve o limite")
    bl = bt.Blocos([(i * 60, "x" * 59) for i in range(60000)])
    inicio = time.monotonic()
    try:
        bt.adiante(bt.compilar("nada", regex=False), bl, 0, bt.Prazo(0.000001))
        checa(False, "devia estourar o prazo")
    except bt.TempoEsgotado:
        checa(time.monotonic() - inicio < 1.5, "estourou o prazo e voltou em menos de 1,5 s")
    inicio = time.monotonic()
    achado = bt.adiante(bt.compilar("nada"), bl, 0, bt.Prazo(30))
    tempo = time.monotonic() - inicio
    checa(achado is None, f"contraprova: sem prazo curto percorre os 3,6 milhoes de caracteres "
                          f"({tempo:.2f} s)")


# -- painel -----------------------------------------------------------------------------------

def testar_regex() -> None:
    secao("regex no painel: casar, grupos, invalida e erro")
    painel = novo("pedido 123 e pedido 45, nada 7")
    ok = busca.localizar(painel, r"\d+", Opcoes(regex=True))
    checa(ok and selecionado(painel) == "123", "regex acha o primeiro numero")
    busca.localizar(painel, r"\d+", Opcoes(regex=True))
    checa_igual(selecionado(painel), "45", "e o segundo")
    n = busca.substituir_todas(painel, r"pedido (\d+)", r"N.\1", Opcoes(regex=True))
    checa_igual((n, painel.toPlainText()), (2, "N.123 e N.45, nada 7"), "grupo \\1 no substituto")
    painel.undo()
    checa_igual(painel.toPlainText(), "pedido 123 e pedido 45, nada 7",
                "um desfazer devolve as duas trocas")
    antes = painel.toPlainText()
    achado = busca.localizar_detalhe(painel, "(", Opcoes(regex=True))
    checa(achado.status == busca.ERRO and "falta o )" in achado.mensagem,
          f"regex invalida: mensagem em portugues ({achado.mensagem})")
    troca = busca.substituir_todas_detalhe(painel, "(", "x", Opcoes(regex=True))
    checa(troca.trocas == 0 and troca.status == busca.ERRO, "substituir com regex invalida: zero")
    checa_igual(busca.validar("(a", None, Opcoes(regex=True)) is not None, True,
                "validar acusa a expressao invalida")
    checa(busca.validar("(a)", r"\2", Opcoes(regex=True)) is not None,
          "validar acusa o grupo que nao existe no substituto")
    checa(busca.validar("(a)", r"\1", Opcoes(regex=True)) is None, "e deixa passar o que serve")
    troca = busca.substituir_todas_detalhe(painel, "pedido (\\d+)", r"\5", Opcoes(regex=True))
    checa(troca.status == busca.ERRO and painel.toPlainText() == antes,
          "grupo inexistente no substituto: nada muda")
    perigosa = busca.localizar_detalhe(painel, "(a+)+$", Opcoes(regex=True))
    checa(perigosa.status == busca.ERRO and "pode travar" in perigosa.mensagem,
          "forma que travaria: recusada com mensagem")
    # palavra inteira e maiusculas valem tambem na regex
    painel = novo("Gato gatos gato")
    busca.localizar(painel, "gat.", Opcoes(regex=True, palavra_inteira=True, maiusculas=True))
    checa_igual(selecionado(painel), "gato", "regex + palavra inteira + maiusculas: so' o 'gato'")


def testar_especiais_no_painel() -> None:
    secao("^p, ^t, ^l, ^^, ^# e ^$ no painel")
    painel = novo("um\ndois\nTres 42")
    ok = busca.localizar(painel, "um^pdois", Opcoes())
    checa(ok and selecionado(painel).replace(" ", "|") == "um|dois",
          "^p localiza atravessando o paragrafo (o Qt puro nao achava)")
    n = busca.substituir_todas(painel, "^p", " ", Opcoes())
    checa_igual((n, painel.toPlainText()), (2, "um dois Tres 42"), "^p trocado por espaco junta os paragrafos")
    painel.undo()
    checa_igual(painel.document().blockCount(), 3, "e um desfazer devolve os tres paragrafos")
    busca.substituir_todas(painel, " ", "^p", Opcoes())
    checa_igual(painel.document().blockCount(), 4, "substituto com ^p cria paragrafo")
    painel.undo()
    painel = novo("a b")
    busca.substituir_todas(painel, " ", "^t", Opcoes())
    checa_igual(painel.toPlainText(), "a\tb", "substituto ^t poe a tabulacao")
    busca.substituir_todas(painel, "^t", "^l", Opcoes())
    checa_igual(painel.document().firstBlock().text(), "a b", "^l poe a quebra de linha")
    checa_igual(painel.document().blockCount(), 1, "a quebra de linha nao cria paragrafo")
    busca.substituir_todas(painel, "^l", "^^", Opcoes())
    checa_igual(painel.toPlainText(), "a^b", "^^ no substituto e' um acento")
    # Tabela de verdade: as posicoes das celulas sao contiguas no Qt, e o ^p nao pode atravessa-las.
    from editdoc.ponte_qt import para_qt
    painel = PainelDocumento("Calibri", 11)
    para_qt.preencher(painel.document(), Documento(paragrafos=[
        Paragrafo(runs=[Run("antes")]),
        Tabela(colunas_tw=[4513, 4513], linhas=[
            Linha(celulas=[Celula(blocos=[Paragrafo(runs=[Run("a")])]),
                           Celula(blocos=[Paragrafo(runs=[Run("b")])])])]),
        Paragrafo(runs=[Run("depois")])]))
    painel.moveCursor(QTextCursor.MoveOperation.Start)
    checa(not busca.localizar(painel, "a^pb", Opcoes()), "^p nao atravessa o fim de celula")
    checa(not busca.localizar(painel, "b^pdepois", Opcoes()), "^p nao atravessa o fim de tabela")
    checa(busca.localizar(painel, "depois", Opcoes()), "o texto depois da tabela continua achavel")
    painel = novo("x^y 7 k")
    busca.localizar(painel, "x^^y", Opcoes())
    checa_igual(selecionado(painel), "x^y", "^^ no campo localizar casa o acento")
    busca.localizar(painel, "^#", Opcoes())
    checa_igual(selecionado(painel), "7", "^# casa um algarismo")
    busca.localizar(painel, "^$", Opcoes())
    checa_igual(selecionado(painel), "k", "^$ casa uma letra (depois do cursor)")


def testar_substituir_atual_regex() -> None:
    secao("substituir (um a um) com regex e grupos")
    painel = novo("a1 b2 c3")
    opcoes = Opcoes(regex=True)
    busca.localizar(painel, r"([a-z])(\d)", opcoes)
    busca.substituir_atual(painel, r"([a-z])(\d)", r"\2\1", opcoes)
    checa_igual(painel.toPlainText(), "1a b2 c3", "troca so' a ocorrencia selecionada, com os grupos")
    checa_igual(selecionado(painel), "b2", "e seleciona a proxima")
    painel.moveCursor(QTextCursor.MoveOperation.End)
    achado = busca.substituir_atual_detalhe(painel, r"([a-z])(\d)", "!", opcoes)
    checa(achado.status == busca.ACHOU, "sem selecao, so' localiza (volta ao inicio)")
    checa_igual(painel.toPlainText(), "1a b2 c3", "e nao troca nada")


def testar_controle_de_alteracoes() -> None:
    secao("substituir tudo com o controle de alteracoes ligado (regressao)")
    painel = novo("gato e gato")
    ed_revisoes.definir_controle(painel, True)
    n = busca.substituir_todas(painel, "gato", "cão", Opcoes())
    checa_igual(n, 2, "duas trocas")
    texto = painel.toPlainText()
    checa("cão" in texto and "gato" in texto,
          f"com o controle ligado o texto antigo fica (excluido) e o novo entra ({texto!r})")
    painel.undo()
    checa_igual(painel.toPlainText(), "gato e gato", "um desfazer devolve tudo")


# -- janela, realce e contador -----------------------------------------------------------------

def _janela(modelo: Documento | None = None, largura: int = 1100, altura: int = 800):
    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(largura, altura)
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


def _esperar_realce(janela, limite_s: float = 20.0) -> None:
    fim = time.monotonic() + limite_s
    while not janela.painel.realce.completo and time.monotonic() < fim:
        drenar_eventos(1)
        QTest.qWait(5)
    drenar_eventos(2)


def _doc_de_paragrafos(textos: list[str], **kw) -> Documento:
    return Documento(paragrafos=[Paragrafo(runs=[Run(t)]) for t in textos], **kw)


def _tinta_amarela(imagem: QImage) -> int:
    """Pixels do realce (amarelo translucido sobre o branco da folha)."""
    achados = 0
    for y in range(0, imagem.height(), 2):
        for x in range(0, imagem.width(), 2):
            c = QColor(imagem.pixel(x, y))
            if c.red() > 240 and c.green() > 215 and c.blue() < 200:
                achados += 1
    return achados


def testar_realce_e_contador() -> None:
    secao("realce das ocorrencias: contador n de N, pintura so' na tela, some ao fechar")
    janela = _janela(_doc_de_paragrafos(["casa azul", "a casa verde e a casa rosa", "sem nada",
                                         "CASA"]))
    painel, barra = janela.painel, janela.barra_busca
    QTest.keyClick(painel, Qt.Key.Key_F, CTRL)
    drenar_eventos()
    barra.definir_texto("casa")
    _esperar_realce(janela)
    checa_igual(painel.realce.total, 4, "quatro ocorrencias (ignora maiusculas)")
    checa_igual(barra.mensagem(), "4 ocorrências", "o rotulo conta as ocorrencias")
    QTest.keyClick(barra._procurar, Qt.Key.Key_Return)
    drenar_eventos()
    checa_igual(barra.mensagem(), "1 de 4", "Enter acha a primeira: '1 de 4'")
    QTest.keyClick(barra._procurar, Qt.Key.Key_Return)
    QTest.keyClick(barra._procurar, Qt.Key.Key_Return)
    drenar_eventos()
    checa_igual(barra.mensagem(), "3 de 4", "duas vezes mais: '3 de 4'")
    barra._anterior.click()
    drenar_eventos()
    checa_igual(barra.mensagem(), "2 de 4", "Anterior volta para '2 de 4'")
    barra._maiusculas.setChecked(True)
    _esperar_realce(janela)
    checa_igual(painel.realce.total, 3, "diferenciar maiusculas: tres")
    barra._maiusculas.setChecked(False)
    _esperar_realce(janela)

    # pintura: na tela, o realce aparece; no arquivo/impressao (tela=False), nao
    painel.moveCursor(QTextCursor.MoveOperation.End)
    painel.viewport().update()
    drenar_eventos()
    com = painel.viewport().grab().toImage()
    checa(_tinta_amarela(com) > 20, f"na tela ha' tinta de realce ({_tinta_amarela(com)} pontos)")
    from editdoc.interface import vista_paginas
    from PySide6.QtGui import QPainter, QTransform
    lay = painel.layout_pag
    cfg = lay.efetiva_da(0)
    escala = 0.5

    def folha(tela: bool) -> QImage:
        img = QImage(int(cfg.largura_tw * escala / 15) + 1, int(cfg.altura_tw * escala / 15) + 1,
                     QImage.Format.Format_ARGB32)
        img.fill(QColor("white"))
        pintor = QPainter(img)
        transf = QTransform().scale(escala / 15, escala / 15)
        vista_paginas.desenhar_folha(pintor, lay, 0, transf, None, None, False, False, tela)
        pintor.end()
        return img
    na_tela, impressa = folha(True), folha(False)
    checa(_tinta_amarela(na_tela) > 0, "desenhar_folha(tela=True) pinta o realce")
    checa_igual(_tinta_amarela(impressa), 0,
                "desenhar_folha(tela=False) (impressao e PDF) nao pinta nada")
    barra._destacar.setChecked(False)
    drenar_eventos()
    _esperar_realce(janela)
    checa_igual(_tinta_amarela(folha(True)), 0, "'Destacar todas' desligado: sem realce")
    checa_igual(painel.realce.total, 4, "mas o contador continua contando")
    barra._destacar.setChecked(True)
    _esperar_realce(janela)
    checa(_tinta_amarela(folha(True)) > 0, "ligado de novo: o realce volta")
    # nao vai para o arquivo
    from editdoc.formato_docx.escritor import escrever
    dados = escrever(janela._modelo_atual())
    modelo_relido, _a = ler(dados)
    checa_igual([sum(len(r.texto) for r in p.runs) for p in modelo_relido.paragrafos],
                [9, 26, 8, 4], "o arquivo gravado tem o texto e mais nada (sem realce)")
    barra.fechar()
    drenar_eventos()
    checa_igual(_tinta_amarela(folha(True)), 0, "fechar a barra tira o realce")
    checa(getattr(painel.documento_corpo(), "_realce_busca", None) is None,
          "e nao deixa dados no documento")
    _fechar(janela)


def testar_realce_acompanha_a_edicao() -> None:
    secao("editar o texto refaz a contagem")
    janela = _janela(_doc_de_paragrafos(["rato rato"]))
    painel, barra = janela.painel, janela.barra_busca
    barra.mostrar(substituir=False)
    barra.definir_texto("rato")
    _esperar_realce(janela)
    checa_igual(painel.realce.total, 2, "duas")
    painel.moveCursor(QTextCursor.MoveOperation.End)
    painel.insertPlainText(" rato")
    QTest.qWait(400)
    _esperar_realce(janela)
    checa_igual(painel.realce.total, 3, "digitar uma ocorrencia nova: tres")
    barra.definir_texto("(")
    barra._regex.setChecked(True)
    drenar_eventos()
    checa("falta o )" in barra.mensagem(), f"regex invalida no campo: a barra explica ({barra.mensagem()!r})")
    _fechar(janela)


def testar_barra_e_substituicao() -> None:
    secao("barra: opcoes, substituir tudo com a contagem e Esc")
    janela = _janela(_doc_de_paragrafos(["a1 b2", "c3"]))
    painel, barra = janela.painel, janela.barra_busca
    QTest.keyClick(painel, Qt.Key.Key_H, CTRL)
    drenar_eventos()
    checa(barra._regex.text() == "Usar expressões regulares" and not barra._regex.isChecked(),
          "opcao 'Usar expressões regulares' existe e comeca desligada")
    checa(barra._todo.text() == "Em todo o documento" and not barra._todo.isChecked(),
          "opcao 'Em todo o documento' existe e o corpo e' o padrao")
    checa(barra._destacar.text() == "Destacar todas" and barra._destacar.isChecked(),
          "opcao 'Destacar todas' existe")
    barra.definir_texto(r"([a-z])(\d)")
    barra._substituto.setText(r"\2\1")
    barra._regex.setChecked(True)
    _esperar_realce(janela)
    barra._trocar_tudo.click()
    drenar_eventos()
    checa_igual(painel.toPlainText(), "1a 2b\n3c", "Substituir tudo com regex e grupos")
    checa_igual(barra.mensagem(), "3 substituições", "a contagem aparece na barra")
    painel.undo()
    checa_igual(painel.toPlainText(), "a1 b2\nc3", "Ctrl+Z (um passo) devolve as tres")
    barra._substituto.setText(r"\9")
    barra._trocar_tudo.click()
    checa("grupo" in barra.mensagem(), f"substituto invalido: a barra explica ({barra.mensagem()!r})")
    checa_igual(painel.toPlainText(), "a1 b2\nc3", "e nada foi trocado")
    barra.definir_texto("zzz")
    barra._regex.setChecked(False)
    barra._substituto.setText("y")
    barra._trocar_tudo.click()
    checa_igual(barra.mensagem(), "0 substituições", "sem ocorrencias: zero substituicoes")
    QTest.keyClick(barra._procurar, Qt.Key.Key_Escape)
    drenar_eventos()
    checa(barra.isHidden(), "Esc fecha a barra")
    _fechar(janela)


def testar_documento_grande() -> None:
    secao("documento grande: a varredura vem em fatias e a busca respeita o prazo")
    textos = [f"linha {i} com algum texto comum para encher o paragrafo numero {i}"
              for i in range(12000)]
    textos[11999] = "o alvo esta aqui no fim"
    janela = _janela(_doc_de_paragrafos(textos))
    painel, barra = janela.painel, janela.barra_busca
    barra.mostrar(substituir=False)
    barra.definir_texto("texto comum")
    maior = 0.0
    inicio = time.monotonic()
    fim = inicio + 60
    while not painel.realce.completo and time.monotonic() < fim:
        t0 = time.monotonic()
        drenar_eventos(1)
        QTest.qWait(1)
        maior = max(maior, time.monotonic() - t0)
    checa(painel.realce.completo, "a varredura de 12 mil paragrafos termina")
    checa_igual(painel.realce.total, 11999, "e conta todas as ocorrencias")
    checa(maior < 3.0, f"nenhuma rodada de eventos ficou presa (maior: {maior:.2f} s)")
    t0 = time.monotonic()
    achado = busca.localizar_detalhe(painel, "alvo", Opcoes())
    checa(achado.status == busca.ACHOU and (time.monotonic() - t0) < 5,
          "localizar no fim de um documento grande volta a tempo")
    barra.fechar()
    _fechar(janela)


# -- todo o documento -------------------------------------------------------------------------

def _modelo_com_partes() -> Documento:
    modelo, _avisos = ler(fx.docx_com_notas())
    modelo.cabecalhos = {"padrao": [Paragrafo(runs=[Run("Relatório confidencial")])]}
    modelo.rodapes = {"padrao": [Paragrafo(runs=[Run("confidencial: página ")])]}
    return modelo


def testar_todo_o_documento() -> None:
    secao("em todo o documento: cabecalho, rodape e notas (achar e trocar)")
    janela = _janela(_modelo_com_partes())
    painel, barra = janela.painel, janela.barra_busca
    barra.mostrar(substituir=True)
    barra.definir_texto("confidencial")
    _esperar_realce(janela)
    checa_igual(painel.realce.total, 0, "padrao: so' o corpo (o termo nao esta' nele)")
    barra._todo.setChecked(True)
    _esperar_realce(janela)
    checa_igual(painel.realce.total, 2, "todo o documento: cabecalho e rodape")
    from editdoc.interface import vista_paginas
    from PySide6.QtGui import QPainter, QTransform
    lay = painel.layout_pag
    cfg = lay.efetiva_da(0)

    def faixas(tela: bool) -> QImage:
        img = QImage(int(cfg.largura_tw / 30) + 1, int(cfg.altura_tw / 30) + 1,
                     QImage.Format.Format_ARGB32)
        img.fill(QColor("white"))
        pintor = QPainter(img)
        vista_paginas.desenhar_faixas(pintor, lay, 0, QTransform().scale(1 / 30, 1 / 30),
                                      painel.total_de_paginas(), tela=tela)
        pintor.end()
        return img
    checa(_tinta_amarela(faixas(True)) > 0, "o realce aparece no cabecalho e no rodape, na tela")
    checa_igual(_tinta_amarela(faixas(False)), 0, "e nao na impressao (tela=False)")
    achado = busca.localizar_detalhe(painel, "confidencial", barra.opcoes())
    checa(achado.status == busca.ACHOU and achado.parte == "cabecalho"
          and painel.editando_faixa() is not None, "a primeira ocorrencia e' a do cabecalho (entra nele)")
    barra._proxima_botao.click()
    drenar_eventos()
    checa(painel.editando_faixa() is not None and painel.editando_faixa().onde == "rodape",
          "a seguinte e' a do rodape")
    barra._proxima_botao.click()
    drenar_eventos()
    checa(painel.editando_faixa() is not None and painel.editando_faixa().onde == "cabecalho",
          "e depois volta ao cabecalho (dando a volta)")
    painel.sair_da_faixa()
    barra.definir_texto("nota")
    _esperar_realce(janela)
    achado = busca.localizar_detalhe(painel, "Segunda nota", Opcoes(todo=True))
    checa(achado.status == busca.ACHOU and achado.parte == "nota"
          and painel.editando_nota() is not None, "acha dentro de uma nota (entra nela)")
    painel.sair_da_faixa()
    barra.definir_texto("confidencial")
    barra._substituto.setText("sigiloso")
    barra._trocar_tudo.click()
    drenar_eventos()
    checa_igual(barra.mensagem(), "2 substituições", "substituir tudo em todo o documento: duas")
    lay = painel.layout_pag
    textos = sorted(f.doc.toPlainText() for f in lay.faixas.todas())
    checa(any("Relatório sigiloso" in t for t in textos) and any("sigiloso: página" in t
                                                                for t in textos),
          f"cabecalho e rodape trocados ({textos})")
    checa(painel.editando_faixa() is None and painel.editando_nota() is None,
          "a edicao volta ao corpo, de onde saiu")
    # nota: troca e vai para o arquivo
    barra.definir_texto("Segunda nota")
    barra._substituto.setText("Nota dois")
    barra._trocar_tudo.click()
    drenar_eventos()
    checa_igual(barra.mensagem(), "1 substituição", "uma nota trocada")
    modelo = janela._modelo_atual()
    checa("Nota dois" in modelo.notas.obter("rodape", 2).texto(),
          "a troca na nota chegou ao modelo que se grava")
    barra._todo.setChecked(False)
    barra.definir_texto("sigiloso")
    drenar_eventos()
    achado = busca.localizar_detalhe(painel, "sigiloso", barra.opcoes())
    checa(achado.status == busca.NAO_ACHOU, "sem 'todo', o termo do cabecalho nao e' achado no corpo")
    _fechar(janela)


# -- Ir para -----------------------------------------------------------------------------------

def _modelo_para_ir() -> Documento:
    from editdoc.modelo.pagina import Pagina
    pars = [Paragrafo(runs=[Run("Introdução")], nivel=0),
            Paragrafo(runs=[Run("texto "), Run("", marca=Marcador("inicio", "Alvo")),
                            Run("marcado"), Run("", marca=Marcador("fim", "Alvo")),
                            Run(" fim")])]
    for i in range(160):
        pars.append(Paragrafo(runs=[Run(f"Parágrafo de enchimento {i}: " + "texto " * 20)]))
    pars.append(Paragrafo(runs=[Run("Conclusão")], nivel=0))
    pars.append(Tabela(colunas_tw=[4513, 4513], linhas=[
        Linha(celulas=[Celula(blocos=[Paragrafo(runs=[Run("a")])]),
                       Celula(blocos=[Paragrafo(runs=[Run("b")])])])]))
    pars.append(Paragrafo(runs=[Run("depois da tabela")]))
    return Documento(paragrafos=pars, pagina=Pagina())


def testar_ir_para() -> None:
    secao("Ir para: pagina, paragrafo, linha, titulo, marcador, tabela e erros")
    janela = _janela(_modelo_para_ir())
    painel = janela.painel
    total = painel.total_de_paginas()
    checa(total >= 3, f"o documento de teste tem varias paginas ({total})")
    checa_igual(ir_para.total(painel, "pagina"), total, "total de paginas")
    checa_igual(ir_para.ir_para(painel, "pagina", "2"), None, "ir para a pagina 2")
    checa_igual(painel.pagina_atual(), 1, "o cursor esta' na pagina 2")
    checa_igual(ir_para.ir_para(painel, "pagina", "+1"), None, "+1: a proxima pagina")
    checa_igual(painel.pagina_atual(), 2, "pagina 3")
    checa_igual(ir_para.ir_para(painel, "pagina", "-2"), None, "-2: duas para tras")
    checa_igual(painel.pagina_atual(), 0, "pagina 1")
    for ruim, trecho in (("0", "1 a"), (str(total + 1), "1 a"), ("abc", "não é um número"),
                         ("", "Digite")):
        checa(trecho in (ir_para.ir_para(painel, "pagina", ruim) or ""),
              f"pagina {ruim!r}: mensagem ({ir_para.ir_para(painel, 'pagina', ruim)})")
    checa_igual(ir_para.ir_para(painel, "paragrafo", "3"), None, "paragrafo 3")
    checa(painel.textCursor().block().text().startswith("Parágrafo de enchimento 0"),
          "o cursor esta' no terceiro paragrafo")
    checa_igual(ir_para.ir_para(painel, "linha", "1"), None, "linha 1")
    checa_igual(painel.textCursor().position(), 0, "no comeco do documento")
    checa_igual(ir_para.ir_para(painel, "linha", "3"), None, "linha 3")
    checa(painel.textCursor().position() > 0, "e anda no layout")
    checa_igual(ir_para.itens(painel, "titulo"), ["Introdução", "Conclusão"], "lista de titulos")
    checa_igual(ir_para.ir_para(painel, "titulo", "2"), None, "titulo 2")
    checa_igual(painel.textCursor().block().text(), "Conclusão", "no titulo Conclusão")
    checa_igual(ir_para.ir_para(painel, "titulo", "introdução"), None, "titulo pelo nome")
    checa_igual(painel.textCursor().block().text(), "Introdução", "no titulo Introdução")
    checa("chamado" in (ir_para.ir_para(painel, "titulo", "nao existe") or ""),
          "titulo que nao existe: mensagem")
    checa_igual(ir_para.itens(painel, "marcador"), ["Alvo"], "lista de marcadores")
    checa_igual(ir_para.ir_para(painel, "marcador", "Alvo"), None, "ir ao marcador")
    checa(painel.textCursor().block().text().startswith("texto "), "no paragrafo do marcador")
    checa("chamado" in (ir_para.ir_para(painel, "marcador", "Nada") or ""),
          "marcador que nao existe: mensagem")
    checa_igual(ir_para.total(painel, "tabela"), 1, "uma tabela")
    checa_igual(ir_para.ir_para(painel, "tabela", "1"), None, "ir a tabela 1")
    checa(painel.textCursor().currentTable() is not None, "o cursor esta' dentro da tabela")
    checa("1 a 1" in (ir_para.ir_para(painel, "tabela", "2") or ""), "tabela 2 nao existe")
    checa("não tem" in (ir_para.ir_para(painel, "comentario", "1") or ""),
          "sem comentarios: mensagem")
    _fechar(janela)


def testar_ir_para_notas_e_comentarios() -> None:
    secao("Ir para: nota de rodape, nota de fim e comentario")
    janela = _janela(_modelo_com_partes())
    painel = janela.painel
    checa_igual(ir_para.total(painel, "nota_rodape"), 4, "quatro notas de rodape")
    checa_igual(ir_para.total(painel, "nota_fim"), 1, "uma nota de fim")
    checa_igual(ir_para.ir_para(painel, "nota_rodape", "2"), None, "nota de rodape 2")
    cursor = painel.textCursor()
    checa(cursor.hasSelection() and painel.editando_nota() is None,
          "a referencia fica selecionada, no corpo")
    checa("Outra" in cursor.block().text(), "no paragrafo da segunda nota")
    checa_igual(ir_para.ir_para(painel, "nota_fim", "1"), None, "nota de fim 1")
    checa("nota de fim" in painel.textCursor().block().text(), "no paragrafo da nota de fim")
    _fechar(janela)
    import teste_comentarios as tc
    corpo = ('<w:p>' + tc.t("antes ") + tc.ini(1) + tc.t("trecho um") + tc.fim(1) + tc.ref(1)
             + '</w:p><w:p>' + tc.t("meio ") + tc.ini(2) + tc.t("trecho dois") + tc.fim(2)
             + tc.ref(2) + '</w:p>')
    docx = tc.docx_com_comentarios(corpo, [tc.comentario(1, "Ana", tc.t("um"), "1000000A"),
                                           tc.comentario(2, "Beto", tc.t("dois"), "1000000B")])
    modelo, _a = ler(docx)
    janela = _janela(modelo)
    painel = janela.painel
    checa_igual(ir_para.total(painel, "comentario"), 2, "dois comentarios")
    checa_igual(ir_para.ir_para(painel, "comentario", "2"), None, "comentario 2")
    checa_igual(painel.textCursor().selectedText(), "trecho dois", "seleciona o trecho comentado")
    checa_igual(ir_para.ir_para(painel, "comentario", "-1"), None, "-1: o anterior")
    checa_igual(painel.textCursor().selectedText(), "trecho um", "o primeiro comentario")
    _fechar(janela)


def testar_ctrl_g() -> None:
    secao("Ctrl+G abre o dialogo e o dialogo vai ao destino")
    janela = _janela(_modelo_para_ir())
    painel = janela.painel
    chamadas = []
    original = dialogos_modais.pedir_ir_para
    montado = {}

    def falso(pai, tipos, tipo_inicial, itens_de, total_de, aplicar):
        chamadas.append(tipo_inicial)
        dialogo = dialogos_modais.montar_dialogo_ir_para(pai, tipos, tipo_inicial, itens_de,
                                                         total_de, aplicar)
        montado["d"] = dialogo
        e = dialogo._estado
        # o usuario digita 2 e clica em "Ir para"
        e["texto"].setText("2")
        e["ir"].click()
        montado["resultado"] = dialogo.result()
        return True
    dialogos_modais.pedir_ir_para = falso
    try:
        QTest.keyClick(painel, Qt.Key.Key_G, CTRL)
        drenar_eventos()
    finally:
        dialogos_modais.pedir_ir_para = original
    checa_igual(chamadas, ["pagina"], "Ctrl+G abre o Ir para, na pagina")
    checa_igual(painel.pagina_atual(), 1, "e o dialogo levou o cursor a pagina 2")
    checa(montado["resultado"] == montado["d"].DialogCode.Accepted, "o dialogo fecha quando foi")
    # erro: o dialogo continua aberto e explica
    dialogo = dialogos_modais.montar_dialogo_ir_para(
        janela, ir_para.TIPOS, "pagina", lambda t: ir_para.itens(painel, t),
        lambda t: ir_para.total(painel, t), lambda t, v: ir_para.ir_para(painel, t, v))
    e = dialogo._estado
    e["texto"].setText("9999")
    e["ir"].click()
    checa("1 a" in e["mensagem"].text() and dialogo.result() != dialogo.DialogCode.Accepted,
          f"numero fora do intervalo: o dialogo explica e nao fecha ({e['mensagem'].text()!r})")
    e["lista"].setCurrentRow([i for i, (k, _r) in enumerate(ir_para.TIPOS) if k == "titulo"][0])
    checa(not e["escolha"].isHidden() and e["texto"].isHidden(),
          "titulo: o dialogo mostra a lista de destinos")
    checa_igual(e["escolha"].count(), 2, "com os dois titulos")
    e["escolha"].setCurrentIndex(1)
    e["ir"].click()
    checa_igual(painel.textCursor().block().text(), "Conclusão", "escolher o titulo leva a ele")
    dialogo.deleteLater()
    _fechar(janela)


def main() -> int:
    testar_modelo_especiais()
    testar_modelo_erros()
    testar_modelo_substituto()
    testar_modelo_prazo()
    testar_regex()
    testar_especiais_no_painel()
    testar_substituir_atual_regex()
    testar_controle_de_alteracoes()
    testar_realce_e_contador()
    testar_realce_acompanha_a_edicao()
    testar_barra_e_substituicao()
    testar_documento_grande()
    testar_todo_o_documento()
    testar_ir_para()
    testar_ir_para_notas_e_comentarios()
    testar_ctrl_g()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
