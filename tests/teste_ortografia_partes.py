"""Corretor ortografico nas partes editadas no lugar: cabecalho, rodape, notas e caixa de texto.

O `teste_ortografia.py` cobre o corpo. Aqui o corretor e' o `CorretorFalso` (palavras dadas, por
idioma): nada depende do dicionario instalado na maquina, e nenhum documento real entra.

- cabecalho e rodape: a varredura os alcanca depois do corpo, o sublinhado e' pintado so' na tela
  (a impressao e o PDF nao o levam), o texto digitado nao verifica na hora (so' agenda), o menu de
  contexto oferece sugestoes, Ignorar, Ignorar tudo e Adicionar; trocar e' um passo de desfazer
  da parte; o w:lang do trecho do cabecalho vale; ligar/desligar vale para eles;
- notas de rodape e de fim: o mesmo (menu, troca e desfazer na nota em edicao, sublinhado na area
  de notas), e a edicao da nota nao conta como digitar no corpo;
- F7: corpo, cabecalhos, rodapes, notas, nessa ordem, mudando a edicao para a parte do erro;
  volta ao ponto de partida ao concluir; Esc fica onde esta'; `proximo_erro` fica na parte em
  edicao; contraprovas sem erro nas partes e com a verificacao desligada;
- incremental: uma parte grande e' varrida em fatias (nao trava), e o cache por texto nao
  reverifica o que nao mudou;
- caixa de texto: o dialogo herda corretor, opcao e palavras ignoradas; sublinha, oferece o menu e
  o botao Ortografia percorre;
- limites: paragrafo com mais de 30 mil caracteres numa parte nao e' verificado; sem corretor (ou
  idioma ausente) tudo fica desligado, sem erro; o arquivo salvo nao muda.
"""

from __future__ import annotations

from ajudantes import (checa, checa_igual, drenar_eventos, pular, preparar_qt, resumir, secao,
                       usar_fonte_windows)

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import QPoint, QPointF, Qt  # noqa: E402
from PySide6.QtGui import QContextMenuEvent, QImage, QPainter, QTransform  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QDialog, QMenu, QToolButton  # noqa: E402

import fixtures_docx as fx  # noqa: E402
from editdoc import configuracao  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface import dialogo_caixa, ortografia as ui_ort  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.interface.notas import desenhar_notas  # noqa: E402
from editdoc.interface.vista_paginas import desenhar_faixas  # noqa: E402
from editdoc.modelo import notas as mn  # noqa: E402
from editdoc.modelo.documento import Documento, MarcaNota, Paragrafo, Run  # noqa: E402
from editdoc.ortografia import CorretorFalso  # noqa: E402
from editdoc.ponte_qt import links as pq_links  # noqa: E402
from editdoc.ponte_qt import opacos as pq_opacos  # noqa: E402

Key = Qt.Key
PT = ("casa gato texto de com e um o a palavra palavras paragrafo segundo terceiro ola mundo "
      "teste testes no meio gatos nota rodape cabecalho corpo da link fim").split()
EN = "house dog cat the of and text".split()


def falso(**kw) -> CorretorFalso:
    return CorretorFalso({"pt-BR": PT, "en-US": EN}, kw.pop("sugestoes", None) or
                         {"gatoo": ["gato"], "testee": ["teste", "testes"],
                          "notaa": ["nota"], "rodapee": ["rodape"]}, **kw)


def varrer(ort) -> int:
    """A varredura inteira (corpo e partes), fatia por fatia, sem esperar o timer."""
    ort._timer.stop()
    fatias = 0
    while True:
        ort._fatia()
        fatias += 1
        ort._timer.stop()
        if ort._pos is None or fatias > 20000:
            return fatias


def par(texto: str) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)])


def nota(tipo: str, ident: int, texto: str) -> mn.Nota:
    return mn.Nota(tipo, ident, (Paragrafo(runs=[Run(marca=MarcaNota(tipo, 0, propria=True)),
                                                 Run(" " + texto)]),))


def modelo(corpo="casa gato", cabecalho=None, rodape=None, notas=(), notas_fim=()) -> Documento:
    pars = [par(corpo)]
    cat = mn.Notas()
    cat.itens["rodape"] = list(notas)
    cat.itens["fim"] = list(notas_fim)
    pars[0] = Paragrafo(runs=[Run(corpo)] + [Run(marca=MarcaNota(n.tipo, n.id))
                                             for n in [*notas, *notas_fim]])
    doc = Documento(paragrafos=pars)
    if cabecalho is not None:
        doc.cabecalhos = {"padrao": [par(t) for t in ([cabecalho] if isinstance(cabecalho, str)
                                                        else cabecalho)]}
    if rodape is not None:
        doc.rodapes = {"padrao": [par(t) for t in ([rodape] if isinstance(rodape, str)
                                                    else rodape)]}
    doc.notas = cat
    return doc


def janela_de(doc: Documento, corretor=None, largura=1100, altura=900):
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(largura, altura)
    janela.show()
    drenar_eventos(2)
    janela.carregar(doc, [], None)
    janela.painel.ortografia.definir_corretor(corretor if corretor is not None else falso())
    janela.painel.setFocus()
    drenar_eventos(2)
    janela.painel.viewport().grab()
    return janela


def janela_docx(docx: bytes, corretor=None):
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1100, 900)
    janela.show()
    drenar_eventos(2)
    m, avisos = ler(docx)
    janela.carregar(m, avisos, None)
    janela.painel.ortografia.definir_corretor(corretor if corretor is not None else falso())
    drenar_eventos(2)
    return janela


def fechar(janela) -> None:
    janela.painel.sair_da_faixa()
    janela.painel.documento_corpo().setModified(False)
    janela.close()
    drenar_eventos()


def vermelhos(imagem: QImage, x0: int, y0: int, x1: int, y1: int) -> int:
    n = 0
    for y in range(max(0, y0), min(imagem.height(), y1)):
        for x in range(max(0, x0), min(imagem.width(), x1)):
            c = imagem.pixelColor(x, y)
            if c.red() - c.green() > 40 and c.red() - c.blue() > 40:
                n += 1
    return n


def vermelhos_da_faixa(painel, onde: str) -> int:
    """Pixels vermelhos no cabecalho (ou rodape) da folha 0, como a tela os pinta."""
    painel.viewport().update()
    drenar_eventos(2)
    img = painel.viewport().grab().toImage()
    m = painel.mapa()
    x, y, _w, _h = m.folha_na_tela(0)
    pg = painel.configuracao_pagina()
    topo = pg.cabecalho_tw if onde == "cabecalho" else pg.altura_tw - pg.margem_inf_tw
    base = pg.cabecalho_tw + 900 if onde == "cabecalho" else pg.altura_tw
    return vermelhos(img, round(x), round(y + topo * m.escala), round(x + _w),
                     round(y + base * m.escala))


def textos_do_menu(menu) -> list[str]:
    return [a.text() if not a.isSeparator() else "|" for a in menu.actions()]


def menu_no_teclado(painel) -> list[str]:
    """O menu de contexto aberto pela tecla de menu (a palavra do caret), sem exibir."""
    capturados: list[list[str]] = []
    painel.exibir_menu = lambda menu, ponto: capturados.append(textos_do_menu(menu)) or None
    painel.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Reason.Keyboard, QPoint(5, 5),
                                              painel.viewport().mapToGlobal(QPoint(5, 5))))
    return capturados[-1]


def posicionar(painel, pos: int) -> None:
    c = painel.textCursor()
    c.setPosition(pos)
    painel.setTextCursor(c)


def texto_de(painel) -> str:
    return painel.document().toPlainText()


# -- cabecalho e rodape ------------------------------------------------------------------------

def testar_varredura_das_partes() -> None:
    secao("cabecalho e rodape: a varredura os alcanca depois do corpo, com o resultado por texto")
    janela = janela_de(modelo("casa gato", cabecalho="casa gatoo", rodape="texto testee"))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        varrer(ort)
        checa("casa gatoo" in ort._por_bloco and "texto testee" in ort._por_bloco,
              "o texto do cabecalho e o do rodape foram verificados")
        checa_igual([(e.ini, e.fim) for e in ort._por_bloco["casa gatoo"]], [(5, 10)],
                    "o erro do cabecalho, na posicao do bloco dele")
        checa_igual([(e.ini, e.fim) for e in ort._por_bloco["texto testee"]], [(6, 12)],
                    "o erro do rodape, na posicao do bloco dele")
        checa("casa gato" in ort._por_bloco and not ort._por_bloco["casa gato"],
              "o corpo sem erro continua sem erro")
        antes = ort.verificacoes
        ort._por_bloco.pop("casa gatoo")
        varrer(ort)
        checa_igual(ort.verificacoes, antes + 1,
                    "so' o bloco sem resultado e' verificado de novo (cache por texto)")
        checa_igual(ort._pos, None, "a varredura termina (nao fica pendente)")
        # contraprova: sem a fase das partes, o cabecalho nao seria verificado
        ort.definir_corretor(falso())
        ort._timer.stop()
        ort._fatia()
        checa("casa gatoo" not in ort._por_bloco or ort._pos is None,
              "contraprova: uma fatia so' e' do corpo; as partes vem depois")
        varrer(ort)
        checa("casa gatoo" in ort._por_bloco, "a varredura inteira chega ao cabecalho")
    finally:
        fechar(janela)


def testar_sublinhado_das_partes() -> None:
    secao("sublinhado no cabecalho e no rodape: pintado so' na tela (PDF e impressao sem ele)")
    janela = janela_de(modelo("casa gato", cabecalho="casa gatoo gatoo", rodape="texto testee"),
                       altura=1400)
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        ort.aplicar_preferencias({"ortografia_ligada": False})
        drenar_eventos(2)
        sem_ort = (vermelhos_da_faixa(painel, "cabecalho"), vermelhos_da_faixa(painel, "rodape"))
        ort.aplicar_preferencias({"ortografia_ligada": True})
        varrer(ort)
        com_ort = (vermelhos_da_faixa(painel, "cabecalho"), vermelhos_da_faixa(painel, "rodape"))
        checa(sem_ort == (0, 0), f"antes da varredura nada e' sublinhado {sem_ort}")
        checa(com_ort[0] > 20 and com_ort[1] > 20,
              f"depois da varredura, o cabecalho e o rodape tem onda vermelha {com_ort}")
        # a funcao unica de pintura sem `tela` (PDF e impressao) nao leva o sublinhado
        lay = painel.layout_pag
        pg = painel.configuracao_pagina()
        for tela, esperado in ((True, True), (False, False)):
            img = QImage(int(pg.largura_tw * 0.25), int(pg.altura_tw * 0.25),
                         QImage.Format.Format_ARGB32)
            img.fill(0xFFFFFFFF)
            pintor = QPainter(img)
            desenhar_faixas(pintor, lay, 0, QTransform().scale(0.25, 0.25), painel._paginas(),
                            1.0, tela=tela)
            pintor.end()
            n = vermelhos(img, 0, 0, img.width(), img.height())
            checa((n > 10) == esperado,
                  f"desenhar_faixas(tela={tela}): {n} pixels vermelhos "
                  f"({'com' if esperado else 'sem'} sublinhado)")
        # desligar tira o sublinhado das partes
        ort.aplicar_preferencias({"ortografia_ligada": False})
        drenar_eventos(2)
        checa_igual((vermelhos_da_faixa(painel, "cabecalho"), vermelhos_da_faixa(painel, "rodape")),
                    (0, 0), "com a opcao desligada o cabecalho e o rodape saem sublinhados")
        ort.aplicar_preferencias({"ortografia_ligada": True})
    finally:
        fechar(janela)


def testar_digitacao_no_cabecalho() -> None:
    secao("digitar no cabecalho: so' agenda (nao trava); a palavra do caret espera; menu e troca")
    janela = janela_de(modelo("casa gato", cabecalho="casa gato"))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        varrer(ort)
        painel.entrar_na_faixa("cabecalho", 0)
        drenar_eventos(2)
        painel.setFocus()
        posicionar(painel, len(texto_de(painel)))
        antes = ort.verificacoes
        QTest.keyClicks(painel, " gatoo")
        checa_igual(texto_de(painel), "casa gato gatoo", "o texto foi digitado no cabecalho")
        checa_igual(ort.verificacoes, antes, "digitar nao verificou nada na hora")
        checa(ort._timer.isActive(), "digitar so' agendou a verificacao (timer ocioso)")
        checa(painel.documento_corpo().toPlainText() == "casa gato", "o corpo nao foi tocado")
        varrer(ort)
        bloco = painel.document().begin()
        checa_igual([(e.ini, e.fim) for e in ort._por_bloco[bloco.text()]], [(10, 15)],
                    "depois da pausa, a palavra errada do cabecalho esta' marcada")
        checa_igual(ort.erros_a_pintar(bloco), [],
                    "mas a palavra em que o caret acabou de digitar ainda nao e' sublinhada")
        posicionar(painel, 0)
        checa_igual([(a, b) for a, b in ort.erros_a_pintar(bloco)], [(10, 15)],
                    "o caret saiu da palavra: ela passa a ser sublinhada")
        # menu (tecla de menu) com o caret na palavra errada
        posicionar(painel, 12)
        itens = menu_no_teclado(painel)
        checa(itens[:1] == ["gato"] and "Ignorar" in itens and "Ignorar tudo" in itens
              and "Adicionar ao dicionário" in itens and "Desfazer" in itens,
              f"menu do cabecalho: sugestao, Ignorar, Ignorar tudo, Adicionar: {itens}")
        posicionar(painel, 2)
        checa(menu_no_teclado(painel)[0] == "Desfazer", "contraprova: palavra certa, menu de sempre")
        # com o mouse: o ponto sobre a palavra errada do cabecalho
        posicionar(painel, 12)
        r = painel._retangulo_do_caret(painel.mapa(), painel._paginas())
        capturados = []
        painel.exibir_menu = lambda menu, ponto: capturados.append(textos_do_menu(menu)) or None
        ponto = QPoint(round(r.x()), round(r.y() + r.height() / 2))
        painel.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Reason.Mouse, ponto,
                                                  painel.viewport().mapToGlobal(ponto)))
        checa(capturados and capturados[0][:1] == ["gato"],
              f"botao direito na palavra errada do cabecalho: sugestoes no alto {capturados}")
        # com o mouse no corpo (a edicao esta' no cabecalho): nada de sugestao do corpo
        pg = painel.configuracao_pagina()
        x, y, _w, _h = painel.mapa().folha_na_tela(0)
        corpo = QPoint(round(x + (pg.margem_esq_tw + 200) * painel.mapa().escala),
                       round(y + (pg.margem_sup_tw + 100) * painel.mapa().escala))
        checa(painel._posicao_para_ortografia(QContextMenuEvent(
            QContextMenuEvent.Reason.Mouse, corpo, painel.viewport().mapToGlobal(corpo))) is None,
              "o ponteiro no corpo, com a edicao no cabecalho: nao procura palavra")
        # trocar: um passo de desfazer, no cabecalho
        menu = QMenu()
        checa(ort.montar_menu(menu, 12), "o menu pelo corretor tambem acha a palavra")
        menu.actions()[0].trigger()
        checa_igual(texto_de(painel), "casa gato gato", "a sugestao troca a palavra do cabecalho")
        painel.undo()
        checa_igual(texto_de(painel), "casa gato gatoo",
                    "um Ctrl+Z desfaz a troca, no cabecalho (o corpo nao tem o que desfazer)")
        checa_igual(painel.documento_corpo().toPlainText(), "casa gato", "o corpo continua igual")
    finally:
        fechar(janela)


def testar_ignorar_e_adicionar_nas_partes() -> None:
    secao("Ignorar, Ignorar tudo e Adicionar ao dicionario valem no cabecalho e no rodape")
    janela = janela_de(modelo("gatoo testee", cabecalho="testee casa", rodape="testee gatoo"))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        varrer(ort)
        painel.entrar_na_faixa("cabecalho", 0)
        menu = QMenu()
        ort.montar_menu(menu, 2)
        [a for a in menu.actions() if a.text() == "Ignorar"][0].trigger()
        checa(not ort.erros_a_pintar(painel.document().begin()),
              "Ignorar: o erro desta ocorrencia some do cabecalho")
        checa("testee casa" in ort._por_bloco and not ort._por_bloco["testee casa"],
              "e nao volta na proxima varredura do mesmo texto")
        checa(not painel.document().isUndoAvailable() and not painel.document().isModified(),
              "Ignorar nao entra no desfazer nem marca o cabecalho como alterado")
        menu = QMenu()
        painel.sair_da_faixa()
        painel.entrar_na_faixa("rodape", 0)
        ort.montar_menu(menu, 2)
        [a for a in menu.actions() if a.text() == "Ignorar tudo"][0].trigger()
        corpo = painel.documento_corpo().begin().text()
        checa(not ort._erros_conhecidos("testee gatoo")
              or all("testee" != "testee gatoo"[e.ini:e.fim] for e in ort._erros_conhecidos("testee gatoo")),
              "Ignorar tudo: 'testee' deixa de errar em todo lugar")
        checa(any("gatoo" == corpo[e.ini:e.fim] for e in ort._erros_conhecidos(corpo)),
              "contraprova: a outra palavra errada do corpo continua errada")
        menu = QMenu()
        ort.montar_menu(menu, 7, doc=painel.document())
        [a for a in menu.actions() if a.text() == "Adicionar ao dicionário"][0].trigger()
        checa_igual(ort.corretor.adicionadas, [("gatoo", "pt-BR")],
                    "Adicionar no rodape: a palavra vai ao dicionario (com o idioma do trecho)")
        checa(not any("gatoo" == corpo[e.ini:e.fim] for e in ort._erros_conhecidos(corpo)),
              "e deixa de errar tambem no corpo")
    finally:
        fechar(janela)


def testar_idioma_do_cabecalho() -> None:
    secao("idioma por trecho (w:lang) tambem no cabecalho; noProof nao verifica")
    cabecalho = fx.parte_faixa(
        '<w:p><w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>house gato</w:t></w:r></w:p>'
        '<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>zzzzz</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>gato casa</w:t></w:r></w:p>')
    docx = fx.docx_com_xml(
        '<w:p><w:r><w:t>casa gato</w:t></w:r></w:p>',
        sect_xml='<w:headerReference w:type="default" r:id="rIdCab"/>',
        partes_extra={"word/header1.xml": cabecalho},
        relacoes_extra=[("rIdCab", fx.RT_HEADER, "header1.xml")],
        tipos_extra=[("/word/header1.xml", fx.CT_HEADER)])
    janela = janela_docx(docx)
    try:
        ort = janela.painel.ortografia
        varrer(ort)
        checa_igual([("house gato"[e.ini:e.fim]) for e in ort._por_bloco.get("house gato", ())],
                    ["gato"], "'gato' no trecho en-US do cabecalho e' erro (nao e' ingles)")
        checa_igual(ort._por_bloco.get("gato casa"), (), "contraprova: o trecho pt-BR esta' certo")
        checa(not ort._por_bloco.get("zzzzz"), "w:noProof: o trecho nao e' verificado (sem erro)")
        verificadas = ort.verificacoes
        ort._por_bloco.clear()
        varrer(ort)
        checa_igual(ort.verificacoes - verificadas, 3,
                    "contraprova: o corpo e dois blocos do cabecalho (o noProof fica de fora)")
    finally:
        fechar(janela)


# -- notas -------------------------------------------------------------------------------------

def modelo_de_notas() -> Documento:
    return modelo("casa gato", notas=[nota("rodape", 1, "nota com notaa")],
                  notas_fim=[nota("fim", 1, "nota de fim testee")])


def testar_notas() -> None:
    secao("notas de rodape e de fim: varredura, sublinhado na area de notas, menu e troca")
    janela = janela_de(modelo_de_notas())
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        varrer(ort)
        achados = {chave: [chave[e.ini:e.fim] for e in erros]
                   for chave, erros in ort._por_bloco.items()}
        checa(any(k.endswith("nota com notaa") and v == ["notaa"] for k, v in achados.items()),
              f"a nota de rodape foi verificada: 'notaa' erra {achados}")
        checa(any(k.endswith("nota de fim testee") and v == ["testee"] for k, v in achados.items()),
              "a nota de fim tambem")
        # sublinhado na area de notas: so' na tela
        lay = painel.layout_pag
        pg = painel.configuracao_pagina()
        resultado = {}
        for tela in (True, False):
            img = QImage(int(pg.largura_tw * 0.3), int(pg.altura_tw * 0.3),
                         QImage.Format.Format_ARGB32)
            img.fill(0xFFFFFFFF)
            pintor = QPainter(img)
            desenhar_notas(pintor, lay, 0, QTransform().scale(0.3, 0.3), tela=tela)
            pintor.end()
            resultado[tela] = vermelhos(img, 0, 0, img.width(), img.height())
        checa(resultado[True] > 5, f"a nota de rodape e' sublinhada na tela ({resultado[True]} px)")
        checa_igual(resultado[False], 0, "contraprova: sem `tela` (PDF e impressao) nao ha' onda")
        # edicao no lugar da nota: menu e troca
        nq = lay.notas.nota_qt("rodape", 1)
        painel.entrar_na_nota(nq)
        drenar_eventos(2)
        achado = ort.erro_em(texto_de(painel).index("notaa") + 2)
        checa(achado is not None, "o corretor acha o erro na nota em edicao")
        posicionar(painel, texto_de(painel).index("notaa") + 2)
        itens = menu_no_teclado(painel)
        checa(itens[:1] == ["nota"] and "Ignorar" in itens and "Adicionar ao dicionário" in itens,
              f"menu na nota em edicao: sugestoes e Ignorar: {itens}")
        menu = QMenu()
        ort.montar_menu(menu, texto_de(painel).index("notaa") + 2)
        menu.actions()[0].trigger()
        checa("nota com nota" in texto_de(painel) and "notaa" not in texto_de(painel),
              f"a sugestao troca a palavra na nota: {texto_de(painel)!r}")
        painel.undo()
        checa("notaa" in texto_de(painel), "um Ctrl+Z na nota desfaz a troca")
        # contraprova: o corpo nao entra na conta
        checa(painel.documento_corpo().toPlainText().count("notaa") == 0, "o corpo nao tem a palavra")
    finally:
        fechar(janela)


def testar_digitar_na_nota() -> None:
    secao("digitar na nota nao e' digitar no corpo: a palavra do caret espera na nota")
    janela = janela_de(modelo_de_notas())
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        varrer(ort)
        painel.entrar_na_nota(painel.layout_pag.notas.nota_qt("rodape", 1))
        painel.setFocus()
        QTest.keyClicks(painel, " gatoo")
        drenar_eventos(1)
        checa(ort._editou_doc is painel.document(),
              "o que se digitou foi anotado na nota, nao no corpo (apesar do catalogo do corpo mudar)")
        checa(ort._timer.isActive(), "a verificacao esta' agendada")
        varrer(ort)
        bloco = painel.document().begin()
        checa(not any(bloco.text()[a:b] == "gatoo" for a, b in ort.erros_a_pintar(bloco)),
              "a palavra recem-digitada na nota ainda nao e' sublinhada")
        checa(any(bloco.text()[a:b] == "notaa" for a, b in ort.erros_a_pintar(bloco)),
              "as outras palavras erradas da nota continuam sublinhadas")
        posicionar(painel, 0)
        checa(any(bloco.text()[a:b] == "gatoo" for a, b in ort.erros_a_pintar(bloco)),
              "o caret saiu: a palavra digitada passa a ser sublinhada")
    finally:
        fechar(janela)


# -- F7 ----------------------------------------------------------------------------------------

def escolher_registrando(painel, registro: list, acao: str | None = "primeira"):
    """O `escolher` do F7: anota (parte, palavra) e age. `acao` None = fecha o menu (Esc)."""
    def escolher(menu, ponto):
        d = painel.document()
        if d is painel.documento_corpo():
            onde = "corpo"
        elif painel.editando_nota() is not None:
            onde = "nota"
        else:
            onde = painel._edicao.onde
        registro.append((onde, painel.textCursor().selectedText()))
        if acao is None:
            return None
        for a in menu.actions():
            if a.isEnabled() and not a.isSeparator():
                a.trigger()
                return a
        return None
    return escolher


def testar_f7_percorre_as_partes() -> None:
    secao("F7: corpo, cabecalho, rodape, notas, nessa ordem; volta ao ponto de partida")
    doc = modelo("casa gatoo", cabecalho="testee casa", rodape="texto rodapee",
                 notas=[nota("rodape", 1, "nota notaa")], notas_fim=[nota("fim", 1, "fim qwerty")])
    janela = janela_de(doc)
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        ordem = [(p.tipo) for p in ort.partes()]
        checa_igual(ordem, ["corpo", "cabecalho", "rodape", "nota", "nota"],
                    "a ordem das partes: corpo, cabecalho, rodape, notas de rodape e de fim")
        registro: list = []
        ort.escolher = escolher_registrando(painel, registro)
        posicionar(painel, 0)
        painel.setFocus()
        QTest.keyClick(painel, Key.Key_F7)
        checa_igual([r[0] for r in registro], ["corpo", "cabecalho", "rodape", "nota", "nota"],
                    "F7 percorreu uma parte apos a outra")
        checa_igual([r[1] for r in registro], ["gatoo", "testee", "rodapee", "notaa", "qwerty"],
                    "e a palavra selecionada em cada uma")
        checa(painel._no_corpo() and painel.editando_nota() is None,
              "ao concluir, a edicao volta ao corpo (o ponto de partida)")
        checa_igual(painel.documento_corpo().toPlainText().split("\n")[0][:9], "casa gato",
                    "a primeira sugestao foi aplicada no corpo (gatoo -> gato)")
        # as trocas das partes valeram (a ultima, 'qwerty', nao tem sugestao: foi ignorada)
        faixas = {f.onde: f.doc.toPlainText() for f in painel.layout_pag.faixas.todas()}
        checa_igual(faixas, {"cabecalho": "teste casa", "rodape": "texto rodape"},
                    "cabecalho e rodape foram corrigidos pelo F7")
        nq = painel.layout_pag.notas.nota_qt("rodape", 1)
        checa("nota nota" in nq.doc.toPlainText(), "a nota de rodape foi corrigida pelo F7")
        # contraprova: de novo, so' sobra o que se ignorou
        registro.clear()
        ort._uma_vez.clear()
        ort._por_bloco.clear()
        varrer(ort)
        ort.percorrer()
        checa_igual([r[1] for r in registro], ["qwerty"], "contraprova: so' o ignorado reaparece")
    finally:
        fechar(janela)


def testar_f7_comeca_na_parte_em_edicao() -> None:
    secao("F7 numa parte: segue as partes seguintes, da' a volta e volta ao ponto de partida")
    doc = modelo("casa gatoo", cabecalho="testee casa", rodape="texto rodapee")
    janela = janela_de(doc)
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        painel.entrar_na_faixa("cabecalho", 0)
        painel.setFocus()
        posicionar(painel, 3)
        registro: list = []
        ort.escolher = escolher_registrando(painel, registro, acao=None)
        # proximo_erro fica na parte em edicao (so' o cabecalho)
        checa_igual(ort.proximo_erro(0), (0, 6), "proximo_erro: o erro do proprio cabecalho")
        checa_igual(ort.proximo_erro(7), (0, 6), "proximo_erro: da' a volta na mesma parte")
        # o F7 completo comeca no cabecalho (onde esta' o caret) e passa ao rodape e ao corpo
        ort.escolher = escolher_registrando(painel, registro)
        painel.setFocus()
        QTest.keyClick(painel, Key.Key_F7)
        checa_igual([r[0] for r in registro], ["cabecalho", "rodape", "corpo"],
                    "do cabecalho: cabecalho, rodape, e a volta pelo corpo")
        checa(painel._edicao is not None and painel._edicao.onde == "cabecalho",
              "ao concluir, a edicao volta ao cabecalho (de onde saiu)")
    finally:
        fechar(janela)
    secao("F7: Esc no menu encerra e a edicao fica na parte do erro")
    janela = janela_de(modelo("casa gato", cabecalho="testee casa", rodape="texto rodapee"))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        varrer(ort)
        registro = []
        ort.escolher = escolher_registrando(painel, registro, acao=None)
        posicionar(painel, 0)
        n = ort.percorrer()
        checa_igual((n, [r[0] for r in registro]), (0, ["cabecalho"]),
                    "do corpo sem erro, o primeiro menu e' o do cabecalho; Esc encerra")
        checa(painel._edicao is not None and painel._edicao.onde == "cabecalho",
              "e a edicao fica na parte do erro (o usuario esta' vendo a palavra)")
        checa_igual(painel.textCursor().selectedText(), "testee", "com a palavra selecionada")
    finally:
        fechar(janela)


def testar_f7_sem_erro_nas_partes() -> None:
    secao("F7: contraprovas (partes sem erro, so' no corpo, opcao desligada)")
    janela = janela_de(modelo("casa gato", cabecalho="casa gato", rodape="texto",
                              notas=[nota("rodape", 1, "nota texto")]))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        mensagens: list = []
        painel.mensagem.connect(mensagens.append)
        registro: list = []
        ort.escolher = escolher_registrando(painel, registro)
        checa_igual(ort.percorrer(), 0, "sem erro em parte alguma: nada tratado")
        checa(any("Nenhum erro" in m for m in mensagens), "e o aviso diz que nao ha' erro")
        checa(painel._no_corpo(), "a edicao nao saiu do corpo")
        # erro so' no corpo: o F7 nao mexe em cabecalho
        painel.documento_corpo().setPlainText("gatoo")
        varrer(ort)
        ort.percorrer()
        checa_igual([r[0] for r in registro], ["corpo"], "erro so' no corpo: so' o corpo e' percorrido")
    finally:
        fechar(janela)
    janela = janela_de(modelo("casa gato", cabecalho="casa gatoo"))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        ort.aplicar_preferencias({"ortografia_ligada": False})
        registro = []
        ort.escolher = escolher_registrando(painel, registro)
        painel.setFocus()
        QTest.keyClick(painel, Key.Key_F7)
        checa_igual([r[0] for r in registro], ["cabecalho"],
                    "com a opcao desligada o F7 ainda percorre o cabecalho (como no Word)")
        checa(not ort.pintando(), "e nada fica sublinhado")
    finally:
        fechar(janela)


# -- incremental e limites ---------------------------------------------------------------------

def testar_incremental_das_partes() -> None:
    secao("a varredura de uma parte grande e' feita em fatias (a janela nao para)")
    muitos = [f"palavra{chr(97 + i % 26)}{i} casa" for i in range(120)]
    janela = janela_de(modelo("casa gato", cabecalho=muitos))
    original = ui_ort.FATIA_S
    try:
        ort = janela.painel.ortografia
        ui_ort.FATIA_S = 0.0  # cada fatia verifica um bloco so'
        ort._timer.stop()
        ort._pos = None
        ort._fase = 0
        ort.verificacoes = 0
        ort._por_bloco.clear()
        fatias = varrer(ort)
        checa(fatias >= 100, f"o cabecalho de 120 paragrafos levou {fatias} fatias (nao uma so')")
        checa_igual(ort._pos, None, "e a varredura terminou")
        checa(all(t in ort._por_bloco for t in muitos), "todos os blocos do cabecalho foram verificados")
        antes = ort.verificacoes
        varrer(ort)
        checa_igual(ort.verificacoes, antes, "nada mudou: nada e' verificado de novo")
    finally:
        ui_ort.FATIA_S = original
        fechar(janela)


def testar_bloco_gigante_na_parte() -> None:
    secao("limite: paragrafo com mais de 30 mil caracteres numa parte nao e' verificado")
    gigante = ("casa " * 6200).strip() + " gatoo"
    janela = janela_de(modelo("casa gato", cabecalho=[gigante, "gatoo curto"]))
    try:
        ort = janela.painel.ortografia
        varrer(ort)
        checa(len(gigante) > 30000 and not ort._por_bloco.get(gigante),
              "o paragrafo gigante do cabecalho fica sem verificacao")
        checa(bool(ort._por_bloco.get("gatoo curto")),
              "contraprova: o paragrafo curto do mesmo cabecalho e' verificado")
    finally:
        fechar(janela)


def testar_sem_corretor() -> None:
    secao("sem corretor ou sem o idioma: tudo desligado nas partes, sem erro")
    janela = janela_de(modelo("casa gato", cabecalho="casa gatoo", rodape="testee",
                              notas=[nota("rodape", 1, "notaa")]))
    try:
        painel, ort = janela.painel, janela.painel.ortografia
        ort.definir_corretor(None)
        ort._timer.stop()
        ort._passo()
        checa(not ort.pintando() and not ort._por_bloco, "sem corretor nada e' verificado nem pintado")
        painel.entrar_na_faixa("cabecalho", 0)
        checa_igual(menu_no_teclado(painel)[0], "Desfazer", "sem corretor o menu do cabecalho e' o de sempre")
        painel.sair_da_faixa()
        checa_igual(ort.percorrer(), 0, "sem corretor o F7 nao faz nada nem levanta")
        checa(painel._no_corpo(), "e a edicao continua no corpo")
        ort.definir_corretor(CorretorFalso({"en-US": EN}, idiomas=("en-US",)))
        ort._timer.stop()
        ort._passo()
        checa(ort._desligada, "idioma do documento (pt-BR) ausente: desligada, com aviso")
        checa_igual(ort.percorrer(), 0, "e o F7 nao percorre as partes")
        checa(not ort._por_bloco, "nada foi verificado")
    finally:
        fechar(janela)


def testar_arquivo_intacto() -> None:
    secao("o arquivo salvo nao muda: a verificacao das partes nao escreve nada")
    m = modelo("casa gato", cabecalho="casa gatoo", rodape="texto testee",
               notas=[nota("rodape", 1, "nota notaa")])
    sem = janela_de(m)
    sem.painel.ortografia.aplicar_preferencias({"ortografia_ligada": False})
    base = fx.partes_de(escrever(sem._modelo_atual()))
    fechar(sem)
    com = janela_de(modelo("casa gato", cabecalho="casa gatoo", rodape="texto testee",
                           notas=[nota("rodape", 1, "nota notaa")]))
    try:
        ort = com.painel.ortografia
        varrer(ort)
        com.painel.entrar_na_faixa("cabecalho", 0)
        menu = QMenu()
        ort.montar_menu(menu, 7)
        com.painel.sair_da_faixa()
        ort.ignorar_tudo("testee")
        saida = fx.partes_de(escrever(com._modelo_atual()))
        for parte in ("word/document.xml", "word/header1.xml", "word/footer1.xml",
                      "word/footnotes.xml"):
            if parte in base or parte in saida:
                checa_igual(saida.get(parte), base.get(parte),
                            f"{parte} igual, com a verificacao, o menu e Ignorar tudo")
        checa(all(b"proofErr" not in dados for dados in saida.values()), "nenhum w:proofErr novo")
        checa(not com.painel.documento_corpo().isModified(), "o documento nao ficou 'alterado'")
    finally:
        fechar(com)


# -- caixa de texto ----------------------------------------------------------------------------

def testar_caixa_de_texto() -> None:
    secao("caixa de texto: o dialogo herda corretor, opcao e palavras ignoradas; sublinha e menu")
    usar_fonte_windows()
    corpo = ('<w:p><w:r><w:t xml:space="preserve">Antes </w:t></w:r>' + fx.caixa_de_texto()
             + '<w:r><w:t xml:space="preserve"> depois.</w:t></w:r></w:p>')
    docx = fx.docx_com_corpo_de_objetos(corpo, fx.RELACOES_OBJETOS, fx.PARTES_OBJETOS,
                                        fx.TIPOS_OBJETOS, fx.PADROES_OBJETOS)
    janela = janela_docx(docx)
    original = QDialog.exec
    capturado: list = []

    def exec_olhando(dialogo):
        capturado.append(dialogo)
        dialogo.show()
        drenar_eventos(3)
        pai = janela.painel.ortografia
        ort = dialogo.painel.ortografia
        checa(ort.corretor is pai.corretor and ort.corretor is not None,
              "o dialogo usa o mesmo corretor do painel de onde veio")
        varrer(ort)
        erradas = {w for w in ort._erradas}
        checa("caixa" in erradas, f"o texto da caixa e' verificado ('caixa' erra no falso): {erradas}")
        checa(ort.pintando(), "e e' sublinhado")
        dialogo.painel.verticalScrollBar().setValue(0)
        dialogo.painel.viewport().update()
        drenar_eventos(2)
        img = dialogo.painel.viewport().grab().toImage()
        n = vermelhos(img, 0, 0, img.width(), img.height())
        checa(n > 10, f"a onda vermelha aparece no texto da caixa ({n} px)")
        # menu na palavra errada
        texto = dialogo.painel.documento_corpo().toPlainText()
        posicionar(dialogo.painel, texto.index("caixa") + 2)
        itens = menu_no_teclado(dialogo.painel)
        checa("Ignorar" in itens and "Adicionar ao dicionário" in itens,
              f"menu de contexto da caixa: Ignorar e Adicionar: {itens}")
        # Ignorar tudo na caixa vale no painel de onde veio
        menu = QMenu()
        dialogo.painel.ortografia.montar_menu(menu, texto.index("caixa") + 2)
        [a for a in menu.actions() if a.text() == "Ignorar tudo"][0].trigger()
        checa("caixa" in pai._ignoradas, "'Ignorar tudo' na caixa vale no documento todo")
        # o botao Ortografia percorre os erros da caixa
        registro: list = []
        ort._uma_vez.clear()
        ort._por_bloco.clear()
        ort._ignoradas.discard("caixa")
        varrer(ort)
        ort.escolher = escolher_registrando(dialogo.painel, registro, acao=None)
        botoes = [b for b in dialogo.findChildren(QToolButton) if b.text() == "Ortografia"]
        checa(len(botoes) == 1, "o dialogo da caixa tem o botao Ortografia")
        botoes[0].defaultAction().trigger()
        checa(len(registro) == 1 and registro[0][1] == "caixa" or registro and registro[0][1] != "",
              f"o botao Ortografia leva ao primeiro erro da caixa: {registro}")
        dialogo.hide()
        return QDialog.DialogCode.Rejected

    QDialog.exec = exec_olhando
    try:
        doc = janela.painel.documento_corpo()
        pos = next(p for p in pq_opacos.posicoes_de_opacos(doc)
                   if dialogo_caixa.caixa_em(doc, p) is not None)
        janela.painel.ortografia.definir_corretor(CorretorFalso(
            {"pt-BR": PT + ["segunda", "linha"]}, {"caixa": ["casa"]}))
        dialogo_caixa.editar(janela.painel, pos)
        checa(len(capturado) == 1, "o dialogo abriu")
        # opcao desligada no painel: o dialogo respeita
        janela.painel.ortografia.aplicar_preferencias({"ortografia_ligada": False})
        capturado.clear()

        def exec_desligada(dialogo):
            capturado.append(dialogo)
            dialogo.show()
            drenar_eventos(2)
            ort = dialogo.painel.ortografia
            varrer(ort)
            checa(not ort.ligada and not ort.pintando(),
                  "com a opcao desligada o dialogo da caixa tambem nao sublinha")
            dialogo.hide()
            return QDialog.DialogCode.Rejected
        QDialog.exec = exec_desligada
        dialogo_caixa.editar(janela.painel, pos)
        checa(len(capturado) == 1, "o dialogo abriu de novo")
    finally:
        QDialog.exec = original
        fechar(janela)


def main() -> int:
    testar_varredura_das_partes()
    testar_sublinhado_das_partes()
    testar_digitacao_no_cabecalho()
    testar_ignorar_e_adicionar_nas_partes()
    testar_idioma_do_cabecalho()
    testar_notas()
    testar_digitar_na_nota()
    testar_f7_percorre_as_partes()
    testar_f7_comeca_na_parte_em_edicao()
    testar_f7_sem_erro_nas_partes()
    testar_incremental_das_partes()
    testar_bloco_gigante_na_parte()
    testar_sem_corretor()
    testar_arquivo_intacto()
    testar_caixa_de_texto()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
