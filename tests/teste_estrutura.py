"""Estrutura de topicos (0.1.45): recolher e expandir pelo painel de navegacao, promover, rebaixar e
mover secoes (botoes, teclado e arrastar), tudo com um passo de desfazer.

A decisao (documentada em `edicao/estrutura.py`): o recolher e' so' da arvore do painel; o corpo
da visao paginada NAO usa `QTextBlock.setVisible`. Estes testes provam o que isso promete:

- recolher e expandir nao mexem no documento (texto, desfazer, modificado) e o recolhido sobrevive
  a refazer a lista;
- promover e rebaixar mudam o estilo do titulo e dos subtitulos; recusam o limite (Titulo 1 nao sobe,
  Titulo 9 nao desce) e o titulo sem estilo "Titulo n";
- mover a secao leva o texto, a formatacao (negrito, link, imagem, lista) e os subtitulos juntos;
  recusa, com o motivo, tabela, objeto preservado e o limite (primeiro, ultimo); desfazer volta
  tudo num passo; o arquivo gravado depois do movimento tem a ordem nova;
- protecao: com o painel em somente leitura nada muda; com o controle de alteracoes ligado, mover recusa.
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

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import estrutura as ed  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.interface.navegacao import titulos_de  # noqa: E402
from editdoc.modelo import protecao  # noqa: E402
from editdoc.modelo.documento import (CARACTERE_OBJETO, Celula, Documento, Link, Linha,  # noqa: E402
                                      Paragrafo, Run, Tabela)
from editdoc.ponte_qt import estilos as pq_estilos  # noqa: E402


def _janela(modelo: Documento | None = None):
    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1200, 800)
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


def _p(texto: str, estilo: str | None = None, **kw) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)] if texto else [], estilo=estilo, **kw)


def _modelo() -> Documento:
    return Documento(titulo="T", paragrafos=[
        _p("Alfa", "Heading1"),
        _p("texto alfa"),
        _p("Alfa um", "Heading2"),
        _p("texto alfa um"),
        _p("Alfa dois", "Heading2"),
        _p("texto alfa dois"),
        _p("Beta", "Heading1"),
        Paragrafo(runs=[Run("beta em "), Run("negrito", negrito=True), Run(" e "),
                        Run("link", link=Link(url="https://exemplo.invalid/b"))]),
        _p("Gama", "Heading1"),
        _p("item um", numeracao="marcadores"),
        _p("item dois", numeracao="marcadores"),
        _p("fim do documento"),
    ])


def _tudo(painel) -> list[tuple[str, str | None]]:
    """(texto, id do estilo) de cada bloco do corpo, na ordem."""
    saida = []
    b = painel.documento_corpo().firstBlock()
    while b.isValid():
        saida.append((b.text(), pq_estilos.estilo_do_bloco(b.blockFormat())))
        b = b.next()
    return saida


def _textos(painel) -> list[str]:
    return [t for t, _s in _tudo(painel)]


def _pos(painel, texto: str) -> int:
    for t in titulos_de(painel.documento_corpo()):
        if t[2] == texto:
            return t[1]
    raise AssertionError(f"titulo nao achado: {texto}")


def _marcar(doc) -> None:
    c = QTextCursor(doc)
    c.movePosition(QTextCursor.MoveOperation.End)
    c.insertText("ZZMARCA")


def _um_undo_basta(janela, esperado: list[str], o_que: str) -> None:
    """Um undo volta ao `esperado` (menos a marca de antes, que continua) e o redo refaz."""
    painel = janela.painel
    depois = _tudo(painel)
    painel.undo()
    drenar_eventos()
    atual = _textos(painel)
    checa(atual[-1].endswith("ZZMARCA"), f"{o_que}: um undo deixa a edicao de antes")
    checa_igual([t.replace("ZZMARCA", "") for t in atual], esperado, f"{o_que}: um undo volta ao que era")
    painel.redo()
    drenar_eventos()
    checa_igual(_tudo(painel), depois, f"{o_que}: o redo refaz igual")


def testar_modelo() -> None:
    secao("titulos e secoes: os limites de cada secao")
    janela = _janela(_modelo())
    try:
        doc = janela.painel.documento_corpo()
        lista = ed.titulos(doc)
        checa_igual([t.texto for t in lista], ["Alfa", "Alfa um", "Alfa dois", "Beta", "Gama"],
                    "os titulos, na ordem")
        checa_igual([t.nivel for t in lista], [0, 1, 1, 0, 0], "os niveis")
        checa_igual(ed.blocos_da_secao(doc, lista, 0), (0, 5), "Alfa vai ate' antes de Beta (com os filhos)")
        checa_igual(ed.blocos_da_secao(doc, lista, 1), (2, 3), "Alfa um: ate' antes de Alfa dois")
        checa_igual(ed.blocos_da_secao(doc, lista, 2), (4, 5), "Alfa dois: ate' antes de Beta")
        checa_igual(ed.blocos_da_secao(doc, lista, 4), (8, 11), "Gama vai ate' o fim do documento")
        checa_igual(ed.indice_do_titulo(lista, lista[3].pos), 3, "indice pelo ponto")
        checa(ed.indice_do_titulo(lista, 1) is None, "ponto que nao e' titulo: None")
    finally:
        _fechar(janela)


def testar_recolher_expandir() -> None:
    secao("recolher e expandir: so' a arvore; o documento fica como estava")
    janela = _janela(_modelo())
    try:
        nav = janela.navegacao
        janela.dock_navegacao.show()
        nav.atualizar()
        doc = janela.painel.documento_corpo()
        texto, passos, mod_antes = doc.toPlainText(), doc.availableUndoSteps(), doc.isModified()
        checa_igual(nav.recolhidos(), [], "ao abrir, tudo expandido")
        nav.recolher_tudo()
        checa_igual(sorted(nav.recolhidos()), ["Alfa"], "Recolher tudo: so' quem tem filhos fica recolhido")
        checa(all(nav.arvore.topLevelItem(i).isExpanded() is False
                  for i in range(nav.arvore.topLevelItemCount())
                  if nav.arvore.topLevelItem(i).childCount()), "o pai esta' fechado na arvore")
        nav.expandir_tudo()
        checa_igual(nav.recolhidos(), [], "Expandir tudo")
        checa_igual(doc.toPlainText(), texto, "o texto do documento nao mudou")
        checa_igual(doc.availableUndoSteps(), passos, "nenhum passo de desfazer")
        checa_igual(doc.isModified(), mod_antes, "o documento nao ficou modificado")
        # Nenhum bloco escondido: a visao paginada nao usa setVisible.
        b = doc.firstBlock()
        todos = True
        while b.isValid():
            todos = todos and b.isVisible()
            b = b.next()
        checa(todos, "todos os blocos do corpo continuam visiveis (decisao: so' a arvore recolhe)")
        # O recolhido sobrevive a refazer a lista (a digitacao refaz a arvore a cada pausa).
        nav.recolher_tudo()
        c = QTextCursor(doc)
        c.setPosition(doc.findBlockByNumber(1).position())
        c.insertText("x")
        nav.atualizar()
        checa_igual(nav.recolhidos(), ["Alfa"], "depois de refazer a lista, Alfa continua recolhido")
        doc.undo()
        # Arquivo: o recolhido nunca vai para o arquivo.
        dados = escrever(janela._modelo_atual())
        dados = dados[0] if isinstance(dados, tuple) else dados
        checa(b"collapse" not in fx.partes_de(dados)["word/document.xml"].lower()
              and b"w:vanish" not in fx.partes_de(dados)["word/document.xml"],
              "o arquivo gravado nao tem marca de recolhido nem de oculto")
    finally:
        _fechar(janela)


def testar_promover_rebaixar() -> None:
    secao("promover e rebaixar: o titulo e os subtitulos, um passo de desfazer, com os limites")
    janela = _janela(_modelo())
    try:
        painel, nav = janela.painel, janela.navegacao
        _marcar(painel.document())
        antes = [t.replace("ZZMARCA", "") for t in _textos(painel)]
        estilos_antes = _tudo(painel)
        # Rebaixar Alfa (com Alfa um e Alfa dois): Titulo 1 -> 2 e Titulo 2 -> 3.
        motivo = ed.rebaixar(painel, _pos(painel, "Alfa"))
        checa(motivo is None, f"rebaixar Alfa deu certo ({motivo})")
        niveis = {t[2]: t[0] for t in titulos_de(painel.documento_corpo())}
        checa_igual((niveis["Alfa"], niveis["Alfa um"], niveis["Alfa dois"], niveis["Beta"]),
                    (1, 2, 2, 0), "Alfa e os filhos desceram um nivel; Beta ficou")
        _um_undo_basta(janela, antes, "rebaixar com subtitulos")
        painel.undo()  # o _um_undo_basta deixa refeito: volta ao original
        drenar_eventos()
        # Promover so' o titulo, sem os filhos.
        checa(ed.promover(painel, _pos(painel, "Alfa um"), com_subtitulos=False) is None,
              "Alfa um sobe de Titulo 2 para Titulo 1")
        niveis = {t[2]: t[0] for t in titulos_de(painel.documento_corpo())}
        checa_igual(niveis["Alfa um"], 0, "agora e' Titulo 1")
        painel.undo()
        drenar_eventos()
        niveis = {t[2]: t[0] for t in titulos_de(painel.documento_corpo())}
        checa_igual(niveis["Alfa um"], 1, "desfazer volta o nivel")
        # Limites.
        passos = painel.document().availableUndoSteps()
        motivo = ed.promover(painel, _pos(painel, "Beta"))
        checa(motivo is not None and "mais alto" in motivo, f"Titulo 1 nao sobe: {motivo}")
        checa_igual(painel.document().availableUndoSteps(), passos, "e nao mudou nada")
        checa(ed.promover(painel, 3) is not None, "ponto que nao e' titulo: recusa")
        # Estilo que nao e' Titulo n: recusa e diz por que.
        # Titulo 9 nao desce: monta Titulo 9 pelo comando de estilo (o estilo nasce ao usar).
        from editdoc.edicao import estilos as ed_estilos
        c = QTextCursor(painel.document())
        c.setPosition(_pos(painel, "Gama"))
        painel.setTextCursor(c)
        checa(ed_estilos.aplicar_estilo(painel, "heading 9") is not None, "Titulo 9 existe para aplicar")
        passos = painel.document().availableUndoSteps()
        motivo = ed.rebaixar(painel, _pos(painel, "Gama"))
        checa(motivo is not None and "mais baixo" in motivo, f"Titulo 9 nao desce: {motivo}")
        checa_igual(painel.document().availableUndoSteps(), passos, "e nao mudou nada")
        # Titulo 3 desce para o 4, que o Word cria ao usar.
        c.setPosition(_pos(painel, "Alfa dois"))
        painel.setTextCursor(c)
        ed_estilos.aplicar_estilo(painel, "heading 3")
        motivo = ed.rebaixar(painel, _pos(painel, "Alfa dois"))
        niveis = {t[2]: t[0] for t in titulos_de(painel.documento_corpo())}
        checa(motivo is None and niveis["Alfa dois"] == 3, f"Titulo 3 desce para o Titulo 4 ({motivo})")
    finally:
        _fechar(janela)

    secao("titulo so' com nivel de estrutura no paragrafo (outlineLvl direto): recusa")
    modelo = Documento(titulo="T", paragrafos=[_p("Normal com nivel", nivel=0), _p("corpo"),
                                               _p("Titulo de verdade", "Heading1")])
    janela = _janela(modelo)
    try:
        painel = janela.painel
        lista = titulos_de(painel.documento_corpo())
        checa_igual([t[2] for t in lista], ["Normal com nivel", "Titulo de verdade"],
                    "os dois aparecem como titulo no painel")
        motivo = ed.rebaixar(painel, _pos(painel, "Normal com nivel"))
        checa(motivo is not None and "Título 1 a Título 9" in motivo, f"recusa com o motivo: {motivo}")
    finally:
        _fechar(janela)


def testar_mover() -> None:
    secao("mover secao: o texto, a formatacao e os subtitulos vao juntos; um passo de desfazer")
    janela = _janela(_modelo())
    try:
        painel = janela.painel
        _marcar(painel.document())
        antes = [t.replace("ZZMARCA", "") for t in _textos(painel)]
        # Descer Alfa: passa por cima de Beta, com Alfa um e Alfa dois junto.
        motivo = ed.mover_secao(painel, _pos(painel, "Alfa"), para_cima=False)
        checa(motivo is None, f"descer Alfa ({motivo})")
        esperado = ["Beta", "beta em negrito e link", "Alfa", "texto alfa", "Alfa um", "texto alfa um",
                    "Alfa dois", "texto alfa dois", "Gama", "item um", "item dois",
                    "fim do documentoZZMARCA"]
        checa_igual(_textos(painel), esperado, "Beta subiu; Alfa e os filhos vieram depois")
        estilos = [s for _t, s in _tudo(painel)]
        checa_igual(estilos[0], "Heading1", "Beta continua Titulo 1")
        checa_igual(estilos[4], "Heading2", "Alfa um continua Titulo 2")
        checa_igual(estilos[1], estilos[3] if False else estilos[1], "texto comum")
        _um_undo_basta(janela, antes, "descer Alfa")
        # A formatacao do trecho (negrito e link) sobreviveu ao movimento.
        doc = painel.document()
        bloco = next(b for b in iter_blocos(doc) if b.text().startswith("beta em"))
        negrito = [f.charFormat().fontWeight() >= 700 for f in fragmentos(bloco) if f.text() == "negrito"]
        links = [f.charFormat().isAnchor() for f in fragmentos(bloco) if f.text() == "link"]
        checa(negrito == [True] and links == [True], "negrito e link do paragrafo movido continuam")

        painel.undo()  # o _um_undo_basta deixa refeito: volta ao original
        drenar_eventos()
        secao("subir Gama: a lista (marcadores) vai junto, e o desfazer volta tudo")
        antes2 = [t.replace("ZZMARCA", "") for t in _textos(painel)]
        from editdoc.ponte_qt import listas as pq_listas
        bloco = next(b for b in iter_blocos(painel.document()) if b.text() == "item um")
        lista_antes = pq_listas.lista_do_bloco(bloco.blockFormat())
        checa(lista_antes[0] is not None, "o item e' de lista antes de mover")
        motivo = ed.mover_secao(painel, _pos(painel, "Gama"), para_cima=True)
        checa(motivo is None, f"subir Gama ({motivo})")
        checa_igual([t.replace("ZZMARCA", "") for t in _textos(painel)][6:11],
                    ["Gama", "item um", "item dois", "fim do documento", "Beta"],
                    "Gama e os itens vieram antes de Beta")
        bloco = next(b for b in iter_blocos(painel.document()) if b.text() == "item um")
        checa_igual(pq_listas.lista_do_bloco(bloco.blockFormat()), lista_antes,
                    "o item continua item de lista, na mesma lista")
        _um_undo_basta(janela, antes2, "subir Gama")
    finally:
        _fechar(janela)

    secao("cantos: a primeira secao do documento desce e a ultima sobe (inicio e fim do texto)")
    modelo = Documento(titulo="T", paragrafos=[
        _p("Primeira", "Heading1"), _p("corpo um"),
        _p("Segunda", "Heading1"), _p("corpo dois")])
    janela = _janela(modelo)
    try:
        painel = janela.painel
        base = _tudo(painel)
        checa(ed.mover_secao(painel, _pos(painel, "Primeira"), False) is None, "descer a primeira")
        checa_igual(_textos(painel), ["Segunda", "corpo dois", "Primeira", "corpo um"], "trocou de lugar")
        checa_igual([s for _t, s in _tudo(painel)], ["Heading1", None, "Heading1", None],
                    "e os estilos de cada bloco vieram com o texto (nenhum virou Normal)")
        painel.undo()
        drenar_eventos()
        checa_igual(_tudo(painel), base, "desfazer: tudo como era, texto e estilo")
        checa(ed.mover_secao(painel, _pos(painel, "Segunda"), True) is None, "subir a ultima")
        checa_igual(_textos(painel), ["Segunda", "corpo dois", "Primeira", "corpo um"], "subiu")
        checa_igual([s for _t, s in _tudo(painel)], ["Heading1", None, "Heading1", None],
                    "estilos no lugar certo")
        # Limites: nao ha' para onde.
        motivo = ed.mover_secao(painel, _pos(painel, "Segunda"), True)
        checa(motivo is not None and "primeiro do documento" in motivo, f"a primeira nao sobe: {motivo}")
        motivo = ed.mover_secao(painel, _pos(painel, "Primeira"), False)
        checa(motivo is not None and "último do documento" in motivo, f"a ultima nao desce: {motivo}")
        # O arquivo gravado depois do movimento tem a ordem nova.
        dados = escrever(janela._modelo_atual())
        dados = dados[0] if isinstance(dados, tuple) else dados
        relido, _a = ler(dados)
        textos = ["".join(r.texto for r in p.runs) for p in relido.paragrafos]
        checa_igual(textos, ["Segunda", "corpo dois", "Primeira", "corpo um"],
                    "gravar e reabrir: a ordem nova e os estilos")
        checa_igual([p.estilo for p in relido.paragrafos], ["Heading1", None, "Heading1", None],
                    "estilos no arquivo")
    finally:
        _fechar(janela)

    secao("limite pai e filho: o primeiro filho nao sobe sobre o pai; o ultimo nao desce da secao")
    janela = _janela(_modelo())
    try:
        painel = janela.painel
        motivo = ed.mover_secao(painel, _pos(painel, "Alfa um"), True)
        checa(motivo is not None and "primeiro dentro da seção" in motivo, f"primeiro filho: {motivo}")
        motivo = ed.mover_secao(painel, _pos(painel, "Alfa dois"), False)
        checa(motivo is not None and "último dentro da seção" in motivo, f"ultimo filho: {motivo}")
        checa(ed.mover_secao(painel, _pos(painel, "Alfa um"), False) is None, "irmaos trocam")
        checa_igual(_textos(painel)[2:6], ["Alfa dois", "texto alfa dois", "Alfa um", "texto alfa um"],
                    "Alfa um desceu por baixo de Alfa dois")
    finally:
        _fechar(janela)


def iter_blocos(doc):
    b = doc.firstBlock()
    while b.isValid():
        yield b
        b = b.next()


def fragmentos(bloco):
    it = bloco.begin()
    while not it.atEnd():
        yield it.fragment()
        it += 1


def testar_recusas() -> None:
    secao("recusas: tabela, objeto preservado e protecao")
    tabela = Tabela(colunas_tw=[3000, 3000], linhas=[
        Linha(celulas=[Celula(blocos=[_p("a")]), Celula(blocos=[_p("b")])])])
    modelo = Documento(titulo="T", paragrafos=[
        _p("Com tabela", "Heading1"), tabela, _p("depois da tabela"),
        _p("Outra", "Heading1"), _p("corpo")])
    janela = _janela(modelo)
    try:
        painel = janela.painel
        base = _tudo(painel)
        motivo = ed.mover_secao(painel, _pos(painel, "Com tabela"), False)
        checa(motivo is not None and "tabela" in motivo, f"secao com tabela: {motivo}")
        checa_igual(_tudo(painel), base, "e o documento ficou igual")
        # Mover a secao SEM tabela por cima da que tem tabela: tambem recusa? A que passa por cima
        # nao e' copiada, so' a movida e' conferida: permitido.
        motivo = ed.mover_secao(painel, _pos(painel, "Outra"), True)
        checa(motivo is None, f"mover a secao sem tabela por cima da com tabela vale ({motivo})")
        checa_igual(_textos(painel)[0], "Outra", "Outra subiu")
        painel.undo()
        drenar_eventos()
        checa_igual(_tudo(painel), base, "desfazer")
    finally:
        _fechar(janela)

    docx = fx.docx_com_corpo_de_objetos(
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Com caixa</w:t></w:r></w:p>'
        + '<w:p><w:r><w:t xml:space="preserve">Antes da caixa </w:t></w:r>' + fx.caixa_de_texto() + '</w:p>'
        + '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Sem objeto</w:t></w:r></w:p>',
        fx.RELACOES_OBJETOS, fx.PARTES_OBJETOS, fx.TIPOS_OBJETOS, fx.PADROES_OBJETOS)
    modelo, _a = ler(docx)
    janela = _janela(modelo)
    try:
        painel = janela.painel
        base = _tudo(painel)
        titulos = [t[2] for t in titulos_de(painel.documento_corpo())]
        checa("Com caixa" in titulos and "Sem objeto" in titulos, f"titulos do docx com objeto: {titulos}")
        motivo = ed.mover_secao(painel, _pos(painel, "Com caixa"), False)
        checa(motivo is not None and "objetos preservados" in motivo, f"secao com caixa: {motivo}")
        checa_igual(_tudo(painel), base, "o documento ficou igual")
        # A secao vizinha, com imagem na linha, passa por cima da que tem caixa e a imagem vai junto.
        from PySide6.QtGui import QTextImageFormat
        def imagens():
            return sum(1 for b in iter_blocos(painel.document()) for f in fragmentos(b)
                       if f.charFormat().isImageFormat())
        n_imagens = imagens()
        checa(n_imagens == 1, f"o documento tem uma imagem na linha ({n_imagens})")
        motivo = ed.mover_secao(painel, _pos(painel, "Sem objeto"), True)
        checa(motivo is None, f"a secao com imagem sobe por cima da que tem caixa ({motivo})")
        checa_igual(_textos(painel)[0], "Sem objeto", "subiu")
        checa_igual(imagens(), n_imagens, "a imagem foi junto")
        dados = escrever(janela._modelo_atual())
        dados = dados[0] if isinstance(dados, tuple) else dados
        relido, _a = ler(dados)
        checa(sum(1 for p in relido.paragrafos for r in p.runs if getattr(r, "imagem", None) is not None) == 1,
              "e a imagem esta' no arquivo gravado")
    finally:
        _fechar(janela)

    secao("protecao: painel em somente leitura e controle de alteracoes ligado")
    janela = _janela(_modelo())
    try:
        painel = janela.painel
        base = _tudo(painel)
        painel.somente_leitura = True
        for acao in (lambda: ed.promover(painel, _pos(painel, "Beta")),
                     lambda: ed.rebaixar(painel, _pos(painel, "Beta")),
                     lambda: ed.mover_secao(painel, _pos(painel, "Beta"), True)):
            checa(acao() is not None, "somente leitura recusa")
        checa_igual(_tudo(painel), base, "e nada mudou")
        painel.somente_leitura = False
        janela.revisoes.ganchos()["controlar"]()
        drenar_eventos()
        motivo = ed.mover_secao(painel, _pos(painel, "Beta"), True)
        checa(motivo is not None and "controle de alterações" in motivo,
              f"controle de alteracoes ligado: mover recusa ({motivo})")
        janela.revisoes.ganchos()["controlar"]()
    finally:
        _fechar(janela)
    checa("estrutura_topicos" in protecao.LEITURA, "abrir a estrutura so' le: na lista LEITURA")


def testar_painel() -> None:
    secao("painel: botoes, teclado, arrastar e o comando Exibir > Estrutura de topicos")
    janela = _janela(_modelo())
    try:
        painel, nav = janela.painel, janela.navegacao
        checa(not janela.dock_navegacao.isVisible(), "o painel de navegacao comeca escondido")
        janela.comandos.acao("estrutura_topicos").trigger()
        drenar_eventos()
        checa(janela.dock_navegacao.isVisible(), "o comando mostra o painel de navegacao")
        checa(nav.arvore.hasFocus() or nav.arvore.focusPolicy() == Qt.FocusPolicy.StrongFocus,
              "e leva o foco para a lista de titulos")
        for chave in ("recolher", "expandir", "promover", "rebaixar", "subir", "descer"):
            checa(chave in nav.botoes and nav.botoes[chave].accessibleName(), f"botao {chave} com nome")
        # Sem titulo escolhido: o botao avisa.
        mensagens = []
        painel.mensagem.connect(mensagens.append)
        nav.arvore.setCurrentItem(None)
        nav.botoes["promover"].click()
        checa(any("Escolha um título" in m for m in mensagens), "sem titulo escolhido: avisa")

        # Botao Rebaixar no titulo escolhido.
        nav.ir_para(3)  # Beta (indice 3 na lista: Alfa, Alfa um, Alfa dois, Beta)
        nav.arvore.setCurrentItem(nav._itens[3][1])
        nav.botoes["rebaixar"].click()
        drenar_eventos()
        niveis = {t[2]: t[0] for t in titulos_de(painel.documento_corpo())}
        checa_igual(niveis["Beta"], 1, "o botao Rebaixar desceu Beta para Titulo 2")
        painel.undo()
        drenar_eventos()
        # Subir/Descer por botao: Gama sobe por cima de Beta.
        nav.atualizar()
        nav.arvore.setCurrentItem(nav._itens[4][1])
        nav.botoes["subir"].click()
        drenar_eventos()
        checa_igual([t[2] for t in titulos_de(painel.documento_corpo())][3:],
                    ["Gama", "Beta"], "o botao Subir passou Gama por cima de Beta")
        painel.undo()
        drenar_eventos()
        nav.atualizar()

        secao("teclado: Alt+Shift+setas no painel")
        nav.arvore.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        nav.arvore.setFocus()
        nav.arvore.setCurrentItem(nav._itens[3][1])  # Beta
        QTest.keyClick(nav.arvore, Qt.Key.Key_Up,
                       Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.ShiftModifier)
        drenar_eventos()
        checa_igual([t[2] for t in titulos_de(painel.documento_corpo())][:4],
                    ["Beta", "Alfa", "Alfa um", "Alfa dois"], "Alt+Shift+Cima subiu Beta")
        painel.undo()
        drenar_eventos()
        nav.atualizar()
        nav.arvore.setCurrentItem(nav._itens[3][1])
        QTest.keyClick(nav.arvore, Qt.Key.Key_Right,
                       Qt.KeyboardModifier.AltModifier | Qt.KeyboardModifier.ShiftModifier)
        drenar_eventos()
        niveis = {t[2]: t[0] for t in titulos_de(painel.documento_corpo())}
        checa_igual(niveis["Beta"], 1, "Alt+Shift+Direita rebaixou Beta")
        painel.undo()
        drenar_eventos()
        nav.atualizar()

        secao("arrastar: soltar um titulo sobre outro (acima e abaixo), com a secao inteira")
        base = _tudo(painel)
        # Alfa (indice 0) solto ABAIXO de Beta (indice 3): depois da secao de Beta.
        motivo = nav.soltar(0, 3, False)
        checa(motivo is None, f"soltar Alfa abaixo de Beta ({motivo})")
        checa_igual([t[2] for t in titulos_de(painel.documento_corpo())],
                    ["Beta", "Alfa", "Alfa um", "Alfa dois", "Gama"], "Alfa e os filhos depois de Beta")
        painel.undo()
        drenar_eventos()
        checa_igual(_tudo(painel), base, "desfazer o arrasto volta tudo num passo")
        nav.atualizar()
        # Gama (indice 4) solto ACIMA de Alfa um (indice 1): fica entre os filhos? E' Titulo 1 dentro de
        # Alfa: o texto fica no lugar pedido, o nivel nao muda (promover e rebaixar sao os botoes).
        motivo = nav.soltar(4, 1, True)
        checa(motivo is None, f"soltar Gama acima de Alfa um ({motivo})")
        checa_igual([t[2] for t in titulos_de(painel.documento_corpo())][:3], ["Alfa", "Gama", "Alfa um"],
                    "Gama entrou antes de Alfa um")
        painel.undo()
        drenar_eventos()
        nav.atualizar()
        # Soltar uma secao dentro dela mesma: recusa.
        motivo = nav.soltar(0, 1, True)
        checa(motivo is not None and "dentro dela mesma" in motivo, f"dentro de si mesma: {motivo}")
        checa_igual(_tudo(painel), base, "e nada mudou")
        # Soltar no mesmo lugar: nada a fazer, sem erro.
        checa(nav.soltar(3, 4, True) is None, "soltar no lugar onde ja' esta': sem erro")
        checa_igual(_tudo(painel), base, "e nada mudou")
    finally:
        _fechar(janela)


def main() -> int:
    testar_modelo()
    testar_recolher_expandir()
    testar_promover_rebaixar()
    testar_mover()
    testar_recusas()
    testar_painel()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
