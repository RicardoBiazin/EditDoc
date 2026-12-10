"""Painel de navegacao (M6): os titulos do documento, em arvore; clique leva ao titulo.

Titulo e' todo paragrafo com nivel de estrutura (o outlineLvl do estilo, como o Titulo 1,
ou o do proprio paragrafo). O nivel efetivo fica no formato do bloco
(ponte_qt/estilos.PROP_NIVEL): a lista sai do documento sem consultar o catalogo.

A lista e' refeita depois de uma pausa na digitacao (um QTimer), e o titulo em que o
cursor esta' fica marcado.

Estrutura de topicos (0.1.45): o painel tambem recolhe e expande as secoes (so' a arvore: o
documento e o arquivo nao mudam, e o recolhido sobrevive as atualizacoes da lista) e muda o
documento por botoes e atalhos: Promover e Rebaixar (Alt+Shift+Esquerda e Direita), Subir e Descer
a secao (Alt+Shift+Cima e Baixo) e arrastar um titulo para outro lugar. Cada mudanca e' um passo de
desfazer (`edicao/estrutura.py`); a recusa vai para a barra de estado. Por que nao esconder os
blocos do corpo (`QTextBlock.setVisible`): ver o cabecalho de `edicao/estrutura.py`.
"""

from __future__ import annotations

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (QAbstractItemView, QGridLayout, QLabel, QPushButton, QTreeWidget,
                               QTreeWidgetItem, QVBoxLayout, QWidget)

from editdoc.edicao import estrutura as ed_estrutura
from editdoc.ponte_qt.estilos import nivel_do_bloco

#: Pausa depois da ultima tecla antes de refazer a lista.
ATRASO_MS = 300
#: Texto maximo de um titulo na lista.
TEXTO_MAXIMO = 120


def titulos_de(doc) -> list[tuple[int, int, str]]:
    """(nivel, posicao, texto) de cada titulo do documento, na ordem."""
    saida = []
    bloco = doc.firstBlock()
    while bloco.isValid():
        nivel = nivel_do_bloco(bloco)
        if nivel is not None:
            texto = bloco.text().replace(" ", " ").replace("￼", "").strip()
            if texto:
                saida.append((nivel, bloco.position(), texto[:TEXTO_MAXIMO]))
        bloco = bloco.next()
    return saida


class _ArvoreDeTitulos(QTreeWidget):
    """A arvore de titulos. Soltar um titulo em outro NAO reordena os itens (a arvore e' refeita
    a partir do documento): avisa `soltou` e o painel muda o documento."""

    #: (posicao do titulo arrastado, posicao do titulo de destino, solto acima dele?)
    soltou = Signal(int, int, bool)

    def dropEvent(self, ev) -> None:  # noqa: N802
        alvo = self.itemAt(ev.position().toPoint())
        origem = self.currentItem()
        acima = self.dropIndicatorPosition() == QAbstractItemView.DropIndicatorPosition.AboveItem
        ev.ignore()
        if alvo is None or origem is None or alvo is origem:
            return
        pos_origem = origem.data(0, Qt.ItemDataRole.UserRole)
        pos_alvo = alvo.data(0, Qt.ItemDataRole.UserRole)
        if isinstance(pos_origem, int) and isinstance(pos_alvo, int):
            self.soltou.emit(pos_origem, pos_alvo, acima)


class PainelNavegacao(QWidget):
    escolhido = Signal(int)

    def __init__(self, painel, parent=None) -> None:
        super().__init__(parent)
        self._painel = painel
        self.arvore = _ArvoreDeTitulos()
        self.arvore.setHeaderHidden(True)
        self.arvore.setAccessibleName("Títulos do documento")
        self.arvore.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.arvore.setDragEnabled(True)
        self.arvore.setAcceptDrops(True)
        self.arvore.setDropIndicatorShown(True)
        self.arvore.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        self.arvore.soltou.connect(self.soltar_posicao)
        self.arvore.itemClicked.connect(self._clicado)
        self._vazio = QLabel("Use os estilos de Título para que os títulos apareçam aqui.")
        self._vazio.setWordWrap(True)
        # Cor do texto da janela (M8): o cinza "mid" tinha contraste de 1,7 para 1.
        self._vazio.setWordWrap(True)
        vertical = QVBoxLayout(self)
        vertical.setContentsMargins(4, 4, 4, 4)
        vertical.addLayout(self._montar_botoes())
        vertical.addWidget(self.arvore, 1)
        vertical.addWidget(self._vazio)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(ATRASO_MS)
        self._timer.timeout.connect(self.atualizar)
        self._itens: list[tuple[int, QTreeWidgetItem]] = []
        painel.textChanged.connect(self._agendar)
        painel.cursorPositionChanged.connect(self.marcar_atual)
        self.atualizar()

    # -- estrutura de topicos (0.1.45) -----------------------------------------------------
    def _montar_botoes(self) -> QGridLayout:
        grade = QGridLayout()
        grade.setSpacing(3)
        definicoes = (
            ("recolher", "Recolher tudo", "Recolher todos os títulos na lista", self.recolher_tudo),
            ("expandir", "Expandir tudo", "Expandir todos os títulos na lista", self.expandir_tudo),
            ("promover", "Promover", "Promover o título escolhido um nível (Alt+Shift+Esquerda)",
             self.promover),
            ("rebaixar", "Rebaixar", "Rebaixar o título escolhido um nível (Alt+Shift+Direita)",
             self.rebaixar),
            ("subir", "Subir", "Subir a seção do título escolhido (Alt+Shift+Cima)",
             lambda: self.mover(True)),
            ("descer", "Descer", "Descer a seção do título escolhido (Alt+Shift+Baixo)",
             lambda: self.mover(False)),
        )
        self.botoes: dict[str, QPushButton] = {}
        for k, (chave, rotulo, nome, acao) in enumerate(definicoes):
            botao = QPushButton(rotulo)
            botao.setAccessibleName(nome)
            botao.setToolTip(nome)
            botao.clicked.connect(lambda _c=False, a=acao: a())
            grade.addWidget(botao, k // 2, k % 2)
            self.botoes[chave] = botao
        for chave, tecla, acao in (("promover", "Alt+Shift+Left", self.promover),
                                   ("rebaixar", "Alt+Shift+Right", self.rebaixar),
                                   ("subir", "Alt+Shift+Up", lambda: self.mover(True)),
                                   ("descer", "Alt+Shift+Down", lambda: self.mover(False))):
            atalho = QShortcut(QKeySequence(tecla), self)
            atalho.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
            atalho.activated.connect(acao)
        return grade

    def recolher_tudo(self) -> None:
        """So' a arvore: o documento nao muda."""
        self.arvore.collapseAll()

    def expandir_tudo(self) -> None:
        self.arvore.expandAll()

    def focar_estrutura(self) -> None:
        """Exibir > Estrutura de topicos: o foco vai para a lista de titulos."""
        self.arvore.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.arvore.setFocus()

    def _pos_escolhida(self) -> int | None:
        item = self.arvore.currentItem()
        pos = item.data(0, Qt.ItemDataRole.UserRole) if item is not None else None
        return pos if isinstance(pos, int) else None

    def _depois_de_mudar(self, motivo: str | None) -> str | None:
        if motivo:
            self._painel.mensagem.emit(motivo)
        else:
            self.atualizar()
        return motivo

    def promover(self) -> str | None:
        """Promove o titulo escolhido (e os subtitulos). None se deu certo, ou o motivo."""
        pos = self._pos_escolhida()
        if pos is None:
            return self._depois_de_mudar("Escolha um título na lista.")
        return self._depois_de_mudar(ed_estrutura.promover(self._painel, pos))

    def rebaixar(self) -> str | None:
        pos = self._pos_escolhida()
        if pos is None:
            return self._depois_de_mudar("Escolha um título na lista.")
        return self._depois_de_mudar(ed_estrutura.rebaixar(self._painel, pos))

    def mover(self, para_cima: bool) -> str | None:
        """Sobe ou desce a secao do titulo escolhido entre as irmas."""
        pos = self._pos_escolhida()
        if pos is None:
            return self._depois_de_mudar("Escolha um título na lista.")
        return self._depois_de_mudar(ed_estrutura.mover_secao(self._painel, pos, para_cima))

    def soltar_posicao(self, pos_origem: int, pos_alvo: int, acima: bool) -> str | None:
        """Arrastar o titulo em `pos_origem` e soltar sobre o de `pos_alvo`: antes dele (acima) ou
        depois da secao dele. Muda o documento (um passo de desfazer)."""
        doc = self._painel.documento_corpo()
        lista = ed_estrutura.titulos(doc)
        io = ed_estrutura.indice_do_titulo(lista, pos_origem)
        ia = ed_estrutura.indice_do_titulo(lista, pos_alvo)
        if io is None or ia is None:
            return self._depois_de_mudar("Os títulos mudaram: tente de novo.")
        if acima:
            destino = lista[ia].bloco
        else:
            destino = ed_estrutura.blocos_da_secao(doc, lista, ia)[1] + 1
        return self._depois_de_mudar(ed_estrutura.mover_secao_para(self._painel, pos_origem,
                                                                   destino))

    def soltar(self, indice_origem: int, indice_alvo: int, acima: bool) -> str | None:
        """Como soltar o item `indice_origem` sobre o `indice_alvo` da lista (para os testes)."""
        return self.soltar_posicao(self._itens[indice_origem][0], self._itens[indice_alvo][0],
                                   acima)

    def _agendar(self) -> None:
        if self.isVisible():
            self._timer.start()

    def showEvent(self, ev) -> None:  # noqa: N802
        super().showEvent(ev)
        self.atualizar()

    def atualizar(self) -> None:
        """Refaz a arvore a partir dos titulos do corpo."""
        recolhidos = self._chaves_recolhidas()
        self.arvore.clear()
        self._itens = []
        pilha: list[tuple[int, QTreeWidgetItem]] = []
        for nivel, pos, texto in titulos_de(self._painel.documento_corpo()):
            while pilha and pilha[-1][0] >= nivel:
                pilha.pop()
            item = QTreeWidgetItem([texto])
            item.setData(0, Qt.ItemDataRole.UserRole, pos)
            item.setToolTip(0, texto)
            if pilha:
                pilha[-1][1].addChild(item)
            else:
                self.arvore.addTopLevelItem(item)
            pilha.append((nivel, item))
            self._itens.append((pos, item))
        self.arvore.expandAll()
        self._recolher(recolhidos)
        self._vazio.setVisible(not self._itens)
        self.marcar_atual()

    # O recolhido e' so' da tela: a chave e' (profundidade, texto, quantas vezes ja' apareceu).
    def _chave_do_item(self, item: QTreeWidgetItem, vistos: dict) -> tuple:
        profundidade, pai = 0, item.parent()
        while pai is not None:
            profundidade += 1
            pai = pai.parent()
        base = (profundidade, item.text(0))
        vistos[base] = vistos.get(base, 0) + 1
        return (*base, vistos[base])

    def _chaves_recolhidas(self) -> set:
        vistos: dict = {}
        saida = set()
        for _pos, item in self._itens:
            chave = self._chave_do_item(item, vistos)
            if item.childCount() and not item.isExpanded():
                saida.add(chave)
        return saida

    def _recolher(self, chaves: set) -> None:
        if not chaves:
            return
        vistos: dict = {}
        for _pos, item in self._itens:
            if self._chave_do_item(item, vistos) in chaves:
                item.setExpanded(False)

    def recolhidos(self) -> list[str]:
        """Os titulos que estao recolhidos na arvore (para os testes)."""
        return [item.text(0) for _pos, item in self._itens
                if item.childCount() and not item.isExpanded()]

    def textos(self) -> list[str]:
        return [item.text(0) for _pos, item in self._itens]

    def niveis(self) -> list[int]:
        """Profundidade de cada item na arvore (0 = no alto)."""
        saida = []
        for _pos, item in self._itens:
            d, pai = 0, item.parent()
            while pai is not None:
                d += 1
                pai = pai.parent()
            saida.append(d)
        return saida

    def marcar_atual(self) -> None:
        """Marca o ultimo titulo antes do cursor."""
        if not self._itens or not self.isVisible():
            return
        pos = self._painel.textCursor().position()
        atual = None
        for inicio, item in self._itens:
            if inicio <= pos:
                atual = item
            else:
                break
        self.arvore.blockSignals(True)
        self.arvore.setCurrentItem(atual) if atual is not None else self.arvore.clearSelection()
        self.arvore.blockSignals(False)

    def item_atual(self) -> str | None:
        item = self.arvore.currentItem()
        return item.text(0) if item is not None else None

    def ir_para(self, indice: int) -> None:
        """Como o clique no item `indice` (para os testes e para o teclado)."""
        self._clicado(self._itens[indice][1])

    def _clicado(self, item: QTreeWidgetItem, _coluna: int = 0) -> None:
        pos = item.data(0, Qt.ItemDataRole.UserRole)
        if isinstance(pos, int):
            self.escolhido.emit(pos)
