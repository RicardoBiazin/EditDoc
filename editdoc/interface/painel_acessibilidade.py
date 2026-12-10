"""Painel "Verificar acessibilidade" (0.1.45): a lista de problemas, por gravidade, como o Word.

Tres grupos (Erros, Avisos, Dicas); cada linha e' um problema. Clicar numa linha (ou Enter)
leva ao ponto no documento; escolher uma linha mostra, embaixo, como corrigir. O botao
"Adicionar texto alternativo" vale para a imagem, a forma, a caixa e a tabela escolhidas.

So' mostra: quem varre o documento e quem grava e' `interface/acessibilidade_janela.py`. O texto
das linhas vem do documento (trecho do arquivo): e' sempre texto puro.
"""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QHBoxLayout, QLabel, QProgressBar, QPushButton, QTreeWidget,
                               QTreeWidgetItem, QVBoxLayout, QWidget)

from editdoc.modelo import acessibilidade_doc as mod
from editdoc.modelo.acessibilidade_doc import Problema

#: Posicao do problema nos dados do item.
_PAPEL = Qt.ItemDataRole.UserRole


class PainelAcessibilidade(QWidget):
    #: Clique ou Enter numa linha: o problema.
    escolhido = Signal(object)
    #: Botao "Adicionar texto alternativo": o problema escolhido.
    adicionar_texto = Signal(object)
    #: Botao "Verificar novamente".
    verificar_de_novo = Signal()

    def __init__(self) -> None:
        super().__init__()
        self.setAccessibleName("Verificar acessibilidade")
        self._resumo = QLabel("Ainda não verificado.")
        self._resumo.setWordWrap(True)
        self._resumo.setAccessibleName("Resumo da verificação de acessibilidade")
        self._andamento = QProgressBar()
        self._andamento.setRange(0, 100)
        self._andamento.setAccessibleName("Andamento da verificação")
        self._andamento.hide()
        self.arvore = QTreeWidget()
        self.arvore.setHeaderHidden(True)
        self.arvore.setAccessibleName("Problemas de acessibilidade")
        self.arvore.setWordWrap(True)
        self.arvore.setUniformRowHeights(False)
        self._como = QLabel("")
        self._como.setWordWrap(True)
        self._como.setAccessibleName("Como corrigir")
        self._como.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.botao_texto = QPushButton("Adicionar texto alternativo...")
        self.botao_texto.setAccessibleName("Adicionar texto alternativo ao item escolhido")
        self.botao_verificar = QPushButton("Verificar novamente")
        self.botao_verificar.setAccessibleName("Verificar a acessibilidade novamente")
        botoes = QHBoxLayout()
        botoes.addWidget(self.botao_texto)
        botoes.addWidget(self.botao_verificar)
        botoes.addStretch(1)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(6, 6, 6, 6)
        raiz.addWidget(self._resumo)
        raiz.addWidget(self._andamento)
        raiz.addWidget(self.arvore, 1)
        raiz.addWidget(self._como)
        raiz.addLayout(botoes)
        self._itens: list[tuple[Problema, QTreeWidgetItem]] = []
        self._verificado = False
        self._desatualizado = False
        self._texto_resumo = ""
        self.arvore.itemClicked.connect(self._clicado)
        self.arvore.itemActivated.connect(self._clicado)
        self.arvore.currentItemChanged.connect(self._mudou_a_escolha)
        self.botao_texto.clicked.connect(self._pedir_texto)
        self.botao_verificar.clicked.connect(self.verificar_de_novo.emit)
        self._mudou_a_escolha(None, None)

    # -- estado --------------------------------------------------------------------------
    def mostrar_andamento(self, fracao: float | None) -> None:
        """Barra de progresso durante a varredura; None a esconde."""
        if fracao is None:
            self._andamento.hide()
            return
        self._andamento.setValue(int(fracao * 100))
        self._andamento.show()
        self._resumo.setText("Verificando o documento…")

    def desatualizar(self) -> None:
        """O documento mudou depois da verificacao."""
        if self._verificado and not self._desatualizado:
            self._desatualizado = True
            self._resumo.setText(self._texto_resumo + " O documento mudou: verifique novamente.")

    def mostrar(self, problemas: list[Problema], truncada: bool = False) -> None:
        """Poe os problemas na lista, agrupados por gravidade."""
        self.arvore.blockSignals(True)
        self.arvore.clear()
        self._itens = []
        grupos = mod.por_gravidade(problemas)
        for gravidade in mod.GRAVIDADES:
            lista = grupos[gravidade]
            if not lista:
                continue
            raiz = QTreeWidgetItem([f"{mod.ROTULOS_PLURAL[gravidade]} ({len(lista)})"])
            raiz.setData(0, _PAPEL, None)
            fonte = raiz.font(0)
            fonte.setBold(True)
            raiz.setFont(0, fonte)
            self.arvore.addTopLevelItem(raiz)
            for p in lista:
                item = QTreeWidgetItem([f"{mod.ROTULOS_GRAVIDADE[gravidade]}: {p.rotulo}"])
                item.setData(0, _PAPEL, p)
                item.setToolTip(0, p.rotulo)
                raiz.addChild(item)
                self._itens.append((p, item))
            raiz.setExpanded(True)
        self.arvore.blockSignals(False)
        n = len(problemas)
        if n == 0:
            texto = "Nenhum problema de acessibilidade encontrado."
        else:
            partes = [f"{len(grupos[g])} {mod.ROTULOS_PLURAL[g].lower() if len(grupos[g]) != 1 else mod.ROTULOS_GRAVIDADE[g].lower()}"
                      for g in mod.GRAVIDADES if grupos[g]]
            texto = f"Encontrados {n} itens: " + ", ".join(partes) + "."
            if truncada:
                texto += " A lista foi limitada: corrija e verifique de novo para ver o resto."
        self._texto_resumo = texto
        self._verificado, self._desatualizado = True, False
        self._resumo.setText(texto)
        self.mostrar_andamento(None)
        self._mudou_a_escolha(None, None)

    # -- consulta (testes e janela) --------------------------------------------------------
    def problemas(self) -> list[Problema]:
        """Os problemas na ordem em que aparecem na lista."""
        return [p for p, _item in self._itens]

    def resumo(self) -> str:
        return self._resumo.text()

    def desatualizado(self) -> bool:
        return self._desatualizado

    def como_corrigir(self) -> str:
        return self._como.text()

    def escolher(self, indice: int) -> None:
        """Escolhe a linha `indice` como o clique faria (sem ir ao documento)."""
        self.arvore.setCurrentItem(self._itens[indice][1])

    def clicar(self, indice: int) -> None:
        """O clique na linha `indice`: escolhe e vai ao ponto."""
        self._clicado(self._itens[indice][1])

    def problema_escolhido(self) -> Problema | None:
        item = self.arvore.currentItem()
        dado = item.data(0, _PAPEL) if item is not None else None
        return dado if isinstance(dado, Problema) else None

    # -- eventos -------------------------------------------------------------------------
    def _clicado(self, item: QTreeWidgetItem, _coluna: int = 0) -> None:
        self.arvore.setCurrentItem(item)
        dado = item.data(0, _PAPEL)
        if isinstance(dado, Problema):
            self.escolhido.emit(dado)

    def _mudou_a_escolha(self, atual, _antes) -> None:
        dado = atual.data(0, _PAPEL) if atual is not None else None
        problema = dado if isinstance(dado, Problema) else None
        self._como.setText(f"Como corrigir: {problema.como_corrigir}" if problema else "")
        self.botao_texto.setEnabled(problema is not None and problema.aceita_texto_alternativo)

    def _pedir_texto(self) -> None:
        problema = self.problema_escolhido()
        if problema is not None and problema.aceita_texto_alternativo:
            self.adicionar_texto.emit(problema)
