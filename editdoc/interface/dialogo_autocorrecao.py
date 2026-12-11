"""Opcoes > Revisao > AutoCorrecao (0.1.48): as regras, a lista "substituir por" e as excecoes.

So' mostra e devolve valores (as chaves `autocorrecao_*` do config); quem grava e' o dialogo de
Opcoes, que passa tudo por `configuracao.validar`.
"""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QDialog, QDialogButtonBox, QFormLayout,
                               QGroupBox, QHBoxLayout, QLabel, QLineEdit, QPushButton, QTableWidget,
                               QTableWidgetItem, QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.modelo import autocorrecao as regras

CHAVES = ("autocorrecao_ligada", "autocorrecao_substituir", "autocorrecao_aspas",
          "autocorrecao_frase", "autocorrecao_duas_maiusculas", "autocorrecao_dias",
          "autocorrecao_lista", "autocorrecao_excecoes_frase",
          "autocorrecao_excecoes_maiusculas")


class DialogoAutoCorrecao(QDialog):
    def __init__(self, valores: dict, pai: QWidget | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"AutoCorreção - {APP}")
        self.setAccessibleName("Opções de AutoCorreção")
        self.resize(520, 560)
        v = valores

        self.ligada = QCheckBox("&Corrigir o texto enquanto digito")
        self.ligada.setChecked(v["autocorrecao_ligada"])
        self.aspas = QCheckBox("Aspas &retas por aspas tipográficas (“ ” e ‘ ’)")
        self.aspas.setChecked(v["autocorrecao_aspas"])
        self.frase = QCheckBox("&Primeira letra de cada frase em maiúscula")
        self.frase.setChecked(v["autocorrecao_frase"])
        self.duas = QCheckBox("Corrigir D&Uas MAiúsculas INiciais")
        self.duas.setChecked(v["autocorrecao_duas_maiusculas"])
        self.dias = QCheckBox("Primeira letra dos &dias da semana em maiúscula")
        self.dias.setChecked(v["autocorrecao_dias"])
        self.dias.setAccessibleDescription(
            "Em português, o nome do dia da semana se escreve em minúscula; ligue só se o seu texto "
            "pedir maiúscula")
        self.substituir = QCheckBox("&Substituir o texto ao digitar, pela lista abaixo")
        self.substituir.setChecked(v["autocorrecao_substituir"])
        self._regras = (self.aspas, self.frase, self.duas, self.dias, self.substituir)

        regras_box = QGroupBox("Regras")
        coluna = QVBoxLayout(regras_box)
        for caixa in (self.ligada, *self._regras):
            coluna.addWidget(caixa)
        self.ligada.toggled.connect(self._ligar_regras)
        self._ligar_regras(self.ligada.isChecked())

        self.tabela = QTableWidget(0, 2)
        self.tabela.setHorizontalHeaderLabels(["Substituir", "Por"])
        self.tabela.horizontalHeader().setStretchLastSection(True)
        self.tabela.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela.setAccessibleName("Lista de substituição da AutoCorreção")
        self.tabela.setAccessibleDescription(
            "Cada linha troca a palavra da primeira coluna pelo texto da segunda ao digitar um "
            "espaço, uma pontuação ou Enter")
        self.preencher_tabela(v["autocorrecao_lista"])
        self.adicionar = QPushButton("&Adicionar")
        self.adicionar.clicked.connect(lambda: self.adicionar_linha())
        self.excluir = QPushButton("E&xcluir")
        self.excluir.clicked.connect(self.excluir_linhas)
        self.restaurar = QPushButton("Restaurar o &padrão")
        self.restaurar.setAccessibleDescription("Volta a lista de substituição à que veio com o EditDoc")
        self.restaurar.clicked.connect(lambda: self.preencher_tabela(regras.padrao_da_lista()))
        botoes_lista = QHBoxLayout()
        for b in (self.adicionar, self.excluir, self.restaurar):
            botoes_lista.addWidget(b)
        botoes_lista.addStretch(1)
        lista_box = QGroupBox("Substituir texto ao digitar")
        vertical_lista = QVBoxLayout(lista_box)
        vertical_lista.addWidget(self.tabela, 1)
        vertical_lista.addLayout(botoes_lista)

        self.excecoes_frase = QLineEdit(" ".join(v["autocorrecao_excecoes_frase"]))
        self.excecoes_frase.setAccessibleName("Abreviaturas depois das quais não começa frase")
        self.excecoes_frase.setAccessibleDescription(
            "Abreviaturas sem o ponto, separadas por espaço. A palavra depois de uma delas não "
            "recebe maiúscula")
        self.excecoes_maiusculas = QLineEdit(" ".join(v["autocorrecao_excecoes_maiusculas"]))
        self.excecoes_maiusculas.setAccessibleName("Palavras que mantêm duas maiúsculas iniciais")
        self.excecoes_maiusculas.setAccessibleDescription(
            "Palavras separadas por espaço que a correção de duas maiúsculas iniciais não muda")
        excecoes_box = QGroupBox("Exceções")
        f = QFormLayout(excecoes_box)
        f.addRow("Abreviaturas (sem o ponto):", self.excecoes_frase)
        f.addRow("Manter duas maiúsculas:", self.excecoes_maiusculas)

        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                  | QDialogButtonBox.StandardButton.Cancel)
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        self.botoes = botoes

        vertical = QVBoxLayout(self)
        vertical.addWidget(regras_box)
        vertical.addWidget(lista_box, 1)
        vertical.addWidget(excecoes_box)
        vertical.addWidget(QLabel("A troca vale ao digitar espaço, pontuação ou Enter; "
                                  "Ctrl+Z desfaz só a correção."))
        vertical.addWidget(botoes)

    def _ligar_regras(self, ligada: bool) -> None:
        for caixa in self._regras:
            caixa.setEnabled(ligada)

    def preencher_tabela(self, pares) -> None:
        self.tabela.setRowCount(0)
        for chave, novo in pares:
            self.adicionar_linha(chave, novo)

    def adicionar_linha(self, chave: str = "", novo: str = "") -> None:
        linha = self.tabela.rowCount()
        self.tabela.insertRow(linha)
        self.tabela.setItem(linha, 0, QTableWidgetItem(chave))
        self.tabela.setItem(linha, 1, QTableWidgetItem(novo))
        if not chave:
            self.tabela.setCurrentCell(linha, 0)
            self.tabela.editItem(self.tabela.item(linha, 0))

    def excluir_linhas(self) -> None:
        for linha in sorted({i.row() for i in self.tabela.selectedIndexes()}, reverse=True):
            self.tabela.removeRow(linha)

    def valores(self) -> dict:
        """As chaves `autocorrecao_*`, ja' limpas (a lista so' leva linha valida)."""
        pares = []
        for linha in range(self.tabela.rowCount()):
            chave, novo = self.tabela.item(linha, 0), self.tabela.item(linha, 1)
            pares.append([chave.text().strip() if chave else "", novo.text() if novo else ""])
        return {
            "autocorrecao_ligada": self.ligada.isChecked(),
            "autocorrecao_substituir": self.substituir.isChecked(),
            "autocorrecao_aspas": self.aspas.isChecked(),
            "autocorrecao_frase": self.frase.isChecked(),
            "autocorrecao_duas_maiusculas": self.duas.isChecked(),
            "autocorrecao_dias": self.dias.isChecked(),
            "autocorrecao_lista": regras.lista_valida(pares),
            "autocorrecao_excecoes_frase": regras.excecoes_validas(
                self.excecoes_frase.text().split()),
            "autocorrecao_excecoes_maiusculas": regras.excecoes_validas(
                self.excecoes_maiusculas.text().split()),
        }
