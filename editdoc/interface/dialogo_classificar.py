"""Classificar (0.1.48): o dialogo das tres chaves, como no Word.

Duas formas: na tabela cada chave escolhe uma coluna e o dialogo pergunta pela linha de cabecalho e,
com varias linhas selecionadas, se so' elas entram; nos paragrafos cada chave escolhe "Paragrafos" ou
um "Campo N" e o dialogo pergunta pelo separador dos campos. `escolha()` devolve o que `edicao/
classificar.py` aplica; quem abre o dialogo nao precisa saber de widgets.
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QGridLayout,
                               QGroupBox, QLabel, QRadioButton, QVBoxLayout)

from editdoc import APP
from editdoc.modelo.classificar import CHAVES_MAXIMAS, SEPARADORES, Chave, Opcoes

TIPOS = (("texto", "Texto"), ("numero", "Número"), ("data", "Data"))
SEPARADORES_NOMES = (("tabulacao", "Tabulações"), ("ponto_e_virgula", "Pontos e vírgulas"),
                     ("virgula", "Vírgulas"))
_NOMES_DAS_CHAVES = ("Classificar por", "Depois por", "Em seguida por")


@dataclass(frozen=True)
class Escolha:
    opcoes: Opcoes
    cabecalho: bool = False
    so_selecao: bool = False
    #: o caractere que parte o paragrafo em campos; None na tabela
    separador: str | None = None


def rotulos_da_tabela(colunas: int, cabecalhos: list[str] | None = None) -> list[str]:
    """"Coluna 1", ou "Nome (Coluna 1)" quando a primeira linha tem texto."""
    saida = []
    for i in range(colunas):
        nome = (cabecalhos[i].strip() if cabecalhos and i < len(cabecalhos) else "")
        saida.append(f"{nome} (Coluna {i + 1})" if nome else f"Coluna {i + 1}")
    return saida


def rotulos_do_paragrafo(campos: int) -> list[str]:
    return ["Parágrafos"] + [f"Campo {i}" for i in range(1, campos + 1)]


class DialogoClassificar(QDialog):
    """`rotulos`: um por coluna (tabela) ou o "Parágrafos" e os campos (texto). `padrao`: o indice
    da primeira chave (a coluna do cursor)."""

    def __init__(self, pai, rotulos: list[str], padrao: int = 0, *, tabela: bool = True,
                 cabecalho: bool = False, selecao: bool = False) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Classificar - {APP}")
        self._tabela = tabela
        self._selecao = selecao and tabela
        raiz = QVBoxLayout(self)
        self.combos: list[QComboBox] = []
        self.tipos: list[QComboBox] = []
        self.sentidos: list[tuple[QRadioButton, QRadioButton]] = []
        for n in range(CHAVES_MAXIMAS):
            caixa = QGroupBox(_NOMES_DAS_CHAVES[n])
            grade = QGridLayout(caixa)
            combo = QComboBox()
            if n > 0:
                combo.addItem("(nenhum)", None)
            for i, rotulo in enumerate(rotulos):
                combo.addItem(rotulo, i)
            combo.setCurrentIndex(max(0, combo.findData(padrao if n == 0 else None)))
            combo.setAccessibleName(f"{_NOMES_DAS_CHAVES[n]}: coluna" if tabela
                                    else f"{_NOMES_DAS_CHAVES[n]}: campo")
            tipo = QComboBox()
            for chave, rotulo in TIPOS:
                tipo.addItem(rotulo, chave)
            tipo.setAccessibleName(f"{_NOMES_DAS_CHAVES[n]}: tipo")
            cres = QRadioButton("Crescente")
            decr = QRadioButton("Decrescente")
            cres.setChecked(True)
            grade.addWidget(combo, 0, 0, 1, 2)
            grade.addWidget(QLabel("Tipo:"), 0, 2)
            grade.addWidget(tipo, 0, 3)
            grade.addWidget(cres, 1, 0)
            grade.addWidget(decr, 1, 1)
            self.combos.append(combo)
            self.tipos.append(tipo)
            self.sentidos.append((cres, decr))
            raiz.addWidget(caixa)
        extras = QFormLayout()
        self.ignora_caixa = QCheckBox("Ignorar maiúsculas e minúsculas")
        self.ignora_caixa.setChecked(True)
        extras.addRow(self.ignora_caixa)
        self.cabecalho = QCheckBox("A lista tem linha de cabeçalho (ela não entra na classificação)")
        self.cabecalho.setChecked(cabecalho)
        self.selecao = QCheckBox("Classificar só as linhas selecionadas")
        self.selecao.setChecked(True)
        self.separador = QComboBox()
        for chave, rotulo in SEPARADORES_NOMES:
            self.separador.addItem(rotulo, chave)
        self.separador.setAccessibleName("Separar campos em")
        if tabela:
            extras.addRow(self.cabecalho)
            if selecao:
                extras.addRow(self.selecao)
        else:
            extras.addRow("Separar campos em:", self.separador)
        raiz.addLayout(extras)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                  | QDialogButtonBox.StandardButton.Cancel)
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        raiz.addWidget(botoes)

    def escolha(self) -> Escolha:
        chaves = []
        for combo, tipo, (cres, _decr) in zip(self.combos, self.tipos, self.sentidos):
            campo = combo.currentData()
            if campo is None:
                continue
            chaves.append(Chave(int(campo), tipo.currentData(), cres.isChecked()))
        separador = None if self._tabela else SEPARADORES[self.separador.currentData()]
        return Escolha(Opcoes(tuple(chaves) or (Chave(),), self.ignora_caixa.isChecked()),
                       self._tabela and self.cabecalho.isChecked(),
                       self._selecao and self.selecao.isChecked(), separador)
