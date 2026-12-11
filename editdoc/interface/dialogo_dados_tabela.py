"""Dialogos dos dados em tabelas (0.1.48): Formula, Converter texto em tabela e Converter em texto.

Cada um devolve so' o que `edicao/formulas_tabela.py` e `edicao/converter_tabela.py` pedem; quem
aplica e recusa e' a edicao, num passo de desfazer.
"""

from __future__ import annotations

from collections.abc import Callable

from PySide6.QtWidgets import (QComboBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit,
                               QSpinBox)

from editdoc import APP
from editdoc.edicao import tabelas as ed_tabelas
from editdoc.modelo import formulas_tabela as mod_formulas

SEPARADORES = (("tabulacao", "Tabulações"), ("ponto_e_virgula", "Pontos e vírgulas"),
               ("virgula", "Vírgulas"), ("paragrafo", "Parágrafos"))
_ROTULO_DO_QUADRO = {"": "(nenhum)"}


def _botoes(dialogo: QDialog) -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


class DialogoFormula(QDialog):
    """Formula (campo `=`): o texto da formula, o formato do numero e o resultado de agora."""

    def __init__(self, pai, formula: str = "=SUM(ABOVE)", quadro: str = "",
                 previa: Callable[[str, str], str] | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Fórmula - {APP}")
        self._previa = previa
        grade = QFormLayout(self)
        self.formula = QLineEdit(formula)
        self.formula.setAccessibleName("Fórmula")
        self.formula.setMaxLength(mod_formulas.INSTRUCAO_MAXIMA - 20)
        self.quadro = QComboBox()
        self.quadro.setEditable(True)
        self.quadro.setAccessibleName("Formato do número")
        for q in mod_formulas.QUADROS:
            self.quadro.addItem(_ROTULO_DO_QUADRO.get(q, q), q)
        self.quadro.setCurrentIndex(max(0, self.quadro.findData(quadro)))
        if quadro and self.quadro.findData(quadro) < 0:
            self.quadro.setEditText(quadro)
        self.resultado = QLabel("")
        self.resultado.setAccessibleName("Resultado da fórmula")
        dica = QLabel("Funções: SUM, AVERAGE, MIN, MAX, COUNT, PRODUCT, ABS, INT, SIGN, MOD, ROUND, IF.\n"
                      "Posições: ABOVE, BELOW, LEFT, RIGHT, ou células como A1 e A1:B3. "
                      "Separe os argumentos com ponto e vírgula.")
        dica.setWordWrap(True)
        grade.addRow("Fórmula:", self.formula)
        grade.addRow("Formato do número:", self.quadro)
        grade.addRow("Resultado:", self.resultado)
        grade.addRow(dica)
        grade.addRow(_botoes(self))
        self.formula.textChanged.connect(self._atualizar)
        self.quadro.editTextChanged.connect(self._atualizar)
        self.quadro.currentIndexChanged.connect(self._atualizar)
        self._atualizar()

    def _quadro(self) -> str:
        texto = self.quadro.currentText().strip()
        return "" if texto == _ROTULO_DO_QUADRO[""] else texto

    def _atualizar(self, *_args) -> None:
        if self._previa is None:
            return
        texto = self._previa(self.formula.text(), self._quadro())
        self.resultado.setText(texto)

    def escolha(self) -> tuple[str, str]:
        """(formula, formato do numero)."""
        return self.formula.text().strip(), self._quadro()


class DialogoTextoEmTabela(QDialog):
    """Converter texto em tabela: como separar o texto e (com parágrafos) quantas colunas."""

    def __init__(self, pai, separador: str = "tabulacao", colunas: int = 2) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Converter texto em tabela - {APP}")
        grade = QFormLayout(self)
        self.separador = QComboBox()
        for chave, rotulo in SEPARADORES:
            self.separador.addItem(rotulo, chave)
        self.separador.setCurrentIndex(max(0, self.separador.findData(separador)))
        self.separador.setAccessibleName("Separar o texto em")
        self.colunas = QSpinBox()
        self.colunas.setRange(1, ed_tabelas.COLUNAS_MAXIMAS)
        self.colunas.setValue(max(1, min(colunas, ed_tabelas.COLUNAS_MAXIMAS)))
        self.colunas.setAccessibleName("Número de colunas")
        self.separador.currentIndexChanged.connect(self._sincronizar)
        grade.addRow("Separar o texto em:", self.separador)
        grade.addRow("Número de colunas:", self.colunas)
        grade.addRow(_botoes(self))
        self._sincronizar()

    def _sincronizar(self, *_args) -> None:
        # com tabulacao, ponto e virgula ou virgula as colunas vem do texto; so' o paragrafo pergunta
        self.colunas.setEnabled(self.separador.currentData() == "paragrafo")

    def escolha(self) -> tuple[str, int]:
        """(separador, colunas)."""
        return self.separador.currentData(), self.colunas.value()


class DialogoTabelaEmTexto(QDialog):
    """Converter em texto: o que separa o texto das celulas de uma linha."""

    def __init__(self, pai, separador: str = "tabulacao") -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Converter em texto - {APP}")
        grade = QFormLayout(self)
        self.separador = QComboBox()
        for chave, rotulo in SEPARADORES:
            self.separador.addItem(rotulo, chave)
        self.separador.setCurrentIndex(max(0, self.separador.findData(separador)))
        self.separador.setAccessibleName("Separar o texto com")
        grade.addRow("Separar o texto com:", self.separador)
        grade.addRow(_botoes(self))

    def escolha(self) -> str:
        return self.separador.currentData()
