"""Referencias > Sumario > Marcar entrada de sumario (campos2): o dialogo do campo TC. O dialogo so'
pergunta; quem aplica e' `edicao/sumario.marcar_entrada`, num passo de desfazer.
"""

from __future__ import annotations

from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout, QLabel,
                               QLineEdit, QSpinBox, QVBoxLayout)

from editdoc.modelo import sumario as mod


class DialogoEntradaSumario(QDialog):
    """O texto da entrada, o nivel (1 a 9), o tipo (`\\f`) e "sem numero de pagina" (`\\n`)."""

    def __init__(self, pai, texto: str = "") -> None:
        super().__init__(pai)
        self.setWindowTitle("Marcar Entrada de Sumário")
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.texto = QLineEdit(texto)
        self.texto.setAccessibleName("Texto da entrada")
        self.texto.setMaxLength(mod.TEXTO_MAXIMO)
        form.addRow("&Entrada:", self.texto)
        self.nivel = QSpinBox()
        self.nivel.setRange(1, 9)
        self.nivel.setAccessibleName("Nível da entrada")
        form.addRow("&Nível:", self.nivel)
        self.tipo = QLineEdit()
        self.tipo.setAccessibleName("Tipo da entrada")
        self.tipo.setMaxLength(1)
        self.tipo.setPlaceholderText(mod.TIPO_PADRAO_TC)
        self.tipo.setToolTip("Uma letra que separa os sumários: só o sumário com o mesmo tipo "
                             "(TOC \\f) lista a entrada. Em branco, o tipo C.")
        form.addRow("&Tipo:", self.tipo)
        layout.addLayout(form)
        self.sem_pagina = QCheckBox("&Sem número de página")
        self.sem_pagina.setAccessibleName("Sem número de página")
        layout.addWidget(self.sem_pagina)
        self.exemplo = QLabel()
        self.exemplo.setAccessibleName("Campo que será inserido")
        layout.addWidget(self.exemplo)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                                  QDialogButtonBox.StandardButton.Cancel)
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        self._ok.setText("Marcar")
        botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        layout.addWidget(botoes)
        self.texto.textChanged.connect(self._atualizar)
        self.nivel.valueChanged.connect(self._atualizar)
        self.tipo.textChanged.connect(self._atualizar)
        self.sem_pagina.toggled.connect(self._atualizar)
        self._atualizar()

    def _atualizar(self, *_args) -> None:
        texto = mod.limpar_texto_tc(self.texto.text())
        self._ok.setEnabled(bool(texto))
        self.exemplo.setText(mod.instrucao_tc(texto, self.nivel.value(), self.tipo.text(),
                                              self.sem_pagina.isChecked()).strip()
                             if texto else "")

    def escolha(self) -> dict:
        return {"texto": mod.limpar_texto_tc(self.texto.text()), "nivel": self.nivel.value(),
                "tipo": self.tipo.text().strip(), "sem_pagina": self.sem_pagina.isChecked()}


def pedir_entrada_sumario(pai, texto: str = "") -> dict | None:
    dialogo = DialogoEntradaSumario(pai, texto)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()
