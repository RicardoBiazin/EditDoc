"""Referencias > Indice (0.1.41): os dialogos de Marcar Entrada e de Inserir Indice. Os dialogos so'
perguntam; quem aplica e' `edicao/indice.py`, num passo de desfazer.
"""

from __future__ import annotations

from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout, QLabel,
                               QLineEdit, QVBoxLayout)

from editdoc.modelo import indice as mod


def _botoes(dialogo: QDialog, ok: str) -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                              QDialogButtonBox.StandardButton.Cancel)
    botoes.button(QDialogButtonBox.StandardButton.Ok).setText(ok)
    botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


class DialogoEntrada(QDialog):
    """Entrada principal, subentrada, referencia cruzada ("Consulte...") e o formato da pagina."""

    def __init__(self, pai, principal: str = "") -> None:
        super().__init__(pai)
        self.setWindowTitle("Marcar Entrada de Índice")
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.principal = QLineEdit(principal)
        self.principal.setAccessibleName("Entrada principal")
        self.principal.setMaxLength(mod.TEXTO_MAXIMO)
        form.addRow("&Entrada:", self.principal)
        self.sub = QLineEdit()
        self.sub.setAccessibleName("Subentrada")
        self.sub.setMaxLength(mod.TEXTO_MAXIMO)
        self.sub.setToolTip("Para um terceiro nível, separe com dois-pontos (Sub:Subsub).")
        form.addRow("&Subentrada:", self.sub)
        self.consulte = QLineEdit()
        self.consulte.setAccessibleName("Referência cruzada")
        self.consulte.setMaxLength(mod.TEXTO_MAXIMO)
        self.consulte.setToolTip("Um texto no lugar do número da página, por exemplo: "
                                 "Consulte Felinos.")
        form.addRow("&Referência cruzada:", self.consulte)
        layout.addLayout(form)
        self.negrito = QCheckBox("Número da página em &negrito")
        self.negrito.setAccessibleName("Número da página em negrito")
        layout.addWidget(self.negrito)
        self.italico = QCheckBox("Número da página em &itálico")
        self.italico.setAccessibleName("Número da página em itálico")
        layout.addWidget(self.italico)
        self.exemplo = QLabel()
        self.exemplo.setAccessibleName("Campo que será inserido")
        layout.addWidget(self.exemplo)
        botoes = _botoes(self, "Marcar")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        layout.addWidget(botoes)
        for campo in (self.principal, self.sub, self.consulte):
            campo.textChanged.connect(self._atualizar)
        for caixa in (self.negrito, self.italico):
            caixa.toggled.connect(self._atualizar)
        self._atualizar()

    def _atualizar(self, *_args) -> None:
        principal = mod.limpar_texto(self.principal.text())
        self._ok.setEnabled(bool(principal))
        self.exemplo.setText(mod.instrucao_xe(principal, self.sub.text(), self.negrito.isChecked(),
                                              self.italico.isChecked(), self.consulte.text()).strip()
                             if principal else "")

    def escolha(self) -> dict:
        return {"principal": mod.limpar_texto(self.principal.text()), "sub": self.sub.text(),
                "negrito": self.negrito.isChecked(), "italico": self.italico.isChecked(),
                "consulte": self.consulte.text()}


def pedir_entrada(pai, principal: str = "") -> dict | None:
    dialogo = DialogoEntrada(pai, principal)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()


class DialogoIndice(QDialog):
    """A letra de cada grupo."""

    def __init__(self, pai) -> None:
        super().__init__(pai)
        self.setWindowTitle("Inserir Índice")
        layout = QVBoxLayout(self)
        self.cabecalho = QCheckBox("Letra de &cabeçalho entre os grupos (A, B, C...)")
        self.cabecalho.setAccessibleName("Letra de cabeçalho entre os grupos")
        self.cabecalho.setChecked(True)
        layout.addWidget(self.cabecalho)
        layout.addWidget(_botoes(self, "Inserir"))

    def escolha(self) -> dict:
        return {"cabecalho": self.cabecalho.isChecked()}


def pedir_indice(pai) -> dict | None:
    dialogo = DialogoIndice(pai)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()
