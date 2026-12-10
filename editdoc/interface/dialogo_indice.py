"""Referencias > Indice (0.1.41): os dialogos de Marcar Entrada e de Inserir Indice. Os dialogos so'
perguntam; quem aplica e' `edicao/indice.py`, num passo de desfazer.
"""

from __future__ import annotations

from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout, QGroupBox,
                               QLabel, QLineEdit, QPushButton, QVBoxLayout)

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
    """Entrada principal, subentrada, referencia cruzada ("Consulte..."), o formato da pagina, o
    tipo (`\\f`) e, campos2, "Marcar tudo": marca o texto em todo o corpo (caixa, acento, palavra
    inteira)."""

    def __init__(self, pai, principal: str = "") -> None:
        super().__init__(pai)
        self.setWindowTitle("Marcar Entrada de Índice")
        self._tudo = False
        self._sugestao = principal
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
        self.tipo = QLineEdit()
        self.tipo.setAccessibleName("Tipo da entrada")
        self.tipo.setMaxLength(mod.TEXTO_MAXIMO)
        self.tipo.setToolTip("Opcional. Só o índice com o mesmo tipo (INDEX \\f) lista a entrada.")
        form.addRow("&Tipo (opcional):", self.tipo)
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
        grupo = QGroupBox("Marcar tudo")
        grupo.setAccessibleName("Marcar tudo")
        interno = QFormLayout(grupo)
        self.procurar = QLineEdit()
        self.procurar.setAccessibleName("Texto a procurar no documento")
        self.procurar.setMaxLength(mod.TEXTO_MAXIMO)
        self.procurar.setPlaceholderText("o mesmo da entrada")
        self.procurar.setToolTip("O texto que Marcar tudo procura no corpo do documento. "
                                 "Em branco, o texto da entrada.")
        interno.addRow("Te&xto a procurar:", self.procurar)
        self.sem_caixa = QCheckBox("Ignorar &maiúsculas e minúsculas")
        self.sem_caixa.setAccessibleName("Ignorar maiúsculas e minúsculas")
        interno.addRow(self.sem_caixa)
        self.sem_acento = QCheckBox("Ignorar a&centos")
        self.sem_acento.setAccessibleName("Ignorar acentos")
        interno.addRow(self.sem_acento)
        self.palavra = QCheckBox("Só &palavras inteiras")
        self.palavra.setAccessibleName("Só palavras inteiras")
        interno.addRow(self.palavra)
        self._tudo_botao = QPushButton("Marcar tu&do")
        self._tudo_botao.setAccessibleName("Marcar tudo")
        self._tudo_botao.setToolTip("Marcar a entrada em todas as ocorrências do texto no "
                                    "documento, num passo só de desfazer")
        self._tudo_botao.clicked.connect(self._marcar_tudo)
        interno.addRow(self._tudo_botao)
        layout.addWidget(grupo)
        botoes = _botoes(self, "Marcar")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        layout.addWidget(botoes)
        for campo in (self.principal, self.sub, self.consulte, self.tipo):
            campo.textChanged.connect(self._atualizar)
        for caixa in (self.negrito, self.italico):
            caixa.toggled.connect(self._atualizar)
        self._atualizar()

    def _atualizar(self, *_args) -> None:
        principal = mod.limpar_texto(self.principal.text())
        self._ok.setEnabled(bool(principal))
        self._tudo_botao.setEnabled(bool(principal))
        self.exemplo.setText(mod.instrucao_xe(principal, self.sub.text(), self.negrito.isChecked(),
                                              self.italico.isChecked(), self.consulte.text(),
                                              self.tipo.text()).strip()
                             if principal else "")

    def _marcar_tudo(self) -> None:
        self._tudo = True
        self.accept()

    def escolha(self) -> dict:
        """A escolha. `tipo` e os campos do Marcar tudo so' entram quando usados."""
        saida = {"principal": mod.limpar_texto(self.principal.text()), "sub": self.sub.text(),
                 "negrito": self.negrito.isChecked(), "italico": self.italico.isChecked(),
                 "consulte": self.consulte.text()}
        if mod.limpar_texto(self.tipo.text()):
            saida["tipo"] = mod.limpar_texto(self.tipo.text())
        if self._tudo:
            saida.update({"tudo": True,
                          "procurar": mod.limpar_texto(self.procurar.text()) or saida["principal"],
                          "sem_caixa": self.sem_caixa.isChecked(),
                          "sem_acento": self.sem_acento.isChecked(),
                          "palavra": self.palavra.isChecked()})
        return saida


def pedir_entrada(pai, principal: str = "") -> dict | None:
    dialogo = DialogoEntrada(pai, principal)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()


class DialogoIndice(QDialog):
    """A letra de cada grupo, o tipo de entrada (`\\f`) e as subentradas na mesma linha (`\\r`)."""

    def __init__(self, pai) -> None:
        super().__init__(pai)
        self.setWindowTitle("Inserir Índice")
        layout = QVBoxLayout(self)
        self.cabecalho = QCheckBox("Letra de &cabeçalho entre os grupos (A, B, C...)")
        self.cabecalho.setAccessibleName("Letra de cabeçalho entre os grupos")
        self.cabecalho.setChecked(True)
        layout.addWidget(self.cabecalho)
        self.em_linha = QCheckBox("&Subentradas na mesma linha da entrada")
        self.em_linha.setAccessibleName("Subentradas na mesma linha da entrada")
        layout.addWidget(self.em_linha)
        form = QFormLayout()
        self.tipo = QLineEdit()
        self.tipo.setAccessibleName("Tipo de entrada do índice")
        self.tipo.setMaxLength(mod.TEXTO_MAXIMO)
        self.tipo.setToolTip("Opcional. O índice lista só as entradas marcadas com este tipo.")
        form.addRow("&Tipo de entrada (opcional):", self.tipo)
        layout.addLayout(form)
        layout.addWidget(_botoes(self, "Inserir"))

    def escolha(self) -> dict:
        """A escolha. `tipo` e `em_linha` so' entram quando usados."""
        saida = {"cabecalho": self.cabecalho.isChecked()}
        if mod.limpar_texto(self.tipo.text()):
            saida["tipo"] = mod.limpar_texto(self.tipo.text())
        if self.em_linha.isChecked():
            saida["em_linha"] = True
        return saida


def pedir_indice(pai) -> dict | None:
    dialogo = DialogoIndice(pai)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()
