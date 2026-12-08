"""Correspondências > Mala direta: os dialogos e a janela de "Visualizar resultados".

Os dialogos so' perguntam; quem aplica e' `interface/mala_direta_janela.py`. A visualizacao NAO troca
o texto do documento (nem entra no desfazer, nem marca o documento como alterado): ela mostra, numa
janela a parte, o texto do documento com os campos trocados pelos valores do registro escolhido.
"""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout, QLabel,
                               QListWidget, QListWidgetItem, QPlainTextEdit, QPushButton,
                               QRadioButton, QSpinBox, QVBoxLayout, QWidget)

from editdoc.armazenamento.fonte_dados import FILTRO
from editdoc.modelo.mala_direta import LIMITE_MESCLAGEM


def _botoes(dialogo: QDialog, ok: str, cancelar: str = "Cancelar") -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                              QDialogButtonBox.StandardButton.Cancel)
    botoes.button(QDialogButtonBox.StandardButton.Ok).setText(ok)
    botoes.button(QDialogButtonBox.StandardButton.Cancel).setText(cancelar)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


def pedir_arquivo_dados(pai: QWidget | None) -> str | None:
    caminho, _filtro = QFileDialog.getOpenFileName(pai, "Selecionar fonte de dados", "", FILTRO)
    return caminho or None


# -- Inserir campo de mesclagem ---------------------------------------------------------------------

class DialogoCampo(QDialog):
    """A lista dos campos da fonte de dados; escolher um insere o campo no cursor."""

    def __init__(self, pai, campos: list[str]) -> None:
        super().__init__(pai)
        self.setWindowTitle("Inserir Campo de Mesclagem")
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("&Campos da fonte de dados:"))
        self.lista = QListWidget()
        self.lista.setAccessibleName("Campos da fonte de dados")
        for nome in campos:
            self.lista.addItem(QListWidgetItem(nome))
        if campos:
            self.lista.setCurrentRow(0)
        self.lista.itemDoubleClicked.connect(lambda _i: self.accept())
        layout.addWidget(self.lista)
        botoes = _botoes(self, "Inserir")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        self._ok.setEnabled(bool(campos))
        layout.addWidget(botoes)

    def escolha(self) -> str | None:
        item = self.lista.currentItem()
        return item.text() if item is not None else None


def pedir_campo(pai, campos: list[str]) -> str | None:
    dialogo = DialogoCampo(pai, campos)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()


# -- Concluir e mesclar -----------------------------------------------------------------------------

class DialogoMesclar(QDialog):
    """Quais registros entram na mesclagem: todos, o atual ou um intervalo."""

    def __init__(self, pai, total: int, atual: int, pdf: bool = False) -> None:
        super().__init__(pai)
        self.setWindowTitle("Mesclar em PDF" if pdf else "Mesclar em Documento Novo")
        self._total = total
        self._atual = atual
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel(f"A fonte de dados tem {total} registros. Cada registro vira uma "
                                "cópia do documento, separadas por quebra de página."))
        self.todos = QRadioButton("&Todos os registros")
        self.todos.setAccessibleName("Todos os registros")
        self.atual = QRadioButton(f"Registro &atual ({atual + 1})")
        self.atual.setAccessibleName("Registro atual")
        self.intervalo = QRadioButton("&Intervalo, do registro:")
        self.intervalo.setAccessibleName("Intervalo de registros")
        self.todos.setChecked(True)
        layout.addWidget(self.todos)
        layout.addWidget(self.atual)
        linha = QHBoxLayout()
        linha.addWidget(self.intervalo)
        self.de = QSpinBox()
        self.de.setRange(1, max(1, total))
        self.de.setValue(atual + 1)
        self.de.setAccessibleName("Primeiro registro do intervalo")
        self.ate = QSpinBox()
        self.ate.setRange(1, max(1, total))
        self.ate.setValue(min(max(1, total), atual + 1 + 49))
        self.ate.setAccessibleName("Último registro do intervalo")
        linha.addWidget(self.de)
        linha.addWidget(QLabel("ao registro:"))
        linha.addWidget(self.ate)
        linha.addStretch(1)
        layout.addLayout(linha)
        self.aviso = QLabel()
        self.aviso.setAccessibleName("Aviso do limite de registros")
        self.aviso.setWordWrap(True)
        layout.addWidget(self.aviso)
        botoes = _botoes(self, "Mesclar")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        layout.addWidget(botoes)
        for caixa in (self.todos, self.atual, self.intervalo):
            caixa.toggled.connect(self._atualizar)
        for spin in (self.de, self.ate):
            spin.valueChanged.connect(self._atualizar)
        self._atualizar()

    def indices(self) -> list[int]:
        """Os registros escolhidos (a partir de 0)."""
        if self.atual.isChecked():
            return [self._atual]
        if self.intervalo.isChecked():
            a, b = sorted((self.de.value(), self.ate.value()))
            return list(range(a - 1, b))
        return list(range(self._total))

    def _atualizar(self, *_args) -> None:
        for spin in (self.de, self.ate):
            spin.setEnabled(self.intervalo.isChecked())
        n = len(self.indices())
        passou = n > LIMITE_MESCLAGEM
        self._ok.setEnabled(n > 0 and not passou)
        if passou:
            self.aviso.setText(f"São {n} registros; o limite de uma mesclagem é "
                               f"{LIMITE_MESCLAGEM}. Escolha um intervalo menor e mescle em partes.")
        else:
            self.aviso.setText(f"{n} {'documento será gerado' if n == 1 else 'documentos serão gerados'}.")


def pedir_intervalo(pai, total: int, atual: int, pdf: bool = False) -> list[int] | None:
    dialogo = DialogoMesclar(pai, total, atual, pdf)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.indices()
    finally:
        dialogo.deleteLater()


# -- Visualizar resultados --------------------------------------------------------------------------

class JanelaDaPrevia(QDialog):
    """Janela a parte (nao modal) com o texto do registro: o documento nao muda."""

    navegar = Signal(str)  # "primeiro", "anterior", "proximo", "ultimo"
    ir_para = Signal(int)  # registro, a partir de 1
    atualizar = Signal()

    def __init__(self, pai) -> None:
        super().__init__(pai)
        self.setWindowTitle("Visualizar Resultados da Mala Direta")
        self.setWindowFlag(Qt.WindowType.Tool, True)
        self.setModal(False)
        self.resize(520, 420)
        layout = QVBoxLayout(self)
        linha = QHBoxLayout()
        self.botoes = {}
        for chave, rotulo, nome in (("primeiro", "|◂", "Primeiro registro"),
                                    ("anterior", "◂", "Registro anterior"),
                                    ("proximo", "▸", "Próximo registro"),
                                    ("ultimo", "▸|", "Último registro")):
            botao = QPushButton(rotulo)
            botao.setAccessibleName(nome)
            botao.setToolTip(nome)
            botao.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
            botao.clicked.connect(lambda _=False, c=chave: self.navegar.emit(c))
            self.botoes[chave] = botao
        linha.addWidget(self.botoes["primeiro"])
        linha.addWidget(self.botoes["anterior"])
        self.numero = QSpinBox()
        self.numero.setAccessibleName("Número do registro")
        self.numero.setRange(1, 1)
        self.numero.editingFinished.connect(lambda: self.ir_para.emit(self.numero.value()))
        linha.addWidget(self.numero)
        self.total = QLabel("de 0")
        self.total.setAccessibleName("Total de registros")
        linha.addWidget(self.total)
        linha.addWidget(self.botoes["proximo"])
        linha.addWidget(self.botoes["ultimo"])
        linha.addStretch(1)
        atualizar = QPushButton("&Atualizar")
        atualizar.setAccessibleName("Atualizar a visualização com o documento de agora")
        atualizar.clicked.connect(self.atualizar.emit)
        linha.addWidget(atualizar)
        layout.addLayout(linha)
        self.texto = QPlainTextEdit()
        self.texto.setReadOnly(True)
        self.texto.setAccessibleName("Texto do documento com os valores do registro")
        layout.addWidget(self.texto)
        aviso = QLabel("Só visualização: o documento não é alterado e o arquivo salvo leva os "
                       "campos de mesclagem.")
        aviso.setAccessibleName("Aviso da visualização")
        aviso.setWordWrap(True)
        layout.addWidget(aviso)

    def definir(self, registro: int, total: int, texto: str) -> None:
        """Mostra o registro `registro` (a partir de 0) de `total`."""
        self.numero.blockSignals(True)
        self.numero.setRange(1, max(1, total))
        self.numero.setValue(registro + 1)
        self.numero.blockSignals(False)
        self.total.setText(f"de {total}")
        self.texto.setPlainText(texto)
        self.botoes["primeiro"].setEnabled(registro > 0)
        self.botoes["anterior"].setEnabled(registro > 0)
        self.botoes["proximo"].setEnabled(registro < total - 1)
        self.botoes["ultimo"].setEnabled(registro < total - 1)
