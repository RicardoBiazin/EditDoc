"""Barra de localizar e substituir, abaixo da faixa.

A barra so' emite sinais. Quem executa a busca e' a janela, que tem o editor.
Assim a barra fica testavel sem documento e a logica fica em edicao/busca.py.

0.1.42: a segunda linha tem as opcoes (maiusculas, palavra inteira, expressao regular, todo o
documento, destacar todas); o texto e o substituto aceitam os caracteres especiais do Word
(`^p`, `^t`, `^l`, `^^`, `^#`, `^$`); o rotulo mostra "n de N" e a mensagem de erro da expressao.
"""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import (QCheckBox, QFrame, QHBoxLayout, QLabel, QLineEdit,
                               QPushButton, QVBoxLayout, QWidget)

from editdoc.edicao.busca import Opcoes

DICA_ESPECIAIS = ("Caracteres especiais: ^p parágrafo, ^t tabulação, ^l quebra de linha, "
                  "^^ o próprio ^, ^# um algarismo, ^$ uma letra (no campo Localizar).")
DICA_REGEX = ("Expressão regular (Python): . \\d \\w \\s [abc] * + ? {n,m} ( ) | ^ $. "
              "No campo Substituir, \\1 é o grupo 1 e \\0 o trecho inteiro.")


class BarraBusca(QFrame):
    #: texto, para tras
    procurar = Signal(str, bool)
    #: texto, substituto
    substituir_um = Signal(str, str)
    substituir_tudo = Signal(str, str)
    #: O texto ou as opcoes mudaram (o realce e o contador recomecam).
    consulta_alterada = Signal()
    fechada = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFrameShape(QFrame.Shape.StyledPanel)

        self._procurar = QLineEdit()
        self._procurar.setPlaceholderText("Localizar")
        self._procurar.setAccessibleName("Texto a localizar")
        self._procurar.setAccessibleDescription(DICA_ESPECIAIS)
        self._procurar.setToolTip(DICA_ESPECIAIS)
        self._procurar.setClearButtonEnabled(True)
        self._procurar.returnPressed.connect(self._proxima)
        self._procurar.textChanged.connect(lambda _t: self.consulta_alterada.emit())

        self._substituto = QLineEdit()
        self._substituto.setPlaceholderText("Substituir por")
        self._substituto.setAccessibleName("Substituir por")
        self._substituto.setAccessibleDescription(DICA_ESPECIAIS)
        self._substituto.setToolTip(DICA_ESPECIAIS)
        self._substituto.setClearButtonEnabled(True)

        self._maiusculas = QCheckBox("Diferenciar maiúsculas")
        self._palavra = QCheckBox("Palavra inteira")
        self._regex = QCheckBox("Usar expressões regulares")
        self._regex.setToolTip(DICA_REGEX)
        self._regex.setAccessibleDescription(DICA_REGEX)
        self._todo = QCheckBox("Em todo o documento")
        self._todo.setToolTip("Procurar também nos cabeçalhos, rodapés e notas "
                              "(sem marcar, só no que está sendo editado).")
        self._destacar = QCheckBox("Destacar todas")
        self._destacar.setToolTip("Realçar na tela todas as ocorrências. O realce não vai "
                                  "para o arquivo, o PDF nem a impressão.")
        self._destacar.setChecked(True)
        for caixa in (self._maiusculas, self._palavra, self._regex, self._todo, self._destacar):
            caixa.toggled.connect(lambda _v: self.consulta_alterada.emit())
        self._mensagem = QLabel("")
        self._mensagem.setMinimumWidth(160)
        self._mensagem.setAccessibleName("Resultado da busca")
        self._mensagem.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)

        self._anterior = QPushButton("Anterior")
        self._anterior.clicked.connect(self._voltar)
        self._proxima_botao = QPushButton("Próxima")
        self._proxima_botao.clicked.connect(self._proxima)
        self._trocar = QPushButton("Substituir")
        self._trocar.clicked.connect(self._substituir_atual)
        self._trocar_tudo = QPushButton("Substituir tudo")
        self._trocar_tudo.clicked.connect(self._substituir_todas)
        self._fechar = QPushButton("Fechar")
        self._fechar.clicked.connect(self.fechar)

        linha = QHBoxLayout()
        linha.setContentsMargins(0, 0, 0, 0)
        linha.addWidget(self._procurar, 2)
        linha.addWidget(self._substituto, 2)
        for widget in (self._anterior, self._proxima_botao, self._trocar, self._trocar_tudo):
            linha.addWidget(widget)
        linha.addWidget(self._mensagem, 1)
        linha.addWidget(self._fechar)
        opcoes = QHBoxLayout()
        opcoes.setContentsMargins(0, 0, 0, 0)
        for widget in (self._maiusculas, self._palavra, self._regex, self._todo, self._destacar):
            opcoes.addWidget(widget)
        opcoes.addStretch(1)
        coluna = QVBoxLayout(self)
        coluna.setContentsMargins(8, 4, 8, 4)
        coluna.setSpacing(2)
        coluna.addLayout(linha)
        coluna.addLayout(opcoes)

    # -- uso ----------------------------------------------------------------

    def mostrar(self, substituir: bool) -> None:
        self._substituto.setVisible(substituir)
        self._trocar.setVisible(substituir)
        self._trocar_tudo.setVisible(substituir)
        self.show()
        self._procurar.setFocus()
        self._procurar.selectAll()
        self.dizer("")
        self.consulta_alterada.emit()

    def fechar(self) -> None:
        self.hide()
        self.fechada.emit()

    def dizer(self, texto: str) -> None:
        self._mensagem.setText(texto)
        self._mensagem.setToolTip(texto)

    def mensagem(self) -> str:
        return self._mensagem.text()

    def definir_texto(self, texto: str) -> None:
        self._procurar.setText(texto)

    def texto(self) -> str:
        return self._procurar.text()

    def substituto(self) -> str:
        return self._substituto.text()

    def maiusculas(self) -> bool:
        return self._maiusculas.isChecked()

    def palavra_inteira(self) -> bool:
        return self._palavra.isChecked()

    def expressao_regular(self) -> bool:
        return self._regex.isChecked()

    def em_todo_o_documento(self) -> bool:
        return self._todo.isChecked()

    def destacar_todas(self) -> bool:
        return self._destacar.isChecked()

    def opcoes(self) -> Opcoes:
        return Opcoes(self.maiusculas(), self.palavra_inteira(), self.expressao_regular(),
                      self.em_todo_o_documento())

    # -- acoes --------------------------------------------------------------

    def _proxima(self) -> None:
        self.procurar.emit(self.texto(), False)

    def _voltar(self) -> None:
        self.procurar.emit(self.texto(), True)

    def _substituir_atual(self) -> None:
        self.substituir_um.emit(self.texto(), self.substituto())

    def _substituir_todas(self) -> None:
        self.substituir_tudo.emit(self.texto(), self.substituto())

    def keyPressEvent(self, evento: QKeyEvent) -> None:  # noqa: N802 - nome do Qt
        if evento.key() == Qt.Key.Key_Escape:
            self.fechar()
            evento.accept()
            return
        super().keyPressEvent(evento)
