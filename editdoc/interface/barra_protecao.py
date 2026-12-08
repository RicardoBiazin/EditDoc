"""Faixa de aviso do documento protegido contra edicao ou marcado como final (0.1.43).

Fica sob a faixa de opcoes, como a faixa amarela dos avisos, e so' some quando o usuario escolhe
"Editar mesmo assim" (que a janela confirma antes). O botao nao tem logica: emite `liberar`.
"""

from __future__ import annotations

from PySide6.QtCore import Signal
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QWidget

_COR = "#e8f0fe"
_BORDA = "#7a9bd6"
_TEXTO = "#1f1f1f"
_ESTILO = (
    f"#barraProtecao {{ background: {_COR}; border-bottom: 1px solid {_BORDA}; }}"
    f"#barraProtecao QLabel {{ color: {_TEXTO}; background: transparent; }}"
    f"#barraProtecao QPushButton {{ color: {_TEXTO}; background: #ffffff;"
    f" border: 1px solid {_BORDA}; border-radius: 3px; padding: 2px 10px; }}"
    f"#barraProtecao QPushButton:hover {{ background: #d6e4fb; }}"
    f"#barraProtecao QPushButton:focus {{ border: 2px solid #2a4f9c; }}")


class BarraProtecao(QFrame):
    liberar = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("barraProtecao")
        self.setStyleSheet(_ESTILO)
        self._rotulo = QLabel()
        self._rotulo.setWordWrap(True)
        self._rotulo.setAccessibleName("Aviso de proteção do documento")
        self._botao = QPushButton("Editar mesmo assim...")
        self._botao.setAccessibleDescription(
            "Libera a edição. A proteção é removida do arquivo quando você salvar")
        self._botao.clicked.connect(self.liberar)
        linha = QHBoxLayout(self)
        linha.setContentsMargins(8, 4, 8, 4)
        linha.addWidget(self._rotulo, 1)
        linha.addWidget(self._botao)
        self.hide()

    def mostrar(self, texto: str) -> None:
        self._rotulo.setText(texto)
        self.show()

    def esconder(self) -> None:
        self._rotulo.setText("")
        self.hide()

    def texto(self) -> str:
        """O texto da faixa (vazio quando escondida)."""
        return self._rotulo.text() if not self.isHidden() else ""

    def botao(self) -> QPushButton:
        return self._botao
