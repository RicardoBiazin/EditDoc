"""Dialogo "Texto alternativo" (0.1.45): a descricao que o leitor de tela le no lugar da imagem,
da forma, da caixa de texto ou da tabela, como o painel do Word.

Imagem, forma e caixa: um campo de descricao e a caixa "Marcar como decorativa" (o objeto e'
enfeite: o leitor de tela o pula; a descricao fica vazia). Tabela: titulo e descricao, sem a
caixa de decorativa (o Word tambem nao a oferece para tabela).
"""

from __future__ import annotations

from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout, QLabel,
                               QLineEdit, QPlainTextEdit, QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.formato_docx.texto_alternativo import TEXTO_MAXIMO

DICA = ("Descreva o que a imagem mostra, em uma ou duas frases, para quem não a enxerga. "
        "Não comece com “imagem de”.")
DICA_TABELA = ("O título resume a tabela; a descrição diz o que ela contém e como ler. "
               "O leitor de tela lê os dois.")


class DialogoTextoAlternativo(QDialog):
    def __init__(self, pai: QWidget | None, alvo) -> None:
        super().__init__(pai)
        self.alvo = alvo
        self.setWindowTitle(f"Texto alternativo - {APP}")
        self.setAccessibleName(f"Texto alternativo: {alvo.rotulo}")
        raiz = QVBoxLayout(self)
        dica = QLabel(DICA_TABELA if alvo.tipo == "tabela" else DICA)
        dica.setWordWrap(True)
        raiz.addWidget(dica)
        grade = QFormLayout()
        self.titulo = QLineEdit(alvo.titulo)
        self.titulo.setMaxLength(TEXTO_MAXIMO)
        self.titulo.setAccessibleName("Título da tabela")
        if alvo.tipo == "tabela":
            grade.addRow("Título:", self.titulo)
        self.descricao = QPlainTextEdit(alvo.descricao)
        self.descricao.setAccessibleName(f"Descrição de {alvo.rotulo.lower()}")
        self.descricao.setTabChangesFocus(True)
        self.descricao.setMinimumHeight(90)
        grade.addRow("Descrição:", self.descricao)
        raiz.addLayout(grade)
        self.decorativa = QCheckBox("Marcar como decorativa")
        self.decorativa.setAccessibleDescription(
            "Enfeite sem informação: o leitor de tela o ignora. O texto alternativo fica vazio.")
        self.decorativa.setChecked(alvo.decorativa)
        self.decorativa.toggled.connect(self._alternar_decorativa)
        if alvo.aceita_decorativa:
            raiz.addWidget(self.decorativa)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                  | QDialogButtonBox.StandardButton.Cancel)
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        raiz.addWidget(botoes)
        self._alternar_decorativa(self.decorativa.isChecked())
        self.descricao.textChanged.connect(self._limitar)

    def _alternar_decorativa(self, ligada: bool) -> None:
        self.descricao.setEnabled(not ligada)

    def _limitar(self) -> None:
        texto = self.descricao.toPlainText()
        if len(texto) > TEXTO_MAXIMO:
            cursor = self.descricao.textCursor()
            self.descricao.setPlainText(texto[:TEXTO_MAXIMO])
            self.descricao.setTextCursor(cursor)

    def escolha(self) -> dict:
        decorativa = self.alvo.aceita_decorativa and self.decorativa.isChecked()
        return {"descricao": "" if decorativa else self.descricao.toPlainText().strip(),
                "decorativa": decorativa,
                "titulo": self.titulo.text().strip() if self.alvo.tipo == "tabela" else ""}


def pedir(pai: QWidget | None, alvo) -> dict | None:
    """Abre o dialogo. None se cancelar; senao {"descricao", "decorativa", "titulo"}."""
    dialogo = DialogoTextoAlternativo(pai, alvo)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()
