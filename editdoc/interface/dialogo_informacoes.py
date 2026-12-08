"""Arquivo > Informacoes (0.1.43): as propriedades do documento.

Mostra titulo, assunto, autor, palavras-chave, comentarios, categoria e empresa (editaveis) e as
datas de criacao e de ultima modificacao, e quem modificou por ultimo (so' leitura: sao do
programa a cada gravacao). O dialogo devolve os valores; a janela grava so' o que mudou
(`JanelaPrincipal.informacoes`).
"""

from __future__ import annotations

import datetime as _dt

from PySide6.QtWidgets import (QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit,
                               QPlainTextEdit, QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.formato_docx.metadados import LIMITES, Propriedades


def formatar_data(iso: str | None) -> str:
    """"11/10/2026 12:00" no horario do computador; "-" sem data; o texto como veio se nao for ISO."""
    if not iso:
        return "—"
    try:
        data = _dt.datetime.fromisoformat(iso.replace("Z", "+00:00"))
    except ValueError:
        return iso
    if data.tzinfo is not None:
        data = data.astimezone()
    return data.strftime("%d/%m/%Y %H:%M")


class DialogoInformacoes(QDialog):
    def __init__(self, atual: Propriedades, pai: QWidget | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Informações do documento - {APP}")
        self.setAccessibleName("Informações do documento")
        self._campos: dict[str, QLineEdit] = {}
        grade = QFormLayout()
        for chave, rotulo in (("titulo", "&Título:"), ("assunto", "&Assunto:"),
                              ("autor", "A&utor:"), ("palavras_chave", "&Palavras-chave:")):
            campo = QLineEdit(getattr(atual, chave))
            campo.setMaxLength(LIMITES[chave])
            campo.setAccessibleName(rotulo.replace("&", "").rstrip(":"))
            self._campos[chave] = campo
            grade.addRow(rotulo, campo)
        self.comentarios = QPlainTextEdit(atual.comentarios)
        self.comentarios.setAccessibleName("Comentários")
        self.comentarios.setTabChangesFocus(True)
        self.comentarios.setFixedHeight(80)
        grade.addRow("&Comentários:", self.comentarios)
        for chave, rotulo in (("categoria", "Cate&goria:"), ("empresa", "&Empresa:")):
            campo = QLineEdit(getattr(atual, chave))
            campo.setMaxLength(LIMITES[chave])
            campo.setAccessibleName(rotulo.replace("&", "").rstrip(":"))
            self._campos[chave] = campo
            grade.addRow(rotulo, campo)
        for rotulo, valor in (("Criado em:", formatar_data(atual.criado_em)),
                              ("Última modificação:", formatar_data(atual.modificado_em)),
                              ("Modificado por:", atual.modificado_por or "—")):
            etiqueta = QLabel(valor)
            etiqueta.setAccessibleName(f"{rotulo.rstrip(':')}: {valor}")
            grade.addRow(rotulo, etiqueta)
        nota = QLabel("As datas são do programa: a última modificação muda a cada vez que o "
                      "documento é salvo.")
        nota.setWordWrap(True)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                  | QDialogButtonBox.StandardButton.Cancel)
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        self.botoes = botoes
        vertical = QVBoxLayout(self)
        vertical.addLayout(grade)
        vertical.addWidget(nota)
        vertical.addWidget(botoes)
        self.resize(520, self.sizeHint().height())

    def campo(self, chave: str) -> QLineEdit:
        return self._campos[chave]

    def valores(self) -> dict[str, str]:
        """Todos os campos editaveis, como estao na tela."""
        saida = {chave: campo.text() for chave, campo in self._campos.items()}
        saida["comentarios"] = self.comentarios.toPlainText()
        return saida
