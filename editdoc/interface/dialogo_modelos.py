"""Arquivo > Novo a partir de modelo (0.1.43): a lista dos modelos do EditDoc e dos .dotx da pasta
de modelos do usuario. O dialogo so' escolhe: quem abre e' o gerente de janelas."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QDialog, QDialogButtonBox, QLabel, QListWidget, QListWidgetItem,
                               QVBoxLayout, QWidget)

from editdoc import APP

#: Papel do item na lista (Qt.UserRole): ("embutido", id) ou ("arquivo", caminho).
_PAPEL = Qt.ItemDataRole.UserRole


class DialogoModelos(QDialog):
    def __init__(self, embutidos, do_usuario, pasta, pai: QWidget | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Novo a partir de modelo - {APP}")
        self.setAccessibleName("Novo a partir de modelo")
        self.lista = QListWidget()
        self.lista.setAccessibleName("Modelos")
        self._descricoes: dict[int, str] = {}
        self._cabecalho("Modelos do EditDoc")
        for d in embutidos:
            self._item(d.nome, ("embutido", d.id), d.texto)
        self._cabecalho("Seus modelos")
        for m in do_usuario:
            self._item(m.nome, ("arquivo", m.caminho), f"Modelo .dotx de {m.caminho.parent}")
        if not do_usuario:
            vazio = QListWidgetItem("(nenhum modelo na sua pasta)")
            vazio.setFlags(Qt.ItemFlag.NoItemFlags)
            self.lista.addItem(vazio)
        self.descricao = QLabel("")
        self.descricao.setWordWrap(True)
        self.descricao.setAccessibleName("Descrição do modelo")
        dica = QLabel(f"Pasta dos seus modelos: {pasta}\n"
                      "Troque a pasta em Arquivo > Opções. Salvar como modelo grava lá.")
        dica.setWordWrap(True)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                  | QDialogButtonBox.StandardButton.Cancel)
        self.botoes = botoes
        botoes.button(QDialogButtonBox.StandardButton.Ok).setText("Criar")
        botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        self.lista.currentItemChanged.connect(self._mudou)
        self.lista.itemDoubleClicked.connect(lambda _i: self.accept())
        vertical = QVBoxLayout(self)
        vertical.addWidget(self.lista)
        vertical.addWidget(self.descricao)
        vertical.addWidget(dica)
        vertical.addWidget(botoes)
        self.resize(480, 420)
        for i in range(self.lista.count()):
            if self.lista.item(i).data(_PAPEL) is not None:
                self.lista.setCurrentRow(i)
                break
        self._mudou(self.lista.currentItem())

    def _cabecalho(self, texto: str) -> None:
        item = QListWidgetItem(texto)
        item.setFlags(Qt.ItemFlag.NoItemFlags)
        fonte = item.font()
        fonte.setBold(True)
        item.setFont(fonte)
        self.lista.addItem(item)

    def _item(self, nome: str, valor: tuple, descricao: str) -> None:
        item = QListWidgetItem(nome)
        item.setData(_PAPEL, valor)
        item.setToolTip(descricao)
        self.lista.addItem(item)
        self._descricoes[self.lista.row(item)] = descricao

    def _mudou(self, item) -> None:
        self.descricao.setText(self._descricoes.get(self.lista.row(item), "") if item else "")
        self.botoes.button(QDialogButtonBox.StandardButton.Ok).setEnabled(
            item is not None and item.data(_PAPEL) is not None)

    def escolha(self) -> tuple | None:
        item = self.lista.currentItem()
        valor = item.data(_PAPEL) if item is not None else None
        return valor
