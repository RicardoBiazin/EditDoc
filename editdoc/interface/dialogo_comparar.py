"""Revisão > Comparar: o dialogo que pergunta o que comparar e o resumo do resultado.

Os dialogos so' perguntam e mostram; quem compara e' `interface/comparar_janela.py`. O documento
ABERTO na janela e' o revisado (o mais novo); o escolhido aqui e' o original (o mais antigo). A
caixa "Inverter" troca os papeis, e o texto do dialogo diz sempre qual e' qual.
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFileDialog, QGroupBox,
                               QHBoxLayout, QLabel, QLineEdit, QListWidget, QPushButton,
                               QVBoxLayout, QWidget)

from editdoc.modelo.comparar import AUTOR_PADRAO

FILTRO_DOCUMENTOS = "Documentos (*.docx *.odt);;Todos os arquivos (*)"


@dataclass(frozen=True)
class Pedido:
    """O que o usuario escolheu no dialogo."""
    caminho: str
    #: True: o documento aberto e' o ORIGINAL e o escolhido e' o revisado.
    aberto_e_original: bool = False
    ignorar_caixa: bool = False
    ignorar_espacos: bool = False
    autor: str = AUTOR_PADRAO


def _botoes(dialogo: QDialog, ok: str, cancelar: str = "Cancelar") -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                              QDialogButtonBox.StandardButton.Cancel)
    botoes.button(QDialogButtonBox.StandardButton.Ok).setText(ok)
    botoes.button(QDialogButtonBox.StandardButton.Cancel).setText(cancelar)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


class DialogoComparar(QDialog):
    """Escolher o outro documento, quem e' o original e as opcoes."""

    def __init__(self, pai: QWidget | None, nome_aberto: str) -> None:
        super().__init__(pai)
        self.setWindowTitle("Comparar Documentos")
        self.setMinimumWidth(520)
        self._nome_aberto = nome_aberto
        layout = QVBoxLayout(self)
        intro = QLabel("As diferenças entre os dois documentos aparecem como alterações "
                       "controladas, num documento novo. Nada é salvo e os dois documentos não "
                       "são alterados.")
        intro.setWordWrap(True)
        layout.addWidget(intro)

        grupo = QGroupBox("Documentos")
        caixa = QVBoxLayout(grupo)
        self.rotulo_outro = QLabel("&Documento original (o mais antigo):")
        caixa.addWidget(self.rotulo_outro)
        linha = QHBoxLayout()
        self.caminho = QLineEdit()
        self.caminho.setAccessibleName("Arquivo do outro documento")
        self.caminho.setPlaceholderText("Escolha um arquivo .docx ou .odt")
        self.rotulo_outro.setBuddy(self.caminho)
        linha.addWidget(self.caminho, 1)
        self.procurar = QPushButton("&Procurar...")
        self.procurar.setAccessibleName("Procurar o outro documento")
        self.procurar.clicked.connect(self._procurar)
        linha.addWidget(self.procurar)
        caixa.addLayout(linha)
        self.inverter = QCheckBox("&Inverter: o documento aberto é o original e o escolhido é "
                                  "o revisado")
        self.inverter.setAccessibleName("Inverter original e revisado")
        caixa.addWidget(self.inverter)
        self.explicacao = QLabel()
        self.explicacao.setWordWrap(True)
        self.explicacao.setAccessibleName("Quem é o original e quem é o revisado")
        caixa.addWidget(self.explicacao)
        layout.addWidget(grupo)

        opcoes = QGroupBox("Opções")
        o = QVBoxLayout(opcoes)
        self.ignorar_caixa = QCheckBox("Ignorar &maiúsculas e minúsculas")
        self.ignorar_caixa.setAccessibleName("Ignorar maiúsculas e minúsculas")
        self.ignorar_espacos = QCheckBox("Ignorar &espaços (repetidos, no começo e no fim)")
        self.ignorar_espacos.setAccessibleName("Ignorar espaços")
        o.addWidget(self.ignorar_caixa)
        o.addWidget(self.ignorar_espacos)
        linha_autor = QHBoxLayout()
        rotulo_autor = QLabel("&Autor das alterações:")
        self.autor = QLineEdit(AUTOR_PADRAO)
        self.autor.setMaxLength(255)
        self.autor.setAccessibleName("Autor das alterações")
        rotulo_autor.setBuddy(self.autor)
        linha_autor.addWidget(rotulo_autor)
        linha_autor.addWidget(self.autor, 1)
        o.addLayout(linha_autor)
        layout.addWidget(opcoes)

        nota = QLabel("A formatação não é comparada: cada texto mantém a formatação do "
                      "documento de onde vem. Cabeçalhos, rodapés e notas ficam como no "
                      "documento revisado.")
        nota.setWordWrap(True)
        layout.addWidget(nota)

        botoes = _botoes(self, "Comparar")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        layout.addWidget(botoes)
        self.caminho.textChanged.connect(self._atualizar)
        self.inverter.toggled.connect(self._atualizar)
        self._atualizar()

    def _procurar(self) -> None:
        escolhido, _filtro = QFileDialog.getOpenFileName(
            self, "Escolher o outro documento", "", FILTRO_DOCUMENTOS)
        if escolhido:
            self.caminho.setText(escolhido)

    def _atualizar(self, *_args) -> None:
        inverso = self.inverter.isChecked()
        self.rotulo_outro.setText("&Documento revisado (o mais novo):" if inverso
                                  else "&Documento original (o mais antigo):")
        escolhido = self.caminho.text().strip() or "(escolha um arquivo)"
        aberto = f"“{self._nome_aberto}” (o documento aberto)"
        original, revisado = (aberto, f"“{escolhido}”") if inverso else (f"“{escolhido}”", aberto)
        self.explicacao.setText(f"Original: {original}.\nRevisado: {revisado}.")
        self._ok.setEnabled(bool(self.caminho.text().strip()))

    def pedido(self) -> Pedido | None:
        caminho = self.caminho.text().strip()
        if not caminho:
            return None
        return Pedido(caminho, self.inverter.isChecked(), self.ignorar_caixa.isChecked(),
                      self.ignorar_espacos.isChecked(),
                      self.autor.text().strip() or AUTOR_PADRAO)


def pedir_comparar(pai: QWidget | None, nome_aberto: str) -> Pedido | None:
    dialogo = DialogoComparar(pai, nome_aberto)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.pedido()
    finally:
        dialogo.deleteLater()


class DialogoResumo(QDialog):
    """O resumo da comparacao: quantas insercoes, exclusoes e paragrafos alterados."""

    def __init__(self, pai: QWidget | None, linhas: list[str], original: str, revisado: str,
                 avisos: list[str] | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle("Resumo da Comparação")
        self.setMinimumWidth(420)
        layout = QVBoxLayout(self)
        quem = QLabel(f"Original: {original}\nRevisado: {revisado}")
        quem.setWordWrap(True)
        quem.setAccessibleName("Documentos comparados")
        layout.addWidget(quem)
        # Uma lista (e nao so' um rotulo): o teclado e o leitor de tela chegam a ela.
        self.resumo = QListWidget()
        self.resumo.setAccessibleName("Resumo da comparação")
        self.resumo.addItems(linhas)
        self.resumo.setMaximumHeight(24 * max(3, len(linhas)) + 8)
        layout.addWidget(self.resumo)
        if avisos:
            aviso = QLabel("\n".join(avisos))
            aviso.setWordWrap(True)
            aviso.setAccessibleName("Avisos da comparação")
            layout.addWidget(aviso)
        dica = QLabel("As diferenças estão no documento novo, na aba Revisão: use Aceitar, "
                      "Rejeitar e o Painel de revisões. Salve o resultado para não perdê-lo.")
        dica.setWordWrap(True)
        layout.addWidget(dica)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        botoes.button(QDialogButtonBox.StandardButton.Close).setText("Fechar")
        botoes.rejected.connect(self.reject)
        layout.addWidget(botoes)


def mostrar_resumo(pai: QWidget | None, linhas: list[str], original: str, revisado: str,
                   avisos: list[str] | None = None) -> None:
    dialogo = DialogoResumo(pai, linhas, original, revisado, avisos)
    try:
        dialogo.exec()
    finally:
        dialogo.deleteLater()
