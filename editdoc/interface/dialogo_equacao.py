"""Inserir e editar equacao (0.1.49): o texto linear de um lado, a equacao pintada do outro.

O usuario escreve no formato linear (UnicodeMath e LaTeX simples: `a/b`, `\\frac{a}{b}`, `\\sqrt{x}`,
`x^2`, `x_i`, `\\sum_{i=1}^{n}`, `\\int_0^1`, letras gregas, `\\left( ... \\right)`, matrizes) e a
previa mostra, a cada tecla, a equacao como ela vai ficar no documento (a mesma composicao da tela,
do PDF e da impressao: `ponte_qt/equacoes.py`). Erro de escrita aparece embaixo, em frases, e o OK
fica desligado. Os botoes das abas escrevem o pedaco no cursor.

A equacao que o EditDoc nao regravaria sem perda (`omml.para_editar`) abre so' para leitura, com o
motivo e o que ela diz; nada muda no documento.

`pedir` e `mostrar` sao o que o painel chama; os testes trocam as duas.
"""

from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QTextCursor
from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QGridLayout, QHBoxLayout,
                               QLabel, QPlainTextEdit, QTabWidget, QToolButton, QVBoxLayout,
                               QWidget)

from editdoc.edicao import equacoes as ed_equacoes
from editdoc.formato_docx import omml
from editdoc.modelo import equacao as eq
from editdoc.modelo.documento import ObjetoOpaco

#: Tamanho do corpo da equacao na previa, em pontos.
PONTOS_DA_PREVIA = 20.0
#: Pixels de tela por unidade de layout (twip): 96 dpi / 1440.
_PX_POR_TWIP = 96.0 / 1440.0

#: (rotulo, texto, dica, posicao do cursor no texto inserido; None = no fim)
ESTRUTURAS = (
    ("a/b", "\\frac{}{}", "Fração", 6),
    ("√", "\\sqrt{}", "Raiz quadrada", 6),
    ("ⁿ√", "\\sqrt[]{}", "Raiz de índice n", 7),
    ("xⁿ", "^{}", "Sobrescrito (potência)", 2),
    ("xₙ", "_{}", "Subscrito (índice)", 2),
    ("∑", "\\sum_{i=1}^{n} ", "Somatório com limites", None),
    ("∫", "\\int_{a}^{b} ", "Integral com limites", None),
    ("∏", "\\prod_{i=1}^{n} ", "Produto com limites", None),
    ("lim", "\\lim_{x\\to 0} ", "Limite", None),
    ("( )", "\\left( \\right)", "Parênteses que acompanham a altura", 7),
    ("[ ]", "\\left[ \\right]", "Colchetes que acompanham a altura", 7),
    ("{ }", "\\left\\{ \\right\\}", "Chaves que acompanham a altura", 8),
    ("| |", "\\left| \\right|", "Módulo", 7),
    ("▦", "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", "Matriz 2 por 2", None),
    ("sen", "\\sin ", "Seno (e cos, tan, log, ln: escreva o nome)", None),
    ("â", "\\hat{}", "Acento circunflexo", 5),
    ("v⃗", "\\vec{}", "Vetor", 5),
    ("x̄", "\\bar{}", "Barra", 5),
)

GREGAS = tuple((c, c, nome, None) for c, nome in (
    ("α", "alfa"), ("β", "beta"), ("γ", "gama"), ("δ", "delta"), ("ε", "épsilon"),
    ("θ", "teta"), ("λ", "lambda"), ("μ", "mi"), ("π", "pi"), ("ρ", "rô"), ("σ", "sigma"),
    ("τ", "tau"), ("φ", "fi"), ("ω", "ômega"), ("Δ", "Delta"), ("Σ", "Sigma"), ("Φ", "Fi"),
    ("Ω", "Ômega"), ("Γ", "Gama"), ("Θ", "Teta"), ("Λ", "Lambda"), ("Π", "Pi")))

SIMBOLOS = tuple((c, c, nome, None) for c, nome in (
    ("±", "mais ou menos"), ("×", "vezes"), ("÷", "dividido"), ("·", "ponto"),
    ("≤", "menor ou igual"), ("≥", "maior ou igual"), ("≠", "diferente"), ("≈", "aproximado"),
    ("≡", "equivalente"), ("∞", "infinito"), ("→", "seta"), ("⇒", "implica"), ("⇔", "se e só se"),
    ("∂", "derivada parcial"), ("∇", "nabla"), ("∈", "pertence"), ("∉", "não pertence"),
    ("⊂", "contido"), ("∪", "união"), ("∩", "interseção"), ("∀", "para todo"),
    ("∃", "existe"), ("∅", "vazio"), ("°", "grau"), ("…", "reticências")))

AJUDA = ("Escreva como no Word ou em LaTeX: a/b, \\frac{a}{b}, \\sqrt{x}, x^2, x_i, "
         "\\sum_{i=1}^{n}, \\int_0^1, \\alpha, \\left( ... \\right), \\begin{pmatrix} a & b \\\\ c & d "
         "\\end{pmatrix}. Um espaço termina o comando.")


class PreviaEquacao(QWidget):
    """A equacao pintada com a composicao do documento."""

    def __init__(self, pai: QWidget | None = None) -> None:
        super().__init__(pai)
        self._equacao: eq.Equacao | None = None
        self._pronta = None
        self.setMinimumHeight(96)
        self.setAccessibleName("Prévia da equação")
        self.setAutoFillBackground(False)

    def definir(self, equacao: eq.Equacao | None) -> None:
        from editdoc.ponte_qt import equacoes
        self._equacao = equacao
        self._pronta = equacoes.compor(equacao, PONTOS_DA_PREVIA * 20.0) \
            if equacao is not None else None
        self.update()

    def composta(self) -> bool:
        return self._pronta is not None

    def paintEvent(self, _ev) -> None:  # noqa: N802
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(255, 255, 255))
        p.setPen(QColor(0xc8, 0xcd, 0xd3))
        p.drawRect(QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5))
        pr = self._pronta
        if pr is None:
            p.end()
            return
        cx = pr.cx
        largura = cx.l * _PX_POR_TWIP
        altura = (cx.a + cx.d) * _PX_POR_TWIP
        disp_l, disp_a = self.width() - 16.0, self.height() - 12.0
        escala = min(1.0, disp_l / largura if largura > 0 else 1.0,
                     disp_a / altura if altura > 0 else 1.0)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.translate(QPointF((self.width() - largura * escala) / 2.0,
                            (self.height() - altura * escala) / 2.0 + cx.a * _PX_POR_TWIP * escala))
        p.scale(_PX_POR_TWIP * escala, _PX_POR_TWIP * escala)
        cx.pintar(p, 0.0, 0.0, QColor(0, 0, 0))
        p.end()


def _aba(dialogo: "DialogoEquacao", itens, colunas: int) -> QWidget:
    pagina = QWidget()
    grade = QGridLayout(pagina)
    grade.setContentsMargins(4, 4, 4, 4)
    grade.setSpacing(2)
    for i, (rotulo, texto, dica, cursor) in enumerate(itens):
        botao = QToolButton(pagina)
        botao.setText(rotulo)
        botao.setToolTip(dica)
        botao.setAccessibleName(dica)
        botao.setAutoRaise(True)
        botao.setMinimumWidth(34)
        botao.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        botao.clicked.connect(lambda _c=False, t=texto, k=cursor: dialogo.escrever(t, k))
        grade.addWidget(botao, i // colunas, i % colunas)
    return pagina


class DialogoEquacao(QDialog):
    """O editor: texto linear, previa, em bloco ou na linha."""

    def __init__(self, pai: QWidget | None, texto: str = "", bloco: bool = False,
                 titulo: str = "Inserir equação", jc: str = "center") -> None:
        super().__init__(pai)
        self.jc = jc
        self.setWindowTitle(titulo)
        self.setAccessibleName(titulo)
        vertical = QVBoxLayout(self)
        abas = QTabWidget(self)
        abas.setAccessibleName("Estruturas e símbolos")
        abas.addTab(_aba(self, ESTRUTURAS, 9), "Estruturas")
        abas.addTab(_aba(self, GREGAS, 11), "Letras gregas")
        abas.addTab(_aba(self, SIMBOLOS, 13), "Símbolos")
        vertical.addWidget(abas)
        self.campo = QPlainTextEdit(self)
        self.campo.setAccessibleName("Equação em formato linear")
        self.campo.setPlaceholderText("Exemplo: x = (-b ± \\sqrt{b^2 - 4ac}) / 2a")
        self.campo.setTabChangesFocus(True)
        self.campo.setMaximumHeight(92)
        self.campo.setPlainText(texto)
        vertical.addWidget(self.campo)
        self.previa = PreviaEquacao(self)
        vertical.addWidget(self.previa, 1)
        self.erro = QLabel(self)
        self.erro.setWordWrap(True)
        self.erro.setAccessibleName("Erro na equação")
        self.erro.setStyleSheet("color: #b3261e;")
        self.erro.setMinimumHeight(self.erro.fontMetrics().height() * 2)
        vertical.addWidget(self.erro)
        linha = QHBoxLayout()
        self.em_bloco = QCheckBox("Em bloco (sozinha na linha, centralizada)", self)
        self.em_bloco.setChecked(bloco)
        self.em_bloco.setAccessibleName("Equação em bloco")
        linha.addWidget(self.em_bloco)
        linha.addStretch(1)
        vertical.addLayout(linha)
        ajuda = QLabel(AJUDA, self)
        ajuda.setWordWrap(True)
        ajuda.setAccessibleName("Como escrever")
        ajuda.setStyleSheet("color: #5f6b7a;")
        vertical.addWidget(ajuda)
        self.botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                       | QDialogButtonBox.StandardButton.Cancel, self)
        self.botoes.button(QDialogButtonBox.StandardButton.Ok).setText("OK")
        self.botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        self.botoes.accepted.connect(self._aceitar)
        self.botoes.rejected.connect(self.reject)
        vertical.addWidget(self.botoes)
        self.campo.textChanged.connect(self._atualizar)
        self.em_bloco.toggled.connect(lambda _b: self._atualizar())
        self.resize(640, 560)
        self._objeto: ObjetoOpaco | None = None
        self._atualizar()
        self.campo.setFocus()
        self.campo.moveCursor(QTextCursor.MoveOperation.End)

    # -- o que o dialogo sabe
    def texto(self) -> str:
        return " ".join(self.campo.toPlainText().split())

    def bloco(self) -> bool:
        return self.em_bloco.isChecked()

    def objeto(self) -> ObjetoOpaco | None:
        """O objeto da equacao escrita, ou None se o texto ainda nao vale."""
        return self._objeto

    def escrever(self, texto: str, cursor: int | None = None) -> None:
        """Escreve `texto` no cursor (substitui a selecao); `cursor`: onde o cursor fica dentro."""
        c = self.campo.textCursor()
        inicio = min(c.selectionStart(), c.selectionEnd())
        c.insertText(texto)
        if cursor is not None:
            c.setPosition(inicio + cursor)
        self.campo.setTextCursor(c)
        self.campo.setFocus()

    def _atualizar(self) -> None:
        texto = self.texto()
        objeto, erro = ed_equacoes.previa_do_texto(texto, self.bloco(), self.jc) if texto \
            else (None, None)
        self._objeto = objeto
        self.previa.definir(omml.da_tela(objeto) if objeto is not None else None)
        self.erro.setText(erro or "")
        self.botoes.button(QDialogButtonBox.StandardButton.Ok).setEnabled(objeto is not None)

    def _aceitar(self) -> None:
        if self._objeto is not None:
            self.accept()


class DialogoEquacaoSomenteLeitura(QDialog):
    """A equacao que nao se edita aqui: o motivo, a previa e o que ela diz."""

    def __init__(self, pai: QWidget | None, obj: ObjetoOpaco, motivo: str) -> None:
        super().__init__(pai)
        self.setWindowTitle("Equação")
        self.setAccessibleName("Equação (somente leitura)")
        vertical = QVBoxLayout(self)
        rotulo = QLabel(f"Esta equação não pode ser editada no EditDoc: {motivo}. Ela continua no "
                        "arquivo, sem nenhuma mudança; para alterá-la, use o Word.", self)
        rotulo.setWordWrap(True)
        rotulo.setAccessibleName("Motivo")
        vertical.addWidget(rotulo)
        self.previa = PreviaEquacao(self)
        self.previa.definir(omml.da_tela(obj))
        vertical.addWidget(self.previa, 1)
        self.texto = QPlainTextEdit(self)
        self.texto.setPlainText(omml.texto_do_objeto(obj))
        self.texto.setReadOnly(True)
        self.texto.setMaximumHeight(80)
        self.texto.setAccessibleName("Texto da equação (somente leitura)")
        vertical.addWidget(self.texto)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Close, self)
        botoes.button(QDialogButtonBox.StandardButton.Close).setText("Fechar")
        botoes.rejected.connect(self.reject)
        botoes.accepted.connect(self.accept)
        vertical.addWidget(botoes)
        self.resize(520, 360)


def pedir(pai, texto: str = "", bloco: bool = False, titulo: str = "Inserir equação",
          jc: str = "center") -> tuple[ObjetoOpaco, bool] | None:
    """Abre o dialogo. Devolve (objeto da equacao, em bloco) ou None se cancelou."""
    dialogo = DialogoEquacao(pai, texto, bloco, titulo, jc)
    if dialogo.exec() != QDialog.DialogCode.Accepted or dialogo.objeto() is None:
        return None
    return dialogo.objeto(), dialogo.bloco()


def mostrar(pai, obj: ObjetoOpaco, motivo: str) -> None:
    """A equacao que nao se edita, so' para ler."""
    DialogoEquacaoSomenteLeitura(pai, obj, motivo).exec()
