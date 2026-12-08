"""Definir novo formato de numero e Ajustar recuos da lista (0.1.41), como o Word.

Edita, para cada nivel (1 a 9) da lista do item do cursor: o formato do numero (1, a, A, i, I,
01, marcador, nenhum), o texto do numero ("%1.%2)": %n e' o numero do nivel n), o "iniciar em", o
alinhamento do numero, a posicao do numero, o recuo do texto, o que vem depois do numero
(tabulacao, espaco ou nada) e a fonte, o negrito e a cor do numero.

A mudanca vale para a lista inteira. O dialogo guarda uma copia de trabalho dos 9 niveis: trocar
o nivel no combo guarda o que foi digitado e mostra o outro, e "Aplicar" devolve so' os niveis
que ficaram diferentes (`escolha`: ilvl -> `Nivel`). Quem aplica e' `edicao/listas.py`, num passo
de desfazer. Valor que o usuario nao mexeu volta como veio (o texto com o simbolo da fonte
Symbol, os recuos em twips): os campos em cm arredondam, e o arredondamento nao vira mudanca.
"""

from __future__ import annotations

from dataclasses import replace

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFontDatabase
from PySide6.QtWidgets import (QCheckBox, QColorDialog, QComboBox, QDialog, QDialogButtonBox,
                               QDoubleSpinBox, QFormLayout, QHBoxLayout, QLabel, QLineEdit,
                               QPushButton, QSpinBox, QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.modelo.numeracao import (FONTE_MAXIMA, LIMITES, NIVEIS, Nivel, montar_texto,
                                      texto_visivel)
from editdoc.modelo.pagina import TWIPS_POR_CM

#: Formatos que o dialogo oferece: (w:numFmt, rotulo). O formato do arquivo que nao esta' aqui
#: (ordinal, japones...) entra como "Mantido do arquivo" e so' sai se o usuario o trocar.
FORMATOS = (("decimal", "1, 2, 3"), ("lowerLetter", "a, b, c"), ("upperLetter", "A, B, C"),
            ("lowerRoman", "i, ii, iii"), ("upperRoman", "I, II, III"),
            ("decimalZero", "01, 02, 03"), ("bullet", "Marcador"), ("none", "Nenhum"))
ALINHAMENTOS = (("left", "Esquerda"), ("center", "Centralizado"), ("right", "Direita"))
SUFIXOS = (("tab", "Tabulação"), ("space", "Espaço"), ("nothing", "Nada"))
SEM_FONTE = "(a mesma do texto)"
MARCADOR_PADRAO = "•"
#: Posicao e recuo em cm: do mesmo tamanho dos limites do dialogo de paragrafo.
CM_MINIMO, CM_MAXIMO = -20.0, 80.0
INICIO_MAXIMO = 32767


def _cm(twips: int | float | None) -> float:
    return round((twips or 0) / TWIPS_POR_CM, 2)


class DialogoLista(QDialog):
    """`niveis`: os 9 niveis efetivos (None onde a lista nao tem o nivel)."""

    def __init__(self, pai, niveis: tuple, ilvl: int = 0, foco: str = "formato") -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Definir novo formato de número - {APP}")
        self._tinha = [n is not None for n in niveis]
        self._originais: list[Nivel] = [n if n is not None else _padrao(k)
                                        for k, n in enumerate(niveis)]
        self._trabalho: list[Nivel] = list(self._originais)
        self._atual = -1
        self._cor: str | None = None
        self._carregando = False
        self._textos_vistos: dict[int, str] = {}  # texto na tela de cada nivel visitado

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.nivel = QComboBox()
        self.nivel.setAccessibleName("Nível da lista")
        for k in range(NIVEIS):
            self.nivel.addItem(f"Nível {k + 1}", k)
        form.addRow("&Nível:", self.nivel)
        self.formato = QComboBox()
        self.formato.setAccessibleName("Formato do número")
        for chave, texto in FORMATOS:
            self.formato.addItem(texto, chave)
        form.addRow("&Formato do número:", self.formato)
        self.texto = QLineEdit()
        self.texto.setMaxLength(LIMITES["lista_texto"])
        self.texto.setAccessibleName("Texto do número")
        self.texto.setAccessibleDescription(
            "Use %1 a %9 onde vai o número de cada nível. Exemplo: %1.%2)")
        form.addRow("&Texto do número:", self.texto)
        self.dica_texto = QLabel("Use %1 a %9 para o número de cada nível. Exemplo: %1.%2)")
        self.dica_texto.setWordWrap(True)
        self.dica_texto.setEnabled(False)
        form.addRow("", self.dica_texto)
        self.inicio = QSpinBox()
        self.inicio.setAccessibleName("Iniciar em")
        self.inicio.setRange(0, INICIO_MAXIMO)
        form.addRow("&Iniciar em:", self.inicio)
        self.alinhamento = QComboBox()
        self.alinhamento.setAccessibleName("Alinhamento do número")
        for chave, texto in ALINHAMENTOS:
            self.alinhamento.addItem(texto, chave)
        form.addRow("&Alinhamento do número:", self.alinhamento)
        self.posicao = _cm_spin("Posição do número, em centímetros")
        form.addRow("&Número alinhado em:", self.posicao)
        self.recuo = _cm_spin("Recuo do texto, em centímetros")
        form.addRow("&Recuo do texto em:", self.recuo)
        self.sufixo = QComboBox()
        self.sufixo.setAccessibleName("Depois do número")
        for chave, texto in SUFIXOS:
            self.sufixo.addItem(texto, chave)
        form.addRow("&Depois do número:", self.sufixo)
        self.fonte = QComboBox()
        self.fonte.setEditable(True)
        self.fonte.setAccessibleName("Fonte do número")
        self.fonte.addItem(SEM_FONTE, None)
        self.fonte.addItems(QFontDatabase.families())
        self.fonte.lineEdit().setMaxLength(FONTE_MAXIMA)
        form.addRow("F&onte do número:", self.fonte)
        self.negrito = QCheckBox("Negrito")
        self.negrito.setTristate(True)
        self.negrito.setAccessibleName("Negrito no número")
        self.negrito.setToolTip("Marcado: negrito. Vazio: sem negrito. Parcial: igual ao texto.")
        self.amostra_cor = QLabel()
        self.amostra_cor.setFixedSize(40, 18)
        self.amostra_cor.setAccessibleName("Cor do número")
        botao_cor = QPushButton("Cor...")
        botao_cor.setAccessibleName("Escolher a cor do número")
        botao_cor.clicked.connect(self._escolher_cor)
        automatica = QPushButton("Automática")
        automatica.setAccessibleName("Cor automática do número")
        automatica.clicked.connect(lambda: self.definir_cor(None))
        linha = QHBoxLayout()
        linha.addWidget(self.negrito)
        linha.addWidget(self.amostra_cor)
        linha.addWidget(botao_cor)
        linha.addWidget(automatica)
        linha.addStretch(1)
        corpo = QWidget()
        corpo.setLayout(linha)
        linha.setContentsMargins(0, 0, 0, 0)
        form.addRow("Estilo do número:", corpo)
        layout.addLayout(form)
        self.previa = QLabel()
        self.previa.setAccessibleName("Prévia do número")
        layout.addWidget(self.previa)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                                  QDialogButtonBox.StandardButton.Cancel)
        botoes.button(QDialogButtonBox.StandardButton.Ok).setText("Aplicar")
        botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        layout.addWidget(botoes)

        self.nivel.setCurrentIndex(max(0, min(NIVEIS - 1, ilvl)))
        self.nivel.currentIndexChanged.connect(self._trocar_nivel)
        self.formato.currentIndexChanged.connect(self._formato_mudou)
        for sinal in (self.texto.textChanged, self.inicio.valueChanged, self.alinhamento.currentIndexChanged,
                      self.sufixo.currentIndexChanged, self.fonte.currentTextChanged,
                      self.negrito.stateChanged, self.posicao.valueChanged, self.recuo.valueChanged):
            sinal.connect(self._atualizar_previa)
        self._trocar_nivel()
        if foco == "recuos":
            self.setWindowTitle(f"Ajustar recuos da lista - {APP}")
            self.posicao.setFocus()

    # -- mostrar e guardar um nivel --------------------------------------------------
    def nivel_atual(self) -> int:
        return self.nivel.currentData()

    def _trocar_nivel(self, *_args) -> None:
        if self._atual >= 0:
            self._guardar()
        self._atual = self.nivel_atual()
        self._mostrar(self._trabalho[self._atual])

    def _mostrar(self, n: Nivel) -> None:
        self._carregando = True
        try:
            i = self.formato.findData(n.formato)
            if i < 0:  # formato do arquivo que o dialogo nao oferece: fica como esta'
                self.formato.addItem(f"Mantido do arquivo ({n.formato})", n.formato)
                i = self.formato.count() - 1
            self.formato.setCurrentIndex(i)
            self.texto.setText(texto_visivel(n.texto or ""))
            self._textos_vistos[n.ilvl] = self.texto.text()
            self.inicio.setValue(max(0, min(INICIO_MAXIMO, n.inicio)))
            self.alinhamento.setCurrentIndex(max(0, self.alinhamento.findData(n.alinhamento)))
            esquerdo = n.recuo_esquerdo_tw or 0
            self.recuo.setValue(_cm(esquerdo))
            self.posicao.setValue(_cm(esquerdo + (n.recuo_primeira_linha_tw or 0)))
            self.sufixo.setCurrentIndex(max(0, self.sufixo.findData(n.sufixo)))
            simbolo = n.simbolo()
            self.fonte.setCurrentIndex(0)
            if simbolo.get("fonte"):
                self.fonte.setCurrentText(simbolo["fonte"])
            negrito = simbolo.get("negrito")
            self.negrito.setCheckState(Qt.CheckState.PartiallyChecked if negrito is None
                                       else Qt.CheckState.Checked if negrito
                                       else Qt.CheckState.Unchecked)
            self.definir_cor(simbolo.get("cor_hex"))
            self._mostrados = (self.recuo.value(), self.posicao.value())
        finally:
            self._carregando = False
        self._ajustar_campos()
        self._atualizar_previa()

    def _guardar(self) -> None:
        """Poe o que esta' nos campos na copia de trabalho do nivel que estava na tela."""
        k = self._atual
        antigo = self._trabalho[k]
        formato = self.formato.currentData()
        texto = self.texto.text()
        if texto == self._textos_vistos.get(k):
            texto = antigo.texto  # nao tocado: igual ao arquivo (com o simbolo da fonte Symbol)
        recuo, posicao = self.recuo.value(), self.posicao.value()
        esquerdo, primeira = antigo.recuo_esquerdo_tw, antigo.recuo_primeira_linha_tw
        if (recuo, posicao) != self._mostrados:
            esquerdo = round(recuo * TWIPS_POR_CM)
            primeira = round(posicao * TWIPS_POR_CM) - esquerdo
        simbolo = dict(antigo.simbolo())
        familia = self.fonte.currentText().strip()
        if not familia or familia == SEM_FONTE:
            simbolo.pop("fonte", None)
        else:
            simbolo["fonte"] = familia
        estado = self.negrito.checkState()
        if estado == Qt.CheckState.PartiallyChecked:
            simbolo.pop("negrito", None)
        else:
            simbolo["negrito"] = estado == Qt.CheckState.Checked
        if self._cor:
            simbolo["cor_hex"] = self._cor
        else:
            simbolo.pop("cor_hex", None)
        self._trabalho[k] = replace(
            antigo, formato=formato, texto=texto, inicio=self.inicio.value(),
            alinhamento=self.alinhamento.currentData(), sufixo=self.sufixo.currentData(),
            recuo_esquerdo_tw=esquerdo, recuo_primeira_linha_tw=primeira,
            caractere=tuple(sorted(simbolo.items())))

    def _formato_mudou(self, *_args) -> None:
        if not self._carregando:
            formato = self.formato.currentData()
            texto = self.texto.text()
            if formato == "bullet" and "%" in texto:
                self.texto.setText(MARCADOR_PADRAO)
            elif formato not in ("bullet", "none") and "%" not in texto:
                self.texto.setText(f"%{self.nivel_atual() + 1}.")
        self._ajustar_campos()
        self._atualizar_previa()

    def _ajustar_campos(self) -> None:
        """"Iniciar em" nao vale para marcador nem para "nenhum"."""
        numerado = self.formato.currentData() not in ("bullet", "none")
        self.inicio.setEnabled(numerado)
        self.dica_texto.setText(
            "Use %1 a %9 para o número de cada nível. Exemplo: %1.%2)" if numerado
            else "O marcador é o caractere do campo acima.")

    def _atualizar_previa(self, *_args) -> None:
        if self._carregando or self._atual < 0:
            return
        try:
            n = self._montar_nivel_atual()
        except (ValueError, TypeError):
            return
        niveis = list(self._trabalho)
        niveis[self._atual] = n
        itens = []
        for passo in range(3):
            valores = [m.inicio for m in niveis]
            valores[self._atual] = n.inicio + passo
            itens.append(montar_texto(n, valores, niveis) or "(sem número)")
        if n.formato == "bullet" and not n.texto:
            itens = ["(sem marcador)"]
        self.previa.setText("Prévia: " + "   ".join(texto_visivel(t) for t in itens))

    def _montar_nivel_atual(self) -> Nivel:
        guardado, antes = self._trabalho[self._atual], self._atual
        self._guardar()
        n = self._trabalho[antes]
        self._trabalho[antes] = guardado
        return n

    # -- cor ----------------------------------------------------------------------------
    def definir_cor(self, cor_hex: str | None) -> None:
        self._cor = cor_hex.upper() if cor_hex else None
        fundo = f"#{self._cor}" if self._cor else "transparent"
        self.amostra_cor.setStyleSheet(f"background: {fundo}; border: 1px solid palette(mid);")
        self.amostra_cor.setToolTip(f"#{self._cor}" if self._cor else "Automática")
        self._atualizar_previa()

    def _escolher_cor(self) -> None:
        cor = QColorDialog.getColor(QColor("#" + self._cor) if self._cor else QColor(0, 0, 0), self,
                                    "Cor do número")
        if cor.isValid():
            self.definir_cor(cor.name()[1:])

    # -- resultado ------------------------------------------------------------------------
    def escolha(self) -> dict[int, Nivel]:
        """ilvl -> Nivel dos niveis que ficaram diferentes do que a lista tinha."""
        self._guardar()
        saida = {}
        for k in range(NIVEIS):
            if self._trabalho[k] != self._originais[k]:
                saida[k] = self._trabalho[k]
        return saida


def _padrao(ilvl: int) -> Nivel:
    from editdoc.edicao.listas import nivel_padrao
    return nivel_padrao(ilvl)


def _cm_spin(nome: str) -> QDoubleSpinBox:
    campo = QDoubleSpinBox()
    campo.setRange(CM_MINIMO, CM_MAXIMO)
    campo.setDecimals(2)
    campo.setSingleStep(0.25)
    campo.setSuffix(" cm")
    campo.setAccessibleName(nome)
    return campo


def pedir(pai, dado: dict, foco: str = "formato") -> dict | None:
    """Abre o dialogo com a lista de `edicao.listas.definicao_no_cursor`. None se cancelar."""
    dialogo = DialogoLista(pai, dado["niveis"], dado["ilvl"], foco)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha() or None
    finally:
        dialogo.deleteLater()
