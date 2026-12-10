"""Dialogo "Formatar forma" (0.1.45): preenchimento, contorno, rotacao, texto alternativo e ordem.

Vale para a forma e a caixa de texto selecionadas (o `formato_docx/formas.Formato` diz o que ha'
hoje). O dialogo so' pergunta: devolve so' o que o usuario mudou (as chaves de
`formas.aplicar`, mais "ordem": "frente" ou "tras"), para o XML mudar so' no que foi tocado (uma
forma de cor de tema continua com a cor de tema se a cor nao for mexida). Quem aplica e'
`PainelDocumento.aplicar_formato_da_forma`, num passo de desfazer. A posicao, o tamanho e a quebra
de texto continuam no dialogo "Posicao e tamanho".

A cor e' RRGGBB. O contorno de linha reta tem tambem as pontas (inicio e fim); a transparencia
e' a do preenchimento (a de `a:alpha`).
"""

from __future__ import annotations

from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QCheckBox, QColorDialog, QComboBox, QDialog, QDialogButtonBox,
                               QDoubleSpinBox, QFormLayout, QGroupBox, QHBoxLayout, QPlainTextEdit,
                               QPushButton, QSpinBox, QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.formato_docx.formas import ESPESSURA_MAXIMA_EMU, ESTILOS_DE_LINHA, PONTAS, Formato

_PT = 12700.0
ORDENS = (("", "Sem alteração"), ("frente", "Trazer para a frente"), ("tras", "Enviar para trás"))


class BotaoDeCor(QPushButton):
    """Mostra a cor (RRGGBB) e abre o seletor de cor do sistema ao clicar."""

    def __init__(self, cor: str, nome: str) -> None:
        super().__init__()
        self.cor = cor
        self.setAccessibleName(nome)
        self.clicked.connect(self.escolher)
        self._atualizar()

    def definir(self, cor: str) -> None:
        self.cor = cor
        self._atualizar()

    def escolher(self) -> None:
        escolhida = QColorDialog.getColor(QColor("#" + self.cor), self, "Cor")
        if escolhida.isValid():
            self.definir(escolhida.name()[1:].upper())

    def _atualizar(self) -> None:
        claro = QColor("#" + self.cor).lightness() > 140
        self.setText("#" + self.cor)
        self.setStyleSheet(f"background-color: #{self.cor}; color: {'black' if claro else 'white'};")


class DialogoForma(QDialog):
    """O dialogo. `formato`: o `formas.Formato` da forma selecionada."""

    def __init__(self, pai: QWidget | None, formato: Formato) -> None:
        super().__init__(pai)
        self.formato = formato
        self.setWindowTitle(f"Formatar forma - {APP}")
        self.setAccessibleName("Formatar forma")
        vertical = QVBoxLayout(self)

        if not formato.eh_linha:
            grupo = QGroupBox("Preenchimento")
            form = QFormLayout(grupo)
            self.sem_preenchimento = QCheckBox("Sem preenchimento")
            self.sem_preenchimento.setChecked(formato.preenchimento is None)
            self.cor_preenchimento = BotaoDeCor(formato.preenchimento or "FFFFFF",
                                                "Cor do preenchimento")
            self.transparencia = QSpinBox()
            self.transparencia.setRange(0, 100)
            self.transparencia.setSuffix(" %")
            self.transparencia.setValue(formato.transparencia)
            self.transparencia.setAccessibleName("Transparência do preenchimento")
            form.addRow(self.sem_preenchimento)
            form.addRow("Cor:", self.cor_preenchimento)
            form.addRow("Transparência:", self.transparencia)
            self.sem_preenchimento.toggled.connect(self._preenchimento_alterado)
            self._preenchimento_alterado()
            vertical.addWidget(grupo)
        else:
            self.sem_preenchimento = self.cor_preenchimento = self.transparencia = None

        grupo = QGroupBox("Contorno")
        form = QFormLayout(grupo)
        self.sem_contorno = QCheckBox("Sem contorno")
        self.sem_contorno.setChecked(formato.contorno is None)
        self.cor_contorno = BotaoDeCor(formato.contorno or "000000", "Cor do contorno")
        self.espessura = QDoubleSpinBox()
        self.espessura.setRange(0.0, ESPESSURA_MAXIMA_EMU / _PT)
        self.espessura.setDecimals(2)
        self.espessura.setSingleStep(0.25)
        self.espessura.setSuffix(" pt")
        self.espessura.setValue(round(formato.espessura_emu / _PT, 2))
        self.espessura.setAccessibleName("Espessura do contorno")
        self.estilo = QComboBox()
        self.estilo.setAccessibleName("Estilo do contorno")
        for valor, rotulo in ESTILOS_DE_LINHA:
            self.estilo.addItem(rotulo, valor)
        if self.estilo.findData(formato.estilo) < 0:
            self.estilo.addItem(formato.estilo, formato.estilo)
        self.estilo.setCurrentIndex(self.estilo.findData(formato.estilo))
        form.addRow(self.sem_contorno)
        form.addRow("Cor:", self.cor_contorno)
        form.addRow("Espessura:", self.espessura)
        form.addRow("Estilo:", self.estilo)
        if formato.eh_linha:
            self.seta_ini = self._combo_de_ponta(formato.seta_ini, "Início da linha")
            self.seta_fim = self._combo_de_ponta(formato.seta_fim, "Fim da linha")
            form.addRow("Início:", self.seta_ini)
            form.addRow("Fim:", self.seta_fim)
        else:
            self.seta_ini = self.seta_fim = None
        self.sem_contorno.toggled.connect(self._contorno_alterado)
        self._contorno_alterado()
        vertical.addWidget(grupo)

        grupo = QGroupBox("Rotação")
        form = QFormLayout(grupo)
        self.rotacao = QDoubleSpinBox()
        self.rotacao.setRange(0.0, 359.99)
        self.rotacao.setDecimals(2)
        self.rotacao.setSuffix("°")
        self.rotacao.setWrapping(True)
        self.rotacao.setValue(round(formato.rotacao, 2) % 360.0)
        self.rotacao.setAccessibleName("Rotação em graus")
        linha = QHBoxLayout()
        linha.addWidget(self.rotacao)
        for rotulo, passo in (("Girar 90° à esquerda", -90.0), ("Girar 90° à direita", 90.0)):
            botao = QPushButton(rotulo)
            botao.clicked.connect(lambda _c=False, p=passo: self._girar(p))
            linha.addWidget(botao)
        form.addRow("Ângulo:", linha)
        self.espelho_h = QCheckBox("Espelhar na horizontal")
        self.espelho_h.setChecked(formato.espelho_h)
        self.espelho_v = QCheckBox("Espelhar na vertical")
        self.espelho_v.setChecked(formato.espelho_v)
        form.addRow(self.espelho_h)
        form.addRow(self.espelho_v)
        vertical.addWidget(grupo)

        grupo = QGroupBox("Texto alternativo")
        form = QFormLayout(grupo)
        self.descr = QPlainTextEdit(formato.descr)
        self.descr.setAccessibleName("Texto alternativo (descrição para leitores de tela)")
        self.descr.setFixedHeight(54)
        form.addRow("Descrição:", self.descr)
        vertical.addWidget(grupo)

        grupo = QGroupBox("Ordem")
        form = QFormLayout(grupo)
        self.ordem = QComboBox()
        self.ordem.setAccessibleName("Ordem de empilhamento")
        for valor, rotulo in ORDENS:
            self.ordem.addItem(rotulo, valor)
        self.ordem.setEnabled(formato.z is not None)
        form.addRow("Posição entre os objetos:", self.ordem)
        vertical.addWidget(grupo)

        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                                  | QDialogButtonBox.StandardButton.Cancel)
        botoes.button(QDialogButtonBox.StandardButton.Ok).setText("OK")
        botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
        botoes.accepted.connect(self.accept)
        botoes.rejected.connect(self.reject)
        vertical.addWidget(botoes)
        self._iniciais = self._valores()

    @staticmethod
    def _combo_de_ponta(atual: str, nome: str) -> QComboBox:
        combo = QComboBox()
        combo.setAccessibleName(nome)
        for valor, rotulo in PONTAS:
            combo.addItem(rotulo, valor)
        if combo.findData(atual) < 0:
            combo.addItem(atual, atual)
        combo.setCurrentIndex(combo.findData(atual))
        return combo

    def _preenchimento_alterado(self) -> None:
        livre = not self.sem_preenchimento.isChecked()
        self.cor_preenchimento.setEnabled(livre)
        self.transparencia.setEnabled(livre)

    def _contorno_alterado(self) -> None:
        livre = not self.sem_contorno.isChecked()
        for campo in (self.cor_contorno, self.espessura, self.estilo, self.seta_ini, self.seta_fim):
            if campo is not None:
                campo.setEnabled(livre)

    def _girar(self, passo: float) -> None:
        self.rotacao.setValue((self.rotacao.value() + passo) % 360.0)

    def _valores(self) -> dict:
        v = {
            "sem_contorno": self.sem_contorno.isChecked(), "contorno": self.cor_contorno.cor,
            "espessura": round(self.espessura.value() * _PT), "estilo": self.estilo.currentData(),
            "rotacao": round(self.rotacao.value(), 2) % 360.0,
            "espelho_h": self.espelho_h.isChecked(), "espelho_v": self.espelho_v.isChecked(),
            "descr": self.descr.toPlainText().strip(), "ordem": self.ordem.currentData()}
        if self.sem_preenchimento is not None:
            v.update({"sem_preenchimento": self.sem_preenchimento.isChecked(),
                      "preenchimento": self.cor_preenchimento.cor,
                      "transparencia": self.transparencia.value()})
        if self.seta_ini is not None:
            v.update({"seta_ini": self.seta_ini.currentData(),
                      "seta_fim": self.seta_fim.currentData()})
        return v

    def escolha(self) -> dict:
        """So' o que mudou (as chaves de `formas.aplicar`, mais "ordem")."""
        ini, ago = self._iniciais, self._valores()
        f = self.formato
        saida: dict = {}
        if self.sem_preenchimento is not None:
            if ago["sem_preenchimento"] != ini["sem_preenchimento"] and ago["sem_preenchimento"]:
                saida["preenchimento"] = "nenhum"
            elif not ago["sem_preenchimento"]:
                if ago["preenchimento"] != ini["preenchimento"] or ini["sem_preenchimento"]:
                    saida["preenchimento"] = ago["preenchimento"]
                if ago["transparencia"] != ini["transparencia"]:
                    saida["transparencia"] = ago["transparencia"]
        if ago["sem_contorno"]:
            if not ini["sem_contorno"]:
                saida["contorno"] = "nenhum"
        else:
            if ago["contorno"] != ini["contorno"] or ini["sem_contorno"]:
                saida["contorno"] = ago["contorno"]
            if ago["espessura"] != ini["espessura"] or (ini["sem_contorno"] and f.contorno is None):
                saida["espessura"] = ago["espessura"]
            if ago["estilo"] != ini["estilo"]:
                saida["estilo"] = ago["estilo"]
            for chave in ("seta_ini", "seta_fim"):
                if chave in ago and ago[chave] != ini[chave]:
                    saida[chave] = ago[chave]
        if ago["rotacao"] != ini["rotacao"]:
            saida["rotacao"] = ago["rotacao"]
        for chave in ("espelho_h", "espelho_v"):
            if ago[chave] != ini[chave]:
                saida[chave] = ago[chave]
        if ago["descr"] != ini["descr"]:
            saida["descr"] = ago["descr"]
        if ago["ordem"]:
            saida["ordem"] = ago["ordem"]
        return saida


def pedir(pai: QWidget | None, formato: Formato) -> dict | None:
    """Abre o dialogo. None se cancelar; {} se nada mudou."""
    dialogo = DialogoForma(pai, formato)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()
