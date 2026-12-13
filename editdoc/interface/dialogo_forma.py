"""Dialogo "Formatar forma" (0.1.45): preenchimento (liso ou gradiente), contorno, sombra, texto
(alinhamento vertical e margens internas), rotacao, texto alternativo e ordem.

Vale para a forma e a caixa de texto selecionadas (o `formato_docx/formas.Formato` diz o que ha'
hoje). O dialogo so' pergunta: devolve so' o que o usuario mudou (as chaves de
`formas.aplicar`, mais "ordem": "frente" ou "tras"), para o XML mudar so' no que foi tocado (uma
forma de cor de tema continua com a cor de tema se a cor nao for mexida). Quem aplica e'
`PainelDocumento.aplicar_formato_da_forma`, num passo de desfazer. A posicao, o tamanho e a quebra
de texto continuam no dialogo "Posicao e tamanho".

Formas 2: o gradiente e' linear de duas cores (cor inicial, cor final, angulo); a sombra e' externa
(cor, transparencia, desfoque, distancia, direcao). Margens internas em pontos.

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
ANCORAS = (("t", "Em cima"), ("ctr", "No meio"), ("b", "Embaixo"))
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
            self.gradiente = QCheckBox("Gradiente de duas cores")
            g = formato.gradiente
            self.gradiente.setChecked(g is not None)
            self.cor_gradiente_ini = BotaoDeCor(g[0] if g else (formato.preenchimento or "FFFFFF"),
                                                "Cor inicial do gradiente")
            self.cor_gradiente_fim = BotaoDeCor(g[1] if g else "FFFFFF", "Cor final do gradiente")
            self.angulo_gradiente = QDoubleSpinBox()
            self.angulo_gradiente.setRange(0.0, 359.99)
            self.angulo_gradiente.setDecimals(2)
            self.angulo_gradiente.setSuffix("°")
            self.angulo_gradiente.setWrapping(True)
            self.angulo_gradiente.setValue(round(g[2], 2) % 360.0 if g else 90.0)
            self.angulo_gradiente.setAccessibleName("Ângulo do gradiente")
            form.addRow(self.sem_preenchimento)
            form.addRow("Cor:", self.cor_preenchimento)
            form.addRow("Transparência:", self.transparencia)
            form.addRow(self.gradiente)
            form.addRow("Cor final:", self.cor_gradiente_fim)
            form.addRow("Ângulo:", self.angulo_gradiente)
            self.sem_preenchimento.toggled.connect(self._preenchimento_alterado)
            self.gradiente.toggled.connect(self._preenchimento_alterado)
            self._preenchimento_alterado()
            vertical.addWidget(grupo)
        else:
            self.sem_preenchimento = self.cor_preenchimento = self.transparencia = None
            self.gradiente = None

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

        grupo = QGroupBox("Sombra")
        form = QFormLayout(grupo)
        sb = formato.sombra
        self.com_sombra = QCheckBox("Sombra externa")
        self.com_sombra.setChecked(sb is not None)
        self.cor_sombra = BotaoDeCor(sb[0] if sb else "000000", "Cor da sombra")
        self.transparencia_sombra = QSpinBox()
        self.transparencia_sombra.setRange(0, 100)
        self.transparencia_sombra.setSuffix(" %")
        self.transparencia_sombra.setValue(sb[1] if sb else 60)
        self.transparencia_sombra.setAccessibleName("Transparência da sombra")
        self.desfoque_sombra = self._pontos(sb[2] if sb else 50800, "Desfoque da sombra", 100.0)
        self.distancia_sombra = self._pontos(sb[3] if sb else 38100, "Distância da sombra", 200.0)
        self.direcao_sombra = QDoubleSpinBox()
        self.direcao_sombra.setRange(0.0, 359.99)
        self.direcao_sombra.setDecimals(2)
        self.direcao_sombra.setSuffix("°")
        self.direcao_sombra.setWrapping(True)
        self.direcao_sombra.setValue(round(sb[4], 2) % 360.0 if sb else 45.0)
        self.direcao_sombra.setAccessibleName("Direção da sombra")
        form.addRow(self.com_sombra)
        form.addRow("Cor:", self.cor_sombra)
        form.addRow("Transparência:", self.transparencia_sombra)
        form.addRow("Desfoque:", self.desfoque_sombra)
        form.addRow("Distância:", self.distancia_sombra)
        form.addRow("Direção:", self.direcao_sombra)
        self.com_sombra.toggled.connect(self._sombra_alterada)
        self._sombra_alterada()
        self._grupo_sombra = grupo  # a linha nao tem sombra na tela: o grupo fica fora do dialogo
        if not formato.eh_linha:
            vertical.addWidget(grupo)

        if not formato.eh_linha:
            grupo = QGroupBox("Texto na forma")
            form = QFormLayout(grupo)
            self.ancora = QComboBox()
            self.ancora.setAccessibleName("Alinhamento vertical do texto")
            for valor, rotulo in ANCORAS:
                self.ancora.addItem(rotulo, valor)
            if self.ancora.findData(formato.ancora) < 0:
                self.ancora.addItem(formato.ancora, formato.ancora)
            self.ancora.setCurrentIndex(self.ancora.findData(formato.ancora))
            form.addRow("Alinhamento vertical:", self.ancora)
            self.margens = []
            for nome, valor in zip(("esquerda", "superior", "direita", "inferior"), formato.margens):
                campo = self._pontos(valor, f"Margem interna {nome}", 720.0)
                self.margens.append(campo)
                form.addRow(f"Margem {nome}:", campo)
            vertical.addWidget(grupo)
        else:
            self.ancora = None
            self.margens = []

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

    @staticmethod
    def _pontos(emu: int, nome: str, maximo: float) -> QDoubleSpinBox:
        campo = QDoubleSpinBox()
        campo.setRange(0.0, maximo)
        campo.setDecimals(1)
        campo.setSuffix(" pt")
        campo.setValue(round(emu / _PT, 1))
        campo.setAccessibleName(nome)
        return campo

    def _preenchimento_alterado(self) -> None:
        livre = not self.sem_preenchimento.isChecked()
        self.cor_preenchimento.setEnabled(livre)
        self.transparencia.setEnabled(livre)
        self.gradiente.setEnabled(livre)
        for campo in (self.cor_gradiente_fim, self.angulo_gradiente):
            campo.setEnabled(livre and self.gradiente.isChecked())

    def _sombra_alterada(self) -> None:
        livre = self.com_sombra.isChecked()
        for campo in (self.cor_sombra, self.transparencia_sombra, self.desfoque_sombra,
                      self.distancia_sombra, self.direcao_sombra):
            campo.setEnabled(livre)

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
            "descr": self.descr.toPlainText().strip(), "ordem": self.ordem.currentData(),
            "sombra": self.com_sombra.isChecked(), "cor_sombra": self.cor_sombra.cor,
            "transparencia_sombra": self.transparencia_sombra.value(),
            "desfoque_sombra": self.desfoque_sombra.value(),
            "distancia_sombra": self.distancia_sombra.value(),
            "direcao_sombra": round(self.direcao_sombra.value(), 2) % 360.0}
        if self.ancora is not None:
            v.update({"ancora": self.ancora.currentData(),
                      "margens": tuple(c.value() for c in self.margens)})
        if self.sem_preenchimento is not None:
            v.update({"sem_preenchimento": self.sem_preenchimento.isChecked(),
                      "preenchimento": self.cor_preenchimento.cor,
                      "transparencia": self.transparencia.value(),
                      "gradiente": self.gradiente.isChecked(),
                      "cor_final": self.cor_gradiente_fim.cor,
                      "angulo_gradiente": round(self.angulo_gradiente.value(), 2) % 360.0})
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
                if ago["gradiente"]:
                    if (not ini["gradiente"] or ini["sem_preenchimento"]
                            or ago["preenchimento"] != ini["preenchimento"]
                            or ago["cor_final"] != ini["cor_final"]
                            or ago["angulo_gradiente"] != ini["angulo_gradiente"]):
                        saida["gradiente"] = (ago["preenchimento"], ago["cor_final"],
                                              ago["angulo_gradiente"])
                    if ago["transparencia"] != ini["transparencia"]:
                        saida["transparencia"] = ago["transparencia"]
                else:
                    if ago["preenchimento"] != ini["preenchimento"] or ini["sem_preenchimento"] \
                            or ini["gradiente"]:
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
        if not ago["sombra"]:
            if ini["sombra"]:
                saida["sombra"] = "nenhuma"
        else:
            nomes = (("cor", "cor_sombra"), ("transparencia", "transparencia_sombra"),
                     ("desfoque", "desfoque_sombra"), ("distancia", "distancia_sombra"),
                     ("direcao", "direcao_sombra"))
            mudou = {k: ago[c] for k, c in nomes if not ini["sombra"] or ago[c] != ini[c]}
            if "desfoque" in mudou:
                mudou["desfoque"] = round(mudou["desfoque"] * _PT)
            if "distancia" in mudou:
                mudou["distancia"] = round(mudou["distancia"] * _PT)
            if mudou:
                saida["sombra"] = mudou
        if self.ancora is not None:
            if ago["ancora"] != ini["ancora"]:
                saida["ancora"] = ago["ancora"]
            if ago["margens"] != ini["margens"]:
                saida["margens"] = tuple(
                    round(n * _PT) if n != i else f.margens[k]
                    for k, (n, i) in enumerate(zip(ago["margens"], ini["margens"])))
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
