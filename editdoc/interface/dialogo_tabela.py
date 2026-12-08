"""Dialogos do layout da tabela: Propriedades da tabela, Ordenar e Estilo da borda.

Cada dialogo devolve so' o que o usuario mudou (as chaves de `mudancas()`), para que um valor que ele
nao tocou volte ao arquivo como veio: os campos em cm arredondam, e o arredondamento nao vira
mudanca (a tolerancia e' de 3 twips). Quem aplica e' `edicao/tabelas_layout.py`, num passo de
desfazer.
"""

from __future__ import annotations

from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QCheckBox, QColorDialog, QComboBox, QDialog, QDialogButtonBox,
                               QDoubleSpinBox, QFormLayout, QLabel, QLineEdit, QPlainTextEdit,
                               QPushButton, QRadioButton, QTabWidget, QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.edicao import tabelas_layout as tl
from editdoc.modelo.pagina import TWIPS_POR_CM

#: Tolerancia de um campo em cm contra o valor do arquivo, em twips.
TOLERANCIA_TW = 3
LARGURAS = (("auto", "Automática"), ("dxa", "Centímetros"), ("pct", "Percentual"))
ALINHAMENTOS = (("esquerda", "Esquerda"), ("centro", "Centro"), ("direita", "Direita"))
ALTURAS = (("auto", "Automática"), ("minima", "Pelo menos"), ("exata", "Exatamente"))
TIPOS_DE_ORDEM = (("texto", "Texto"), ("numero", "Número"))
ONDE = (("todas", "Todas as bordas"), ("externas", "Bordas externas"),
        ("internas", "Bordas internas"), ("superior", "Borda superior"),
        ("inferior", "Borda inferior"), ("esquerda", "Borda esquerda"),
        ("direita", "Borda direita"), ("nenhuma", "Sem borda"))
ESTILOS = (("simples", "Simples"), ("dupla", "Dupla"), ("pontilhada", "Pontilhada"),
           ("tracejada", "Tracejada"))
ESPESSURAS = ((2, "¼ pt"), (4, "½ pt"), (6, "¾ pt"), (8, "1 pt"), (12, "1½ pt"), (18, "2¼ pt"),
              (24, "3 pt"), (36, "4½ pt"))


def _tw(cm: float) -> int:
    return round(cm * TWIPS_POR_CM)


def _cm(tw: float) -> float:
    return round(tw / TWIPS_POR_CM, 2)


def _diferente(novo_tw: int, antigo_tw: int) -> bool:
    return abs(novo_tw - antigo_tw) > TOLERANCIA_TW


def _combo(opcoes, atual) -> QComboBox:
    combo = QComboBox()
    for chave, rotulo in opcoes:
        combo.addItem(rotulo, chave)
    combo.setCurrentIndex(max(0, combo.findData(atual)))
    return combo


def _campo_cm(valor: float, minimo: float, maximo: float, nome: str) -> QDoubleSpinBox:
    campo = QDoubleSpinBox()
    campo.setRange(minimo, maximo)
    campo.setDecimals(2)
    campo.setSingleStep(0.1)
    campo.setSuffix(" cm")
    campo.setValue(valor)
    campo.setAccessibleName(nome)
    return campo


def _botoes(dialogo: QDialog) -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


class DialogoPropriedadesTabela(QDialog):
    """Propriedades da tabela, como no Word: abas Tabela, Linha, Coluna e Texto alternativo."""

    def __init__(self, pai, atual: tl.Propriedades) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Propriedades da tabela - {APP}")
        self._atual = atual
        abas = QTabWidget()
        abas.addTab(self._aba_tabela(), "Tabela")
        abas.addTab(self._aba_linha(), "Linha")
        abas.addTab(self._aba_coluna(), "Coluna")
        abas.addTab(self._aba_texto(), "Texto alternativo")
        self.abas = abas
        raiz = QVBoxLayout(self)
        raiz.addWidget(abas)
        raiz.addWidget(_botoes(self))

    # -- abas --------------------------------------------------------------------------------
    def _aba_tabela(self) -> QWidget:
        a = self._atual
        pagina = QWidget()
        grade = QFormLayout(pagina)
        self.largura_tipo = _combo(LARGURAS, a.largura_tipo)
        self.largura_tipo.setAccessibleName("Largura preferida")
        self.largura = QDoubleSpinBox()
        self.largura.setAccessibleName("Valor da largura preferida")
        self.largura_tipo.currentIndexChanged.connect(self._largura_mudou_de_tipo)
        self._largura_mudou_de_tipo(preencher=a)
        grade.addRow("Largura preferida:", self.largura_tipo)
        grade.addRow("", self.largura)
        self.alinhamento = _combo(ALINHAMENTOS, a.alinhamento)
        self.alinhamento.setAccessibleName("Alinhamento da tabela")
        grade.addRow("Alinhamento:", self.alinhamento)
        self.recuo = _campo_cm(_cm(a.recuo_tw), -55.0, 55.0, "Recuo da esquerda")
        grade.addRow("Recuo da esquerda:", self.recuo)
        self.margens = {}
        for chave, rotulo, valor in (("cima", "Margem superior:", a.margens_tw[0]),
                                     ("baixo", "Margem inferior:", a.margens_tw[2]),
                                     ("esquerda", "Margem esquerda:", a.margens_tw[1]),
                                     ("direita", "Margem direita:", a.margens_tw[3])):
            campo = _campo_cm(_cm(valor), 0.0, _cm(tl.MARGEM_MAXIMA_TW),
                              rotulo.rstrip(":") + " das células")
            self.margens[chave] = campo
            grade.addRow(rotulo, campo)
        return pagina

    def _largura_mudou_de_tipo(self, _i=None, preencher=None) -> None:
        tipo = self.largura_tipo.currentData()
        campo = self.largura
        campo.setEnabled(tipo != "auto")
        if tipo == "pct":
            campo.setRange(1.0, 100.0)
            campo.setDecimals(0)
            campo.setSuffix(" %")
            campo.setSingleStep(5.0)
            if preencher is not None:
                campo.setValue(preencher.largura / 50 if preencher.largura_tipo == "pct"
                               else min(100.0, round(preencher.total_tw * 100
                                                     / max(1, preencher.disponivel_tw))))
            elif _i is not None:
                campo.setValue(min(100.0, round(self._atual.total_tw * 100
                                                / max(1, self._atual.disponivel_tw))))
        else:
            campo.setRange(_cm(tl.COLUNA_MINIMA_TW), _cm(tl.LARGURA_MAXIMA_TW))
            campo.setDecimals(2)
            campo.setSuffix(" cm")
            campo.setSingleStep(0.1)
            valor = preencher.largura if preencher is not None and preencher.largura_tipo == "dxa" \
                else self._atual.total_tw
            campo.setValue(_cm(valor))

    def _aba_linha(self) -> QWidget:
        a = self._atual
        pagina = QWidget()
        grade = QFormLayout(pagina)
        n = a.linhas_selecionadas
        grade.addRow(QLabel("Vale para a linha do cursor." if n == 1 else
                            f"Vale para as {n} linhas selecionadas."))
        self.altura_regra = _combo(ALTURAS, a.altura_regra)
        self.altura_regra.setAccessibleName("Altura da linha")
        self.altura = _campo_cm(_cm(a.altura_tw or 567), _cm(tl.ALTURA_MINIMA_TW),
                                _cm(tl.ALTURA_MAXIMA_TW), "Valor da altura da linha")
        self.altura.setEnabled(a.altura_regra != "auto")
        self.altura_regra.currentIndexChanged.connect(
            lambda _i: self.altura.setEnabled(self.altura_regra.currentData() != "auto"))
        grade.addRow("Altura da linha:", self.altura_regra)
        grade.addRow("", self.altura)
        self.quebrar = QCheckBox("Permitir quebrar a linha entre páginas")
        self.quebrar.setChecked(not a.nao_partir)
        self.cabecalho = QCheckBox("Repetir como linha de cabeçalho no alto de cada página")
        self.cabecalho.setChecked(a.cabecalho)
        grade.addRow(self.quebrar)
        grade.addRow(self.cabecalho)
        return pagina

    def _aba_coluna(self) -> QWidget:
        a = self._atual
        pagina = QWidget()
        grade = QFormLayout(pagina)
        grade.addRow(QLabel(f"Coluna {a.coluna + 1} de {a.colunas}."))
        self.coluna = _campo_cm(_cm(a.coluna_tw), _cm(tl.COLUNA_MINIMA_TW), _cm(tl.LARGURA_MAXIMA_TW),
                                "Largura da coluna")
        grade.addRow("Largura da coluna:", self.coluna)
        return pagina

    def _aba_texto(self) -> QWidget:
        a = self._atual
        pagina = QWidget()
        grade = QFormLayout(pagina)
        self.titulo = QLineEdit(a.titulo)
        self.titulo.setAccessibleName("Título do texto alternativo")
        self.descricao = QPlainTextEdit(a.descricao)
        self.descricao.setAccessibleName("Descrição do texto alternativo")
        self.descricao.setTabChangesFocus(True)
        grade.addRow("Título:", self.titulo)
        grade.addRow("Descrição:", self.descricao)
        return pagina

    # -- resultado ---------------------------------------------------------------------------
    def mudancas(self) -> dict:
        """So' as propriedades que mudaram, nas chaves de `tabelas_layout.aplicar_propriedades`."""
        a = self._atual
        m: dict = {}
        tipo = self.largura_tipo.currentData()
        valor = self.largura.value()
        if tipo == "auto":
            if a.largura_tipo != "auto":
                m["largura"] = ("auto", 0)
        elif tipo == "dxa":
            if a.largura_tipo != "dxa" or _diferente(_tw(valor), a.largura):
                m["largura"] = ("dxa", _tw(valor))
        else:
            # o campo mostra % inteiro; o arquivo guarda 50 avos de %, e o resto nao e' mudanca
            if a.largura_tipo != "pct" or abs(valor - a.largura / 50) > 0.5:
                m["largura"] = ("pct", round(valor * 50))
        if self.alinhamento.currentData() != a.alinhamento:
            m["alinhamento"] = self.alinhamento.currentData()
        if _diferente(_tw(self.recuo.value()), a.recuo_tw):
            m["recuo_tw"] = _tw(self.recuo.value())
        novas = (_tw(self.margens["cima"].value()), _tw(self.margens["esquerda"].value()),
                 _tw(self.margens["baixo"].value()), _tw(self.margens["direita"].value()))
        if any(_diferente(n, v) for n, v in zip(novas, a.margens_tw)):
            m["margens_tw"] = tuple(a.margens_tw[i] if not _diferente(novas[i], a.margens_tw[i])
                                    else novas[i] for i in range(4))
        regra = self.altura_regra.currentData()
        if regra != a.altura_regra or (regra != "auto" and _diferente(_tw(self.altura.value()),
                                                                      a.altura_tw)):
            m["altura"] = (regra, _tw(self.altura.value()) if regra != "auto" else 0)
        if (not self.quebrar.isChecked()) != a.nao_partir:
            m["nao_partir"] = not self.quebrar.isChecked()
        if self.cabecalho.isChecked() != a.cabecalho:
            m["cabecalho"] = self.cabecalho.isChecked()
        if _diferente(_tw(self.coluna.value()), a.coluna_tw):
            m["coluna_tw"] = _tw(self.coluna.value())
        if self.titulo.text() != a.titulo:
            m["titulo"] = self.titulo.text()
        if self.descricao.toPlainText() != a.descricao:
            m["descricao"] = self.descricao.toPlainText()
        return m


class DialogoOrdenar(QDialog):
    """Ordenar, como no Word: coluna, tipo, sentido, cabecalho e (com selecao) so' as selecionadas."""

    def __init__(self, pai, colunas: int, coluna: int, cabecalho: bool, selecao: bool) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Ordenar - {APP}")
        grade = QFormLayout(self)
        self.coluna = QComboBox()
        for i in range(colunas):
            self.coluna.addItem(f"Coluna {i + 1}", i)
        self.coluna.setCurrentIndex(max(0, min(coluna, colunas - 1)))
        self.coluna.setAccessibleName("Ordenar pela coluna")
        self.tipo = _combo(TIPOS_DE_ORDEM, "texto")
        self.tipo.setAccessibleName("Tipo da ordenação")
        self.crescente = QRadioButton("Crescente (A a Z, 0 a 9)")
        self.decrescente = QRadioButton("Decrescente (Z a A, 9 a 0)")
        self.crescente.setChecked(True)
        self.cabecalho = QCheckBox("A tabela tem linha de cabeçalho (ela não entra na ordenação)")
        self.cabecalho.setChecked(cabecalho)
        self.selecao = QCheckBox("Ordenar só as linhas selecionadas")
        self.selecao.setChecked(True)
        grade.addRow("Ordenar por:", self.coluna)
        grade.addRow("Tipo:", self.tipo)
        grade.addRow(self.crescente)
        grade.addRow(self.decrescente)
        grade.addRow(self.cabecalho)
        if selecao:
            grade.addRow(self.selecao)
        self._selecao = selecao
        grade.addRow(_botoes(self))

    def escolha(self) -> tuple[int, str, bool, bool, bool]:
        """(coluna, tipo, crescente, tem cabecalho, so' a selecao)."""
        return (self.coluna.currentData(), self.tipo.currentData(), self.crescente.isChecked(),
                self.cabecalho.isChecked(), self._selecao and self.selecao.isChecked())


class DialogoBorda(QDialog):
    """Estilo da borda: onde, estilo, espessura e cor (automatica ou escolhida)."""

    def __init__(self, pai) -> None:
        super().__init__(pai)
        self.setWindowTitle(f"Estilo da borda - {APP}")
        grade = QFormLayout(self)
        self.onde = _combo(ONDE, "todas")
        self.onde.setAccessibleName("Onde pôr a borda")
        self.estilo = _combo(ESTILOS, "simples")
        self.estilo.setAccessibleName("Estilo da borda")
        self.espessura = _combo(ESPESSURAS, 4)
        self.espessura.setAccessibleName("Espessura da borda")
        self.automatica = QCheckBox("Cor automática (preta)")
        self.automatica.setChecked(True)
        self.cor = QPushButton("Escolher a cor...")
        self.cor.setEnabled(False)
        self._cor_hex = "000000"
        self.automatica.toggled.connect(lambda ligado: self.cor.setEnabled(not ligado))
        self.cor.clicked.connect(self._escolher_cor)
        grade.addRow("Onde:", self.onde)
        grade.addRow("Estilo:", self.estilo)
        grade.addRow("Espessura:", self.espessura)
        grade.addRow(self.automatica)
        grade.addRow(self.cor)
        grade.addRow(_botoes(self))

    #: Quem abre o seletor de cor (modal). Os testes trocam.
    escolher = staticmethod(lambda atual, pai: QColorDialog.getColor(QColor("#" + atual), pai))

    def _escolher_cor(self) -> None:
        cor = self.escolher(self._cor_hex, self)
        if cor.isValid():
            self._cor_hex = cor.name().lstrip("#").upper()
            self.cor.setText(f"Cor: #{self._cor_hex}")

    def escolha(self) -> tuple[str, str, int, str | None]:
        """(onde, estilo, espessura em oitavos de ponto, cor ou None se automatica)."""
        return (self.onde.currentData(), self.estilo.currentData(), self.espessura.currentData(),
                None if self.automatica.isChecked() else self._cor_hex)
