"""Dialogos do layout de pagina visual (0.1.44): Bordas da Pagina, Numeros de Linha, Marca d'Agua,
Data e Hora, Campo e Simbolo.

Os dialogos so' perguntam e devolvem um valor (do `modelo/`); quem aplica e' `interface/
pagina_visual_janela.py`. Nada aqui escreve no documento.
"""

from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, replace

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QColorDialog, QComboBox, QDialog,
                               QDialogButtonBox, QDoubleSpinBox, QFileDialog, QFormLayout,
                               QGridLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QListWidget,
                               QListWidgetItem, QPushButton, QRadioButton, QSpinBox,
                               QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)

from editdoc.modelo import data_hora as mod_dh
from editdoc.modelo import pagina_visual as mod
from editdoc.modelo import simbolos
from editdoc.modelo.pagina_visual import Borda, BordasPagina, MarcaDagua, NumeroLinhas
from editdoc.ponte_qt import pagina_visual as pq

TWIPS_POR_CM = 566.929


def _botoes(dialogo: QDialog, ok: str = "OK") -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                              QDialogButtonBox.StandardButton.Cancel)
    botoes.button(QDialogButtonBox.StandardButton.Ok).setText(ok)
    botoes.button(QDialogButtonBox.StandardButton.Cancel).setText("Cancelar")
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


def _nome(widget, nome: str):
    widget.setAccessibleName(nome)
    return widget


def _cor_valida(cor: str) -> bool:
    return len(cor) == 6 and all(c in "0123456789abcdefABCDEF" for c in cor)


class _BotaoDeCor(QPushButton):
    """Botao que mostra a cor e abre o seletor. `cor`: "auto" ou RRGGBB."""

    def __init__(self, cor: str, automatica: bool, nome: str) -> None:
        super().__init__()
        self._automatica = automatica
        self.cor = cor if (_cor_valida(cor) or (automatica and cor == "auto")) else "000000"
        self.setAccessibleName(nome)
        self.clicked.connect(self.escolher)
        self.alterada = None  # chamada quando o usuario troca a cor
        self._atualizar()

    def definir(self, cor: str) -> None:
        self.cor = cor if (_cor_valida(cor) or (self._automatica and cor == "auto")) else "000000"
        self._atualizar()

    def escolher(self) -> None:
        inicial = QColor("#" + self.cor) if _cor_valida(self.cor) else QColor("black")
        escolhida = QColorDialog.getColor(inicial, self, "Cor")
        if escolhida.isValid():
            self.cor = escolhida.name()[1:].upper()
            self._atualizar()
            if self.alterada is not None:
                self.alterada()

    def _atualizar(self) -> None:
        if self.cor == "auto":
            self.setText("Automática")
            self.setStyleSheet("")
            return
        c = QColor("#" + self.cor)
        claro = c.lightness() > 140
        self.setText("#" + self.cor.upper())
        self.setStyleSheet(f"background-color: #{self.cor}; color: {'black' if claro else 'white'};")


# -- Bordas da pagina ---------------------------------------------------------------------------

class PreviaDeBordas(QWidget):
    """A folha em miniatura com as bordas (a mesma pintura da tela e do PDF)."""

    def __init__(self) -> None:
        super().__init__()
        self.bordas = BordasPagina()
        self.setFixedSize(150, 200)
        self.setAccessibleName("Visualização das bordas")

    def paintEvent(self, _evento) -> None:
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#e6e6e6"))
        folha = QRectF(15, 10, 120, 180)
        p.fillRect(folha, QColor("white"))
        p.setPen(QPen(QColor("#b0b0b0"), 0))
        p.drawRect(folha)
        # Linhas de texto de enfeite.
        p.setPen(QPen(QColor("#d0d0d0"), 2))
        for i in range(10):
            y = folha.top() + 40 + i * 11
            p.drawLine(QPointF(folha.left() + 24, y), QPointF(folha.right() - 24, y))
        largura, altura = 11906.0, 16838.0
        escala = folha.width() / largura
        p.save()
        p.translate(folha.topLeft())
        p.scale(escala, escala)
        pq.desenhar_bordas(p, self.bordas, largura, altura, 1417, 1417, 1701, 1701)
        p.restore()
        p.end()


class DialogoBordas(QDialog):
    """Layout > Bordas da Pagina: configuracao pronta, estilo, espessura, cor, lados, distancia."""

    def __init__(self, pai, atual: BordasPagina | None, secoes: int = 1) -> None:
        super().__init__(pai)
        self.setWindowTitle("Bordas da Página")
        self._bordas = atual or BordasPagina()
        self._carregando = True
        raiz = QHBoxLayout(self)
        esquerda = QVBoxLayout()
        raiz.addLayout(esquerda)

        caixa = QGroupBox("Configuração")
        caixa_l = QVBoxLayout(caixa)
        self.configuracoes: dict[str, QRadioButton] = {}
        for chave in mod.CONFIGURACOES:
            r = QRadioButton(mod.ROTULOS_CONFIGURACAO[chave])
            r.setAccessibleName(mod.ROTULOS_CONFIGURACAO[chave])
            r.clicked.connect(lambda _c=False, k=chave: self._configuracao_escolhida(k))
            self.configuracoes[chave] = r
            caixa_l.addWidget(r)
        esquerda.addWidget(caixa)

        lados = QGroupBox("Lados")
        lados_l = QGridLayout(lados)
        self.lados: dict[str, QCheckBox] = {}
        for i, nome in enumerate(mod.LADOS):
            c = QCheckBox(mod.ROTULOS_LADOS[nome])
            c.setAccessibleName(f"Borda {mod.ROTULOS_LADOS[nome].lower()}")
            c.clicked.connect(lambda marcado, n=nome: self._lado_alterado(n, marcado))
            self.lados[nome] = c
            lados_l.addWidget(c, i // 2, i % 2)
        esquerda.addWidget(lados)
        esquerda.addStretch(1)

        direita = QVBoxLayout()
        raiz.addLayout(direita)
        form = QFormLayout()
        self.estilo = _nome(QComboBox(), "Estilo da borda")
        for chave, rotulo in mod.ESTILOS_BORDA.items():
            self.estilo.addItem(rotulo, chave)
        self.estilo.activated.connect(lambda _i: self._aparencia_alterada())
        form.addRow("&Estilo:", self.estilo)
        self.espessura = _nome(QComboBox(), "Espessura da borda")
        for v in mod.ESPESSURAS_8:
            self.espessura.addItem(_pt(v / 8.0) + " pt", v)
        self.espessura.activated.connect(lambda _i: self._aparencia_alterada())
        form.addRow("&Largura:", self.espessura)
        cores = QHBoxLayout()
        self.cor = _BotaoDeCor("auto", True, "Cor da borda")
        self.cor.alterada = self._aparencia_alterada
        automatica = QPushButton("Automática")
        automatica.setAccessibleName("Cor automática")
        automatica.clicked.connect(lambda: (self.cor.definir("auto"), self._aparencia_alterada()))
        cores.addWidget(self.cor)
        cores.addWidget(automatica)
        form.addRow("&Cor:", cores)
        self.distancia = _nome(QSpinBox(), "Distância da borda")
        self.distancia.setRange(0, mod.ESPACO_MAXIMO_PT)
        self.distancia.setSuffix(" pt")
        self.distancia.valueChanged.connect(lambda _v: self._aparencia_alterada())
        form.addRow("&Distância:", self.distancia)
        self.referencia = _nome(QComboBox(), "Medir a distância a partir de")
        for chave in mod.REFERENCIAS:
            self.referencia.addItem(mod.ROTULOS_REFERENCIA[chave], chave)
        self.referencia.activated.connect(lambda _i: self._pagina_alterada())
        form.addRow("&Medir a partir de:", self.referencia)
        self.exibir = _nome(QComboBox(), "Em quais páginas aparece")
        for chave in mod.EXIBIR:
            self.exibir.addItem(mod.ROTULOS_EXIBIR[chave], chave)
        self.exibir.activated.connect(lambda _i: self._pagina_alterada())
        form.addRow("&Aparece em:", self.exibir)
        self.aplicar_a = _nome(QComboBox(), "Aplicar a")
        self.aplicar_a.addItem("Seção atual", False)
        self.aplicar_a.addItem("Documento inteiro", True)
        if secoes <= 1:
            self.aplicar_a.setCurrentIndex(1)
            self.aplicar_a.setEnabled(False)
        form.addRow("&Aplicar a:", self.aplicar_a)
        direita.addLayout(form)
        self.previa = PreviaDeBordas()
        direita.addWidget(self.previa, 0, Qt.AlignmentFlag.AlignHCenter)
        direita.addWidget(_botoes(self))
        self._carregar()
        self._carregando = False

    # -- o que o dialogo mostra --------------------------------------------------------------
    def _carregar(self) -> None:
        bordas = self._bordas
        primeira = bordas.lados()[0][1] if bordas.lados() else Borda()
        self._mostrar_borda(primeira)
        i = self.referencia.findData(bordas.a_partir_de)
        self.referencia.setCurrentIndex(max(0, i))
        i = self.exibir.findData(bordas.exibir)
        self.exibir.setCurrentIndex(max(0, i))
        self._sincronizar()

    def _mostrar_borda(self, b: Borda) -> None:
        i = self.estilo.findData(b.estilo)
        if i < 0:  # estilo de arte do Word: aparece como item proprio, e volta como estava
            self.estilo.addItem(f"Arte do Word ({b.estilo})", b.estilo)
            i = self.estilo.count() - 1
        self.estilo.setCurrentIndex(i)
        j = self.espessura.findData(b.espessura_8)
        if j < 0:
            self.espessura.addItem(_pt(b.espessura_8 / 8.0) + " pt", b.espessura_8)
            j = self.espessura.count() - 1
        self.espessura.setCurrentIndex(j)
        self.cor.definir(b.cor if b.cor == "auto" or _cor_valida(b.cor) else "auto")
        self.distancia.setValue(b.limitada().espaco_pt)

    def _sincronizar(self) -> None:
        """Marca a configuracao e os lados que as bordas de agora descrevem; refaz a previa."""
        atual = self._bordas.configuracao()
        for chave, r in self.configuracoes.items():
            r.setChecked(chave == atual)
        for nome, c in self.lados.items():
            c.setChecked(getattr(self._bordas, nome) is not None)
        self.previa.bordas = self._bordas
        self.previa.update()

    def _base(self) -> Borda:
        return Borda(estilo=self.estilo.currentData() or "single",
                     espessura_8=int(self.espessura.currentData() or 4),
                     cor=self.cor.cor, espaco_pt=self.distancia.value())

    # -- o que o usuario mexe ----------------------------------------------------------------
    def _configuracao_escolhida(self, chave: str) -> None:
        if chave == "personalizada":
            self._sincronizar()
            return
        self._bordas = mod.com_configuracao(chave, self._base(), self._bordas)
        self._sincronizar()

    def _lado_alterado(self, nome: str, marcado: bool) -> None:
        self._bordas = self._bordas.com_lado(nome, self._base() if marcado else None)
        self._sincronizar()

    def _aparencia_alterada(self) -> None:
        if self._carregando:
            return
        base = self._base()
        mudado = self._bordas
        for nome, borda in self._bordas.lados():
            mudado = mudado.com_lado(nome, replace(
                borda, estilo=base.estilo, espessura_8=base.espessura_8, cor=base.cor,
                espaco_pt=base.espaco_pt))
        self._bordas = mudado
        self._sincronizar()

    def _pagina_alterada(self) -> None:
        self._bordas = replace(self._bordas, a_partir_de=self.referencia.currentData(),
                               exibir=self.exibir.currentData())
        self._sincronizar()

    def resultado(self) -> tuple[BordasPagina | None, bool]:
        """(bordas, documento inteiro). None = sem borda."""
        bordas = self._bordas
        if bordas.vazia():
            return None, bool(self.aplicar_a.currentData())
        bordas = replace(bordas, a_partir_de=self.referencia.currentData(),
                         exibir=self.exibir.currentData())
        return bordas, bool(self.aplicar_a.currentData())


def _pt(valor: float) -> str:
    texto = f"{valor:.2f}".rstrip("0").rstrip(".")
    return texto.replace(".", ",")


def pedir_bordas(pai, atual: BordasPagina | None, secoes: int = 1):
    """(bordas ou None, documento_inteiro), ou None se cancelou."""
    d = DialogoBordas(pai, atual, secoes)
    try:
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
        return d.resultado()
    finally:
        d.deleteLater()


# -- Numeros de linha ---------------------------------------------------------------------------

class DialogoNumerosLinha(QDialog):
    """Layout > Numeros de Linha > Opcoes: intervalo, inicio, distancia e quando recomeca."""

    def __init__(self, pai, atual: NumeroLinhas | None, secoes: int = 1) -> None:
        super().__init__(pai)
        self.setWindowTitle("Números de Linha")
        cfg = (atual or NumeroLinhas()).limitado()
        layout = QVBoxLayout(self)
        self.ativo = _nome(QCheckBox("&Adicionar numeração de linhas"), "Adicionar numeração de linhas")
        self.ativo.setChecked(atual is not None)
        self.ativo.toggled.connect(self._habilitar)
        layout.addWidget(self.ativo)
        form = QFormLayout()
        self.inicio = _nome(QSpinBox(), "Começar em")
        self.inicio.setRange(1, mod.INICIO_MAXIMO)
        self.inicio.setValue(cfg.inicio)
        form.addRow("&Começar em:", self.inicio)
        distancia = QHBoxLayout()
        self.auto = _nome(QCheckBox("Automática"), "Distância automática")
        self.auto.setChecked(cfg.distancia_tw is None)
        self.distancia = _nome(QDoubleSpinBox(), "Distância do texto")
        self.distancia.setRange(0.0, mod.DISTANCIA_MAXIMA_TW / TWIPS_POR_CM)
        self.distancia.setDecimals(2)
        self.distancia.setSingleStep(0.1)
        self.distancia.setSuffix(" cm")
        self.distancia.setValue(cfg.distancia_efetiva_tw() / TWIPS_POR_CM)
        self.auto.toggled.connect(self._habilitar)
        distancia.addWidget(self.distancia)
        distancia.addWidget(self.auto)
        form.addRow("&Distância do texto:", distancia)
        self.intervalo = _nome(QSpinBox(), "Contar de")
        self.intervalo.setRange(1, mod.INTERVALO_MAXIMO)
        self.intervalo.setValue(cfg.intervalo)
        form.addRow("Contar &de:", self.intervalo)
        layout.addLayout(form)
        reinicio = QGroupBox("Numeração")
        reinicio_l = QVBoxLayout(reinicio)
        self.reinicios: dict[str, QRadioButton] = {}
        for chave in ("newPage", "newSection", "continuous"):
            r = QRadioButton({"newPage": "Reiniciar a cada &página",
                              "newSection": "Reiniciar a cada &seção",
                              "continuous": "C&ontínua"}[chave])
            r.setAccessibleName(mod.ROTULOS_REINICIO[chave])
            r.setChecked(chave == cfg.reinicio)
            self.reinicios[chave] = r
            reinicio_l.addWidget(r)
        layout.addWidget(reinicio)
        self.aplicar_a = _nome(QComboBox(), "Aplicar a")
        self.aplicar_a.addItem("Seção atual", False)
        self.aplicar_a.addItem("Documento inteiro", True)
        if secoes <= 1:
            self.aplicar_a.setCurrentIndex(1)
            self.aplicar_a.setEnabled(False)
        linha = QFormLayout()
        linha.addRow("A&plicar a:", self.aplicar_a)
        layout.addLayout(linha)
        layout.addWidget(_botoes(self))
        self._habilitar()

    def _habilitar(self) -> None:
        ligado = self.ativo.isChecked()
        for w in (self.inicio, self.intervalo, *self.reinicios.values(), self.auto):
            w.setEnabled(ligado)
        self.distancia.setEnabled(ligado and not self.auto.isChecked())

    def resultado(self) -> tuple[NumeroLinhas | None, bool]:
        inteiro = bool(self.aplicar_a.currentData())
        if not self.ativo.isChecked():
            return None, inteiro
        reinicio = next(k for k, r in self.reinicios.items() if r.isChecked())
        distancia = None if self.auto.isChecked() else round(self.distancia.value() * TWIPS_POR_CM)
        return NumeroLinhas(intervalo=self.intervalo.value(), inicio=self.inicio.value(),
                            distancia_tw=distancia, reinicio=reinicio).limitado(), inteiro


def pedir_numeros_linha(pai, atual: NumeroLinhas | None, secoes: int = 1):
    d = DialogoNumerosLinha(pai, atual, secoes)
    try:
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
        return d.resultado()
    finally:
        d.deleteLater()


# -- Marca d'agua -------------------------------------------------------------------------------

@dataclass(frozen=True)
class PedidoDeMarca:
    """O que o dialogo da marca d'agua pediu. `marca` None = tirar a marca."""
    marca: MarcaDagua | None
    caminho_imagem: str = ""


class DialogoMarcaDagua(QDialog):
    """Layout > Marca d'Agua personalizada: sem marca, de imagem ou de texto."""

    def __init__(self, pai, atual: MarcaDagua | None, escolher_imagem=None) -> None:
        super().__init__(pai)
        self.setWindowTitle("Marca d'Água Impressa")
        self._escolher_imagem = escolher_imagem or self._escolher_arquivo
        layout = QVBoxLayout(self)
        self.sem = _nome(QRadioButton("&Sem marca d'água"), "Sem marca d'água")
        self.imagem = _nome(QRadioButton("Marca d'água de &imagem"), "Marca d'água de imagem")
        self.texto = _nome(QRadioButton("Marca d'água de &texto"), "Marca d'água de texto")
        for r in (self.sem, self.imagem, self.texto):
            r.toggled.connect(self._habilitar)
            layout.addWidget(r)
        # imagem
        caixa_i = QGroupBox("Imagem")
        form_i = QFormLayout(caixa_i)
        linha = QHBoxLayout()
        self.caminho = _nome(QLineEdit(), "Arquivo da imagem")
        self.caminho.setReadOnly(True)
        botao = QPushButton("Selecionar imagem...")
        botao.setAccessibleName("Selecionar imagem")
        botao.clicked.connect(self._selecionar)
        self.botao_imagem = botao
        linha.addWidget(self.caminho)
        linha.addWidget(botao)
        form_i.addRow("&Arquivo:", linha)
        self.escala = _nome(QSpinBox(), "Escala da imagem")
        self.escala.setRange(5, 1000)
        self.escala.setSuffix(" %")
        self.escala.setValue(100)
        form_i.addRow("E&scala:", self.escala)
        self.lavado = _nome(QCheckBox("&Descolorida"), "Descolorida")
        self.lavado.setChecked(True)
        form_i.addRow("", self.lavado)
        layout.addWidget(caixa_i)
        self._caixa_imagem = caixa_i
        # texto
        caixa_t = QGroupBox("Texto")
        form_t = QFormLayout(caixa_t)
        self.frase = _nome(QComboBox(), "Texto da marca d'água")
        self.frase.setEditable(True)
        self.frase.lineEdit().setMaxLength(mod.TEXTO_MARCA_MAXIMO)
        for t in mod.TEXTOS_PRONTOS:
            self.frase.addItem(t)
        form_t.addRow("&Texto:", self.frase)
        self.fonte = _nome(QComboBox(), "Fonte da marca d'água")
        self.fonte.setEditable(True)
        for f in mod.FONTES_MARCA:
            self.fonte.addItem(f)
        form_t.addRow("&Fonte:", self.fonte)
        self.tamanho = _nome(QComboBox(), "Tamanho da fonte da marca d'água")
        for t in mod.TAMANHOS_MARCA:
            self.tamanho.addItem("Automático" if t == 0 else f"{t} pt", t)
        form_t.addRow("Ta&manho:", self.tamanho)
        self.cor = _BotaoDeCor(mod.COR_PADRAO_MARCA, False, "Cor da marca d'água")
        form_t.addRow("&Cor:", self.cor)
        self.semitransparente = _nome(QCheckBox("Se&mitransparente"), "Semitransparente")
        self.semitransparente.setChecked(True)
        form_t.addRow("", self.semitransparente)
        orient = QHBoxLayout()
        self.diagonal = _nome(QRadioButton("Dia&gonal"), "Diagonal")
        self.horizontal = _nome(QRadioButton("&Horizontal"), "Horizontal")
        self.diagonal.setChecked(True)
        orient.addWidget(self.diagonal)
        orient.addWidget(self.horizontal)
        form_t.addRow("Layout:", orient)
        layout.addWidget(caixa_t)
        self._caixa_texto = caixa_t
        layout.addWidget(_botoes(self, "Aplicar"))
        self._carregar(atual)
        self._habilitar()

    def _carregar(self, atual: MarcaDagua | None) -> None:
        if atual is None:
            self.sem.setChecked(True)
            self.texto.setChecked(False)
            return
        if atual.tipo == "imagem":
            self.imagem.setChecked(True)
            self.escala.setValue(round(atual.escala * 100))
            self.lavado.setChecked(atual.descolorida)
            self.diagonal.setChecked(atual.diagonal)
            self.horizontal.setChecked(not atual.diagonal)
            return
        self.texto.setChecked(True)
        self.frase.setCurrentText(atual.texto)
        self.fonte.setCurrentText(atual.fonte)
        i = self.tamanho.findData(atual.tamanho_pt)
        if i < 0:
            self.tamanho.addItem(f"{atual.tamanho_pt} pt", atual.tamanho_pt)
            i = self.tamanho.count() - 1
        self.tamanho.setCurrentIndex(i)
        self.cor.definir(atual.cor if _cor_valida(atual.cor) else mod.COR_PADRAO_MARCA)
        self.semitransparente.setChecked(atual.semitransparente)
        self.diagonal.setChecked(atual.diagonal)
        self.horizontal.setChecked(not atual.diagonal)

    def _habilitar(self) -> None:
        e_imagem, e_texto = self.imagem.isChecked(), self.texto.isChecked()
        self._caixa_imagem.setEnabled(e_imagem)
        self._caixa_texto.setEnabled(e_texto)
        self.diagonal.setEnabled(e_imagem or e_texto)
        self.horizontal.setEnabled(e_imagem or e_texto)

    def _escolher_arquivo(self) -> str:
        caminho, _f = QFileDialog.getOpenFileName(
            self, "Selecionar imagem", "", "Imagens (*.png *.jpg *.jpeg *.gif *.bmp)")
        return caminho

    def _selecionar(self) -> None:
        caminho = self._escolher_imagem()
        if caminho:
            self.caminho.setText(caminho)

    def pedido(self) -> PedidoDeMarca:
        if self.sem.isChecked():
            return PedidoDeMarca(None)
        diagonal = self.diagonal.isChecked()
        if self.imagem.isChecked():
            return PedidoDeMarca(MarcaDagua(tipo="imagem", texto="", diagonal=diagonal,
                                            escala=self.escala.value() / 100.0,
                                            descolorida=self.lavado.isChecked()),
                                 self.caminho.text())
        return PedidoDeMarca(MarcaDagua(
            tipo="texto", texto=self.frase.currentText().strip(), fonte=self.fonte.currentText().strip()
            or "Calibri", tamanho_pt=int(self.tamanho.currentData() or 0), cor=self.cor.cor,
            semitransparente=self.semitransparente.isChecked(), diagonal=diagonal))

    def accept(self) -> None:
        p = self.pedido()
        if p.marca is not None and p.marca.tipo == "texto" and not p.marca.texto:
            self.frase.setFocus()
            return
        if p.marca is not None and p.marca.tipo == "imagem" and not p.caminho_imagem:
            self.botao_imagem.setFocus()
            return
        super().accept()


def pedir_marca_dagua(pai, atual: MarcaDagua | None) -> PedidoDeMarca | None:
    d = DialogoMarcaDagua(pai, atual)
    try:
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
        return d.pedido()
    finally:
        d.deleteLater()


# -- Data e hora e Campo ---------------------------------------------------------------------------

class DialogoDataHora(QDialog):
    """Inserir > Data e Hora: a lista de formatos em portugues e "Atualizar automaticamente"."""

    def __init__(self, pai, agora: _dt.datetime | None = None, formato: str | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle("Data e Hora")
        self._agora = agora or _dt.datetime.now()
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("&Formatos disponíveis (Português do Brasil):"))
        self.lista = _nome(QListWidget(), "Formatos de data e hora")
        for imagem in mod_dh.FORMATOS_DATA_HORA:
            item = QListWidgetItem(mod_dh.exemplo(imagem, self._agora))
            item.setData(Qt.ItemDataRole.UserRole, imagem)
            self.lista.addItem(item)
        self.lista.setCurrentRow(max(0, self._indice(formato or mod_dh.FORMATO_PADRAO_DATA)))
        self.lista.itemDoubleClicked.connect(lambda _i: self.accept())
        layout.addWidget(self.lista)
        self.atualizar = _nome(QCheckBox("&Atualizar automaticamente"), "Atualizar automaticamente")
        self.atualizar.setToolTip("Insere um campo que o Word e o EditDoc recalculam; sem isso, "
                                  "entra só o texto de agora")
        layout.addWidget(self.atualizar)
        layout.addWidget(_botoes(self, "Inserir"))

    def _indice(self, imagem: str) -> int:
        try:
            return mod_dh.FORMATOS_DATA_HORA.index(imagem)
        except ValueError:
            return 0

    def resultado(self) -> tuple[str, bool]:
        item = self.lista.currentItem()
        imagem = item.data(Qt.ItemDataRole.UserRole) if item else mod_dh.FORMATO_PADRAO_DATA
        return imagem, self.atualizar.isChecked()


def pedir_data_hora(pai, agora: _dt.datetime | None = None):
    d = DialogoDataHora(pai, agora)
    try:
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
        return d.resultado()
    finally:
        d.deleteLater()


class DialogoInserirCampo(QDialog):
    """Inserir > Campo: o tipo (DATE, TIME, PAGE, NUMPAGES, NUMWORDS, FILENAME, AUTHOR, TITLE) e,
    para o que tem, o formato."""

    def __init__(self, pai, resultado_de=None, agora: _dt.datetime | None = None) -> None:
        super().__init__(pai)
        self.setWindowTitle("Campo")
        self._agora = agora or _dt.datetime.now()
        self._resultado_de = resultado_de
        layout = QHBoxLayout(self)
        esquerda = QVBoxLayout()
        esquerda.addWidget(QLabel("&Campos:"))
        self.tipos = _nome(QListWidget(), "Tipo do campo")
        for chave, rotulo in mod_dh.CAMPOS_SIMPLES.items():
            item = QListWidgetItem(rotulo)
            item.setData(Qt.ItemDataRole.UserRole, chave)
            self.tipos.addItem(item)
        self.tipos.currentRowChanged.connect(self._tipo_alterado)
        esquerda.addWidget(self.tipos)
        layout.addLayout(esquerda)
        direita = QVBoxLayout()
        self.rotulo_formato = QLabel("&Formato:")
        direita.addWidget(self.rotulo_formato)
        self.formatos = _nome(QListWidget(), "Formato do campo")
        self.formatos.currentRowChanged.connect(lambda _r: self._amostra())
        direita.addWidget(self.formatos)
        self.amostra = _nome(QLabel(""), "Resultado do campo")
        self.amostra.setWordWrap(True)
        direita.addWidget(self.amostra)
        direita.addWidget(_botoes(self, "Inserir"))
        layout.addLayout(direita)
        self.tipos.setCurrentRow(0)

    def _tipo(self) -> str:
        item = self.tipos.currentItem()
        return item.data(Qt.ItemDataRole.UserRole) if item else "DATE"

    def _tipo_alterado(self, _linha: int) -> None:
        tipo = self._tipo()
        self.formatos.blockSignals(True)
        self.formatos.clear()
        if tipo in mod_dh.TIPOS_DE_DATA_HORA:
            self.rotulo_formato.setText("&Formato de data e hora:")
            for imagem in mod_dh.FORMATOS_DATA_HORA:
                if tipo == "TIME" and not any(c in imagem for c in "Hhms"):
                    continue
                item = QListWidgetItem(mod_dh.exemplo(imagem, self._agora))
                item.setData(Qt.ItemDataRole.UserRole, imagem)
                self.formatos.addItem(item)
            self.formatos.setEnabled(True)
        elif tipo in mod_dh.TIPOS_DE_TEXTO:
            self.rotulo_formato.setText("&Formato do texto:")
            for chave, rotulo in mod_dh.FORMATOS_DE_TEXTO.items():
                item = QListWidgetItem(rotulo)
                item.setData(Qt.ItemDataRole.UserRole, chave)
                self.formatos.addItem(item)
            self.formatos.setEnabled(True)
        else:
            self.rotulo_formato.setText("Formato:")
            self.formatos.setEnabled(False)
        self.formatos.blockSignals(False)
        if self.formatos.count():
            self.formatos.setCurrentRow(0)
        self._amostra()

    def pedido(self) -> mod_dh.PedidoDeCampo:
        tipo = self._tipo()
        item = self.formatos.currentItem()
        valor = item.data(Qt.ItemDataRole.UserRole) if item is not None and self.formatos.isEnabled() else None
        if tipo in mod_dh.TIPOS_DE_DATA_HORA:
            return mod_dh.PedidoDeCampo(tipo, valor or None)
        if tipo in mod_dh.TIPOS_DE_TEXTO:
            return mod_dh.PedidoDeCampo(tipo, None, valor or "")
        return mod_dh.PedidoDeCampo(tipo)

    def _amostra(self) -> None:
        pedido = self.pedido()
        texto = self._resultado_de(pedido) if self._resultado_de is not None else ""
        self.amostra.setText(f"Resultado: {texto}" if texto else "Resultado: (vazio)")


def pedir_campo(pai, resultado_de=None):
    d = DialogoInserirCampo(pai, resultado_de)
    try:
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
        return d.pedido()
    finally:
        d.deleteLater()


# -- Simbolo --------------------------------------------------------------------------------------

COLUNAS_SIMBOLO = 16


class DialogoSimbolo(QDialog):
    """Inserir > Simbolo: a grade de um bloco do Unicode, os recentes e o codigo em hexadecimal."""

    def __init__(self, pai, recentes: list[int] | None = None, bloco: int = 0) -> None:
        super().__init__(pai)
        self.setWindowTitle("Símbolo")
        self.codigo_escolhido: int | None = None
        layout = QVBoxLayout(self)
        topo = QHBoxLayout()
        topo.addWidget(QLabel("&Bloco:"))
        self.bloco = _nome(QComboBox(), "Bloco do Unicode")
        for nome, _a, _b in simbolos.BLOCOS:
            self.bloco.addItem(nome)
        topo.addWidget(self.bloco, 1)
        layout.addLayout(topo)
        self.grade = _nome(QTableWidget(), "Símbolos")
        self.grade.setColumnCount(COLUNAS_SIMBOLO)
        self.grade.horizontalHeader().setVisible(False)
        self.grade.verticalHeader().setVisible(False)
        self.grade.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.grade.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        for c in range(COLUNAS_SIMBOLO):
            self.grade.setColumnWidth(c, 30)
        self.grade.setMinimumSize(COLUNAS_SIMBOLO * 30 + 24, 220)
        self.grade.currentItemChanged.connect(self._item_alterado)
        self.grade.itemDoubleClicked.connect(lambda _i: self.accept())
        layout.addWidget(self.grade)
        layout.addWidget(QLabel("Usados &recentemente:"))
        self.recentes = _nome(QTableWidget(), "Símbolos usados recentemente")
        self.recentes.setRowCount(1)
        self.recentes.setColumnCount(simbolos.RECENTES_MAXIMO)
        self.recentes.horizontalHeader().setVisible(False)
        self.recentes.verticalHeader().setVisible(False)
        self.recentes.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.recentes.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.recentes.setFixedHeight(40)
        for c in range(simbolos.RECENTES_MAXIMO):
            self.recentes.setColumnWidth(c, 30)
        for c, codigo in enumerate(simbolos.recentes_validos(list(recentes or []))):
            self._item(self.recentes, 0, c, codigo)
        self.recentes.currentItemChanged.connect(self._item_alterado)
        self.recentes.itemDoubleClicked.connect(lambda _i: self.accept())
        layout.addWidget(self.recentes)
        linha = QHBoxLayout()
        linha.addWidget(QLabel("&Código do caractere (hexadecimal):"))
        self.codigo = _nome(QLineEdit(), "Código do caractere em hexadecimal")
        self.codigo.setMaxLength(8)
        self.codigo.setFixedWidth(90)
        self.codigo.textEdited.connect(self._codigo_digitado)
        linha.addWidget(self.codigo)
        linha.addStretch(1)
        layout.addLayout(linha)
        self.nome = _nome(QLabel(""), "Nome do caractere")
        layout.addWidget(self.nome)
        botoes = _botoes(self, "Inserir")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        self._ok.setEnabled(False)
        layout.addWidget(botoes)
        self.bloco.currentIndexChanged.connect(self._preencher)
        self.bloco.setCurrentIndex(min(max(0, bloco), self.bloco.count() - 1))
        self._preencher(self.bloco.currentIndex())

    @staticmethod
    def _item(tabela: QTableWidget, linha: int, coluna: int, codigo: int) -> None:
        item = QTableWidgetItem(chr(codigo))
        item.setData(Qt.ItemDataRole.UserRole, codigo)
        item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        item.setToolTip(f"U+{codigo:04X} {simbolos.nome_do_caractere(codigo)}")
        tabela.setItem(linha, coluna, item)

    def _preencher(self, indice: int) -> None:
        codigos = simbolos.caracteres_do_bloco(indice)
        linhas = max(1, -(-len(codigos) // COLUNAS_SIMBOLO))
        self.grade.blockSignals(True)
        self.grade.clearContents()
        self.grade.setRowCount(linhas)
        for r in range(linhas):
            self.grade.setRowHeight(r, 28)
        for i, codigo in enumerate(codigos):
            self._item(self.grade, i // COLUNAS_SIMBOLO, i % COLUNAS_SIMBOLO, codigo)
        for i in range(len(codigos), linhas * COLUNAS_SIMBOLO):
            vazio = QTableWidgetItem("")
            vazio.setFlags(Qt.ItemFlag.NoItemFlags)
            self.grade.setItem(i // COLUNAS_SIMBOLO, i % COLUNAS_SIMBOLO, vazio)
        self.grade.blockSignals(False)
        if codigos:
            self.grade.setCurrentCell(0, 0)
            self._item_alterado(self.grade.item(0, 0), None)
        else:
            self._escolher(None)

    def _item_alterado(self, item, _anterior) -> None:
        codigo = item.data(Qt.ItemDataRole.UserRole) if item is not None else None
        self._escolher(codigo if isinstance(codigo, int) else None)
        if codigo is not None:
            self.codigo.setText(f"{codigo:04X}")

    def _escolher(self, codigo: int | None) -> None:
        self.codigo_escolhido = codigo
        self._ok.setEnabled(codigo is not None)
        self.nome.setText("" if codigo is None
                          else f"U+{codigo:04X}  {simbolos.nome_do_caractere(codigo)}")

    def _codigo_digitado(self, texto: str) -> None:
        codigo = simbolos.ler_codigo(texto)
        if codigo is None:
            self._escolher(None)
            return
        indice = simbolos.bloco_do_caractere(codigo)
        if indice is not None and indice != self.bloco.currentIndex():
            self.bloco.setCurrentIndex(indice)
            self.codigo.setText(texto)
        if indice is not None:
            posicao = simbolos.caracteres_do_bloco(indice).index(codigo)
            self.grade.blockSignals(True)
            self.grade.setCurrentCell(posicao // COLUNAS_SIMBOLO, posicao % COLUNAS_SIMBOLO)
            self.grade.blockSignals(False)
        self._escolher(codigo)

    def accept(self) -> None:
        if self.codigo_escolhido is None:
            return
        super().accept()


def pedir_simbolo(pai, recentes: list[int] | None = None) -> int | None:
    d = DialogoSimbolo(pai, recentes)
    try:
        if d.exec() != QDialog.DialogCode.Accepted:
            return None
        return d.codigo_escolhido
    finally:
        d.deleteLater()
