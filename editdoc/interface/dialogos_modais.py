"""Todo dialogo modal do programa passa por estas funcoes.

Regra do CLAUDE.md: um dialogo modal aberto numa suite trava a suite. Por isso os
testes trocam estas funcoes por respostas programadas, e a janela nunca chama
QMessageBox nem QFileDialog diretamente. O nome de cada funcao diz a pergunta.
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox,
                               QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit,
                               QListWidget, QMessageBox, QPushButton, QRadioButton, QSpinBox,
                               QVBoxLayout, QWidget)

from editdoc import APP
from editdoc.modelo.pagina import CORPO_MINIMO_TW, TWIPS_POR_CM, Pagina

FILTRO_DOCX = "Documento Word (*.docx)"
FILTRO_ODT = "Documento OpenDocument (*.odt)"
FILTRO_RTF = "Rich Text Format (*.rtf)"
#: Abrir aceita os dois formatos (0.1.42); o primeiro filtro mostra os dois juntos.
FILTRO_ABRIR = ("Documentos (*.docx *.odt *.rtf);;" + FILTRO_DOCX + ";;" + FILTRO_ODT + ";;"
                + FILTRO_RTF)
EXTENSAO = ".docx"
FILTRO_IMAGEM = "Imagens (*.png *.jpg *.jpeg *.gif *.bmp)"
#: Maior lado de imagem no dialogo de tamanho, em cm (o maior papel tem 176 cm).
IMAGEM_MAXIMA_CM = 100.0


def _caixa(pai: QWidget | None, titulo: str, texto: str,
           icone=QMessageBox.Icon.Question) -> QMessageBox:
    caixa = QMessageBox(pai)
    caixa.setWindowTitle(f"{titulo} - {APP}")
    caixa.setText(texto)
    caixa.setIcon(icone)
    return caixa


def pedir_abrir_arquivo(pai: QWidget | None) -> str | None:
    caminho, _filtro = QFileDialog.getOpenFileName(pai, "Abrir documento", "", FILTRO_ABRIR)
    return caminho or None


def pedir_salvar_arquivo(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Salvar como", sugestao, FILTRO_DOCX)
    if not caminho:
        return None
    if not caminho.lower().endswith(EXTENSAO):
        caminho += EXTENSAO
    return caminho


def confirmar(pai: QWidget | None, titulo: str, texto: str) -> bool:
    caixa = _caixa(pai, titulo, texto)
    sim = caixa.addButton("Sim", QMessageBox.ButtonRole.YesRole)
    caixa.addButton("Não", QMessageBox.ButtonRole.NoRole)
    caixa.setDefaultButton(sim)
    caixa.exec()
    return caixa.clickedButton() is sim


def avisar(pai: QWidget | None, titulo: str, texto: str) -> None:
    caixa = _caixa(pai, titulo, texto, QMessageBox.Icon.Warning)
    caixa.addButton("OK", QMessageBox.ButtonRole.AcceptRole)
    caixa.exec()


def mostrar_detalhes(pai: QWidget | None, titulo: str, texto: str) -> None:
    caixa = _caixa(pai, titulo, texto, QMessageBox.Icon.Information)
    caixa.addButton("OK", QMessageBox.ButtonRole.AcceptRole)
    caixa.exec()


def pedir_perda(pai: QWidget | None, nome: str, linhas: list[str]) -> str:
    """'salvar', 'copia' ou 'cancelar'. `linhas` sao os textos dos avisos com perda."""
    texto = (f"Salvar \"{nome}\" vai apagar do arquivo:\n\n- "
             + "\n- ".join(linhas)
             + "\n\nSalvar mesmo assim, salvar uma cópia em outro arquivo ou cancelar?")
    caixa = _caixa(pai, "Salvar", texto, QMessageBox.Icon.Warning)
    salvar = caixa.addButton("Salvar mesmo assim", QMessageBox.ButtonRole.AcceptRole)
    copia = caixa.addButton("Salvar cópia", QMessageBox.ButtonRole.ActionRole)
    cancelar = caixa.addButton("Cancelar", QMessageBox.ButtonRole.RejectRole)
    caixa.setDefaultButton(cancelar)
    caixa.exec()
    clicado = caixa.clickedButton()
    if clicado is salvar:
        return "salvar"
    if clicado is copia:
        return "copia"
    return "cancelar"


def texto_da_falha_na_conferencia(nome: str, log: str) -> str:
    """O que o usuario le quando a releitura do arquivo gravado nao bate (0.1.11)."""
    return (f"Não foi possível salvar \"{nome}\".\n\n"
            "Antes de substituir um arquivo, o EditDoc grava uma cópia e a lê de volta. "
            "Desta vez a cópia lida não ficou igual ao documento na tela, e por isso nada foi "
            "substituído: o arquivo original NÃO foi alterado, e o documento continua aberto "
            "aqui, com as suas alterações.\n\n"
            "Você pode salvar essa cópia, sem a conferência, em outro arquivo e abri-la no Word "
            "para conferir. O detalhe técnico foi registrado no log do EditDoc:\n" + log)


def pedir_falha_na_conferencia(pai: QWidget | None, nome: str, log: str) -> str:
    """'copia' (salvar a copia nao conferida em outro arquivo) ou 'fechar'."""
    caixa = _caixa(pai, "Salvar", texto_da_falha_na_conferencia(nome, log),
                   QMessageBox.Icon.Warning)
    copia = caixa.addButton("Salvar cópia não conferida...", QMessageBox.ButtonRole.ActionRole)
    fechar = caixa.addButton("Fechar", QMessageBox.ButtonRole.RejectRole)
    caixa.setDefaultButton(fechar)
    caixa.exec()
    return "copia" if caixa.clickedButton() is copia else "fechar"


def pedir_sobrescrever(pai: QWidget | None, nome: str) -> bool:
    """True para gravar por cima de uma alteracao feita no disco por outro programa."""
    texto = (f"\"{nome}\" foi alterado por outro programa depois de aberto aqui.\n\n"
             "Salvar por cima apaga essa alteração. Sobrescrever?")
    caixa = _caixa(pai, "Arquivo alterado", texto, QMessageBox.Icon.Warning)
    sobrescrever = caixa.addButton("Sobrescrever", QMessageBox.ButtonRole.AcceptRole)
    caixa.addButton("Cancelar", QMessageBox.ButtonRole.RejectRole)
    caixa.exec()
    return caixa.clickedButton() is sobrescrever


def pedir_descartar(pai: QWidget | None, nome: str) -> str:
    """'salvar', 'descartar' ou 'cancelar', ao fechar um documento com alteracoes."""
    texto = f"\"{nome}\" tem alterações que não foram salvas."
    caixa = _caixa(pai, "Fechar documento", texto)
    salvar = caixa.addButton("Salvar", QMessageBox.ButtonRole.AcceptRole)
    descartar = caixa.addButton("Descartar", QMessageBox.ButtonRole.DestructiveRole)
    cancelar = caixa.addButton("Cancelar", QMessageBox.ButtonRole.RejectRole)
    caixa.setDefaultButton(salvar)
    caixa.exec()
    clicado = caixa.clickedButton()
    if clicado is salvar:
        return "salvar"
    if clicado is descartar:
        return "descartar"
    return "cancelar"


def _botoes_ok(dialogo: QDialog) -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


def pedir_tamanho_tabela(pai: QWidget | None, maximo_linhas: int = 2000,
                         maximo_colunas: int = 63) -> tuple[int, int] | None:
    """(linhas, colunas) da tabela nova, ou None se cancelar."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Inserir tabela - {APP}")
    grade = QFormLayout(dialogo)
    colunas = QSpinBox()
    colunas.setRange(1, maximo_colunas)
    colunas.setValue(5)
    linhas = QSpinBox()
    linhas.setRange(1, maximo_linhas)
    linhas.setValue(2)
    grade.addRow("Número de colunas:", colunas)
    grade.addRow("Número de linhas:", linhas)
    grade.addRow(_botoes_ok(dialogo))
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return linhas.value(), colunas.value()


def pedir_dividir_celulas(pai: QWidget | None, colunas: int, linhas: int, varias: bool,
                          maximo_colunas: int = 63,
                          maximo_linhas: int = 2000) -> tuple[int, int, bool] | None:
    """Dividir células (0.1.41), como o Word: número de colunas e de linhas; com varias celulas
    selecionadas, "Mesclar células antes de dividir" (marcado por padrao). (colunas, linhas,
    mesclar antes) ou None se cancelar."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Dividir células - {APP}")
    grade = QFormLayout(dialogo)
    campo_colunas = QSpinBox()
    campo_colunas.setRange(1, maximo_colunas)
    campo_colunas.setValue(colunas)
    campo_colunas.setAccessibleName("Número de colunas")
    campo_linhas = QSpinBox()
    campo_linhas.setRange(1, maximo_linhas)
    campo_linhas.setValue(linhas)
    campo_linhas.setAccessibleName("Número de linhas")
    mesclar = QCheckBox("Mesclar células antes de dividir")
    mesclar.setChecked(True)
    grade.addRow("Número de colunas:", campo_colunas)
    grade.addRow("Número de linhas:", campo_linhas)
    if varias:
        grade.addRow(mesclar)
    grade.addRow(_botoes_ok(dialogo))
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return campo_colunas.value(), campo_linhas.value(), mesclar.isChecked()


def pedir_propriedades_tabela(pai: QWidget | None, atual) -> dict | None:
    """Propriedades da tabela (`tabelas_layout.Propriedades`): so' o que o usuario mudou, nas
    chaves de `tabelas_layout.aplicar_propriedades`, ou None se cancelar."""
    from editdoc.interface.dialogo_tabela import DialogoPropriedadesTabela
    dialogo = DialogoPropriedadesTabela(pai, atual)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.mudancas()


def pedir_classificar(pai: QWidget | None, rotulos: list[str], padrao: int, tabela: bool,
                      cabecalho: bool = False, selecao: bool = False):
    """Classificar (0.1.48): `dialogo_classificar.Escolha` (chaves, cabecalho, so' a selecao e o
    separador dos campos) ou None se cancelar."""
    from editdoc.interface.dialogo_classificar import DialogoClassificar
    dialogo = DialogoClassificar(pai, rotulos, padrao, tabela=tabela, cabecalho=cabecalho,
                                 selecao=selecao)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()


def pedir_borda(pai: QWidget | None) -> tuple[str, str, int, str | None] | None:
    """Estilo da borda: (onde, estilo, espessura em oitavos de ponto, cor ou None) ou None."""
    from editdoc.interface.dialogo_tabela import DialogoBorda
    dialogo = DialogoBorda(pai)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()


def pedir_cor(pai: QWidget | None, titulo: str, atual: str = "FFFFFF") -> str | None:
    """Uma cor "RRGGBB" ou None se cancelar."""
    from PySide6.QtGui import QColor
    from PySide6.QtWidgets import QColorDialog
    cor = QColorDialog.getColor(QColor("#" + atual), pai, titulo)
    return cor.name().lstrip("#").upper() if cor.isValid() else None


def pedir_arquivo_imagem(pai: QWidget | None) -> str | None:
    caminho, _filtro = QFileDialog.getOpenFileName(pai, "Inserir imagem", "", FILTRO_IMAGEM)
    return caminho or None


def pedir_tamanho_imagem(pai: QWidget | None, largura_cm: float,
                         altura_cm: float) -> tuple[float, float] | None:
    """Novo (largura, altura) em cm. Com a proporcao travada (padrao), um campo segue o outro."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Tamanho da imagem - {APP}")
    grade = QFormLayout(dialogo)
    proporcao = altura_cm / largura_cm if largura_cm > 0 else 1.0
    campos = []
    for valor in (largura_cm, altura_cm):
        spin = QDoubleSpinBox()
        spin.setRange(0.1, IMAGEM_MAXIMA_CM)
        spin.setDecimals(2)
        spin.setSingleStep(0.1)
        spin.setSuffix(" cm")
        spin.setValue(round(valor, 2))
        campos.append(spin)
    largura, altura = campos
    travar = QCheckBox("Manter a proporção")
    travar.setChecked(True)
    ocupado = [False]

    def seguir(origem: QDoubleSpinBox, destino: QDoubleSpinBox, fator: float) -> None:
        if travar.isChecked() and not ocupado[0]:
            ocupado[0] = True
            destino.setValue(origem.value() * fator)
            ocupado[0] = False

    largura.valueChanged.connect(lambda _v: seguir(largura, altura, proporcao))
    altura.valueChanged.connect(lambda _v: seguir(altura, largura, 1 / proporcao))
    grade.addRow("Largura:", largura)
    grade.addRow("Altura:", altura)
    grade.addRow(travar)
    grade.addRow(_botoes_ok(dialogo))
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return largura.value(), altura.value()


def pedir_margens(pai: QWidget | None, atual: Pagina) -> Pagina | None:
    """Margens em centimetros, para a pagina `atual`. None se cancelar ou se nao couber texto."""
    pedido = pedir_configurar_pagina(pai, atual, varias_secoes=False)
    return None if pedido is None else pedido[0]


def pedir_configurar_pagina(pai: QWidget | None, atual: Pagina,
                            varias_secoes: bool = False) -> tuple[Pagina, bool] | None:
    """Margens em centimetros (e, com secoes, 0.1.12, "Aplicar a: Esta seção / Documento
    inteiro"). (pagina, documento inteiro) ou None se cancelar ou se nao couber texto."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Margens personalizadas - {APP}")
    grade = QFormLayout(dialogo)
    campos: dict[str, QDoubleSpinBox] = {}
    valores = (("Superior", atual.margem_sup_tw), ("Inferior", atual.margem_inf_tw),
               ("Esquerda", atual.margem_esq_tw), ("Direita", atual.margem_dir_tw))
    for rotulo, twips in valores:
        spin = QDoubleSpinBox()
        spin.setRange(0.0, 10.0)
        spin.setDecimals(2)
        spin.setSingleStep(0.1)
        spin.setSuffix(" cm")
        spin.setValue(round(twips / TWIPS_POR_CM, 2))
        grade.addRow(f"{rotulo}:", spin)
        campos[rotulo] = spin
    aplicar = None
    if varias_secoes:
        from PySide6.QtWidgets import QComboBox
        aplicar = QComboBox()
        aplicar.addItems(["Esta seção", "Documento inteiro"])
        aplicar.setAccessibleName("Aplicar a")
        grade.addRow("Aplicar a:", aplicar)
    dialogo._aplicar = aplicar  # o teste escolhe "Documento inteiro" por aqui
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    grade.addRow(botoes)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None

    def twips(rotulo: str) -> int:
        return round(campos[rotulo].value() * TWIPS_POR_CM)

    novo = atual.com_margens(twips("Superior"), twips("Inferior"),
                             twips("Esquerda"), twips("Direita"))
    if not novo.valida():
        avisar(pai, "Margens", "As margens deixam pouco espaço para o texto. "
               f"O corpo precisa ter pelo menos {CORPO_MINIMO_TW / TWIPS_POR_CM:.0f} cm "
               "de largura e de altura.")
        return None
    return novo, aplicar is not None and aplicar.currentIndex() == 1


def pedir_numero_inicial(pai: QWidget | None, atual: int | None,
                         maximo: int = 32767) -> tuple[bool, int | None]:
    """Numero da primeira pagina. (False, None) se cancelar; (True, None) = comecar em 1
    sem numero fixo (continua); (True, n) = comecar em n."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Numeração de páginas - {APP}")
    grade = QFormLayout(dialogo)
    fixo = QCheckBox("Começar em:")
    fixo.setChecked(atual is not None)
    valor = QSpinBox()
    valor.setRange(0, maximo)
    valor.setValue(atual if atual is not None else 1)
    valor.setEnabled(atual is not None)
    valor.setAccessibleName("Número da primeira página")
    fixo.toggled.connect(valor.setEnabled)
    grade.addRow(fixo, valor)
    grade.addRow(_botoes_ok(dialogo))
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return False, None
    return True, (valor.value() if fixo.isChecked() else None)


def pedir_valor_numeracao(pai: QWidget | None, atual: int, maximo: int = 32767) -> int | None:
    """Definir valor de numeracao (0.1.4): o numero deste item. None se cancelar."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Definir valor de numeração - {APP}")
    grade = QFormLayout(dialogo)
    valor = QSpinBox()
    valor.setRange(0, maximo)
    valor.setValue(max(0, min(int(atual), maximo)))
    valor.setAccessibleName("Definir valor como")
    grade.addRow("Definir valor como:", valor)
    grade.addRow(_botoes_ok(dialogo))
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return valor.value()


def pedir_modo_colar(pai: QWidget | None, atual: str = "manter") -> str | None:
    """Colar especial (0.1.43): "manter", "mesclar" ou "texto". None se cancelar."""
    from editdoc.edicao.colar import MODOS, NOMES_DOS_MODOS
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Colar especial - {APP}")
    dialogo.setAccessibleName("Colar especial")
    coluna = QVBoxLayout(dialogo)
    coluna.addWidget(QLabel("Como colar o que está na área de transferência:"))
    botoes = {}
    for modo in MODOS:
        botao = QRadioButton(NOMES_DOS_MODOS[modo])
        botao.setChecked(modo == atual)
        coluna.addWidget(botao)
        botoes[modo] = botao
    if not any(b.isChecked() for b in botoes.values()):
        botoes["manter"].setChecked(True)
    coluna.addWidget(_botoes_ok(dialogo))
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return next(modo for modo, b in botoes.items() if b.isChecked())


# -- impressao e PDF (M7) -------------------------------------------------------------

FILTRO_PDF = "Documento PDF (*.pdf)"
FILTRO_TXT = "Texto sem formatação (*.txt)"
FILTRO_HTML = "Página da web (*.html)"
FILTRO_MD = "Markdown (*.md)"


@dataclass
class OpcoesPdf:
    #: folhas a exportar, indices a partir de 0
    paginas: list[int]
    #: abrir o PDF no leitor padrao depois de gravar
    abrir: bool = False


def _com_extensao(caminho: str, extensao: str) -> str:
    return caminho if caminho.lower().endswith(extensao) else caminho + extensao


def pedir_opcoes_pdf(pai: QWidget | None, total: int, atual: int,
                     abrir: bool = False) -> OpcoesPdf | None:
    """Paginas (todas, a atual ou um intervalo como "1-3, 5") e "abrir ao terminar"."""
    from editdoc.modelo.intervalo import analisar_intervalo

    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Exportar PDF - {APP}")
    grade = QFormLayout(dialogo)
    todas = QRadioButton(f"Todas ({total} página{'s' if total != 1 else ''})")
    todas.setChecked(True)
    so_atual = QRadioButton(f"Página atual ({atual + 1})")
    intervalo = QRadioButton("Páginas:")
    campo = QLineEdit()
    campo.setPlaceholderText("por exemplo: 1-3, 5")
    campo.setMaxLength(200)
    campo.setAccessibleName("Intervalo de páginas")
    campo.setAccessibleDescription("Por exemplo: 1-3, 5")
    campo.textEdited.connect(lambda _t: intervalo.setChecked(True))
    grade.addRow(todas)
    grade.addRow(so_atual)
    grade.addRow(intervalo, campo)
    abrir_depois = QCheckBox("Abrir o PDF depois de exportar")
    abrir_depois.setChecked(abrir)
    grade.addRow(abrir_depois)
    escolha: list[list[int]] = []

    def aceitar() -> None:
        if todas.isChecked():
            escolha[:] = [list(range(total))]
        elif so_atual.isChecked():
            escolha[:] = [[atual]]
        else:
            paginas = analisar_intervalo(campo.text(), total)
            if paginas is None:
                avisar(dialogo, "Exportar PDF", "Intervalo de páginas inválido. Use números "
                       f"de 1 a {total}, separados por vírgula, como 1-3, 5.")
                campo.setFocus()
                return
            escolha[:] = [paginas]
        dialogo.accept()

    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
    botoes.accepted.connect(aceitar)
    botoes.rejected.connect(dialogo.reject)
    grade.addRow(botoes)
    if dialogo.exec() != QDialog.DialogCode.Accepted or not escolha:
        return None
    return OpcoesPdf(paginas=escolha[0], abrir=abrir_depois.isChecked())


def pedir_salvar_pdf(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Exportar PDF", sugestao, FILTRO_PDF)
    return _com_extensao(caminho, ".pdf") if caminho else None


def pedir_salvar_txt(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Exportar texto", sugestao, FILTRO_TXT)
    return _com_extensao(caminho, ".txt") if caminho else None


def pedir_salvar_html(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Exportar página da web", sugestao,
                                                   FILTRO_HTML)
    return _com_extensao(caminho, ".html") if caminho else None


def pedir_salvar_md(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Exportar Markdown", sugestao, FILTRO_MD)
    return _com_extensao(caminho, ".md") if caminho else None


def pedir_salvar_odt(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Exportar OpenDocument", sugestao,
                                                   FILTRO_ODT)
    return _com_extensao(caminho, ".odt") if caminho else None


def pedir_salvar_rtf(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Exportar Rich Text Format", sugestao,
                                                   FILTRO_RTF)
    return _com_extensao(caminho, ".rtf") if caminho else None


def escolher_pasta(pai: QWidget | None, atual: str = "") -> str | None:
    """Escolher uma pasta (0.1.43: a dos modelos, em Opcoes)."""
    caminho = QFileDialog.getExistingDirectory(pai, "Escolher a pasta dos modelos", atual)
    return caminho or None


def pedir_impressao(pai: QWidget | None, impressora, total: int, atual: int) -> bool:
    """Dialogo Imprimir do sistema: impressora, intervalo, copias e agrupar. True = imprimir."""
    from PySide6.QtPrintSupport import QAbstractPrintDialog, QPrintDialog

    dialogo = QPrintDialog(impressora, pai)
    dialogo.setWindowTitle(f"Imprimir - {APP}")
    opcoes = QAbstractPrintDialog.PrintDialogOption
    dialogo.setOptions(opcoes.PrintPageRange | opcoes.PrintCurrentPage
                       | opcoes.PrintCollateCopies | opcoes.PrintShowPageSize)
    dialogo.setMinMax(1, max(1, total))
    return dialogo.exec() == QDialog.DialogCode.Accepted


def mostrar_previa(dialogo) -> None:
    """A pre-visualizacao e' modal: fica aberta ate' o usuario fechar ou imprimir."""
    dialogo.exec()


# -- preferencias e recuperacao (M8) -------------------------------------------------

def pedir_opcoes(pai: QWidget | None, valores: dict,
                 idiomas: tuple | list | None = None) -> dict | None:
    """Arquivo > Opções. As preferencias escolhidas (com "limpar_recentes"), ou None.
    `idiomas` (0.1.36): os que o corretor ortografico tem; sem eles, os do painel da janela."""
    from editdoc.interface.dialogo_opcoes import DialogoOpcoes

    if idiomas is None:
        corretor = getattr(getattr(pai, "painel", None), "ortografia", None)
        idiomas = corretor.idiomas_disponiveis() if corretor is not None else ()
    dialogo = DialogoOpcoes(valores, pai, idiomas)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.valores()


def mostrar_recuperacao(dialogo) -> None:
    """O dialogo de recuperacao nao e' modal: aparece e o programa segue."""
    dialogo.show()
    dialogo.raise_()
    dialogo.activateWindow()


# -- secoes (0.1.12) -------------------------------------------------------------------

def confirmar_vincular_anterior(pai: QWidget | None) -> bool:
    """Vincular ao anterior apaga o cabecalho (ou rodape) proprio da secao, como no Word."""
    caixa = _caixa(pai, "Vincular ao anterior",
                   "Esta seção tem cabeçalho (ou rodapé) próprio. Vincular ao anterior apaga "
                   "o desta seção e passa a usar o da seção anterior. Continuar?",
                   QMessageBox.Icon.Question)
    sim = caixa.addButton("Vincular", QMessageBox.ButtonRole.YesRole)
    nao = caixa.addButton("Cancelar", QMessageBox.ButtonRole.NoRole)
    caixa.setDefaultButton(nao)
    caixa.exec()
    return caixa.clickedButton() is sim


# -- hiperlinks (0.1.3) ----------------------------------------------------------------

def confirmar_abrir_link(pai: QWidget | None, url: str) -> bool:
    """Endereco que nao e' de pagina da Web nem de e-mail (arquivo, rede, outro programa):
    so' abre com o Sim do usuario. O padrao e' Nao."""
    curto = url if len(url) <= 300 else url[:300] + "…"
    caixa = _caixa(pai, "Abrir link",
                   "Este link não é de uma página da Web nem de e-mail:\n\n"
                   f"{curto}\n\nLinks assim podem abrir arquivos ou programas do computador. "
                   "Abrir mesmo assim?", QMessageBox.Icon.Warning)
    sim = caixa.addButton("Abrir", QMessageBox.ButtonRole.YesRole)
    nao = caixa.addButton("Não abrir", QMessageBox.ButtonRole.NoRole)
    caixa.setDefaultButton(nao)
    caixa.exec()
    return caixa.clickedButton() is sim


def pedir_link(pai: QWidget | None, texto: str, link=None, marcadores=(),
               editar: bool = False):
    """Inserir (ou editar) link: (texto exibido, Link) ou None se cancelar.

    O destino e' um endereco (pagina da Web, e-mail ou arquivo) ou um marcador do documento.
    """
    from PySide6.QtWidgets import QComboBox

    from editdoc.modelo.documento import Link
    from editdoc.ponte_qt.links import endereco_normalizado

    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"{'Editar' if editar else 'Inserir'} link - {APP}")
    grade = QFormLayout(dialogo)
    exibido = QLineEdit(texto.replace(" ", " ").replace(" ", " "))
    exibido.setMaxLength(4000)
    exibido.setAccessibleName("Texto para exibir")
    grade.addRow("&Texto para exibir:", exibido)
    externo = QRadioButton("&Endereço (página da Web, e-mail ou arquivo)")
    endereco = QLineEdit(link.url if link is not None and link.url else "")
    endereco.setPlaceholderText("https://... ou nome@exemplo.com")
    endereco.setMaxLength(2000)
    endereco.setAccessibleName("Endereço do link")
    interno = QRadioButton("&Lugar neste documento (marcador)")
    lista = QComboBox()
    lista.addItems(list(marcadores))
    lista.setAccessibleName("Marcador do documento")
    if link is not None and link.interno() and link.ancora in marcadores:
        lista.setCurrentIndex(list(marcadores).index(link.ancora))
    interno.setEnabled(bool(marcadores))
    lista.setEnabled(bool(marcadores))
    (interno if link is not None and link.interno() and marcadores else externo).setChecked(True)
    endereco.textEdited.connect(lambda _t: externo.setChecked(True))
    lista.activated.connect(lambda _i: interno.setChecked(True))
    grade.addRow(externo)
    grade.addRow("Endereço:", endereco)
    grade.addRow(interno)
    grade.addRow("Marcador:", lista)
    escolha: list = []

    def aceitar() -> None:
        if interno.isChecked() and lista.currentText():
            novo = Link(ancora=lista.currentText(),
                        historico=link.historico if link is not None else True)
        else:
            url = endereco_normalizado(endereco.text())
            if url is None:
                avisar(dialogo, "Link", "Digite o endereço do link ou escolha um marcador.")
                endereco.setFocus()
                return
            novo = Link(url=url, dica=link.dica if link is not None else None,
                        historico=link.historico if link is not None else True)
        mostrado = exibido.text() or (novo.url or novo.ancora or "")
        escolha[:] = [(mostrado, novo)]
        dialogo.accept()

    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
    botoes.accepted.connect(aceitar)
    botoes.rejected.connect(dialogo.reject)
    grade.addRow(botoes)
    exibido.setFocus()
    if dialogo.exec() != QDialog.DialogCode.Accepted or not escolha:
        return None
    return escolha[0]


# -- Ir para e Contar palavras (0.1.42) ---------------------------------------------------------

def montar_dialogo_ir_para(pai: QWidget | None, tipos, tipo_inicial: str, itens_de, total_de,
                           aplicar) -> QDialog:
    """O dialogo Ir para (Ctrl+G), como o do Word: a lista do que procurar a esquerda, o destino
    a direita. `itens_de(tipo)`: a lista de destinos (titulos, marcadores) ou None;
    `total_de(tipo)`: quantos ha'; `aplicar(tipo, valor)`: vai (None) ou devolve a mensagem de
    tela, que o dialogo mostra sem fechar. "Ir para" nao fecha o dialogo quando falha."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Ir para - {APP}")
    lista = QListWidget()
    lista.setAccessibleName("Ir para o quê")
    for id_, rotulo in tipos:
        lista.addItem(rotulo)
        lista.item(lista.count() - 1).setData(Qt.ItemDataRole.UserRole, id_)
    rotulo_do_campo = QLabel()
    rotulo_do_campo.setWordWrap(True)
    texto = QLineEdit()
    texto.setAccessibleName("Número do destino")
    escolha = QComboBox()
    escolha.setEditable(True)
    escolha.setAccessibleName("Destino")
    mensagem = QLabel("")
    mensagem.setAccessibleName("Resultado")
    mensagem.setWordWrap(True)
    ir = QPushButton("Ir para")
    ir.setDefault(True)
    fechar = QPushButton("Fechar")
    fechar.clicked.connect(dialogo.reject)
    dialogo._estado = {"lista": lista, "texto": texto, "escolha": escolha, "mensagem": mensagem,
                       "ir": ir}

    def tipo_atual() -> str:
        item = lista.currentItem()
        return item.data(Qt.ItemDataRole.UserRole) if item is not None else tipos[0][0]

    def trocar_tipo() -> None:
        tipo = tipo_atual()
        mensagem.setText("")
        itens = itens_de(tipo)
        quantos = total_de(tipo)
        rotulo = dict(tipos)[tipo]
        if itens is not None:
            escolha.clear()
            escolha.addItems(itens)
            escolha.setVisible(True)
            texto.setVisible(False)
            rotulo_do_campo.setText(f"{rotulo}: escolha na lista ({quantos}).")
        else:
            escolha.setVisible(False)
            texto.setVisible(True)
            texto.clear()
            rotulo_do_campo.setText(f"{rotulo}: digite o número (1 a {quantos}). Use +n ou "
                                    "-n para andar a partir do cursor." if quantos else
                                    f"O documento não tem {rotulo.lower()}.")

    def vai() -> None:
        tipo = tipo_atual()
        com_lista = not escolha.isHidden()
        valor = escolha.currentText() if com_lista else texto.text()
        if com_lista and escolha.currentIndex() >= 0 and tipo == "titulo":
            valor = str(escolha.currentIndex() + 1)
        problema = aplicar(tipo, valor)
        mensagem.setText(problema or "")
        if problema is None:
            dialogo.accept()

    lista.currentRowChanged.connect(lambda _i: trocar_tipo())
    ir.clicked.connect(vai)
    texto.returnPressed.connect(vai)
    direita = QVBoxLayout()
    direita.addWidget(rotulo_do_campo)
    direita.addWidget(texto)
    direita.addWidget(escolha)
    direita.addWidget(mensagem)
    direita.addStretch(1)
    botoes = QHBoxLayout()
    botoes.addStretch(1)
    botoes.addWidget(ir)
    botoes.addWidget(fechar)
    corpo = QHBoxLayout()
    corpo.addWidget(lista, 1)
    corpo.addLayout(direita, 2)
    coluna = QVBoxLayout(dialogo)
    coluna.addLayout(corpo)
    coluna.addLayout(botoes)
    linha_inicial = next((i for i, (id_, _r) in enumerate(tipos) if id_ == tipo_inicial), 0)
    lista.setCurrentRow(linha_inicial)
    trocar_tipo()
    return dialogo


def pedir_ir_para(pai: QWidget | None, tipos, tipo_inicial: str, itens_de, total_de,
                  aplicar) -> bool:
    """Abre o Ir para; True se foi a algum destino."""
    dialogo = montar_dialogo_ir_para(pai, tipos, tipo_inicial, itens_de, total_de, aplicar)
    return dialogo.exec() == QDialog.DialogCode.Accepted


def montar_dialogo_estatisticas(pai: QWidget | None, calcular) -> QDialog:
    """O dialogo Contar palavras: a lista do que foi contado e "Incluir notas de rodapé, notas de
    fim e caixas de texto". `calcular(incluir)` devolve (Estatisticas, da_selecao)."""
    dialogo = QDialog(pai)
    dialogo.setWindowTitle(f"Contar palavras - {APP}")
    titulo = QLabel()
    grade = QFormLayout()
    valores: dict[str, QLabel] = {}
    incluir = QCheckBox("Incluir notas de rodapé, notas de fim e caixas de texto")
    incluir.setChecked(True)
    fechar = QPushButton("Fechar")
    fechar.setDefault(True)
    fechar.clicked.connect(dialogo.accept)
    dialogo._estado = {"titulo": titulo, "valores": valores, "incluir": incluir}

    def atualizar() -> None:
        estatisticas, selecao = calcular(incluir.isChecked())
        titulo.setText("Contagem da seleção" if selecao else "Contagem do documento")
        incluir.setEnabled(not selecao)
        for rotulo, valor in estatisticas.linhas_do_dialogo():
            texto = f"{valor:,}".replace(",", ".")
            if rotulo in valores:
                valores[rotulo].setText(texto)
            else:
                celula = QLabel(texto)
                celula.setAccessibleName(rotulo)
                celula.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
                valores[rotulo] = celula
                grade.addRow(f"{rotulo}:", celula)

    incluir.toggled.connect(lambda _v: atualizar())
    coluna = QVBoxLayout(dialogo)
    coluna.addWidget(titulo)
    coluna.addLayout(grade)
    coluna.addWidget(incluir)
    coluna.addWidget(fechar, 0, Qt.AlignmentFlag.AlignRight)
    atualizar()
    return dialogo


def mostrar_estatisticas(pai: QWidget | None, calcular) -> None:
    montar_dialogo_estatisticas(pai, calcular).exec()


# -- modelos e propriedades do documento (0.1.43) ----------------------------------------

FILTRO_DOTX = "Modelo do Word (*.dotx)"


def pedir_modelo(pai: QWidget | None, embutidos, do_usuario, pasta) -> tuple | None:
    """Arquivo > Novo a partir de modelo: ("embutido", id), ("arquivo", caminho) ou None."""
    from editdoc.interface.dialogo_modelos import DialogoModelos

    dialogo = DialogoModelos(embutidos, do_usuario, pasta, pai)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()


def pedir_salvar_modelo(pai: QWidget | None, sugestao: str) -> str | None:
    caminho, _filtro = QFileDialog.getSaveFileName(pai, "Salvar como modelo", sugestao,
                                                   FILTRO_DOTX)
    return _com_extensao(caminho, ".dotx") if caminho else None


def pedir_informacoes(pai: QWidget | None, atual) -> dict | None:
    """Arquivo > Informações: os campos como o usuario os deixou (todos; quem chama compara com
    os de antes), ou None se cancelou."""
    from editdoc.interface.dialogo_informacoes import DialogoInformacoes

    dialogo = DialogoInformacoes(atual, pai)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.valores()


def pedir_formula(pai: QWidget | None, formula: str, quadro: str, previa) -> tuple[str, str] | None:
    """Formula de tabela (0.1.48): (formula, formato do numero) ou None se cancelar. `previa`:
    (formula, formato) -> o resultado de agora, para o dialogo mostrar."""
    from editdoc.interface.dialogo_dados_tabela import DialogoFormula
    dialogo = DialogoFormula(pai, formula, quadro, previa)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()


def pedir_texto_em_tabela(pai: QWidget | None, separador: str,
                          colunas: int) -> tuple[str, int] | None:
    """Converter texto em tabela (0.1.48): (separador, colunas) ou None se cancelar."""
    from editdoc.interface.dialogo_dados_tabela import DialogoTextoEmTabela
    dialogo = DialogoTextoEmTabela(pai, separador, colunas)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()


def pedir_tabela_em_texto(pai: QWidget | None) -> str | None:
    """Converter tabela em texto (0.1.48): o separador ou None se cancelar."""
    from editdoc.interface.dialogo_dados_tabela import DialogoTabelaEmTexto
    dialogo = DialogoTabelaEmTexto(pai)
    if dialogo.exec() != QDialog.DialogCode.Accepted:
        return None
    return dialogo.escolha()
