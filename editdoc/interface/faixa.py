"""Faixa de opcoes: abas, grupos de botoes e recolhimento responsivo.

Cada grupo tem dois estados. Expandido: os botoes (em uma ou duas linhas). Recolhido:
um botao com menu, que oferece os mesmos comandos. Quando a janela estreita, os grupos
recolhem na ordem de prioridade (planejamento) ate caber. A combinacao de fonte e
tamanho nunca recolhe: e' a parte que o usuario mais usa.

Os botoes da faixa usam rotulos curtos. O texto completo do comando continua
no menu e na dica (tooltip). Botao nao usa setDefaultAction, porque o Qt copia
o texto da acao para o botao e nao deixa encurtar: cada botao sincroniza com a
acao por sinal.

Abas (M6): Pagina Inicial (Area de transferencia, Fonte, Paragrafo, Estilos e Edicao),
Inserir (Paginas, Tabelas, Ilustracoes, Links, Cabecalho e Rodape), Layout (Configurar Pagina e
Paragrafo: recuos e espacamento), Referencias (Sumario; 0.1.10: Notas de Rodape), Revisao (0.1.6: Comentarios) e Exibir (Mostrar e Zoom). A aba "Cabeçalho e Rodapé"
(M5) so' aparece durante a edicao do cabecalho, como a aba contextual do Word. Cada aba
tem o seu recolhimento; a largura minima da faixa e' a da aba mais larga toda recolhida.

Galeria de estilos (M6): na Pagina Inicial, mostra quantas miniaturas couberem. Ela tem
preferencia sobre o grupo Edicao, como no Word: com a janela estreitando, Edicao
recolhe antes de a galeria encolher (planejamento.recolher_com_galeria). A aba contextual
"Layout da Tabela" so' aparece com o cursor numa tabela (propriedades, linhas e colunas, mesclar,
tamanho da celula, ordenar, bordas e sombreamento); a de imagem fica para depois: os comandos de
imagem estao na aba Inserir e no menu de contexto.

Acessibilidade (M8): cada botao tem nome para o leitor de tela (a dica do comando, nunca o
rotulo curto) e pega foco pelo teclado (Alt ou F10, setas: `dicas_teclas.py`), mas nao no
clique. O titulo dos grupos usa a cor do texto da janela: o cinza "mid" de antes tinha
contraste de 1,6 para 1 sobre o fundo claro.
"""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QColor, QDoubleValidator, QPainter, QPalette
from PySide6.QtWidgets import (QComboBox, QDoubleSpinBox, QFontComboBox, QFrame, QGridLayout,
                               QHBoxLayout, QLabel, QMenu, QStackedWidget, QTabBar, QToolButton, QVBoxLayout,
                               QWidget, QWidgetAction)

from editdoc.edicao import formatacao, tabelas
from editdoc.formato_docx import formas as fx_formas
from editdoc.interface.comandos import (AUTOAJUSTE_DAS_ACOES, BORDAS_DAS_ACOES, FORMATO_DAS_ACOES,
                                        MARGENS_DAS_ACOES, PAPEL_DAS_ACOES, QUEBRA_DAS_ACOES,
                                        QUEBRA_DE_SECAO_DAS_ACOES, SOMBREAMENTO_DAS_ACOES,
                                        Comandos)
from editdoc.interface.galeria_estilos import GaleriaEstilos, GrupoGaleria
from editdoc.interface.partes_rapidas import botao_partes
from editdoc.interface.planejamento import recolher_com_galeria, recolher_grupos
from editdoc.interface.seletor_grade import SeletorDeGrade
from editdoc.modelo.pagina import TWIPS_POR_CM

TAMANHOS = (8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72)
MARGEM_FAIXA = 8
_RESPIRO_GRUPO = 14
#: Miniaturas que a galeria quer mostrar antes de o grupo Edicao recolher.
MINIATURAS_PREFERIDAS = 5
MINIATURAS_MINIMAS = 2

#: Rotulo curto de cada botao. O que nao esta aqui usa o texto da acao.
ROTULOS = {
    "colar": "Colar", "recortar": "Recortar", "copiar": "Copiar", "pincel": "Pincel",
    "negrito": "N", "italico": "I", "sublinhado": "S", "tachado": "Tachado",
    "subscrito": "X₂", "sobrescrito": "X²", "aumentar_fonte": "A▲",
    "diminuir_fonte": "A▼", "limpar_formatacao": "Limpar",
    "marcadores": "Marcadores", "numeracao": "Numeração",
    "diminuir_recuo": "◂ Recuo", "aumentar_recuo": "Recuo ▸",
    "alinhar_esquerda": "Esquerda", "centralizar": "Centro",
    "alinhar_direita": "Direita", "justificar": "Justificar",
    "localizar": "Localizar", "substituir": "Substituir", "ir_para": "Ir para",
    "contar_palavras": "Contar palavras",
    "selecionar_tudo": "Selecionar", "quebra_pagina": "Quebra",
    "excluir_tabela": "Excluir tabela", "inserir_imagem": "Imagem",
    "tamanho_imagem": "Tamanho da imagem", "inserir_link": "Link", "remover_link": "Remover link",
    "posicao_tamanho": "Posição",
    "inserir_equacao": "Equação", "editar_equacao": "Editar",
    "inserir_caixa_texto": "Caixa de Texto", "formatar_forma": "Formatar Forma",
    "agrupar_objetos": "Agrupar", "desagrupar_objetos": "Desagrupar",
    "selecionar_objetos": "Selecionar Objetos",
    "editar_texto_forma": "Editar Texto",
    "primeira_diferente": "Primeira página diferente",
    "pares_impares": "Pares e ímpares diferentes",
    "ir_cabecalho": "Ir para o cabeçalho", "ir_rodape": "Ir para o rodapé",
    "fechar_cabecalho": "Fechar cabeçalho e rodapé",
    "painel_estilos": "Estilos", "mostrar_regua": "Régua",
    "painel_navegacao": "Navegação", "marcas_formatacao": "¶",
    "novo_comentario": "Novo comentário", "excluir_comentario": "Excluir",
    "comentario_anterior": "Anterior", "comentario_proximo": "Próximo",
    "mostrar_comentarios": "Mostrar comentários",
    "controlar_alteracoes": "Controlar alterações", "aceitar_revisao": "Aceitar",
    "rejeitar_revisao": "Rejeitar", "revisao_anterior": "Anterior", "revisao_proxima": "Próxima",
    "painel_revisoes": "Painel de revisões", "ortografia": "Ortografia",
    "comparar_documentos": "Comparar",
    "verificar_acessibilidade": "Verificar acessibilidade", "texto_alternativo": "Texto alternativo",
    "estrutura_topicos": "Estrutura de tópicos",
    "inserir_nota_rodape": "Nota de Rodapé", "inserir_nota_fim": "Nota de Fim",
    "proxima_nota": "Próxima", "nota_anterior": "Anterior", "opcoes_notas": "Opções",
    "atualizar_sumario": "Atualizar Sumário",
    "inserir_legenda": "Inserir Legenda", "referencia_cruzada": "Referência Cruzada",
    "atualizar_campos": "Atualizar Campos",
    "marcar_entrada_indice": "Marcar Entrada", "inserir_indice": "Inserir Índice",
    "atualizar_indice": "Atualizar Índice",
    "inserir_citacao": "Inserir Citação", "editar_citacao": "Editar Citação",
    "gerenciar_fontes": "Gerenciar Fontes",
    "propriedades_tabela": "Propriedades", "ordenar_tabela": "Classificar",
    "classificar_paragrafos": "Classificar", "formula_tabela": "Fórmula",
    "converter_tabela_em_texto": "Converter em texto",
    "repetir_cabecalho": "Repetir cabeçalho", "distribuir_colunas": "Distribuir colunas",
    "distribuir_linhas": "Distribuir linhas", "mesclar_celulas": "Mesclar células",
    "dividir_celula": "Dividir células", "inserir_linha_acima": "Linha acima",
    "inserir_linha_abaixo": "Linha abaixo", "inserir_coluna_esquerda": "Coluna à esquerda",
    "inserir_coluna_direita": "Coluna à direita", "excluir_linha": "Excluir linha",
    "excluir_coluna": "Excluir coluna",
    "bordas_pagina": "Bordas da Página", "inserir_data_hora": "Data e Hora",
    "inserir_campo": "Campo", "inserir_simbolo": "Símbolo",
    "mala_fonte": "Selecionar Dados", "mala_campo": "Inserir Campo",
    "mala_previa": "Visualizar Resultados", "mala_primeiro": "|◂", "mala_anterior": "◂",
    "mala_proximo": "▸", "mala_ultimo": "▸|", "mala_ir": "Ir ao Registro",
    "mala_mesclar": "Editar Documentos Individuais", "mala_pdf": "Mesclar em PDF",
}

#: Nome da aba contextual do cabecalho e do rodape.
ABA_CABECALHO = "Cabeçalho e Rodapé"
#: Aba contextual da tabela (so' com o cursor numa tabela).
ABA_TABELA = "Layout da Tabela"
ABA_REVISAO = "Revisão"
#: Notas de rodape e de fim (0.1.10), na ordem do Word (entre Layout e Revisao).
ABA_REFERENCIAS = "Referências"
#: Mala direta, na ordem do Word (entre Referencias e Revisao).
ABA_CORRESPONDENCIAS = "Correspondências"
#: Design (0.1.48), na ordem do Word (depois de Inserir): temas, cores, fontes e plano de fundo.
ABA_DESIGN = "Design"
ABAS = ("Página Inicial", "Inserir", ABA_DESIGN, "Layout", ABA_REFERENCIAS, ABA_CORRESPONDENCIAS, ABA_REVISAO,
        "Exibir", ABA_CABECALHO, ABA_TABELA)


class BotaoAcao(QToolButton):
    """Botao da faixa ligado a um QAction: dispara a acao e reflete o estado dela."""

    def __init__(self, acao: QAction, rotulo: str | None = None) -> None:
        super().__init__()
        self._acao = acao
        self.setText(rotulo or acao.text())
        self.setToolTip(acao.toolTip())
        nome = acao.property("nome_acessivel") or acao.text()
        self.setAccessibleName(str(nome))
        self.setAccessibleDescription(acao.toolTip())
        self.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
        self.setAutoRaise(True)
        # Botao da faixa nao rouba o foco no clique: o teclado continua no documento. Pelo
        # teclado (Alt, F10, setas) ele e' alcancado (M8).
        self.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.setCheckable(acao.isCheckable())
        self.clicked.connect(acao.trigger)
        acao.changed.connect(self._sincronizar)
        self._sincronizar()

    def _sincronizar(self) -> None:
        self.setEnabled(self._acao.isEnabled())
        self.setChecked(self._acao.isChecked())


class BotaoPincel(BotaoAcao):
    """O botao do Pincel: um clique liga para um uso; o duplo clique deixa ligado ate' o Esc."""

    def __init__(self, acao: QAction, acao_fixa: QAction, rotulo: str | None = None) -> None:
        super().__init__(acao, rotulo)
        self._acao_fixa = acao_fixa
        self.setToolTip(f"{acao.toolTip()}. Duplo clique: vários trechos, até o Esc")

    def mouseDoubleClickEvent(self, ev) -> None:  # noqa: N802 - nome do Qt
        # Sem chamar o pai: o segundo clique nao desliga o que o primeiro ligou.
        self._acao_fixa.trigger()
        ev.accept()


def _botao(comandos: Comandos, id_: str) -> BotaoAcao:
    if id_ == "pincel":
        return BotaoPincel(comandos.acao("pincel"), comandos.acao("pincel_fixo"), ROTULOS.get(id_))
    return BotaoAcao(comandos.acao(id_), ROTULOS.get(id_))


def _botao_colar(comandos: Comandos) -> BotaoAcao:
    """Colar (0.1.43): o clique cola do jeito das Opcoes; a seta abre os modos e o Colar especial."""
    c = comandos
    botao = _botao(c, "colar")
    menu = QMenu(botao)
    for i in ("colar_manter", "colar_mesclar", "colar_texto"):
        menu.addAction(c.acao(i))
    menu.addSeparator()
    menu.addAction(c.acao("colar_especial"))
    botao.setMenu(menu)
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
    botao.setAccessibleDescription(f"{botao.accessibleDescription()}. A seta abre os modos de colar.")
    return botao


#: Nome falado do botao de menu cujo rotulo e' abreviado.
_NOMES_DE_MENU = {"Transf.": "Área de transferência", "Acessib.": "Acessibilidade"}


def _sem_indicador(botao: QToolButton) -> None:
    """O rotulo ja' traz o "▾": tira a setinha que o estilo desenha no canto do botao, que com
    o botao mais largo que o texto aparecia solta, longe do rotulo (0.1.46)."""
    botao.setStyleSheet("QToolButton::menu-indicator { image: none; width: 0px; }")


def _menu(texto: str, acoes: list[QAction]) -> QToolButton:
    botao = QToolButton()
    _sem_indicador(botao)
    botao.setText(f"{texto} ▾")
    botao.setAccessibleName(_NOMES_DE_MENU.get(texto, texto))
    botao.setAccessibleDescription("Abre um menu com: " + ", ".join(
        str(a.property("nome_acessivel") or a.text()) for a in acoes))
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
    botao.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
    botao.setAutoRaise(True)
    botao.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    menu = QMenu(botao)
    for acao in acoes:
        menu.addAction(acao)
    botao.setMenu(menu)
    return botao


def _menu_formas(comandos: Comandos, extras: list[QAction] | None = None) -> QToolButton:
    """Botao "Formas" (Formas 2): um submenu por grupo da galeria (`fx_formas.CATEGORIAS`) e, no
    fim, o que for pedido em `extras`."""
    c = comandos
    botao = QToolButton()
    _sem_indicador(botao)
    botao.setText("Formas ▾")
    botao.setAccessibleName("Formas")
    grupos = [rotulo for _chave, rotulo in fx_formas.CATEGORIAS]
    botao.setAccessibleDescription("Abre um menu com os grupos: " + ", ".join(grupos))
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
    botao.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
    botao.setAutoRaise(True)
    botao.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    menu = QMenu(botao)
    for chave, rotulo in fx_formas.CATEGORIAS:
        sub = menu.addMenu(rotulo)
        for t in fx_formas.FORMAS_DO_MENU:
            if t.categoria == chave:
                sub.addAction(c.acao(f"forma_{t.chave}"))
    if extras:
        menu.addSeparator()
        for acao in extras:
            menu.addAction(acao)
    botao.setMenu(menu)
    return botao


def _menu_numero_de_pagina(comandos: Comandos) -> QToolButton:
    """Botao "Número de Página" com os submenus de posicao, campo no cursor e formato."""
    c = comandos
    botao = QToolButton()
    _sem_indicador(botao)
    botao.setText("Número de Página ▾")
    botao.setToolTip("Número de página no cabeçalho ou no rodapé")
    botao.setAccessibleName("Número de Página")
    botao.setAccessibleDescription("Abre o menu de número de página: posição, campo e formato")
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
    botao.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
    botao.setAutoRaise(True)
    botao.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    menu = QMenu(botao)
    topo = menu.addMenu("Início da página")
    for id_ in ("numero_topo_esquerda", "numero_topo_centro", "numero_topo_direita"):
        topo.addAction(c.acao(id_))
    fim = menu.addMenu("Fim da página")
    for id_ in ("numero_rodape_esquerda", "numero_rodape_centro", "numero_rodape_direita",
                "numero_x_de_y"):
        fim.addAction(c.acao(id_))
    menu.addSeparator()
    menu.addAction(c.acao("campo_pagina"))
    menu.addAction(c.acao("campo_total"))
    menu.addSeparator()
    formato = menu.addMenu("Formato do número")
    for id_ in FORMATO_DAS_ACOES:
        formato.addAction(c.acao(id_))
    menu.addAction(c.acao("numero_inicial"))
    botao.setMenu(menu)
    return botao


def _botao_de_lista(comandos: Comandos, id_: str) -> BotaoAcao:
    """Marcadores ou Numeracao (0.1.4): o clique liga e desliga, a seta abre a galeria, como no
    Word. A Numeracao traz tambem a lista de varios niveis e o valor do numero."""
    c = comandos
    botao = _botao(c, id_)
    menu = QMenu(botao)
    if id_ == "marcadores":
        for i in ("marcador_redondo", "marcador_vazado", "marcador_quadrado"):
            menu.addAction(c.acao(i))
    else:
        for i in ("numero_decimal_ponto", "numero_decimal_parentese", "numero_letra_minuscula",
                  "numero_letra_maiuscula", "numero_romano_minusculo", "numero_romano_maiusculo"):
            menu.addAction(c.acao(i))
        varios = menu.addMenu("Lista de vários níveis")
        for i in ("multinivel_decimal", "multinivel_capitulo", "multinivel_titulos"):
            varios.addAction(c.acao(i))
        menu.addSeparator()
        for i in ("reiniciar_numeracao", "continuar_numeracao", "definir_valor_numeracao"):
            menu.addAction(c.acao(i))
        menu.addSeparator()
        menu.addAction(c.acao("definir_formato_lista"))
    if id_ == "marcadores":
        menu.addSeparator()
    menu.addAction(c.acao("ajustar_recuos_lista"))
    botao.setMenu(menu)
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
    botao.setAccessibleDescription(f"{botao.accessibleDescription()}. A seta abre a galeria.")
    return botao


def _linha(widgets: list[QWidget]) -> QWidget:
    corpo = QWidget()
    linha = QHBoxLayout(corpo)
    linha.setContentsMargins(0, 0, 0, 0)
    linha.setSpacing(2)
    for widget in widgets:
        linha.addWidget(widget)
    return corpo


#: Folga lateral (px, somada nos dois lados) dos botoes com rotulo de texto, e altura minima de
#: qualquer botao da faixa: o texto nao fica colado na borda do botao (0.1.46).
_FOLGA_ROTULO = 10
_ALTURA_BOTAO = 26
_ESPACO_ENTRE_BOTOES = 3


def _duas_linhas(cima: list[QWidget], baixo: list[QWidget], compacto: bool = False) -> QWidget:
    """Corpo de grupo em duas linhas (o estado intermediario do Word).

    Os botoes ficam numa grade: o de cima e o de baixo da mesma coluna ganham a mesma largura
    (a do maior) e o texto vai centralizado, entao as duas linhas se alinham (0.1.46). O botao
    so' de simbolo (B, I, A+...) nao ganha folga lateral; o de rotulo, sim. `compacto` (o grupo
    Fonte, que nunca recolhe) mantem as linhas independentes e juntas, como antes."""
    corpo = QWidget()
    if compacto:
        vertical = QVBoxLayout(corpo)
        vertical.setContentsMargins(0, 0, 0, 0)
        vertical.setSpacing(1)
        for widgets in (cima, baixo):
            linha = _linha(widgets)
            linha.layout().addStretch(1)
            vertical.addWidget(linha)
        return corpo
    grade = QGridLayout(corpo)
    grade.setContentsMargins(0, 0, 0, 0)
    grade.setHorizontalSpacing(_ESPACO_ENTRE_BOTOES)
    grade.setVerticalSpacing(2)
    colunas = max(len(cima), len(baixo))
    for col in range(colunas):
        par = [(linha, widgets[col]) for linha, widgets in enumerate((cima, baixo))
               if col < len(widgets)]
        largura = 0
        for _linha_i, w in par:
            folga = _FOLGA_ROTULO if (isinstance(w, QToolButton) and len(w.text()) > 3) else 0
            largura = max(largura, w.sizeHint().width() + folga)
        for linha_i, w in par:
            if isinstance(w, QToolButton):
                w.setMinimumWidth(largura)
                w.setMinimumHeight(_ALTURA_BOTAO)
            grade.addWidget(w, linha_i, col)
    grade.setColumnStretch(colunas, 1)
    return corpo


class GrupoFaixa(QWidget):
    """Um grupo com titulo. `fixo` nunca recolhe; `corpo` e `menu` se alternam.

    Sem `menu`, o grupo nunca recolhe.
    """

    def __init__(self, titulo: str, corpo: QWidget, menu: QWidget | None,
                 fixo: QWidget | None = None) -> None:
        super().__init__()
        self._titulo = QLabel(titulo)
        self._titulo.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        self._titulo.setStyleSheet("font-size: 8pt;")
        self._separador = True  # a linha fina no canto direito (a ultima do conjunto a tira)
        self._corpo = corpo
        self._menu = menu
        self._fixo = fixo
        self._recolhido = False

        linha = QHBoxLayout()
        linha.setContentsMargins(0, 0, 0, 0)
        linha.setSpacing(4)
        if fixo is not None:
            linha.addWidget(fixo)
        linha.addWidget(corpo)
        if menu is not None:
            linha.addWidget(menu)

        vertical = QVBoxLayout(self)
        vertical.setContentsMargins(_RESPIRO_GRUPO // 2, 2, _RESPIRO_GRUPO // 2, 0)
        vertical.setSpacing(0)
        vertical.addLayout(linha)
        vertical.addWidget(self._titulo)
        self.recolher(False)

    def titulo(self) -> str:
        return self._titulo.text()

    def paintEvent(self, evento) -> None:  # noqa: N802 - nome do Qt
        super().paintEvent(evento)
        if self._separador:
            pintor = QPainter(self)
            cor = QColor(self.palette().color(QPalette.ColorRole.Mid))
            cor.setAlpha(150)
            pintor.setPen(cor)
            x = self.width() - 1
            pintor.drawLine(x, 4, x, max(4, self.height() - 6))
            pintor.end()

    def largura(self, recolhido: bool) -> int:
        """Largura que o grupo ocupa no estado pedido, sem depender de qual esta visivel."""
        corpo = self._menu if (recolhido and self._menu is not None) else self._corpo
        fixo = self._fixo.sizeHint().width() + 4 if self._fixo is not None else 0
        conteudo = fixo + corpo.sizeHint().width()
        return max(self._titulo.sizeHint().width(), conteudo) + _RESPIRO_GRUPO

    def recolher(self, valor: bool) -> None:
        valor = bool(valor) and self._menu is not None
        self._recolhido = valor
        self._corpo.setVisible(not valor)
        if self._menu is not None:
            self._menu.setVisible(valor)

    def recolhido(self) -> bool:
        return self._recolhido


class LinhaDeGrupos(QWidget):
    """O conteudo de uma aba: grupos lado a lado e a ordem em que recolhem.

    `galeria`: o grupo de estilos (so' na Pagina Inicial), que encolhe junto.
    """

    def __init__(self, grupos: list[GrupoFaixa], prioridade: list[GrupoFaixa],
                 galeria: GrupoGaleria | None = None, posicao_galeria: int = 0) -> None:
        super().__init__()
        self.grupos = grupos
        self.prioridade = prioridade
        self.galeria = galeria
        linha = QHBoxLayout(self)
        linha.setContentsMargins(0, 0, 0, 0)
        linha.setSpacing(6)
        if grupos:
            grupos[-1]._separador = False
        for i, grupo in enumerate(grupos):
            if galeria is not None and i == posicao_galeria:
                linha.addWidget(galeria)
            linha.addWidget(grupo)
        if galeria is not None and posicao_galeria >= len(grupos):
            linha.addWidget(galeria)
        linha.addStretch(1)

    def _espacos(self) -> int:
        n = len(self.grupos) + (1 if self.galeria is not None else 0)
        return 6 * max(0, n - 1)

    def minimo(self) -> int:
        """Largura com tudo recolhido."""
        total = sum(g.largura(True) for g in self.grupos) + self._espacos()
        if self.galeria is not None:
            total += self.galeria.largura(0)
        return total

    def ajustar(self, disponivel: int) -> None:
        disponivel -= self._espacos()
        expandidos = [g.largura(False) for g in self.grupos]
        recolhidos = [g.largura(True) for g in self.grupos]
        ordem = [self.grupos.index(g) for g in self.prioridade]
        if self.galeria is None:
            estados = recolher_grupos(expandidos, recolhidos, ordem, disponivel)
        else:
            maximo = max(1, self.galeria.galeria.quantidade())
            larguras = [self.galeria.largura(n) for n in range(maximo + 1)]
            estados, n = recolher_com_galeria(expandidos, recolhidos, ordem, larguras,
                                              min(MINIATURAS_PREFERIDAS, maximo),
                                              min(MINIATURAS_MINIMAS, maximo), disponivel)
            self.galeria.definir(n)
        for grupo, recolhido in zip(self.grupos, estados):
            grupo.recolher(recolhido)

    def recolhidos(self) -> list[bool]:
        return [g.recolhido() for g in self.grupos]


def _campo_medida(sufixo: str, maximo: float, passo: float, minimo: float = 0.0) -> QDoubleSpinBox:
    campo = QDoubleSpinBox()
    campo.setRange(minimo, maximo)
    campo.setDecimals(1 if sufixo == " pt" else 2)
    campo.setSingleStep(passo)
    campo.setSuffix(sufixo)
    campo.setKeyboardTracking(False)
    campo.setButtonSymbols(QDoubleSpinBox.ButtonSymbols.UpDownArrows)
    return campo


class Faixa(QFrame):
    def __init__(self, comandos: Comandos, editor, botao_arquivo: QWidget | None = None) -> None:
        super().__init__()
        self._editor = editor
        self._comandos = comandos
        c = comandos
        self.setFrameShape(QFrame.Shape.NoFrame)

        # -- fonte: os dois controles ficam sempre visiveis
        self.familia = QFontComboBox()
        self.familia.setMaximumWidth(150)
        self.familia.currentFontChanged.connect(self._familia_escolhida)

        self.tamanho = QComboBox()
        self.tamanho.setEditable(True)
        self.tamanho.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.tamanho.addItems([f"{t:g}" for t in TAMANHOS])
        self.tamanho.setMaximumWidth(64)
        validador = QDoubleValidator(1.0, 400.0, 1)
        validador.setNotation(QDoubleValidator.Notation.StandardNotation)
        self.tamanho.lineEdit().setValidator(validador)
        self.tamanho.activated.connect(self._tamanho_escolhido)
        self.tamanho.lineEdit().returnPressed.connect(self._tamanho_digitado)

        self._abas = QTabBar()
        self._conteudo = QStackedWidget()
        self._linhas: list[LinhaDeGrupos | QWidget] = []
        self._pagina_inicial = self._montar_pagina_inicial(c)
        self._inserir = self._montar_inserir(c)
        self._design = self._montar_design(c)
        self._layout = self._montar_layout(c)
        self._referencias = self._montar_referencias(c)
        self._correspondencias = self._montar_correspondencias(c)
        self._revisao = self._montar_revisao(c)
        self._exibir = self._montar_exibir(c)
        self._tabela = self._montar_tabela(c)
        cabecalho_linha = _linha([
            _menu_numero_de_pagina(c),
            _botao(c, "primeira_diferente"),
            _botao(c, "pares_impares"),
            _botao(c, "vincular_anterior"),
            _botao(c, "ir_cabecalho"),
            _botao(c, "ir_rodape"),
            _botao(c, "fechar_cabecalho"),
        ])
        cabecalho_linha.layout().addStretch(1)
        cabecalho_linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._cabecalho = cabecalho_linha
        # Compatibilidade (M1): os grupos da Pagina Inicial.
        self._grupos = self._pagina_inicial.grupos
        self._prioridade = self._pagina_inicial.prioridade

        topo = QHBoxLayout()
        topo.setContentsMargins(0, 0, 0, 0)
        #: Arquivo, Desfazer e Refazer: o que fica acima das abas (dicas A, 1 e 2).
        self.topo_widgets: list[QWidget] = []
        if botao_arquivo is not None:
            topo.addWidget(botao_arquivo)
            self.topo_widgets.append(botao_arquivo)
        for id_ in ("desfazer", "refazer"):
            botao = _botao(c, id_)
            topo.addWidget(botao)
            self.topo_widgets.append(botao)
        for nome in ABAS:
            self._abas.addTab(nome)
        self._abas.setTabVisible(ABAS.index(ABA_CABECALHO), False)
        self._abas.setTabVisible(ABAS.index(ABA_TABELA), False)
        self._abas.setExpanding(False)
        self._aba_antes_da_faixa = 0
        self._aba_antes_da_tabela = 0
        topo.addWidget(self._abas, 1)

        # Na ordem de ABAS: o indice da aba e' o da pagina do QStackedWidget.
        for widget in (self._pagina_inicial, self._inserir, self._design, self._layout,
                       self._referencias,
                       self._correspondencias, self._revisao, self._exibir, self._cabecalho,
                       self._tabela):
            self._conteudo.addWidget(widget)
        self._abas.currentChanged.connect(self._conteudo.setCurrentIndex)
        self._abas.currentChanged.connect(self._lembrar_aba)
        if hasattr(editor, "cursorPositionChanged"):
            editor.cursorPositionChanged.connect(self._cursor_na_tabela)
        if hasattr(editor, "modoFaixaAlterado"):
            editor.modoFaixaAlterado.connect(self._modo_da_faixa)

        vertical = QVBoxLayout(self)
        vertical.setContentsMargins(MARGEM_FAIXA, 4, MARGEM_FAIXA, 4)
        vertical.setSpacing(2)
        vertical.addLayout(topo)
        vertical.addWidget(self._conteudo)

        # A largura minima e' a da aba mais larga com tudo recolhido: abaixo disso nada cabe.
        minimo = max(linha.minimo() for linha in self._linhas_responsivas()) + 2 * MARGEM_FAIXA
        self.setMinimumWidth(minimo)
        self.ajustar()

    # -- abas -----------------------------------------------------------------
    def _montar_pagina_inicial(self, c: Comandos) -> LinhaDeGrupos:
        fonte_fixo = _linha([self.familia, self.tamanho])
        fonte_corpo = _duas_linhas(
            [_botao(c, i) for i in ("aumentar_fonte", "diminuir_fonte", "limpar_formatacao")],
            [_botao(c, i) for i in ("negrito", "italico", "sublinhado", "tachado", "subscrito",
                                    "sobrescrito")], compacto=True)
        espacos = [c.acao(i) for i in ("espaco_1", "espaco_115", "espaco_15", "espaco_2")]
        paragrafo_corpo = _duas_linhas(
            [_botao_de_lista(c, "marcadores"), _botao_de_lista(c, "numeracao")]
            + [_botao(c, i) for i in ("diminuir_recuo", "aumentar_recuo")]
            + [_menu("Espaçamento", espacos), _botao(c, "classificar_paragrafos")],
            [_botao(c, i) for i in ("alinhar_esquerda", "centralizar", "alinhar_direita",
                                    "justificar", "marcas_formatacao")])
        clipboard = GrupoFaixa(
            "Área de transferência",
            _duas_linhas([_botao_colar(c), _botao(c, "recortar")],
                         [_botao(c, "copiar"), _botao(c, "pincel")]),
            _menu("Transf.", [c.acao(i) for i in (
                "colar", "colar_manter", "colar_mesclar", "colar_texto", "colar_especial",
                "recortar", "copiar", "pincel", "pincel_fixo")]))
        fonte = GrupoFaixa(
            "Fonte", fonte_corpo,
            _menu("Fonte", [c.acao(i) for i in (
                "negrito", "italico", "sublinhado", "tachado", "subscrito", "sobrescrito",
                "aumentar_fonte", "diminuir_fonte", "limpar_formatacao", "limpar_caractere")]),
            fixo=fonte_fixo)
        paragrafo = GrupoFaixa(
            "Parágrafo", paragrafo_corpo,
            _menu("Parágrafo", [c.acao(i) for i in (
                "marcadores", "numeracao", "diminuir_recuo", "aumentar_recuo",
                "alinhar_esquerda", "centralizar", "alinhar_direita", "justificar",
                "espaco_1", "espaco_115", "espaco_15", "espaco_2", "classificar_paragrafos",
                "marcas_formatacao")]))
        edicao = GrupoFaixa(
            "Edição", _linha([_botao(c, i) for i in ("localizar", "substituir", "ir_para",
                                                       "selecionar_tudo")]),
            _menu("Edição", [c.acao(i) for i in ("localizar", "substituir", "ir_para",
                                                  "selecionar_tudo")]))
        extras = [c.acao(i) for i in ("criar_estilo", "modificar_estilo", "atualizar_estilo",
                                      "limpar_formatacao", "painel_estilos")]
        self.galeria = GaleriaEstilos(extras)
        self.grupo_estilos = GrupoGaleria(self.galeria, extras)
        linha = LinhaDeGrupos([clipboard, fonte, paragrafo, edicao],
                              # O primeiro da lista e' o primeiro a recolher.
                              [edicao, clipboard, paragrafo, fonte],
                              galeria=self.grupo_estilos, posicao_galeria=3)
        self._linhas.append(linha)
        return linha

    def _montar_inserir(self, c: Comandos) -> LinhaDeGrupos:
        # Tabela: grade de escolha ou dialogo.
        self.seletor_grade = SeletorDeGrade()
        self.seletor_grade.escolhido.connect(self._grade_escolhida)
        self._botao_tabela = QToolButton()
        _sem_indicador(self._botao_tabela)
        self._botao_tabela.setText("Tabela ▾")
        self._botao_tabela.setToolTip("Inserir tabela")
        self._botao_tabela.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self._botao_tabela.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
        self._botao_tabela.setAutoRaise(True)
        self._botao_tabela.setAccessibleName("Tabela")
        self._botao_tabela.setAccessibleDescription("Abre a grade para escolher o tamanho da "
                                                    "tabela, ou o diálogo Inserir tabela")
        self._botao_tabela.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        self.menu_tabela = QMenu(self._botao_tabela)
        grade_acao = QWidgetAction(self.menu_tabela)
        grade_acao.setDefaultWidget(self.seletor_grade)
        self.menu_tabela.addAction(grade_acao)
        self.menu_tabela.addAction(c.acao("inserir_tabela"))
        self.menu_tabela.addAction(c.acao("converter_texto_em_tabela"))
        self._botao_tabela.setMenu(self.menu_tabela)
        linhas_colunas = ("inserir_linha_acima", "inserir_linha_abaixo", "inserir_coluna_esquerda",
                          "inserir_coluna_direita", "excluir_linha", "excluir_coluna")
        paginas = GrupoFaixa("Páginas", _linha([_botao(c, "quebra_pagina")]),
                             _menu("Páginas", [c.acao("quebra_pagina")]))
        tabela = GrupoFaixa(
            "Tabelas", _duas_linhas(
                [self._botao_tabela, _botao(c, "excluir_tabela")],
                [_menu("Linhas e colunas", [c.acao(i) for i in linhas_colunas]),
                 _menu("Mesclar", [c.acao("mesclar_celulas"), c.acao("dividir_celula")])]),
            _menu("Tabelas", [c.acao(i) for i in ("inserir_tabela", "converter_texto_em_tabela",
                                                  *linhas_colunas,
                                                  "mesclar_celulas", "dividir_celula",
                                                  "excluir_tabela")]))
        ilustracoes = GrupoFaixa(
            "Ilustrações", _duas_linhas([_botao(c, "inserir_imagem")], [_botao(c, "tamanho_imagem")]),
            _menu("Ilustrações", [c.acao("inserir_imagem"), c.acao("tamanho_imagem")]))
        links = GrupoFaixa(
            "Links", _duas_linhas([_botao(c, "inserir_link")], [_botao(c, "remover_link")]),
            _menu("Links", [c.acao("inserir_link"), c.acao("remover_link"), c.acao("abrir_link")]))
        cabecalho = GrupoFaixa(
            "Cabeçalho e Rodapé", _duas_linhas(
                [_menu("Cabeçalho", [c.acao("editar_cabecalho"), c.acao("remover_cabecalho")]),
                 _menu("Rodapé", [c.acao("editar_rodape"), c.acao("remover_rodape")])],
                [_menu_numero_de_pagina(c)]),
            _menu("Cabeçalho e Rodapé", [c.acao(i) for i in (
                "editar_cabecalho", "remover_cabecalho", "editar_rodape", "remover_rodape",
                "numero_topo_centro", "numero_rodape_centro", "numero_x_de_y")]))
        # Texto e simbolos (0.1.44): data e hora, campo e simbolo. A equacao (sem numero de versao
        # ainda) mora aqui, como no Word (Simbolos), sem grupo novo: um grupo a mais tira a
        # largura dos outros e recolhe o das Paginas antes da hora.
        texto = GrupoFaixa(
            "Texto e Símbolos", _duas_linhas(
                [_botao(c, "inserir_data_hora"), _botao(c, "inserir_campo"),
                 _botao(c, "inserir_equacao")],
                [_botao(c, "inserir_simbolo"), botao_partes(c, self._editor),
                 _botao(c, "editar_equacao")]),
            _menu("Texto e Símbolos", [c.acao(i) for i in (
                "inserir_data_hora", "inserir_campo", "inserir_simbolo", "inserir_equacao",
                "editar_equacao", "partes_salvar", "partes_expandir")]))
        # Formas e caixas de texto (0.1.45).
        formas = GrupoFaixa(
            "Formas", _duas_linhas(
                [_menu_formas(c), _botao(c, "inserir_caixa_texto")],
                [_botao(c, "formatar_forma"),
                 _menu("Organizar", [c.acao(i) for i in (
                     "forma_para_frente", "forma_para_tras", "selecionar_objetos", "agrupar_objetos",
                     "desagrupar_objetos", "objetos_esquerda", "objetos_centro", "objetos_direita",
                     "objetos_topo", "objetos_meio", "objetos_base", "objetos_distribuir_h",
                     "objetos_distribuir_v", "objetos_a_selecao", "objetos_a_pagina",
                     "objetos_a_margem")])]),
            _menu_formas(c, [c.acao(i) for i in ("inserir_caixa_texto", "formatar_forma",
                                                  "editar_texto_forma", "forma_para_frente",
                                                  "forma_para_tras", "selecionar_objetos",
                                                  "agrupar_objetos", "desagrupar_objetos")]))
        linha = LinhaDeGrupos([paginas, tabela, ilustracoes, formas, links, cabecalho, texto],
                              [formas, texto, ilustracoes, links, tabela, paginas, cabecalho])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _montar_design(self, c: Comandos) -> LinhaDeGrupos:
        """Design (0.1.48): temas, cores, fontes e cor da pagina; ver `faixa_design.py`."""
        from editdoc.interface import faixa_design
        return faixa_design.montar(self, c)

    def _montar_layout(self, c: Comandos) -> LinhaDeGrupos:
        linhas_de_texto = ("linhas_nenhum", "linhas_continua", "linhas_pagina", "linhas_secao",
                           "linhas_suprimir", "linhas_opcoes")
        pagina = GrupoFaixa(
            "Configurar Página", _duas_linhas(
                [_menu("Margens", [c.acao(i) for i in MARGENS_DAS_ACOES]),
                 _menu("Orientação", [c.acao("retrato"), c.acao("paisagem")]),
                 _menu("Números de linha", [c.acao(i) for i in linhas_de_texto])],
                [_menu("Tamanho", [c.acao(i) for i in PAPEL_DAS_ACOES]),
                 _menu("Quebras", [c.acao(i) for i in ("quebra_pagina",
                                                       *QUEBRA_DE_SECAO_DAS_ACOES)])]),
            _menu("Página", [c.acao(i) for i in (*MARGENS_DAS_ACOES, "retrato", "paisagem",
                                                 *PAPEL_DAS_ACOES, "quebra_pagina",
                                                 *QUEBRA_DE_SECAO_DAS_ACOES, *linhas_de_texto)]))
        # Plano de fundo (0.1.44): marca d'agua e bordas da pagina.
        plano = GrupoFaixa(
            "Plano de Fundo da Página", _duas_linhas(
                [_menu("Marca d'água", [c.acao("marca_dagua"), c.acao("marca_dagua_remover")])],
                [_botao(c, "bordas_pagina")]),
            _menu("Plano de fundo", [c.acao(i) for i in (
                "marca_dagua", "marca_dagua_remover", "bordas_pagina")]))
        # Paragrafo: recuos (cm) e espacamento (pt) do paragrafo do cursor.
        self.recuo_esquerdo = _campo_medida(" cm", 20.0, 0.25, -5.0)
        self.recuo_direito = _campo_medida(" cm", 20.0, 0.25, -5.0)
        self.espaco_antes = _campo_medida(" pt", 400.0, 6.0)
        self.espaco_depois = _campo_medida(" pt", 400.0, 6.0)
        for campo, dica in ((self.recuo_esquerdo, "Recuo à esquerda"),
                            (self.recuo_direito, "Recuo à direita"),
                            (self.espaco_antes, "Espaçamento antes do parágrafo"),
                            (self.espaco_depois, "Espaçamento depois do parágrafo")):
            campo.setToolTip(dica)
            campo.setAccessibleName(dica)
            campo.valueChanged.connect(self._paragrafo_alterado)
        paragrafo = GrupoFaixa(
            "Parágrafo", _duas_linhas(
                [QLabel("Recuar:"), QLabel("Esquerda"), self.recuo_esquerdo, QLabel("Direita"),
                 self.recuo_direito],
                [QLabel("Espaçar:"), QLabel("Antes"), self.espaco_antes, QLabel("Depois"),
                 self.espaco_depois]),
            None)
        # Organizar (0.1.9): quebra de texto e posicao do objeto selecionado, como no Word.
        quebras = [c.acao(i) for i in QUEBRA_DAS_ACOES]
        organizar = GrupoFaixa(
            "Organizar", _duas_linhas([_menu("Quebra de texto", quebras)],
                                      [_botao(c, "posicao_tamanho")]),
            _menu("Organizar", [*quebras, c.acao("posicao_tamanho")]))
        linha = LinhaDeGrupos([pagina, plano, paragrafo, organizar], [organizar, plano, pagina])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _montar_referencias(self, c: Comandos) -> LinhaDeGrupos:
        """Referencias (0.1.10): os grupos Sumario e Notas de Rodape, como no Word."""
        atualizar = _botao(c, "atualizar_sumario")
        menu_atualizar = QMenu(atualizar)
        menu_atualizar.addAction(c.acao("atualizar_sumario"))
        menu_atualizar.addAction(c.acao("atualizar_numeros_sumario"))
        atualizar.setMenu(menu_atualizar)
        atualizar.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        atualizar.setAccessibleDescription(
            f"{atualizar.accessibleDescription()}. A seta abre Atualizar só os números de página.")
        sumario = GrupoFaixa(
            "Sumário", _duas_linhas(
                [_menu("Sumário", [c.acao("inserir_sumario"), c.acao("inserir_sumario_com_titulo"),
                                   c.acao("marcar_entrada_sumario")])],
                [atualizar]),
            _menu("Sumário", [c.acao(i) for i in (
                "inserir_sumario", "inserir_sumario_com_titulo", "marcar_entrada_sumario",
                "atualizar_sumario", "atualizar_numeros_sumario")]))
        indice = _menu("Índice de Ilustrações", [c.acao(i) for i in (
            "inserir_indice_ilustracoes", "atualizar_indice_ilustracoes",
            "atualizar_numeros_indice_ilustracoes")])
        legendas = GrupoFaixa(
            "Legendas", _duas_linhas(
                [_botao(c, "inserir_legenda"), _botao(c, "referencia_cruzada")],
                [indice, _botao(c, "atualizar_campos")]),
            _menu("Legendas", [c.acao(i) for i in (
                "inserir_legenda", "referencia_cruzada", "inserir_indice_ilustracoes",
                "atualizar_indice_ilustracoes", "atualizar_numeros_indice_ilustracoes",
                "atualizar_campos")]))
        indice_remissivo = GrupoFaixa(
            "Índice", _duas_linhas(
                [_botao(c, "marcar_entrada_indice"), _botao(c, "inserir_indice")],
                [_botao(c, "atualizar_indice")]),
            _menu("Índice", [c.acao(i) for i in (
                "marcar_entrada_indice", "inserir_indice", "atualizar_indice")]))
        citacoes = GrupoFaixa(
            "Citações e Bibliografia", _duas_linhas(
                [_botao(c, "inserir_citacao"), _botao(c, "editar_citacao"),
                 _botao(c, "gerenciar_fontes")],
                [_menu("Estilo", [c.acao(i) for i in (
                    "estilo_citacao_abnt", "estilo_citacao_apa", "estilo_citacao_numerico")]),
                 _menu("Bibliografia", [c.acao(i) for i in (
                     "inserir_bibliografia", "inserir_referencias", "atualizar_bibliografia")])]),
            _menu("Citações", [c.acao(i) for i in (
                "inserir_citacao", "editar_citacao", "gerenciar_fontes", "estilo_citacao_abnt",
                "estilo_citacao_apa", "estilo_citacao_numerico", "inserir_bibliografia",
                "inserir_referencias", "atualizar_bibliografia")]))
        notas = GrupoFaixa(
            "Notas de Rodapé", _duas_linhas(
                [_botao(c, "inserir_nota_rodape"), _botao(c, "inserir_nota_fim")],
                [_botao(c, "proxima_nota"), _botao(c, "nota_anterior"),
                 _botao(c, "opcoes_notas")]),
            _menu("Notas de Rodapé", [c.acao(i) for i in (
                "inserir_nota_rodape", "inserir_nota_fim", "proxima_nota", "nota_anterior",
                "opcoes_notas")]))
        linha = LinhaDeGrupos([sumario, notas, citacoes, legendas, indice_remissivo],
                              [indice_remissivo, legendas, citacoes, notas, sumario])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _montar_correspondencias(self, c: Comandos) -> LinhaDeGrupos:
        """Correspondencias: mala direta, como no Word (fonte, campos, visualizar, concluir)."""
        dados = GrupoFaixa(
            "Mala Direta", _duas_linhas(
                [_botao(c, "mala_fonte")], [_botao(c, "mala_campo")]),
            _menu("Mala Direta", [c.acao("mala_fonte"), c.acao("mala_campo")]))
        visualizar = GrupoFaixa(
            "Visualizar Resultados", _duas_linhas(
                [_botao(c, "mala_previa"), _botao(c, "mala_ir")],
                [_botao(c, "mala_primeiro"), _botao(c, "mala_anterior"), _botao(c, "mala_proximo"),
                 _botao(c, "mala_ultimo")]),
            _menu("Visualizar Resultados", [c.acao(i) for i in (
                "mala_previa", "mala_ir", "mala_primeiro", "mala_anterior", "mala_proximo",
                "mala_ultimo")]))
        concluir_acoes = [c.acao("mala_mesclar"), c.acao("mala_pdf")]
        concluir = GrupoFaixa(
            "Concluir", _duas_linhas([_menu("Concluir e Mesclar", concluir_acoes)], []),
            _menu("Concluir e Mesclar", concluir_acoes))
        linha = LinhaDeGrupos([dados, visualizar, concluir], [concluir, visualizar, dados])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _montar_revisao(self, c: Comandos) -> LinhaDeGrupos:
        """Revisao (0.1.6): o grupo Comentarios, como no Word."""
        botao_excluir = _botao(c, "excluir_comentario")
        menu = QMenu(botao_excluir)
        menu.addAction(c.acao("excluir_comentario"))
        menu.addAction(c.acao("excluir_todos_comentarios"))
        botao_excluir.setMenu(menu)
        botao_excluir.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        botao_excluir.setAccessibleDescription(
            f"{botao_excluir.accessibleDescription()}. A seta abre Excluir todos.")
        comentarios = GrupoFaixa(
            "Comentários", _duas_linhas(
                [_botao(c, "novo_comentario"), botao_excluir, _botao(c, "mostrar_comentarios")],
                [_botao(c, "comentario_anterior"), _botao(c, "comentario_proximo"),
                 _botao(c, "responder_comentario"), _botao(c, "resolver_comentario")]),
            _menu("Comentários", [c.acao(i) for i in (
                "novo_comentario", "responder_comentario", "editar_comentario",
                "resolver_comentario", "excluir_comentario", "excluir_todos_comentarios",
                "comentario_anterior", "comentario_proximo", "mostrar_comentarios")]))
        controle = self._grupo_controle(c)
        alteracoes = self._grupo_alteracoes(c)
        # Comparar (0.1.43): como no Word, depois de Alteracoes.
        comparar = GrupoFaixa("Comparar", _duas_linhas([_botao(c, "comparar_documentos")], []),
                              _menu("Comparar", [c.acao("comparar_documentos")]))
        # Revisao de texto (0.1.36): o botao Ortografia (F7), como no Word.
        botao_ortografia = _botao(c, "ortografia")
        # Contar palavras (0.1.42): na segunda linha, como o Word.
        texto = GrupoFaixa(
            "Revisão de texto", _duas_linhas([botao_ortografia], [_botao(c, "contar_palavras")]),
            _menu("Texto", [c.acao("ortografia"), c.acao("contar_palavras")]))
        # Recolhe primeiro o grupo Controle, depois Alteracoes, depois Comentarios e, por
        # ultimo, a Revisao de texto.
        # Acessibilidade (0.1.45): verificar e o texto alternativo, depois de Comparar.
        acessibilidade = GrupoFaixa(
            "Acessibilidade", _duas_linhas([_botao(c, "verificar_acessibilidade")],
                                           [_botao(c, "texto_alternativo")]),
            _menu("Acessib.", [c.acao("verificar_acessibilidade"), c.acao("texto_alternativo")]))
        linha = LinhaDeGrupos([texto, comentarios, controle, alteracoes, comparar, acessibilidade],
                              [acessibilidade, comparar, controle, alteracoes, comentarios, texto])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _grupo_controle(self, c: Comandos) -> GrupoFaixa:
        """Controle de alteracoes (0.1.13): ligar, o modo de exibicao e o painel, como no Word."""
        modos = ("modo_simples", "modo_todas", "modo_sem", "modo_original")
        botao_modo = _menu("Exibir", [c.acao(i) for i in (*modos, "imprimir_marcacoes")])
        botao_modo.setAccessibleName("Exibir para revisão")
        botao_modo.setToolTip("Como as alterações aparecem: Marcação simples, Toda a marcação, "
                              "Sem marcação ou Original")
        return GrupoFaixa(
            "Controle", _duas_linhas(
                [_botao(c, "controlar_alteracoes")],
                [botao_modo, _botao(c, "painel_revisoes")]),
            _menu("Controle", [c.acao(i) for i in (
                "controlar_alteracoes", *modos, "imprimir_marcacoes", "painel_revisoes")]))

    def _grupo_alteracoes(self, c: Comandos) -> GrupoFaixa:
        """Aceitar e rejeitar (a atual, todas, as de um autor), anterior e proxima (0.1.13)."""
        def com_menu(id_, ids):
            botao = _botao(c, id_)
            menu = QMenu(botao)
            for i in ids:
                menu.addAction(c.acao(i))
            botao.setMenu(menu)
            botao.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
            botao.setAccessibleDescription(
                f"{botao.accessibleDescription()}. A seta abre Todas e De um autor.")
            return botao
        aceitar = com_menu("aceitar_revisao", ("aceitar_revisao", "aceitar_todas",
                                               "aceitar_do_autor"))
        rejeitar = com_menu("rejeitar_revisao", ("rejeitar_revisao", "rejeitar_todas",
                                                 "rejeitar_do_autor"))
        return GrupoFaixa(
            "Alterações", _duas_linhas(
                [aceitar, rejeitar],
                [_botao(c, "revisao_anterior"), _botao(c, "revisao_proxima")]),
            _menu("Alterações", [c.acao(i) for i in (
                "aceitar_revisao", "aceitar_todas", "aceitar_do_autor", "rejeitar_revisao",
                "rejeitar_todas", "rejeitar_do_autor", "revisao_anterior", "revisao_proxima")]))

    def _montar_exibir(self, c: Comandos) -> LinhaDeGrupos:
        mostrar = GrupoFaixa(
            "Mostrar", _duas_linhas(
                [_botao(c, "mostrar_regua"), _botao(c, "painel_navegacao")],
                [_botao(c, "marcas_formatacao"), _botao(c, "painel_estilos")]),
            _menu("Mostrar", [c.acao(i) for i in ("mostrar_regua", "painel_navegacao",
                                                  "marcas_formatacao", "painel_estilos")]))
        zoom = GrupoFaixa(
            "Zoom", _duas_linhas(
                [_botao(c, "zoom_100"), _botao(c, "zoom_pagina"), _botao(c, "ampliar")],
                [_botao(c, "zoom_varias"), _botao(c, "zoom_largura"), _botao(c, "reduzir")]),
            _menu("Zoom", [c.acao(i) for i in ("zoom_100", "zoom_pagina", "zoom_varias",
                                               "zoom_largura", "ampliar", "reduzir")]))
        estrutura = GrupoFaixa(
            "Estrutura", _duas_linhas([_botao(c, "estrutura_topicos")], []),
            _menu("Estrutura", [c.acao("estrutura_topicos")]))
        linha = LinhaDeGrupos([mostrar, estrutura, zoom], [zoom, estrutura, mostrar])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _montar_tabela(self, c: Comandos) -> LinhaDeGrupos:
        """Layout da Tabela: a aba contextual, na ordem do Word (Tabela, Linhas e Colunas,
        Mesclar, Tamanho da Célula, Dados, Bordas e Sombreamento)."""
        tabela = GrupoFaixa(
            "Tabela", _duas_linhas([_botao(c, "propriedades_tabela")], [_botao(c, "excluir_tabela")]),
            _menu("Tabela", [c.acao(i) for i in ("propriedades_tabela", "excluir_tabela")]))
        linhas_colunas = GrupoFaixa(
            "Linhas e Colunas", _duas_linhas(
                [_botao(c, i) for i in ("inserir_linha_acima", "inserir_linha_abaixo", "excluir_linha")],
                [_botao(c, i) for i in ("inserir_coluna_esquerda", "inserir_coluna_direita",
                                        "excluir_coluna")]),
            _menu("Linhas e Colunas", [c.acao(i) for i in (
                "inserir_linha_acima", "inserir_linha_abaixo", "excluir_linha",
                "inserir_coluna_esquerda", "inserir_coluna_direita", "excluir_coluna")]))
        mesclar = GrupoFaixa(
            "Mesclar", _duas_linhas([_botao(c, "mesclar_celulas")], [_botao(c, "dividir_celula")]),
            _menu("Mesclar", [c.acao(i) for i in ("mesclar_celulas", "dividir_celula")]))
        autoajuste = _menu("Autoajuste", [c.acao(i) for i in AUTOAJUSTE_DAS_ACOES])
        autoajuste.setToolTip("Como a largura das colunas acompanha o texto e a janela")
        tamanho = GrupoFaixa(
            "Tamanho da Célula", _duas_linhas(
                [autoajuste, _botao(c, "distribuir_colunas")], [_botao(c, "distribuir_linhas")]),
            _menu("Tamanho", [c.acao(i) for i in (*AUTOAJUSTE_DAS_ACOES, "distribuir_colunas",
                                                  "distribuir_linhas")]))
        dados = GrupoFaixa(
            "Dados", _duas_linhas([_botao(c, "ordenar_tabela"), _botao(c, "formula_tabela")],
                                  [_botao(c, "repetir_cabecalho"),
                                   _botao(c, "converter_tabela_em_texto")]),
            _menu("Dados", [c.acao(i) for i in ("ordenar_tabela", "formula_tabela",
                                                "repetir_cabecalho", "converter_tabela_em_texto")]))
        bordas = _menu("Bordas", [c.acao(i) for i in (*BORDAS_DAS_ACOES, "bordas_dialogo")])
        bordas.menu().insertSeparator(c.acao("bordas_dialogo"))
        bordas.setToolTip("Bordas das células selecionadas")
        sombreamento = _menu("Sombreamento", [c.acao(i) for i in (
            *SOMBREAMENTO_DAS_ACOES, "sombreamento_cor", "sombreamento_nenhum")])
        sombreamento.menu().insertSeparator(c.acao("sombreamento_cor"))
        sombreamento.setToolTip("Cor de fundo das células selecionadas")
        borda_e_cor = GrupoFaixa(
            "Bordas e Sombreamento", _duas_linhas([bordas], [sombreamento]),
            _menu("Bordas", [c.acao(i) for i in ("bordas_todas", "bordas_externas", "bordas_nenhuma",
                                                 "bordas_dialogo", "sombreamento_cor",
                                                 "sombreamento_nenhum")]))
        linha = LinhaDeGrupos(
            [tabela, linhas_colunas, mesclar, tamanho, dados, borda_e_cor],
            [borda_e_cor, dados, tamanho, mesclar, linhas_colunas, tabela])
        linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
        self._linhas.append(linha)
        return linha

    def _linhas_responsivas(self) -> list[LinhaDeGrupos]:
        return [x for x in self._linhas if isinstance(x, LinhaDeGrupos)]

    # -- recolhimento -------------------------------------------------------
    def ajustar(self) -> None:
        disponivel = self.width() - 2 * MARGEM_FAIXA
        for linha in self._linhas_responsivas():
            margens = linha.layout().contentsMargins()
            linha.ajustar(disponivel - margens.left() - margens.right())

    def recolhidos(self) -> list[bool]:
        """Grupos da Pagina Inicial recolhidos (Area de transferencia, Fonte, Paragrafo, Edicao)."""
        return self._pagina_inicial.recolhidos()

    def recolhidos_da_aba(self, nome: str) -> list[bool]:
        linha = self._linha_da_aba(nome)
        return linha.recolhidos() if linha is not None else []

    def _linha_da_aba(self, nome: str):
        return {"Página Inicial": self._pagina_inicial, "Inserir": self._inserir,
                ABA_DESIGN: self._design, "Layout": self._layout, ABA_REFERENCIAS: self._referencias, ABA_REVISAO: self._revisao,
                "Exibir": self._exibir, ABA_TABELA: self._tabela}.get(nome)

    def grupos_da_aba(self, nome: str) -> list[str]:
        """Os titulos dos grupos da aba, na ordem em que aparecem."""
        linha = self._linha_da_aba(nome)
        return [g.titulo() for g in linha.grupos] if linha is not None else []

    def comandos_da_aba(self, nome: str) -> list[str]:
        """Os ids dos comandos que a aba oferece (em botao ou em menu)."""
        linha = self._linha_da_aba(nome)
        if linha is None:
            return []
        ids = {acao: id_ for id_, acao in self._comandos._acoes.items()}
        achadas = [b._acao for b in linha.findChildren(BotaoAcao)]
        for menu in linha.findChildren(QMenu):
            achadas.extend(menu.actions())
        return sorted({ids[a] for a in achadas if a in ids})

    def miniaturas_visiveis(self) -> int:
        """Quantas miniaturas a galeria mostra (0 = recolhida no botao Estilos)."""
        return self.grupo_estilos.miniaturas()

    def resizeEvent(self, evento) -> None:  # noqa: N802 - nome do Qt
        super().resizeEvent(evento)
        self.ajustar()

    def _modo_da_faixa(self) -> None:
        """Entrou na edicao do cabecalho: mostra a aba contextual; saiu: esconde e volta."""
        editando = self._editor.editando_faixa() is not None
        indice = ABAS.index(ABA_CABECALHO)
        if editando and not self._abas.isTabVisible(indice):
            self._aba_antes_da_faixa = self._abas.currentIndex()
            self._abas.setTabVisible(indice, True)
            self._abas.setCurrentIndex(indice)
        elif not editando and self._abas.isTabVisible(indice):
            if self._abas.currentIndex() == indice:
                self._abas.setCurrentIndex(self._aba_antes_da_faixa)
            self._abas.setTabVisible(indice, False)

    def _lembrar_aba(self, indice: int) -> None:
        """A aba fixa que estava aberta: para onde voltar quando a contextual da tabela some."""
        if self._abas.tabText(indice) not in (ABA_TABELA, ABA_CABECALHO):
            self._aba_antes_da_tabela = indice

    def _cursor_na_tabela(self) -> None:
        """Layout da Tabela (aba contextual): aparece com o cursor numa tabela e some fora dela;
        se estava aberta, a faixa volta para a aba de antes."""
        em_tabela = self._editor.textCursor().currentTable() is not None
        indice = ABAS.index(ABA_TABELA)
        visivel = self._abas.isTabVisible(indice)
        if em_tabela and not visivel:
            self._abas.setTabVisible(indice, True)
        elif not em_tabela and visivel:
            if self._abas.currentIndex() == indice:
                self._abas.setCurrentIndex(self._aba_antes_da_tabela)
            self._abas.setTabVisible(indice, False)

    def aba_atual(self) -> str:
        return self._abas.tabText(self._abas.currentIndex())

    def abas_visiveis(self) -> list[str]:
        return [self._abas.tabText(i) for i in range(self._abas.count())
                if self._abas.isTabVisible(i)]

    def abrir_aba(self, nome: str) -> None:
        """Mostra a aba pelo nome ("Página Inicial", "Inserir", "Layout", "Exibir")."""
        for i in range(self._abas.count()):
            if self._abas.tabText(i) == nome:
                self._abas.setCurrentIndex(i)
                return

    # -- layout: paragrafo ------------------------------------------------------
    def mostrar_paragrafo(self, esquerdo_tw: int, direito_tw: int, antes_tw: int,
                          depois_tw: int) -> None:
        """Valores do paragrafo do cursor nos campos (sem disparar a edicao)."""
        for campo, valor in ((self.recuo_esquerdo, esquerdo_tw / TWIPS_POR_CM),
                             (self.recuo_direito, direito_tw / TWIPS_POR_CM),
                             (self.espaco_antes, antes_tw / 20.0),
                             (self.espaco_depois, depois_tw / 20.0)):
            if abs(campo.value() - valor) > 1e-6:
                campo.blockSignals(True)
                campo.setValue(valor)
                campo.blockSignals(False)

    def _paragrafo_alterado(self, _valor=None) -> None:
        campo = self.sender()
        if campo is self.recuo_esquerdo:
            formatacao.definir_paragrafo(self._editor, esquerdo_tw=round(campo.value() * TWIPS_POR_CM))
        elif campo is self.recuo_direito:
            formatacao.definir_paragrafo(self._editor, direito_tw=round(campo.value() * TWIPS_POR_CM))
        elif campo is self.espaco_antes:
            formatacao.definir_paragrafo(self._editor, antes_tw=round(campo.value() * 20))
        elif campo is self.espaco_depois:
            formatacao.definir_paragrafo(self._editor, depois_tw=round(campo.value() * 20))

    # -- tabela ---------------------------------------------------------------
    def _grade_escolhida(self, linhas: int, colunas: int) -> None:
        self.menu_tabela.close()
        tabelas.inserir_tabela(self._editor, linhas, colunas)
        self._editor.setFocus()

    # -- fonte --------------------------------------------------------------
    def _familia_escolhida(self, fonte) -> None:
        formatacao.definir_familia(self._editor, fonte.family())
        self._editor.setFocus()

    def _tamanho_escolhido(self, indice: int) -> None:
        self._aplicar_tamanho(self.tamanho.itemText(indice))

    def _tamanho_digitado(self) -> None:
        self._aplicar_tamanho(self.tamanho.currentText())

    def _aplicar_tamanho(self, texto: str) -> None:
        try:
            pontos = float(texto.replace(",", "."))
        except ValueError:
            return
        formatacao.definir_tamanho(self._editor, pontos)
        self._editor.setFocus()
