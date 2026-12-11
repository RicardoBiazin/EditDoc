"""A aba Design da faixa (0.1.48): Formatacao do Documento (Temas, Cores, Fontes) e Plano de Fundo
da Pagina (Marca d'agua, Cor da Pagina, Bordas da Pagina), na ordem do Word.

Marca d'agua e Bordas da Pagina sao os mesmos comandos da aba Layout (`marca_dagua`,
`marca_dagua_remover`, `bordas_pagina`): so' ha' mais um botao para eles, sem logica nova. As
galerias sao menus com amostras (quadradinhos de cor, "Aa" na fonte do par); nao ha' previa ao
passar o mouse.

Montada por `Faixa._montar_design`, que importa este modulo na hora (ele usa a Faixa).
"""

from __future__ import annotations

from PySide6.QtCore import QRect, QSize, Qt
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QMenu, QProxyStyle, QStyle, QToolButton

from editdoc.edicao import cor_pagina as ed_cor
from editdoc.interface import design_acoes as da
from editdoc.modelo import temas as mod

#: Tamanho das amostras dos menus.
AMOSTRA = QSize(56, 20)
AMOSTRA_COR = QSize(18, 18)


class _EstiloDeAmostra(QProxyStyle):
    """O QMenu nao tem `setIconSize`: o tamanho do icone vem do estilo. Este devolve o tamanho
    das amostras (quadradinhos, "Aa") no lugar do icone pequeno padrao."""

    def __init__(self, tamanho: QSize) -> None:
        super().__init__()
        self._tamanho = tamanho

    def pixelMetric(self, metrica, opcao=None, widget=None) -> int:
        if metrica == QStyle.PixelMetric.PM_SmallIconSize:
            return self._tamanho.height()
        return super().pixelMetric(metrica, opcao, widget)


#: O Qt nao adota o estilo passado a `setStyle`: precisa de dono vivo enquanto houver menu.
_ESTILOS: dict[tuple[int, int], _EstiloDeAmostra] = {}


def _tamanho_do_icone(menu: QMenu, tamanho: QSize) -> None:
    """Amostras de `tamanho` nos itens do menu (e nos submenus que vierem depois)."""
    chave = (tamanho.width(), tamanho.height())
    if chave not in _ESTILOS:
        _ESTILOS[chave] = _EstiloDeAmostra(tamanho)
    menu.setStyle(_ESTILOS[chave])


def icone_de_cores(cores: list[str], tamanho: QSize = AMOSTRA) -> QIcon:
    """Quadradinhos lado a lado com as cores (a miniatura do esquema de cores)."""
    pm = QPixmap(tamanho)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    n = max(1, len(cores))
    largura = tamanho.width() / n
    for i, cor in enumerate(cores):
        p.fillRect(QRect(round(i * largura), 1, round(largura) - 1, tamanho.height() - 2),
                   QColor("#" + cor))
    p.setPen(QPen(QColor(120, 120, 120)))
    p.drawRect(0, 0, tamanho.width() - 1, tamanho.height() - 1)
    p.end()
    return QIcon(pm)


def icone_de_cor(cor: str) -> QIcon:
    return icone_de_cores([cor], AMOSTRA_COR)


def icone_de_fontes(titulo: str, corpo: str) -> QIcon:
    """"Aa" na fonte de titulo e "Aa" na de corpo."""
    pm = QPixmap(AMOSTRA)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setPen(QColor(30, 30, 30))
    f1 = QFont(titulo)
    f1.setPixelSize(17)
    p.setFont(f1)
    p.drawText(QRect(0, 0, 30, AMOSTRA.height()), Qt.AlignmentFlag.AlignCenter, "Aa")
    f2 = QFont(corpo)
    f2.setPixelSize(12)
    p.setFont(f2)
    p.drawText(QRect(28, 0, 28, AMOSTRA.height()), Qt.AlignmentFlag.AlignCenter, "Aa")
    p.end()
    return QIcon(pm)


def icone_de_tema(t: mod.Tema) -> QIcon:
    e, par = mod.esquema_de_cores(t.cores), mod.par_de_fontes(t.fontes)
    pm = QPixmap(AMOSTRA)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    for i, cor in enumerate(e.amostra()):
        p.fillRect(QRect(i * 8 + 2, 12, 7, 7), QColor("#" + cor))
    f = QFont(par.titulo)
    f.setPixelSize(13)
    p.setFont(f)
    p.setPen(QColor("#" + e.cores["dk2"]))
    p.drawText(QRect(2, 0, 50, 12), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
               "Aa")
    p.end()
    return QIcon(pm)


def _botao_de_menu(texto: str, nome: str, descricao: str) -> tuple[QToolButton, QMenu]:
    from editdoc.interface.faixa import _sem_indicador
    botao = QToolButton()
    _sem_indicador(botao)
    botao.setText(f"{texto} ▾")
    botao.setToolTip(descricao)
    botao.setAccessibleName(nome)
    botao.setAccessibleDescription(descricao)
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
    botao.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
    botao.setAutoRaise(True)
    botao.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    menu = QMenu(botao)
    _tamanho_do_icone(menu, AMOSTRA)
    botao.setMenu(menu)
    return botao, menu


def _galerias(c) -> None:
    """As amostras de cada acao das galerias (uma vez; a acao e' compartilhada)."""
    for t in mod.TEMAS:
        c.acao(f"tema_{t.chave}").setIcon(icone_de_tema(t))
    for e in mod.ESQUEMAS_DE_CORES:
        c.acao(f"cores_{e.chave}").setIcon(icone_de_cores(
            [e.cores[s] for s in ("dk2", "lt2", "accent1", "accent2", "accent3", "accent4",
                                  "accent5", "accent6")]))
    for p in mod.PARES_DE_FONTES:
        c.acao(f"fontes_{p.chave}").setIcon(icone_de_fontes(p.titulo, p.corpo))
    for _nome, hex_ in da.CORES_PADRAO:
        c.acao(f"cor_pagina_{hex_.lower()}").setIcon(icone_de_cor(hex_))


def _amostras_do_tema(c, editor) -> None:
    """As cores do tema do menu Cor da Pagina acompanham o esquema vigente do documento."""
    try:
        paleta = ed_cor.paleta_do_tema(editor)
    except Exception:  # noqa: BLE001 - editor de teste sem documento: o esquema Office
        paleta = [(s, mod.NOMES_DOS_SLOTS[s], mod.CORES_DO_OFFICE[s]) for s in da.SLOTS_DO_MENU]
    for slot, _nome, cor in paleta:
        c.acao(f"cor_pagina_tema_{slot}").setIcon(icone_de_cor(cor))


def menu_cor_da_pagina(c, editor) -> QToolButton:
    botao, menu = _botao_de_menu(
        "Cor da Página", "Cor da Página",
        "Abre o menu da cor de fundo das páginas: cores do tema, cores padrão, mais cores e sem cor")
    _tamanho_do_icone(menu, AMOSTRA_COR)
    menu.addSection("Cores do Tema")
    for slot in da.SLOTS_DO_MENU:
        menu.addAction(c.acao(f"cor_pagina_tema_{slot}"))
    menu.addSection("Cores Padrão")
    for _nome, hex_ in da.CORES_PADRAO:
        menu.addAction(c.acao(f"cor_pagina_{hex_.lower()}"))
    menu.addSeparator()
    menu.addAction(c.acao("cor_pagina_mais"))
    menu.addAction(c.acao("cor_pagina_nenhuma"))
    menu.aboutToShow.connect(lambda: _amostras_do_tema(c, editor))
    _amostras_do_tema(c, editor)
    return botao


def _galeria(c, texto: str, nome: str, descricao: str, ids: list[str]) -> QToolButton:
    botao, menu = _botao_de_menu(texto, nome, descricao)
    for id_ in ids:
        menu.addAction(c.acao(id_))
    return botao


def montar(faixa, c):
    """A linha de grupos da aba Design."""
    from editdoc.interface.faixa import (MARGEM_FAIXA, GrupoFaixa, LinhaDeGrupos, _botao,
                                         _duas_linhas, _menu, _sem_indicador)
    _galerias(c)
    ids_temas = [f"tema_{t.chave}" for t in mod.TEMAS]
    ids_cores = [f"cores_{e.chave}" for e in mod.ESQUEMAS_DE_CORES]
    ids_fontes = [f"fontes_{p.chave}" for p in mod.PARES_DE_FONTES]
    temas = _galeria(c, "Temas", "Temas",
                     "Abre a galeria de temas: um esquema de cores e um par de fontes juntos",
                     ids_temas)
    cores = _galeria(c, "Cores", "Cores",
                     "Abre a galeria de esquemas de cores do documento", ids_cores)
    fontes = _galeria(c, "Fontes", "Fontes",
                      "Abre a galeria de pares de fontes (títulos e corpo) do documento",
                      ids_fontes)
    # Recolhido: um botao com os tres como submenus.
    recolhido, menu_r = _botao_de_menu(
        "Formatação", "Formatação do Documento",
        "Abre o menu da formatação do documento: temas, cores e fontes")
    for titulo, ids in (("Temas", ids_temas), ("Cores", ids_cores), ("Fontes", ids_fontes)):
        sub = menu_r.addMenu(titulo)
        _tamanho_do_icone(sub, AMOSTRA)
        for id_ in ids:
            sub.addAction(c.acao(id_))
    formatacao = GrupoFaixa("Formatação do Documento", _duas_linhas([temas, cores], [fontes]),
                            recolhido)
    marca = _menu("Marca d'água", [c.acao("marca_dagua"), c.acao("marca_dagua_remover")])
    plano = GrupoFaixa(
        "Plano de Fundo da Página", _duas_linhas(
            [marca, menu_cor_da_pagina(c, faixa._editor)], [_botao(c, "bordas_pagina")]),
        _menu("Plano de fundo", [c.acao(i) for i in (
            "marca_dagua", "marca_dagua_remover", "bordas_pagina", "cor_pagina_mais",
            "cor_pagina_nenhuma")]))
    linha = LinhaDeGrupos([formatacao, plano], [plano, formatacao])
    linha.layout().setContentsMargins(MARGEM_FAIXA, 0, MARGEM_FAIXA, 0)
    faixa._linhas.append(linha)
    return linha
