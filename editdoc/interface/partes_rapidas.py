"""Partes Rapidas (0.1.48): o menu Inserir > Partes Rapidas, os dialogos e o controle do painel.

`PartesRapidas` (uma por `PainelDocumento`, `painel.partes_rapidas`) liga a galeria do usuario
(`armazenamento/partes_rapidas.py`) a' edicao (`edicao/autotexto.py`):

- Salvar selecao na galeria: pede o nome, troca a Parte de mesmo nome so' depois de perguntar;
- inserir da galeria (cada Parte e' um item do menu), um passo de desfazer;
- excluir (submenu, com confirmacao);
- digitar o nome e apertar F3 (comando `partes_expandir`).

Em documento protegido os itens de inserir e excluir ficam desabilitados e `inserir` recusa. O
menu le a galeria do arquivo cada vez que abre: nada fica velho em memoria entre janelas.
"""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QInputDialog, QMenu, QToolButton, QWidget

from editdoc import log_interno
from editdoc.armazenamento import partes_rapidas as galeria
from editdoc.edicao import autotexto as ed
from editdoc.modelo import autotexto as mod

log = log_interno.obter(__name__)

#: Quantos caracteres da Parte aparecem na dica do item do menu.
PREVIA = 80


def pedir_nome(pai: QWidget | None, sugestao: str) -> str | None:
    """Pergunta o nome da Parte Rapida. None se cancelou. Os testes trocam esta funcao."""
    nome, ok = QInputDialog.getText(
        pai, "Nova Parte Rápida", "Nome da Parte Rápida (você a expande digitando o nome e "
        "apertando F3):", text=sugestao)
    return nome if ok else None


def confirmar(pai: QWidget | None, titulo: str, texto: str) -> bool:
    from editdoc.interface import dialogos_modais
    return dialogos_modais.confirmar(pai, titulo, texto)


def _sugestao(texto: str) -> str:
    primeiras = " ".join(texto.split())[:20].strip()
    return primeiras if mod.nome_valido(primeiras) else ""


class PartesRapidas:
    def __init__(self, painel) -> None:
        self._painel = painel

    def _pai(self) -> QWidget:
        return self._painel.window()

    def _dizer(self, texto: str) -> None:
        self._painel.mensagem.emit(texto)

    # -- salvar --------------------------------------------------------------------------
    def salvar(self) -> bool:
        """Salvar selecao na galeria: pede o nome e grava. True se gravou."""
        p = self._painel
        cursor = p.textCursor()
        if not cursor.hasSelection():
            self._dizer("Selecione o texto que será a Parte Rápida.")
            return False
        sugestao = _sugestao(cursor.selection().toPlainText())
        nome = pedir_nome(self._pai(), sugestao)
        if nome is None:
            return False
        try:
            parte = ed.capturar(p, nome)
        except ed.ParteRecusada as motivo:
            self._dizer(str(motivo))
            return False
        if mod.achar(galeria.carregar(), parte.nome) is not None and not confirmar(
                self._pai(), "Partes Rápidas",
                f"Já existe uma Parte Rápida chamada “{parte.nome}”. Substituir?"):
            return False
        try:
            ed.guardar(parte)
        except ed.ParteRecusada as motivo:
            self._dizer(str(motivo))
            return False
        except OSError as erro:
            log.error("galeria de partes rapidas nao gravada: %s", erro)
            self._dizer("Não foi possível gravar a galeria de Partes Rápidas.")
            return False
        self._dizer(f"Parte Rápida “{parte.nome}” salva. Para usar, digite o nome e aperte F3.")
        return True

    # -- usar ----------------------------------------------------------------------------
    def inserir(self, nome: str) -> bool:
        parte = mod.achar(galeria.carregar(), nome)
        if parte is None:
            self._dizer("Essa Parte Rápida não existe mais.")
            return False
        return ed.inserir(self._painel, parte)

    def expandir(self) -> bool:
        return ed.expandir(self._painel)

    def excluir(self, nome: str, perguntar: bool = True) -> bool:
        if perguntar and not confirmar(self._pai(), "Partes Rápidas",
                                       f"Excluir a Parte Rápida “{nome}” da galeria?"):
            return False
        try:
            achou = ed.excluir(nome)
        except OSError as erro:
            log.error("galeria de partes rapidas nao gravada: %s", erro)
            self._dizer("Não foi possível gravar a galeria de Partes Rápidas.")
            return False
        if achou:
            self._dizer(f"Parte Rápida “{nome}” excluída.")
        return achou

    # -- menu ----------------------------------------------------------------------------
    def preencher_menu(self, menu: QMenu, fixas: list) -> None:
        """Reescreve o menu: as acoes fixas (salvar, expandir), as Partes da galeria e o submenu
        Excluir. Chamado quando o menu vai abrir."""
        for sub in menu.findChildren(QMenu):
            sub.deleteLater()  # o submenu Excluir da abertura anterior
        menu.clear()
        livre = not self._painel.somente_leitura
        for acao in fixas:
            menu.addAction(acao)
        partes = mod.ordenadas(galeria.carregar())
        menu.addSeparator()
        if not partes:
            vazio = menu.addAction("A galeria está vazia")
            vazio.setEnabled(False)
            return
        for parte in partes:
            acao = menu.addAction(parte.nome)
            acao.setToolTip(self._dica(parte))
            acao.setStatusTip(self._dica(parte))
            acao.setProperty("nome_acessivel", f"Inserir a Parte Rápida {parte.nome}")
            acao.setEnabled(livre)
            acao.triggered.connect(lambda _=False, n=parte.nome: self.inserir(n))
        menu.addSeparator()
        excluir = menu.addMenu("Excluir")
        excluir.setEnabled(livre)
        for parte in partes:
            acao = excluir.addAction(parte.nome)
            acao.triggered.connect(lambda _=False, n=parte.nome: self.excluir(n))

    @staticmethod
    def _dica(parte: mod.Parte) -> str:
        texto = " ".join(parte.texto().split())
        return texto if len(texto) <= PREVIA else texto[:PREVIA - 1] + "…"


def botao_partes(comandos, painel) -> QToolButton:
    """O botao "Partes Rápidas" da faixa Inserir: o menu e' refeito a cada abertura."""
    botao = QToolButton()
    botao.setStyleSheet("QToolButton::menu-indicator { image: none; width: 0px; }")
    botao.setText("Partes Rápidas ▾")
    botao.setToolTip("Partes Rápidas: textos que você guarda e insere de novo")
    botao.setAccessibleName("Partes Rápidas")
    botao.setAccessibleDescription(
        "Abre a galeria de Partes Rápidas: salvar a seleção, inserir ou excluir uma parte. "
        "Para expandir pelo nome, digite o nome e aperte F3")
    botao.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
    botao.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
    botao.setAutoRaise(True)
    botao.setFocusPolicy(Qt.FocusPolicy.TabFocus)
    menu = QMenu(botao)
    fixas = [comandos.acao("partes_salvar"), comandos.acao("partes_expandir")]
    controle = getattr(painel, "partes_rapidas", None)
    if controle is not None:
        menu.aboutToShow.connect(lambda: controle.preencher_menu(menu, fixas))
        # Menu com as acoes fixas ja' antes da primeira abertura (leitor de tela, teste).
        controle.preencher_menu(menu, fixas)
    botao.setMenu(menu)
    return botao
