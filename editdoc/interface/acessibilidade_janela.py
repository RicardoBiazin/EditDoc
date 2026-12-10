"""Revisão > Verificar acessibilidade e Texto alternativo na janela (0.1.45).

O painel lateral (`PainelAcessibilidade`) mostra os problemas; a varredura (`edicao/
acessibilidade_doc.Verificacao`) anda em fatias de uns 10 ms, intercaladas com o laco de eventos,
entao um documento grande nunca trava a tela. Cada nova verificacao cancela a anterior. Clicar num
problema leva ao ponto (a imagem, a forma e a tabela ficam selecionadas); "Adicionar texto
alternativo" abre o mesmo dialogo do comando Texto alternativo e, ao gravar, verifica de novo.

`pedir` do dialogo e' o de `dialogo_texto_alternativo.pedir` (os testes o trocam: um dialogo
modal travaria a suite). Verificar so' le; o texto alternativo e' edicao e segue a protecao.
"""

from __future__ import annotations

from PySide6.QtCore import QObject, Qt, QTimer
from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QDockWidget

from editdoc import log_interno
from editdoc.edicao import acessibilidade_doc as ed_verificar
from editdoc.edicao import texto_alternativo as ed_alt
from editdoc.interface import dialogo_texto_alternativo
from editdoc.interface.painel_acessibilidade import PainelAcessibilidade
from editdoc.modelo.acessibilidade_doc import Problema

log = log_interno.obter(__name__)

#: Tempo de cada fatia da varredura, em segundos, e pausa entre as fatias, em ms.
FATIA_S = 0.010
PAUSA_MS = 1


class AcessibilidadeDoDocumento(QObject):

    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela
        self.painel_lista = PainelAcessibilidade()
        self.dock = QDockWidget("Verificar acessibilidade", janela)
        self.dock.setObjectName("dock_acessibilidade")
        self.dock.setWidget(self.painel_lista)
        janela.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.dock)
        self.dock.hide()
        self._verificacao: ed_verificar.Verificacao | None = None
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(PAUSA_MS)
        self._timer.timeout.connect(self._passo)
        self.painel_lista.escolhido.connect(self.ir_para)
        self.painel_lista.adicionar_texto.connect(self.adicionar_texto)
        self.painel_lista.verificar_de_novo.connect(self.verificar)
        janela.painel.textChanged.connect(self._documento_mudou)

    # -- verificacao -----------------------------------------------------------------------
    def abrir(self) -> None:
        """O comando Verificar acessibilidade: mostra o painel e comeca a varredura."""
        self.dock.show()
        self.verificar()

    def verificar(self) -> None:
        """Comeca a varredura do documento (cancela a que estiver andando)."""
        self._timer.stop()
        self._verificacao = ed_verificar.Verificacao(
            self.janela.painel, getattr(self.janela, "_titulo", "") or "")
        self.painel_lista.mostrar_andamento(0.0)
        self._timer.start()

    def verificar_agora(self) -> None:
        """A varredura inteira de uma vez (testes e atalhos que precisam do resultado ja')."""
        self.verificar()
        while self._verificacao is not None and not self._verificacao.passo(0.05):
            pass
        self._concluir()

    def _passo(self) -> None:
        v = self._verificacao
        if v is None:
            return
        try:
            terminou = v.passo(FATIA_S)
        except Exception:  # noqa: BLE001 - nunca derrubar a janela por causa da verificacao
            log.exception("falha na verificacao de acessibilidade")
            self._verificacao = None
            self.painel_lista.mostrar([])
            self.janela.statusBar().showMessage(
                "Não foi possível terminar a verificação de acessibilidade.", 6000)
            return
        if terminou:
            self._concluir()
        else:
            self.painel_lista.mostrar_andamento(v.progresso)
            self._timer.start()

    def _concluir(self) -> None:
        v = self._verificacao
        self._verificacao = None
        if v is not None:
            self.painel_lista.mostrar(v.resultado.problemas, v.resultado.truncada)

    def andando(self) -> bool:
        return self._verificacao is not None

    def _documento_mudou(self) -> None:
        if self.dock.isVisible() and self._verificacao is None:
            self.painel_lista.desatualizar()

    # -- ir ao ponto -----------------------------------------------------------------------
    def ir_para(self, problema: Problema) -> None:
        """Leva o cursor ao ponto do problema; imagem, forma e caixa ficam selecionadas."""
        painel = self.janela.painel
        pos = problema.pos
        if pos is None:
            self.janela.statusBar().showMessage(
                "Este item é do documento todo e não tem um ponto no texto.", 6000)
            return
        painel.ir_para_posicao(pos)
        if problema.alvo in ("imagem", "objeto"):
            doc = painel.document()
            if ed_alt.alvo_em(doc, pos) is not None:
                c = QTextCursor(doc)
                c.setPosition(pos)
                c.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
                painel.setTextCursor(c)

    # -- texto alternativo -----------------------------------------------------------------
    def _alvo_do_problema(self, problema: Problema):
        doc = self.janela.painel.documento_corpo()
        if problema.pos is None:
            return None
        if problema.alvo == "tabela":
            tabela = ed_alt.tabela_em(doc, problema.pos)
            return ed_alt.alvo_da_tabela(tabela) if tabela is not None else None
        return ed_alt.alvo_em(doc, problema.pos)

    def adicionar_texto(self, problema: Problema) -> bool:
        """O botao da lista: o dialogo de texto alternativo para o problema; verifica de novo."""
        alvo = self._alvo_do_problema(problema)
        if alvo is None:
            self.janela.statusBar().showMessage(
                "O documento mudou depois da verificação. Verificando de novo.", 6000)
            self.verificar()
            return False
        self.ir_para(problema)
        gravou = self._gravar_com_dialogo(alvo)
        if gravou:
            self.verificar()
        return gravou

    def texto_alternativo(self) -> bool:
        """O comando Texto alternativo: o objeto selecionado ou a tabela do cursor."""
        alvo = self.janela.painel.alvo_de_texto_alternativo()
        if alvo is None:
            self.janela.statusBar().showMessage(
                "Selecione uma imagem, forma ou caixa, ou clique numa tabela.", 6000)
            return False
        gravou = self._gravar_com_dialogo(alvo)
        if gravou and self.dock.isVisible():
            self.verificar()
        self.janela.painel.setFocus()
        return gravou

    def _gravar_com_dialogo(self, alvo) -> bool:
        escolha = dialogo_texto_alternativo.pedir(self.janela, alvo)
        if escolha is None:
            return False
        return self.janela.painel.aplicar_texto_alternativo(
            alvo, escolha["descricao"], escolha["decorativa"], escolha["titulo"])
