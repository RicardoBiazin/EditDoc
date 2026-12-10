"""Layout de pagina visual na janela (0.1.44): bordas, numeros de linha, marca d'agua, data e hora,
campo e simbolo. Os comandos sao de `interface/comandos.py`; os dialogos, de `interface/
dialogo_pagina_visual.py`; o que muda o documento, de `edicao/pagina_visual.py`.

Os `_pedir_*` e `_avisar` sao trocados pelos testes (um dialogo modal travaria a suite).
"""

from __future__ import annotations

from PySide6.QtCore import QObject

from editdoc import configuracao, log_interno
from editdoc.edicao import imagens as ed_imagens
from editdoc.edicao import pagina_visual as ed
from editdoc.interface import dialogo_pagina_visual as dlg
from editdoc.interface import dialogos_modais
from editdoc.modelo import data_hora as mod_dh
from editdoc.modelo import simbolos
from editdoc.modelo.pagina_visual import NumeroLinhas

log = log_interno.obter(__name__)

#: Atalhos de numeracao de linha do Word: nenhuma, continua, a cada pagina, a cada secao.
PRESETS_DE_LINHAS = {
    "continua": NumeroLinhas(intervalo=1, inicio=1, reinicio="continuous"),
    "pagina": NumeroLinhas(intervalo=1, inicio=1, reinicio="newPage"),
    "secao": NumeroLinhas(intervalo=1, inicio=1, reinicio="newSection"),
}


class PaginaVisual(QObject):

    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela

    @property
    def painel(self):
        return self.janela.painel

    # -- dialogos (trocaveis nos testes) ----------------------------------------------------
    def _pedir_bordas(self, atual, secoes: int):
        return dlg.pedir_bordas(self.janela, atual, secoes)

    def _pedir_linhas(self, atual, secoes: int):
        return dlg.pedir_numeros_linha(self.janela, atual, secoes)

    def _pedir_marca(self, atual):
        return dlg.pedir_marca_dagua(self.janela, atual)

    def _pedir_data_hora(self):
        return dlg.pedir_data_hora(self.janela)

    def _pedir_campo(self, resultado_de):
        return dlg.pedir_campo(self.janela, resultado_de)

    def _pedir_simbolo(self, recentes: list[int]):
        return dlg.pedir_simbolo(self.janela, recentes)

    def _avisar(self, titulo: str, texto: str) -> None:
        dialogos_modais.avisar(self.janela, titulo, texto)

    def _recado(self, texto: str) -> None:
        self.janela.statusBar().showMessage(texto, 6000)

    # -- bordas -----------------------------------------------------------------------------
    def bordas(self) -> None:
        painel = self.painel
        pedido = self._pedir_bordas(ed.bordas_atuais(painel), painel.total_de_secoes())
        if pedido is None:
            return
        bordas, inteiro = pedido
        mudou = ed.aplicar_bordas(painel, bordas, inteiro)
        self._recado("Bordas da página aplicadas." if bordas is not None and mudou
                     else "Bordas da página removidas." if mudou else "Nada mudou nas bordas.")

    # -- numeros de linha -------------------------------------------------------------------
    def linhas_opcoes(self) -> None:
        painel = self.painel
        pedido = self._pedir_linhas(ed.linhas_atuais(painel), painel.total_de_secoes())
        if pedido is None:
            return
        linhas, inteiro = pedido
        mudou = ed.aplicar_linhas(painel, linhas, inteiro)
        self._recado("Números de linha aplicados." if linhas is not None and mudou
                     else "Números de linha removidos." if mudou else "Nada mudou nos números de linha.")

    def linhas_atalho(self, nome: str) -> None:
        """Nenhum / Continuo / Reiniciar a cada pagina / a cada secao, no documento inteiro."""
        painel = self.painel
        mudou = ed.aplicar_linhas(painel, PRESETS_DE_LINHAS.get(nome), documento_inteiro=True)
        self._recado("Números de linha removidos." if nome == "nenhum" and mudou
                     else "Números de linha aplicados." if mudou else "Nada mudou nos números de linha.")

    def suprimir_linhas(self) -> None:
        estado = ed.alternar_suprimir_linhas(self.painel)
        if estado is None:
            return
        self._recado("Os parágrafos escolhidos ficam sem número de linha." if estado
                     else "Os parágrafos escolhidos voltam a ter número de linha.")

    # -- marca d'agua -----------------------------------------------------------------------
    def marca_dagua(self) -> None:
        painel = self.painel
        pedido = self._pedir_marca(ed.marca_atual(painel))
        if pedido is None:
            return
        if pedido.marca is None:
            self.remover_marca()
            return
        imagem = None
        if pedido.marca.tipo == "imagem":
            try:
                imagem = ed.imagem_para_marca(pedido.caminho_imagem)
            except ed_imagens.ImagemRecusada as erro:
                self._avisar("Marca d'água", str(erro))
                return
        try:
            n = ed.inserir_marca(painel, pedido.marca, imagem)
        except ValueError as erro:
            self._avisar("Marca d'água", str(erro))
            return
        self._recado(f"Marca d'água aplicada ({n} cabeçalho{'s' if n != 1 else ''}).")

    def remover_marca(self) -> None:
        n = ed.remover_marca(self.painel)
        if n:
            self.painel.documento_corpo().setModified(True)
        self._recado("Marca d'água removida." if n else "O documento não tem marca d'água.")

    # -- data e hora, campo, simbolo ------------------------------------------------------------
    def _contexto(self):
        caminho = self.janela.caminho
        return ed.contexto_de_resultado(self.painel, arquivo=caminho.name if caminho else "",
                                        autor=self.janela._autor, titulo=self.janela._titulo)

    def data_hora(self) -> None:
        pedido = self._pedir_data_hora()
        if pedido is None:
            return
        imagem, atualizar = pedido
        ed.inserir_data_hora(self.painel, imagem, atualizar)

    def campo(self) -> None:
        contexto = self._contexto()

        def resultado_de(pedido: mod_dh.PedidoDeCampo) -> str:
            if pedido.tipo in ("PAGE", "NUMPAGES"):
                return ed.resultado_de_pagina(self.painel, pedido.tipo)
            return mod_dh.resultado(pedido, contexto)

        pedido = self._pedir_campo(resultado_de)
        if pedido is None:
            return
        ed.inserir_campo_simples(self.painel, pedido, self._contexto())

    def atualizar_campos(self) -> None:
        """F9: recalcula data, hora, palavras, arquivo, autor e titulo (depois dos campos que o
        `ed_referencias` ja' atualiza)."""
        n = ed.atualizar_campos_simples(self.painel, self._contexto())
        if n:
            self._recado(f"{n} campo{'s' if n != 1 else ''} de data, hora ou documento atualizado"
                         f"{'s' if n != 1 else ''}.")

    def simbolo(self) -> None:
        recentes = simbolos.recentes_validos(configuracao.carregar().get("simbolos_recentes", []))
        codigo = self._pedir_simbolo(recentes)
        if codigo is None:
            return
        if not ed.inserir_simbolo(self.painel, codigo):
            return
        try:
            valores = configuracao.carregar()
            valores["simbolos_recentes"] = simbolos.com_recente(
                simbolos.recentes_validos(valores.get("simbolos_recentes", [])), codigo)
            configuracao.gravar(valores)
        except OSError as erro:
            log.warning("recentes de simbolos nao gravados: %s", erro)


__all__ = ["PaginaVisual", "PRESETS_DE_LINHAS"]
