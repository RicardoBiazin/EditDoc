"""Dados em tabelas e listas na janela (0.1.48): Classificar, Formula e converter texto e tabela.

Os dialogos sao do `dialogos_modais` (os testes trocam por registros); quem aplica e recusa, num passo
de desfazer, e' `edicao/classificar.py`, `edicao/formulas_tabela.py` e `edicao/converter_tabela.py`.
A recusa vira aviso com o motivo em portugues.
"""

from __future__ import annotations

from editdoc.edicao import classificar as ed_classificar
from editdoc.edicao import converter_tabela as ed_converter
from editdoc.edicao import formulas_tabela as ed_formulas
from editdoc.interface import dialogo_classificar, dialogos_modais


class DadosDeTabela:
    def __init__(self, janela) -> None:
        self._janela = janela

    @property
    def _painel(self):
        return self._janela.painel

    def _avisar(self, titulo: str, motivo: str | None) -> None:
        if motivo is not None:
            dialogos_modais.avisar(self._janela, titulo, motivo)
        self._painel.setFocus()

    # -- classificar -------------------------------------------------------------------------------

    def classificar(self) -> None:
        """Na tabela (o cursor numa celula) classifica as linhas; fora dela, os paragrafos
        selecionados."""
        painel = self._painel
        padrao = ed_classificar.padrao_da_tabela(painel)
        if padrao is not None:
            coluna, colunas, cabecalho, selecao = padrao
            rotulos = dialogo_classificar.rotulos_da_tabela(
                colunas, ed_classificar.cabecalhos_da_tabela(painel))
            escolha = dialogos_modais.pedir_classificar(self._janela, rotulos, coluna, True,
                                                        cabecalho, selecao)
            motivo = None
            if escolha is not None:
                motivo = ed_classificar.classificar_tabela(painel, escolha.opcoes, escolha.cabecalho,
                                                           escolha.so_selecao)
            self._avisar("Classificar", motivo)
            return
        cursor = painel.textCursor()
        if not cursor.hasSelection():
            self._avisar("Classificar", "Selecione os parágrafos que serão classificados.")
            return
        campos = max(ed_classificar.contar_campos(painel, c) for c in ("\t", ";", ","))
        rotulos = dialogo_classificar.rotulos_do_paragrafo(campos)
        escolha = dialogos_modais.pedir_classificar(self._janela, rotulos, 0, False)
        motivo = None
        if escolha is not None:
            motivo = ed_classificar.classificar_paragrafos(painel, escolha.opcoes, escolha.separador)
        self._avisar("Classificar", motivo)

    # -- formula -----------------------------------------------------------------------------------

    def formula(self) -> None:
        painel = self._painel
        if painel.textCursor().currentTable() is None:
            return
        atual = ed_formulas.formula_do_cursor(painel)
        formula, quadro = (atual if atual is not None
                           else (ed_formulas.sugestao(painel), "0,00"))
        escolha = dialogos_modais.pedir_formula(
            self._janela, formula, quadro, lambda f, q: ed_formulas.previa(painel, f, q))
        motivo = None
        if escolha is not None:
            motivo = ed_formulas.inserir(painel, *escolha)
        self._avisar("Fórmula", motivo)

    # -- converter ---------------------------------------------------------------------------------

    def texto_em_tabela(self) -> None:
        painel = self._painel
        if not painel.textCursor().hasSelection():
            self._avisar("Converter texto em tabela", "Selecione o texto que será convertido em tabela.")
            return
        separador, colunas = ed_converter.separador_provavel(painel)
        escolha = dialogos_modais.pedir_texto_em_tabela(self._janela, separador, colunas)
        motivo = None
        if escolha is not None:
            motivo = ed_converter.texto_em_tabela(painel, *escolha)
        self._avisar("Converter texto em tabela", motivo)

    def tabela_em_texto(self) -> None:
        painel = self._painel
        if painel.textCursor().currentTable() is None:
            return
        separador = dialogos_modais.pedir_tabela_em_texto(self._janela)
        motivo = ed_converter.tabela_em_texto(painel, separador) if separador is not None else None
        self._avisar("Converter em texto", motivo)
