"""Referencias > Citacoes e Bibliografia na janela.

A janela cria um `ControleDeCitacoes`. Ele guarda o `Catalogo` de fontes no editor (as funcoes de
`edicao/citacoes.py` o leem de la'), le as fontes do pacote ao abrir (com os avisos do que nao
serviu) e as devolve ao pacote ao gravar (`formato_docx/citacoes.aplicar`: so' se o usuario mudou
as fontes ou o estilo; o pacote de um documento sem mudanca volta igual). Mudar fonte ou estilo deixa
o documento alterado (Salvar grava, fechar pergunta).

Os `_pedir_*` sao trocados pelos testes (um dialogo modal travaria a suite).
"""

from __future__ import annotations

from PySide6.QtCore import QObject

from editdoc.edicao import citacoes as ed
from editdoc.formato_docx import citacoes as fx
from editdoc.interface import dialogo_fontes
from editdoc.modelo import citacoes as mod

#: id da acao do menu "Estilo de citacao" -> estilo.
ESTILO_DAS_ACOES = {"estilo_citacao_abnt": "abnt", "estilo_citacao_apa": "apa",
                    "estilo_citacao_numerico": "numerico"}


def _instantaneo(catalogo: mod.Catalogo) -> tuple:
    return (tuple(catalogo.fontes), catalogo.estilo)


class ControleDeCitacoes(QObject):

    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela
        self.painel = janela.painel
        ed.definir_fontes(self.painel, mod.Catalogo())

    @property
    def catalogo(self) -> mod.Catalogo:
        return ed.fontes_do_editor(self.painel)

    def ganchos(self) -> dict:
        """Os ganchos dos comandos da aba Referencias (`interface/comandos.py`)."""
        return {"fontes": self.gerenciar, "citacao": self.inserir_citacao,
                "editar_citacao": self.editar_citacao, "estilo_citacao": self.definir_estilo,
                "bibliografia": self.bibliografia,
                "atualizar_bibliografia": self.atualizar}

    # -- abrir e gravar ---------------------------------------------------------------------------
    def ao_carregar(self, pacote) -> list:
        """As fontes do arquivo que entra na janela. Devolve os avisos."""
        catalogo, avisos = fx.ler(pacote)
        ed.definir_fontes(self.painel, catalogo)
        self.sintonizar()
        return avisos

    def pacote_para_gravar(self, pacote):
        """O pacote com as fontes de agora; o mesmo pacote se nada mudou."""
        return fx.aplicar(pacote, self.catalogo)

    # -- dialogos (trocaveis nos testes) ----------------------------------------------------------
    def _pedir_fontes(self) -> None:
        dialogo_fontes.pedir_gerenciar(self.janela, self.catalogo)

    def _pedir_citacao(self, inicial: mod.Citacao | None) -> dict | None:
        return dialogo_fontes.pedir_citacao(self.janela, self.catalogo, inicial)

    def _recado(self, texto: str) -> None:
        self.janela.statusBar().showMessage(texto, 8000)

    # -- comandos ---------------------------------------------------------------------------------
    def _alterado(self, antes: tuple) -> None:
        """O catalogo mudou: o documento fica alterado."""
        if _instantaneo(self.catalogo) != antes:
            self.painel.documento_corpo().setModified(True)
            self.sintonizar()

    def gerenciar(self) -> bool:
        antes = _instantaneo(self.catalogo)
        self._pedir_fontes()
        self._alterado(antes)
        self.painel.setFocus()
        return _instantaneo(self.catalogo) != antes

    def inserir_citacao(self) -> bool:
        antes = _instantaneo(self.catalogo)
        escolha = self._pedir_citacao(None)
        self._alterado(antes)  # a fonte nova fica, mesmo se a citacao for cancelada
        if escolha is None:
            self.painel.setFocus()
            return False
        feito = ed.inserir_citacao(self.painel, **escolha)
        self.painel.setFocus()
        return feito

    def editar_citacao(self) -> bool:
        doc = self.painel.documento_corpo()
        achada = ed.citacao_do_cursor(doc, self.painel.textCursor().position())
        if achada is None:
            self._recado("O cursor não está numa citação. Posicione-o dentro dela.")
            return False
        antes = _instantaneo(self.catalogo)
        escolha = self._pedir_citacao(achada[3])
        self._alterado(antes)
        if escolha is None:
            self.painel.setFocus()
            return False
        feito = ed.editar_citacao(self.painel, **escolha)
        self.painel.setFocus()
        return feito

    def definir_estilo(self, estilo: str) -> bool:
        feito = ed.definir_estilo(self.painel, estilo)
        if feito:
            self.painel.documento_corpo().setModified(True)
        self.sintonizar()
        return feito

    def bibliografia(self, com_titulo: bool = False) -> bool:
        feito = ed.inserir_bibliografia(self.painel, com_titulo)
        self.painel.setFocus()
        return feito

    def atualizar(self) -> bool:
        feito = ed.atualizar_bibliografia_do_cursor(self.painel)
        self.painel.setFocus()
        return feito

    def sintonizar(self) -> None:
        """O estilo do documento marcado no menu "Estilo de citacao" (nenhum, se for um que o
        EditDoc nao formata)."""
        c = self.janela.comandos
        estilo = self.catalogo.estilo
        for id_, nome in ESTILO_DAS_ACOES.items():
            acao = c.acao(id_)
            if acao.isChecked() != (nome == estilo):
                acao.setChecked(nome == estilo)
