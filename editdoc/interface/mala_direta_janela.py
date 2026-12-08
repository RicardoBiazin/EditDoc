"""Mala direta na janela: a aba Correspondências.

A janela cria um `MalaDireta` e liga a ele os comandos da aba (os QAction sao de
`interface/comandos.py`). O estado vale para a janela: a fonte de dados escolhida (so' o nome do
arquivo fica guardado, nao a pasta) e o registro mostrado. A fonte e' DADO: `armazenamento/
fonte_dados.py` le e limita; aqui so' se pergunta e se mostra.

- Selecionar fonte de dados: CSV ou .xlsx; o erro vira um aviso em portugues.
- Inserir campo de mesclagem: a lista dos campos da fonte; o campo entra no cursor (`edicao/
  mala_direta.py`).
- Visualizar resultados: liga e desliga uma janela a parte com o texto do registro; nao troca o
  texto do documento (decisao: o resultado do campo e' texto editavel entre as marcas, e trocar
  isso a cada registro poria o desfazer, o "alterado" e o arquivo salvo em risco). A janela tem
  primeiro, anterior, proximo, ultimo e ir ao registro.
- Concluir e mesclar > Editar documentos individuais: um documento NOVO (uma janela, sem salvar,
  como Arquivo > Novo) com uma copia do corpo por registro; e Mesclar e exportar PDF, que faz o
  mesmo e abre o Exportar PDF do resultado.

Os `_pedir_*` e `_avisar` sao trocados pelos testes (um dialogo modal travaria a suite).
"""

from __future__ import annotations

from PySide6.QtCore import QObject, Qt
from PySide6.QtWidgets import QApplication, QInputDialog

from editdoc import log_interno
from editdoc.armazenamento import fonte_dados
from editdoc.edicao import mala_direta as ed
from editdoc.formato_docx import mala_direta as fx
from editdoc.interface import dialogo_mala_direta, dialogos_modais
from editdoc.modelo import mesclagem
from editdoc.modelo.mala_direta import ErroDeDados, Fonte

log = log_interno.obter(__name__)

#: Nome da janela do resultado (o titulo mostra o nome ate' salvar).
NOME_DO_RESULTADO = "Documentos mesclados"


class MalaDireta(QObject):

    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela
        self.fonte: Fonte | None = None
        #: registro mostrado (a partir de 0)
        self.registro = 0
        self.previa: dialogo_mala_direta.JanelaDaPrevia | None = None

    # -- dialogos (trocaveis nos testes) ----------------------------------------------------
    def _pedir_fonte(self) -> str | None:
        return dialogo_mala_direta.pedir_arquivo_dados(self.janela)

    def _pedir_campo(self, campos: list[str]) -> str | None:
        return dialogo_mala_direta.pedir_campo(self.janela, campos)

    def _pedir_intervalo(self, total: int, atual: int, pdf: bool) -> list[int] | None:
        return dialogo_mala_direta.pedir_intervalo(self.janela, total, atual, pdf)

    def _pedir_registro(self, total: int, atual: int) -> int | None:
        valor, ok = QInputDialog.getInt(self.janela, "Ir ao registro", "Registro:", atual + 1, 1,
                                        max(1, total))
        return valor - 1 if ok else None

    def _avisar(self, titulo: str, texto: str) -> None:
        dialogos_modais.avisar(self.janela, titulo, texto)

    def _recado(self, texto: str) -> None:
        self.janela.statusBar().showMessage(texto, 6000)

    # -- fonte de dados ---------------------------------------------------------------------
    def tem_fonte(self) -> bool:
        return self.fonte is not None and len(self.fonte) > 0

    def _exigir_fonte(self) -> bool:
        if self.fonte is None:
            self._recado("Escolha primeiro a fonte de dados (Selecionar fonte de dados).")
            return False
        if len(self.fonte) == 0:
            self._recado("A fonte de dados não tem nenhum registro.")
            return False
        return True

    def selecionar_fonte(self, caminho: str | None = None) -> bool:
        """Correspondencias > Selecionar fonte de dados. `caminho` so' nos testes."""
        if caminho is None:
            caminho = self._pedir_fonte()
        if not caminho:
            return False
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            fonte = fonte_dados.ler_fonte(caminho)
        except ErroDeDados as erro:
            QApplication.restoreOverrideCursor()
            self._avisar("Fonte de dados", erro.mensagem)
            return False
        except Exception:  # noqa: BLE001 - arquivo de dados hostil nunca derruba o programa
            QApplication.restoreOverrideCursor()
            log.exception("fonte de dados")
            self._avisar("Fonte de dados", "Não foi possível ler o arquivo de dados.")
            return False
        QApplication.restoreOverrideCursor()
        self.fonte = fonte
        self.registro = 0
        n = len(fonte)
        self._recado(f"Fonte de dados: {fonte.origem}, {n} {'registro' if n == 1 else 'registros'}"
                     f" e {len(fonte.campos)} {'campo' if len(fonte.campos) == 1 else 'campos'}.")
        if fonte.avisos:
            self._avisar("Fonte de dados", "\n".join(fonte.avisos))
        if n == 0:
            self._avisar("Fonte de dados", "O arquivo só tem a linha dos nomes dos campos: não há "
                                           "nenhum registro para mesclar.")
        self.atualizar_previa()
        return True

    # -- campo ------------------------------------------------------------------------------
    def inserir_campo(self, nome: str | None = None) -> bool:
        """Correspondencias > Inserir campo de mesclagem. `nome` so' nos testes."""
        painel = self.janela.painel
        if self.fonte is None:
            self._recado("Escolha primeiro a fonte de dados (Selecionar fonte de dados).")
            return False
        if nome is None:
            nome = self._pedir_campo(list(self.fonte.campos))
        if not nome:
            painel.setFocus()
            return False
        feito = ed.inserir_campo(painel, nome)
        painel.setFocus()
        return feito

    # -- visualizar resultados --------------------------------------------------------------
    def _acao_previa(self):
        return self.janela.comandos.acao("mala_previa")

    def alternar_previa(self) -> bool:
        """Liga ou desliga a janela dos resultados, pelo estado do botao."""
        quer = self._acao_previa().isChecked()
        if not quer:
            self._fechar_previa()
            return False
        if not self._exigir_fonte():
            self._acao_previa().setChecked(False)
            return False
        if self.previa is None:
            self.previa = dialogo_mala_direta.JanelaDaPrevia(self.janela)
            self.previa.navegar.connect(self.navegar)
            self.previa.ir_para.connect(lambda n: self.ir_para(n - 1))
            self.previa.atualizar.connect(self.atualizar_previa)
            self.previa.finished.connect(self._previa_fechada)
        self.atualizar_previa()
        self.previa.show()
        self.previa.raise_()
        return True

    def _previa_fechada(self, *_args) -> None:
        self.previa = None
        self._acao_previa().setChecked(False)

    def _fechar_previa(self) -> None:
        previa, self.previa = self.previa, None
        if previa is not None:
            previa.finished.disconnect(self._previa_fechada)
            previa.close()
            previa.deleteLater()

    def texto_da_previa(self) -> str:
        """O texto do registro de agora (ou o motivo de nao poder mostrar)."""
        if self.fonte is None or len(self.fonte) == 0:
            return ""
        try:
            return mesclagem.previa(self.janela._modelo_atual(), self.fonte, self.registro)
        except ErroDeDados as erro:
            return erro.mensagem

    def atualizar_previa(self) -> None:
        if self.previa is None or self.fonte is None:
            return
        self.previa.definir(self.registro, len(self.fonte), self.texto_da_previa())

    def ir_para(self, indice: int) -> bool:
        """Mostra o registro `indice` (a partir de 0); liga a visualizacao se estava desligada."""
        if not self._exigir_fonte():
            return False
        self.registro = max(0, min(len(self.fonte) - 1, int(indice)))
        if self.previa is None:
            self._acao_previa().setChecked(True)
            return self.alternar_previa()
        self.atualizar_previa()
        return True

    def navegar(self, para: str) -> bool:
        if not self._exigir_fonte():
            return False
        alvo = {"primeiro": 0, "anterior": self.registro - 1, "proximo": self.registro + 1,
                "ultimo": len(self.fonte) - 1}[para]
        return self.ir_para(alvo)

    def ir_ao_registro(self) -> bool:
        if not self._exigir_fonte():
            return False
        escolhido = self._pedir_registro(len(self.fonte), self.registro)
        if escolhido is None:
            return False
        return self.ir_para(escolhido)

    # -- concluir e mesclar -----------------------------------------------------------------
    def mesclar(self, pdf: bool = False, registros: list[int] | None = None):
        """Concluir e mesclar: o documento novo (a janela dele), ou None. `registros` so' nos
        testes; com `pdf`, abre tambem o Exportar PDF do resultado."""
        if not self._exigir_fonte():
            return None
        if registros is None:
            registros = self._pedir_intervalo(len(self.fonte), self.registro, pdf)
        if not registros:
            return None
        gerente = self.janela._gerente
        if gerente is None:
            self._avisar("Mesclar", "Não há como abrir uma janela nova neste modo.")
            return None
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            resultado, relatorio = mesclagem.mesclar(self.janela._modelo_atual(), self.fonte,
                                                     registros)
            resultado.pacote = fx.sem_fonte_de_dados(resultado.pacote)
        except ErroDeDados as erro:
            QApplication.restoreOverrideCursor()
            self._avisar("Mesclar", erro.mensagem)
            return None
        except Exception:  # noqa: BLE001 - uma falha na mesclagem nao derruba o programa
            QApplication.restoreOverrideCursor()
            log.exception("mesclagem")
            self._avisar("Mesclar", "Não foi possível mesclar o documento.")
            return None
        try:
            nova = gerente.novo_com_modelo(resultado, NOME_DO_RESULTADO)
        finally:
            QApplication.restoreOverrideCursor()
        n = relatorio.copias
        self._recado(f"{n} {'documento gerado' if n == 1 else 'documentos gerados'} em uma janela "
                     "nova. Salve o resultado para não perdê-lo.")
        if relatorio.avisos:
            self._avisar("Mesclar", "\n".join(relatorio.avisos))
        if pdf:
            nova.exportar_pdf()
        return nova
