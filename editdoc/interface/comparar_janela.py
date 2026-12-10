"""Revisão > Comparar na janela.

O documento aberto (com o que ainda nao foi salvo) e' comparado com outro arquivo, que e' DADO:
passa pelo leitor de sempre e seus limites. O resultado e' um documento NOVO, sem arquivo e
alterado, numa janela nova (como Arquivo > Novo e a mala direta): `GerenteDeJanelas.novo_com_modelo`.
Os dois documentos nao mudam. A comparacao e' de `modelo/comparar.py`; aqui ficam o dialogo, a
leitura do outro arquivo, o progresso com Cancelar e o resumo.

Combinar (aceitar as diferencas de um segundo documento como revisoes do autor dele) nao existe:
fica para depois (docs no CHANGELOG da 0.1.43).

Os `_pedir_*`, `_avisar`, `_progresso` e `_mostrar_resumo` sao trocados pelos testes (um dialogo
modal travaria a suite).
"""

from __future__ import annotations

import pathlib

from PySide6.QtCore import QObject, Qt
from PySide6.QtWidgets import QApplication, QProgressDialog

from editdoc import log_interno
from editdoc.formato_docx import leitor
from editdoc.formato_docx.erros import ErroDocx
from editdoc.formato_odt import leitor as leitor_odt
from editdoc.interface import dialogo_comparar, dialogos_modais
from editdoc.interface.dialogo_comparar import Pedido
from editdoc.modelo import comparar as mod
from editdoc.modelo.documento import Documento

log = log_interno.obter(__name__)

#: Nome da janela do resultado (o titulo mostra o nome ate' salvar).
NOME_DO_RESULTADO = "Comparação de documentos"
#: Acima disso o outro arquivo pede confirmacao (como Arquivo > Abrir).
LIMITE_BYTES = 20 * 1024 * 1024
#: Demora minima antes de o progresso aparecer, em ms.
ATRASO_DO_PROGRESSO_MS = 400


class Comparador(QObject):

    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela

    # -- dialogos (trocaveis nos testes) -----------------------------------------------------
    def _pedir(self) -> Pedido | None:
        return dialogo_comparar.pedir_comparar(self.janela, self.janela._nome())

    def _avisar(self, titulo: str, texto: str) -> None:
        dialogos_modais.avisar(self.janela, titulo, texto)

    def _confirmar(self, titulo: str, texto: str) -> bool:
        return dialogos_modais.confirmar(self.janela, titulo, texto)

    def _recado(self, texto: str) -> None:
        self.janela.statusBar().showMessage(texto, 8000)

    def _progresso(self):
        """Funcao `(fracao, texto) -> bool` do progresso com Cancelar, e a funcao que o fecha."""
        caixa = QProgressDialog("Comparando os documentos...", "Cancelar", 0, 100, self.janela)
        caixa.setWindowTitle("Comparar Documentos")
        caixa.setWindowModality(Qt.WindowModality.WindowModal)
        caixa.setMinimumDuration(ATRASO_DO_PROGRESSO_MS)
        caixa.setAutoClose(False)
        caixa.setAutoReset(False)

        def atualizar(fracao: float, texto: str) -> bool:
            caixa.setLabelText(texto)
            caixa.setValue(int(fracao * 100))
            QApplication.processEvents()
            return not caixa.wasCanceled()

        fechado: list[bool] = []

        def fechar() -> None:
            if not fechado:
                fechado.append(True)
                caixa.close()
                caixa.deleteLater()
        return atualizar, fechar

    def _mostrar_resumo(self, rel: mod.Relatorio, original: str, revisado: str) -> None:
        dialogo_comparar.mostrar_resumo(self.janela, rel.linhas(), original, revisado, rel.avisos)

    # -- o outro documento -------------------------------------------------------------------
    def ler_outro(self, caminho: str) -> Documento | None:
        """Le o outro arquivo (.docx ou .odt) ou avisa o motivo e devolve None."""
        from editdoc.interface.gerente import caminho_aceitavel
        if not caminho_aceitavel(caminho):
            self._avisar("Comparar", "O caminho do arquivo não é válido.")
            return None
        alvo = pathlib.Path(caminho)
        extensao = alvo.suffix.lower()
        if extensao not in (".docx", ".odt"):
            self._avisar("Comparar", f"O EditDoc compara arquivos .docx e .odt. \"{alvo.name}\" "
                                     "não é um deles.")
            return None
        try:
            tamanho = alvo.stat().st_size if alvo.is_file() else None
        except OSError:
            tamanho = None
        if tamanho is None:
            self._avisar("Comparar", "O arquivo não foi encontrado ou não pode ser lido.")
            return None
        if tamanho > LIMITE_BYTES and not self._confirmar(
                "Arquivo grande", f"\"{alvo.name}\" tem {tamanho / (1024 * 1024):.0f} MB. "
                                  "Comparar arquivos grandes é lento. Continuar?"):
            return None
        try:
            modelo, _avisos = (leitor_odt if extensao == ".odt" else leitor).ler(str(alvo))
        except ErroDocx as erro:
            log.warning("comparar: arquivo recusado: %s", erro.codigo)
            self._avisar("Comparar", erro.mensagem)
            return None
        except Exception:  # noqa: BLE001 - arquivo hostil nunca derruba o programa
            log.exception("comparar: leitura")
            self._avisar("Comparar", "Não foi possível ler o arquivo.")
            return None
        return modelo

    # -- comparar ----------------------------------------------------------------------------
    def comparar(self, pedido: Pedido | None = None):
        """Revisao > Comparar. Devolve a janela do resultado, ou None (cancelou, sem diferencas
        ou erro). `pedido` so' nos testes."""
        gerente = self.janela._gerente
        if gerente is None:
            self._avisar("Comparar", "Não há como abrir uma janela nova neste modo.")
            return None
        if pedido is None:
            pedido = self._pedir()
        if pedido is None:
            return None
        outro = self.ler_outro(pedido.caminho)
        if outro is None:
            return None
        try:
            aberto = self.janela._modelo_atual()
        except ErroDocx:
            self._avisar("Comparar", "Não foi possível ler o documento aberto.")
            return None
        if pedido.aberto_e_original:
            original, revisado = aberto, outro
            nome_original, nome_revisado = self.janela._nome(), pathlib.Path(pedido.caminho).name
        else:
            original, revisado = outro, aberto
            nome_original, nome_revisado = pathlib.Path(pedido.caminho).name, self.janela._nome()
        opcoes = mod.Opcoes(ignorar_caixa=pedido.ignorar_caixa,
                            ignorar_espacos=pedido.ignorar_espacos, autor=pedido.autor)
        atualizar, fechar = self._progresso()
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            resultado, rel = mod.comparar(original, revisado, opcoes, atualizar)
        except mod.ComparacaoCancelada:
            self._recado("Comparação cancelada.")
            return None
        except mod.ErroComparar as erro:
            erro_de_comparar = erro.mensagem
        except Exception:  # noqa: BLE001 - uma falha na comparacao nao derruba o programa
            log.exception("comparacao")
            erro_de_comparar = "Não foi possível comparar os documentos."
        else:
            erro_de_comparar = None
        finally:
            fechar()
            QApplication.restoreOverrideCursor()
        if erro_de_comparar is not None:
            self._avisar("Comparar", erro_de_comparar)
            return None
        if rel.iguais():
            self._avisar("Comparar", "Os dois documentos têm o mesmo texto: não há diferenças "
                                     "para mostrar. (A formatação não é comparada.)")
            return None
        nova = gerente.novo_com_modelo(resultado, NOME_DO_RESULTADO)
        self._recado(f"Comparação pronta: {rel.insercoes} inserções e {rel.exclusoes} exclusões, "
                     "numa janela nova. Salve o resultado para não perdê-lo.")
        log.info("comparacao: %d insercoes, %d exclusoes", rel.insercoes, rel.exclusoes)
        self._mostrar_resumo(rel, nome_original, nome_revisado)
        return nova
