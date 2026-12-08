"""Protecao contra edicao e "Marcar como final" na janela (0.1.43).

Quem decide o que vale e' `modelo/protecao.py` (que modo deixa que comando); aqui fica a parte da
janela: ler a protecao do settings.xml e o `_MarkAsFinal` do custom.xml ao carregar, mostrar a
faixa, travar o painel, os comandos e os controles da faixa de opcoes que nao sao comandos, e
"Editar mesmo assim".

Honestidade (a protecao do Word nao e' criptografia):

- o EditDoc NAO verifica senha e diz isso na faixa e na confirmacao do "Editar mesmo assim";
- enquanto o usuario nao libera, o settings.xml volta inteiro ao arquivo, com o hash da senha;
- liberar remove o `w:documentProtection` (e a marca de final) so' ao salvar.

A trava tem tres camadas, e nenhuma depende das outras: `Comandos.permite` (todo botao, menu e
atalho passa por `_executar`), os comandos desabilitados na faixa (para o usuario ver) e o
`PainelDocumento.somente_leitura` (teclado, mouse, colagem e metodos de edicao).
"""

from __future__ import annotations

from PySide6.QtCore import QObject
from PySide6.QtGui import QAction

from editdoc.edicao import revisoes as ed_revisoes
from editdoc.formato_docx import metadados, protecao as fx_protecao
from editdoc.interface import dialogos_modais
from editdoc.interface.barra_protecao import BarraProtecao
from editdoc.modelo import protecao as mod

#: Controles da faixa que nao sao comandos (o `QAction` deles nao existe): em somente leitura
#: ficam desabilitados.
_CONTROLES_DA_FAIXA = ("familia", "tamanho", "recuo_esquerdo", "recuo_direito", "espaco_antes",
                       "espaco_depois", "galeria", "menu_tabela")


class ControleDeProtecao(QObject):
    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela
        #: A protecao lida do settings.xml (formato_docx/protecao.Protecao) ou None.
        self.protecao: fx_protecao.Protecao | None = None
        #: `_MarkAsFinal` ligado no arquivo.
        self.final = False
        #: O usuario escolheu "Editar mesmo assim" neste documento.
        self.liberado = False
        self.barra = BarraProtecao()
        self.barra.liberar.connect(self.liberar)
        self._travadas: set[QAction] = set()
        self._ids = {acao: id_ for id_, acao in janela.comandos._acoes.items()}
        for acao in janela.comandos.todas():
            acao.changed.connect(lambda a=acao: self._religar(a))

    # -- estado ---------------------------------------------------------------------------
    @property
    def modo(self) -> str | None:
        """O modo que vale agora: None = livre (sem protecao, ou o usuario liberou)."""
        if self.liberado:
            return None
        if self.final:
            return "final"
        return self.protecao.modo if self.protecao is not None else None

    def remover_ao_salvar(self) -> bool:
        """O arquivo deve sair sem o w:documentProtection (o usuario liberou a edicao)."""
        return self.liberado and self.protecao is not None

    def ao_carregar(self, pacote) -> None:
        """Documento novo na janela: le a protecao e a marca de final e aplica."""
        self.protecao = fx_protecao.ler(pacote.configuracoes if pacote is not None else None)
        self.final = metadados.marcado_como_final(pacote)
        self.liberado = False
        self.aplicar()

    # -- trava ----------------------------------------------------------------------------
    def permite(self, id_: str) -> bool:
        """`Comandos.permite`: recusa o comando que o modo nao deixa e diz por que."""
        modo = self.modo
        if mod.permitido(modo, id_):
            return True
        self.janela.statusBar().showMessage(self._motivo_curto(modo), 6000)
        return False

    def _religar(self, acao: QAction) -> None:
        """Um comando travado que alguem habilitou (o atualizador, um sinal do Qt) volta a ficar
        desabilitado enquanto a trava vale."""
        modo = self.modo
        if modo is not None and acao.isEnabled() and not mod.permitido(modo, self._ids.get(acao, "")):
            acao.setEnabled(False)

    def _motivo_curto(self, modo: str | None) -> str:
        if modo == "final":
            return "Documento marcado como final. Use Editar mesmo assim para editar."
        return f"Documento protegido contra edição: {mod.NOMES.get(modo or '', '')}."

    def aplicar(self) -> None:
        """Poe a janela no estado do `modo` (ou a solta, se ele e' None)."""
        j = self.janela
        modo = self.modo
        painel = j.painel
        painel.somente_leitura = modo is not None and mod.texto_so_leitura(modo)
        painel.motivo_somente_leitura = self._motivo_curto(modo)
        j.comandos.permite = self.permite if modo is not None else None
        # Comandos: os que o modo recusa ficam desabilitados (e o `_religar` os mantem assim).
        for acao, id_ in self._ids.items():
            if modo is not None and not mod.permitido(modo, id_):
                self._travadas.add(acao)
                acao.setEnabled(False)
        if modo is None and self._travadas:
            for acao in self._travadas:
                acao.setEnabled(True)
            self._travadas.clear()
            j.atualizador.atualizar()  # os que dependem do cursor voltam ao estado certo
            c = j.comandos
            doc = painel.document()
            c.acao("desfazer").setEnabled(doc.isUndoAvailable())
            c.acao("refazer").setEnabled(doc.isRedoAvailable())
            tem_selecao = painel.textCursor().hasSelection()
            c.acao("recortar").setEnabled(tem_selecao)
        livre = modo is None or not mod.texto_so_leitura(modo)
        for nome in _CONTROLES_DA_FAIXA:
            controle = getattr(j.faixa, nome, None)
            if controle is not None:
                controle.setEnabled(livre)
        if modo == "alteracoes":
            corpo = painel.documento_corpo()
            era = corpo.isModified()
            ed_revisoes.definir_controle(painel, True)
            corpo.setModified(era)
            j.revisoes.sintonizar()
        j.comandos.acao("marcar_como_final").setChecked(self.final and not self.liberado)
        if modo is None:
            self.barra.esconder()
        elif modo == "final":
            self.barra.mostrar(mod.aviso("final"))
        else:
            self.barra.mostrar(mod.aviso(modo, bool(self.protecao and self.protecao.com_senha)))

    # -- Editar mesmo assim ---------------------------------------------------------------
    def liberar(self) -> bool:
        """"Editar mesmo assim": confirma e libera. A protecao e a marca de final saem so' ao
        salvar. False se o usuario desistiu (ou se nao havia o que liberar)."""
        j = self.janela
        if self.modo is None:
            return True
        texto = mod.CONFIRMAR_LIBERAR_FINAL if self.protecao is None else mod.CONFIRMAR_LIBERAR
        if not dialogos_modais.confirmar(j, "Editar mesmo assim", texto):
            j.comandos.acao("marcar_como_final").setChecked(self.final and not self.liberado)
            return False
        if self.final:
            j._pacote = metadados.definir_final(j._pacote, False)
        self.liberado = True
        # O arquivo vai mudar (sem a protecao ou a marca): o documento fica alterado, e fechar
        # pergunta se salva.
        j.painel.documento_corpo().setModified(True)
        self.aplicar()
        j.statusBar().showMessage(
            "Edição liberada. A proteção será removida do arquivo quando você salvar.", 8000)
        return True

    # -- Marcar como final ----------------------------------------------------------------
    def marcar_como_final(self) -> bool:
        """Arquivo > Marcar como final. Ja' marcado: o mesmo que "Editar mesmo assim". Senao
        confirma, marca, salva (como o Word) e fecha o documento para edicao."""
        j = self.janela
        acao = j.comandos.acao("marcar_como_final")
        if self.final and not self.liberado:
            return self.liberar()
        if self.liberado:
            # Foi liberado e quer marcar de novo: vale como marcar um documento qualquer.
            self.liberado = False
        if not dialogos_modais.confirmar(
                j, "Marcar como final",
                "O documento será marcado como final e salvo. Depois disso ele abre só para "
                "leitura, para desencorajar a edição. Isso não protege o conteúdo: qualquer "
                "pessoa pode escolher editar mesmo assim.\n\nMarcar como final?"):
            acao.setChecked(False)
            return False
        corpo = j.painel.documento_corpo()
        era_sujo, anterior = corpo.isModified(), j._pacote
        j._pacote = metadados.definir_final(j._pacote, True)
        corpo.setModified(True)
        if not j.salvar():
            j._pacote = anterior
            corpo.setModified(era_sujo)
            acao.setChecked(False)
            return False
        self.final = True
        self.aplicar()
        j.statusBar().showMessage("Documento marcado como final e salvo.", 6000)
        return True
