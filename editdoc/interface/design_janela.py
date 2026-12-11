"""A aba Design na janela (0.1.48): temas, cores, fontes e cor da pagina.

Os comandos sao de `interface/design_acoes.py`; o que muda o documento, de `edicao/temas.py` e
`edicao/cor_pagina.py`. Os `_pedir_*`, `_confirmar` e `_avisar` sao trocados pelos testes (um
dialogo modal travaria a suite).
"""

from __future__ import annotations

from PySide6.QtCore import QObject

from editdoc import log_interno
from editdoc.edicao import cor_pagina as ed_cor
from editdoc.edicao import temas as ed
from editdoc.interface import dialogos_modais
from editdoc.modelo import temas as mod

log = log_interno.obter(__name__)

#: Quando o tema do arquivo tem imagem ou outra parte ligada: o EditDoc o preserva como veio e nao
#: o troca (regravaria as partes ligadas sem as relacoes delas).
AVISO_TEMA_OPACO = ("O tema deste documento usa imagens ou outras partes ligadas e o EditDoc "
                    "não consegue trocá-lo sem perdê-las. O documento não foi alterado.")


class Design(QObject):

    def __init__(self, janela) -> None:
        super().__init__(janela)
        self.janela = janela

    @property
    def painel(self):
        return self.janela.painel

    # -- dialogos (trocaveis nos testes) ----------------------------------------------------
    def _pedir_cor(self, atual: str) -> str | None:
        return dialogos_modais.pedir_cor(self.janela, "Cor da página", atual)

    def _confirmar(self, titulo: str, texto: str) -> bool:
        return dialogos_modais.confirmar(self.janela, titulo, texto)

    def _avisar(self, titulo: str, texto: str) -> None:
        dialogos_modais.avisar(self.janela, titulo, texto)

    def _recado(self, texto: str) -> None:
        self.janela.statusBar().showMessage(texto, 6000)

    # -- tema -------------------------------------------------------------------------------
    def _tema_opaco(self) -> bool:
        """O arquivo tem um tema que o EditDoc preservou como parte opaca (com imagens)?"""
        pacote = getattr(self.janela, "_pacote", None)
        if pacote is None or ed.atual(self.painel).tem_tema:
            return False
        return any(str(tipo).rstrip("/").rsplit("/", 1)[-1] == "theme"
                   for tipo, _alvo, _externo in pacote.do_documento)

    def _aplicar(self, esquema=None, par=None) -> None:
        if self._tema_opaco():
            self._avisar("Tema", AVISO_TEMA_OPACO)
            return
        _mudou, mensagem = ed.aplicar(self.painel, esquema, par)
        self._recado(mensagem)

    def tema(self, chave: str) -> None:
        t = mod.tema_pela_chave(chave)
        if t is None:
            return
        self._aplicar(mod.esquema_de_cores(t.cores), mod.par_de_fontes(t.fontes))

    def cores(self, chave: str) -> None:
        esquema = mod.esquema_de_cores(chave)
        if esquema is not None:
            self._aplicar(esquema=esquema)

    def fontes(self, chave: str) -> None:
        par = mod.par_de_fontes(chave)
        if par is not None:
            self._aplicar(par=par)

    # -- cor da pagina ----------------------------------------------------------------------
    def _pode_trocar_o_fundo(self) -> bool:
        """Fundo com gradiente ou textura: a cor lisa o troca, entao o usuario confirma."""
        if not ed_cor.tem_fundo_complexo(self.painel):
            return True
        return self._confirmar(
            "Cor da página",
            "A página tem um plano de fundo com gradiente, textura ou padrão, que o EditDoc não "
            "edita. Trocar a cor o substitui por uma cor lisa. Continuar?")

    def _depois(self, resultado: tuple[bool, str]) -> None:
        self._recado(resultado[1])

    def cor_pagina_tema(self, slot: str) -> None:
        if self._pode_trocar_o_fundo():
            self._depois(ed_cor.aplicar_cor_do_tema(self.painel, slot))

    def cor_pagina(self, cor_hex: str) -> None:
        if self._pode_trocar_o_fundo():
            self._depois(ed_cor.aplicar_cor(self.painel, cor_hex))

    def cor_pagina_dialogo(self) -> None:
        atual = ed_cor.atual(self.painel).cor or "FFFFFF"
        escolhida = self._pedir_cor(atual)
        if escolhida is not None:
            self.cor_pagina(escolhida)

    def cor_pagina_nenhuma(self) -> None:
        self._depois(ed_cor.remover(self.painel))


__all__ = ["Design", "AVISO_TEMA_OPACO"]
