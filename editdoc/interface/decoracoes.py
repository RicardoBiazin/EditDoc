"""O que a folha leva por cima do corpo e nao e' texto: bordas de pagina e numeros de linha (0.1.44).

`desenhar_decoracoes` e' chamada por `vista_paginas.desenhar_folha` (a funcao unica de pintura da
folha: PDF, impressao e a tela com selecao) e, na tela com cache de tiles, pelo `paintEvent`, que a
pinta por cima dos tiles (os tiles so' guardam o corpo; as bordas ficam nas margens e os numeros
dependem das linhas das paginas de antes, entao nada disto entra no cache). A marca d'agua nao
passa aqui: ela e' um objeto do cabecalho (`ponte_qt/flutuantes.py`).
"""

from __future__ import annotations

from editdoc import log_interno
from editdoc.formato_docx import pagina_visual as fx
from editdoc.modelo import pagina_visual as mod
from editdoc.ponte_qt import pagina_visual as pq
from editdoc.ponte_qt import secoes as pq_secoes

log = log_interno.obter(__name__)


def _texto(secao) -> str | None:
    return secao.original or secao.extras


def secao_da_folha(layout, n: int):
    """(Secao, indice da folha dentro da secao) da folha `n`."""
    if layout.secoes.multiplas():
        indice_na_secao = layout.campos_da_folha(n)[0]
        return layout.secoes.info_da_folha(n).secao, indice_na_secao
    return pq_secoes.secao_final(layout.doc), n


def numera_linhas(layout) -> bool:
    """Alguma secao do documento numera as linhas."""
    secoes = layout.secoes.secoes_atuais() if layout.secoes.multiplas() \
        else [pq_secoes.secao_final(layout.doc)]
    return any(fx.linhas_de(_texto(s)) is not None for s in secoes)


def bordas_da_folha(layout, n: int):
    """As bordas de pagina que valem na folha `n` (ja' conferido o "mostrar em"), ou None."""
    secao, indice = secao_da_folha(layout, n)
    bordas = fx.bordas_de(_texto(secao))
    if bordas is None or not mod.aparece_na_folha(bordas.exibir, indice):
        return None
    return bordas


def desenhar_decoracoes(painter, layout, n: int, transf) -> None:
    """Bordas e numeros de linha da folha `n`. `transf` leva twips da folha para o painter."""
    try:
        bordas = bordas_da_folha(layout, n)
        linhas = numera_linhas(layout)
        if bordas is None and not linhas:
            return
        painter.save()
        painter.setWorldTransform(transf)
        if bordas is not None:
            p = layout.pagina_da_folha(n)
            pq.desenhar_bordas(painter, bordas, p.largura_tw, p.altura_tw, p.margem_sup_tw,
                               p.margem_inf_tw, p.margem_esq_tw, p.margem_dir_tw)
        if linhas:
            pq.desenhar_numeros(painter, layout, n, layout.efetiva_da(n))
        painter.restore()
    except Exception:  # noqa: BLE001 - chamado no meio da pintura: sem decoracao, nunca sem folha
        log.exception("decoracoes da folha")
