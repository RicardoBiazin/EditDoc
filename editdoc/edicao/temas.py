"""Design > Temas, Cores e Fontes (0.1.48): trocar o tema do documento.

Trocar o tema e' UM passo de desfazer: o tema novo e o catalogo de estilos sincronizado entram no
JSON do quadro raiz (`ponte_qt/estilos.trocar_catalogo`, como o "Modificar estilo"), e os textos
que usam o que mudou sao recompostos no mesmo bloco de edicao. O que muda:

- estilos (e o docDefaults) cuja cor ou fonte vem do tema: titulos, corpo, hiperlink...;
- texto com cor ou fonte de TEMA direta (`w:color w:themeColor`, `w:rFonts w:asciiTheme`);
- formas e a cor da pagina que citam o tema;
- o que tem cor ou fonte LITERAL (RGB escolhido no seletor, fonte escolhida pelo nome) nao muda.

Documento sem tema ganha um tema Office minimo (`formato_docx/tema.tema_padrao`) ao aplicar.
O cabecalho e o rodape sao recompostos no desfazer deles (como o "Modificar estilo").
"""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QBrush, QColor, QTextBlockFormat, QTextCharFormat, QTextCursor

from editdoc import log_interno
from editdoc.edicao import estilos as ed_estilos
from editdoc.formato_docx import fundo_pagina as fx_fundo
from editdoc.formato_docx import tema as fx_tema
from editdoc.formato_docx import tema_catalogo
from editdoc.formato_docx.propriedades import aparencia_paragrafo
from editdoc.modelo import temas as mod
from editdoc.ponte_qt import estilos as pq
from editdoc.ponte_qt import fundo_pagina as pq_fundo
from editdoc.ponte_qt import propriedades as pq_props

log = log_interno.obter(__name__)


@dataclass(frozen=True)
class Atual:
    """O tema que vale no documento: as 12 cores, as duas fontes e o que o EditDoc reconhece."""
    cores: dict
    titulo: str
    corpo: str
    tem_tema: bool
    esquema: str | None  # chave do esquema pronto igual ao atual
    par: str | None  # chave do par de fontes pronto igual ao atual


def atual(editor) -> Atual:
    estilos = pq.catalogo(ed_estilos._corpo(editor))
    cores = fx_tema.cores_efetivas(estilos.tema_original)
    fontes = {**fx_tema.fontes_efetivas(estilos.tema_original),
              **{k: v for k, v in (estilos.fontes_tema or {}).items() if v}}
    return Atual(cores, fontes["major"], fontes["minor"], bool(estilos.tema_original),
                 mod.esquema_igual_a(cores), mod.par_igual_a(fontes["major"], fontes["minor"]))


def cores_atuais(editor) -> dict:
    return atual(editor).cores


# -- aplicar -----------------------------------------------------------------------------------

def aplicar(editor, esquema: mod.EsquemaDeCores | None = None,
            par: mod.ParDeFontes | None = None) -> tuple[bool, str]:
    """Troca o esquema de cores e/ou o par de fontes. Devolve (mudou, mensagem).

    Um passo de desfazer. Sem mudanca (o documento ja' tem o que foi pedido) nada e' gravado e o
    documento nao fica alterado."""
    if esquema is None and par is None:
        return False, "Nada a aplicar."
    corpo = ed_estilos._corpo(editor)
    velho = pq.catalogo(corpo)
    agora = atual(editor)
    mesmas_cores = esquema is None or all(
        agora.cores.get(s, "").upper() == v for s, v in esquema.cores.items())
    mesmas_fontes = par is None or (agora.titulo.lower() == par.titulo.lower()
                                    and agora.corpo.lower() == par.corpo.lower())
    if mesmas_cores and mesmas_fontes:
        return False, "O documento já usa este tema."
    base = velho.tema_original or fx_tema.tema_padrao()
    try:
        novo_tema = base
        if esquema is not None:
            novo_tema = fx_tema.com_cores(novo_tema, esquema.nome, esquema.cores)
        if par is not None:
            novo_tema = fx_tema.com_fontes(novo_tema, par.nome, par.titulo, par.corpo)
    except ValueError as erro:
        log.warning("tema nao trocado: %s", erro)
        return False, "Não foi possível trocar o tema: o tema do documento não pôde ser lido."
    erros = fx_tema.problemas(novo_tema)
    if erros:
        log.warning("tema novo recusado: %s", erros)
        return False, "Não foi possível trocar o tema: o tema do documento tem uma estrutura " \
                      "que o EditDoc não consegue alterar."

    novo = velho.copia()
    resumo = tema_catalogo.sincronizar(novo, novo_tema)
    afetados: set[str] = set()
    for sid in resumo.ids:
        afetados |= ed_estilos._afetados(novo, sid) | ed_estilos._afetados(velho, sid)

    def filtro(sid_par, sid_car) -> bool:
        if resumo.padrao:
            return True  # o docDefaults mudou: todo texto herda dele
        par_ = sid_par or velho.id_padrao()
        return par_ in afetados or (sid_car is not None and sid_car in afetados)

    rv, rn = pq.Resolvedor(velho), pq.Resolvedor(novo)
    cursor = QTextCursor(corpo)
    cursor.beginEditBlock()
    pq.trocar_catalogo(corpo, novo)
    _recompor(corpo, rv, rn, filtro)
    _sincronizar_textos(corpo, resumo)
    pq_fundo.definir(corpo, fx_tema.sincronizar_fundo(pq_fundo.fundo_de(corpo), resumo.cores))
    cursor.endEditBlock()
    for doc in ed_estilos._documentos_de_faixa(editor):
        c = QTextCursor(doc)
        c.beginEditBlock()
        _recompor(doc, rv, rn, filtro)
        _sincronizar_textos(doc, resumo)
        c.endEditBlock()
    _depois(editor, corpo, resumo)
    return True, "Tema aplicado."


def _recompor(doc, rv, rn, filtro) -> None:
    """Os textos dos estilos que mudaram, sem refazer o formato do paragrafo (so' a cor e a fonte
    mudam): o formato do caractere de cada trecho e o do bloco vazio."""
    pq.recompor_blocos(doc, ed_estilos._todos_os_blocos(doc), rv, rn, filtro=filtro,
                       mexer_no_bloco=False)
    for bloco in ed_estilos._todos_os_blocos(doc):
        sid = pq.estilo_do_bloco(bloco.blockFormat())
        bcf = bloco.charFormat()
        sid_car = pq.estilo_do_caractere(bcf)
        if not filtro(sid, sid_car):
            continue
        novo = pq.recompor_caractere(bcf, rv.caractere(sid, sid_car), rn.caractere(sid, sid_car))
        if novo != bcf:
            QTextCursor(bloco).setBlockCharFormat(novo)


def _sincronizar_textos(doc, resumo) -> int:
    """Texto e paragrafo com cor ou fonte de TEMA direta (nos extras do formato): o valor
    resolvido vai para o tema novo, no arquivo e na tela. Devolve quantos trechos mudaram."""
    mudados = 0
    for bloco in ed_estilos._todos_os_blocos(doc):
        bf = bloco.blockFormat()
        extras = pq_props.extras_de_ppr(bf)
        if extras and ("heme" in extras):
            novo, _ = fx_tema.sincronizar_extras(extras, resumo.cores, resumo.fontes)
            if novo != extras:
                nbf = QTextBlockFormat(bf)
                nbf.setProperty(pq_props.PROP_PPR_EXTRA, novo)
                fundo = aparencia_paragrafo(novo).fundo
                if fundo:
                    nbf.setBackground(QBrush(QColor("#" + fundo)))
                QTextCursor(bloco).setBlockFormat(nbf)
                mudados += 1
        for inicio, fim, cf in pq.trechos_do_bloco(bloco):
            extras = pq_props.extras_de_rpr(cf)
            if not extras or "heme" not in extras:
                continue
            novo, derivados = fx_tema.sincronizar_extras(extras, resumo.cores, resumo.fontes)
            fmt = QTextCharFormat()
            if novo != extras:
                pq_props.aplicar_rpr(fmt, novo)
            if derivados.get("cor_hex"):
                fmt.setForeground(QColor("#" + derivados["cor_hex"]))
            if derivados.get("fonte"):
                fmt.setFontFamilies([derivados["fonte"]])
            atual_ = pq.props_de_caractere(cf)
            if novo == extras and (derivados.get("cor_hex") in (None, atual_.get("cor_hex"))) \
                    and (derivados.get("fonte") in (None, atual_.get("fonte"))):
                continue
            c = QTextCursor(doc)
            c.setPosition(inicio)
            c.setPosition(fim, QTextCursor.MoveMode.KeepAnchor)
            c.mergeCharFormat(fmt)
            mudados += 1
    return mudados


def _depois(editor, corpo, resumo) -> None:
    """A fonte padrao do layout (texto sem formato), o cache de tiles e a faixa."""
    layout = getattr(editor, "layout_pag", None)
    if layout is not None and resumo.padrao:
        familia = pq.catalogo(corpo).padrao_caractere.get("fonte")
        if familia:
            layout.definir_fonte_padrao(familia, corpo.defaultFont().pointSizeF())
    limpar = getattr(editor, "_limpar_cache", None)
    if limpar is not None:
        limpar()
    ed_estilos._formato_de_digitacao(editor)
    ed_estilos._depois(editor)


# -- cor da pagina que cita o tema, para a aba Design ---------------------------------------------

def cores_para_a_pagina(editor) -> dict:
    """As 12 cores do tema vigente: a paleta do menu Cor da Pagina."""
    return atual(editor).cores


def tema_do_fundo(editor) -> str | None:
    """O themeColor da cor da pagina atual (ou None)."""
    return fx_fundo.tema_do_fundo(pq_fundo.fundo_de(ed_estilos._corpo(editor)))
