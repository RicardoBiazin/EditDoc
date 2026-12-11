"""Trocar o tema no catalogo de estilos (0.1.48). Sem Qt.

Quando o tema muda, o que o catalogo guardou do tema precisa mudar junto:

- o arquivo do Word cita o tema (`w:color w:themeColor`, `w:rFonts w:asciiTheme`) e o EditDoc leu o
  valor resolvido (`cor_hex`, `fonte`) para o estilo. `sincronizar` reescreve no `styles.xml` o
  valor resolvido pelo tema novo (o nome do tema fica), e leva ao estilo o campo que vinha do
  tema e que o usuario nao mexeu nesta sessao (a comparacao e' pelo valor lido: o campo que o
  usuario trocou deixou de ser igual ao do tema velho, e fica);
- o arquivo sem ligacao com o tema (o que o proprio EditDoc grava: cor e fonte literais) segue
  uma tabela dos estilos do conjunto padrao (titulos nas cores e na fonte de titulo do tema,
  corpo na fonte de corpo), valida so' quando o valor atual ainda e' o do tema velho. Estilo
  com ligacao so' no valor atual e' regravado (`alterado`), porque o escritor devolve o
  `styles.xml` como veio para o estilo que nao mudou.

Nada aqui avalia texto do arquivo.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from lxml import etree

from editdoc.formato_docx import tema as fx_tema
from editdoc.formato_docx.estilos import props_de_rpr
from editdoc.formato_docx.nomes import q
from editdoc.formato_docx.opacos import parser_seguro
from editdoc.modelo import temas as mod
from editdoc.modelo.estilos import Estilos

#: Estilos do conjunto padrao do EditDoc que seguem o tema quando o arquivo nao tem ligacao:
#: id -> (themeColor, themeShade). Os valores sao os do Word (Titulo 1 e 2: accent1 shade BF).
_COR_LEGADA = {"Heading1": ("accent1", "BF"), "Heading2": ("accent1", "BF"),
               "Heading3": ("accent1", "7F"), "Heading4": ("accent1", "BF"),
               "Heading5": ("accent1", "BF"), "Heading6": ("accent1", "7F"),
               "Heading7": ("accent1", "7F")}
#: Estilos com a fonte de titulo do tema.
_FONTE_LEGADA = tuple(f"Heading{n}" for n in range(1, 10)) + ("Title",)


@dataclass
class Resumo:
    """O que a troca mexeu: os estilos (ids), o docDefaults, e o esquema e as fontes novos."""
    ids: set = field(default_factory=set)
    padrao: bool = False
    cores: dict = field(default_factory=dict)
    fontes: dict = field(default_factory=dict)
    cores_antes: dict = field(default_factory=dict)
    fontes_antes: dict = field(default_factory=dict)


def ha_ligacao(dados: bytes | None) -> bool:
    """O `styles.xml` cita o tema (cor ou fonte)? Busca barata nos bytes."""
    return bool(dados) and any(m in dados for m in (b"themeColor", b"asciiTheme", b"hAnsiTheme",
                                                    b"themeFill"))


def _parse(dados: bytes | None):
    if not dados:
        return None
    try:
        return etree.fromstring(dados, parser_seguro())
    except (etree.LxmlError, ValueError):
        return None


def _rpr_do_padrao(raiz):
    if raiz is None:
        return None
    return raiz.find(q("docDefaults") + "/" + q("rPrDefault") + "/" + q("rPr"))


def sincronizar(est: Estilos, tema_novo: bytes) -> Resumo:
    """Poe o tema novo no catalogo `est` (que quem chama copiou) e leva a ele o que vinha do
    tema. Devolve o que mudou."""
    cores_v = fx_tema.cores_efetivas(est.tema_original)
    fontes_v = {**fx_tema.fontes_efetivas(est.tema_original), **{
        k: v for k, v in (est.fontes_tema or {}).items() if v}}
    cores_n = fx_tema.cores_efetivas(tema_novo)
    fontes_n = fx_tema.fontes_efetivas(tema_novo)
    resumo = Resumo(cores=cores_n, fontes=fontes_n, cores_antes=cores_v, fontes_antes=fontes_v)
    xml_velho = est.xml_original
    if ha_ligacao(xml_velho):
        _com_ligacao(est, cores_n, fontes_v, fontes_n, resumo)
    else:
        _sem_ligacao(est, cores_v, cores_n, fontes_v, fontes_n, resumo)
    est.tema_original = tema_novo
    est.fontes_tema = dict(fontes_n)
    est.tema_trocado = True
    return resumo


def _com_ligacao(est: Estilos, cores_n: dict, fontes_v: dict, fontes_n: dict,
                 resumo: Resumo) -> None:
    xml_velho = est.xml_original
    xml_novo = fx_tema.sincronizar_estilos(xml_velho, cores_n, fontes_n)
    raiz_v, raiz_n = _parse(xml_velho), _parse(xml_novo)
    est.xml_original = xml_novo
    if raiz_v is None or raiz_n is None:
        return
    novos = {el.get(q("styleId")): el for el in raiz_n.findall(q("style"))}
    for el_v in raiz_v.findall(q("style")):
        sid = el_v.get(q("styleId"))
        el_n = novos.get(sid)
        estilo = est.itens.get(sid)
        if el_n is None or estilo is None:
            continue
        antes = props_de_rpr(el_v.find(q("rPr")), fontes_v)
        depois = props_de_rpr(el_n.find(q("rPr")), fontes_n)
        for campo in ("fonte", "cor_hex"):
            if depois.get(campo) is None or antes.get(campo) == depois.get(campo):
                continue
            if estilo.caractere.get(campo) != antes.get(campo):
                continue  # o usuario trocou este campo nesta sessao: fica
            estilo.caractere[campo] = depois[campo]
            originais = estilo.originais.get("caractere")
            if isinstance(originais, dict) and originais.get(campo) == antes.get(campo):
                originais[campo] = depois[campo]
            resumo.ids.add(sid)
    antes = props_de_rpr(_rpr_do_padrao(raiz_v), fontes_v)
    depois = props_de_rpr(_rpr_do_padrao(raiz_n), fontes_n)
    for campo in ("fonte", "cor_hex"):
        if depois.get(campo) is not None and antes.get(campo) != depois.get(campo) \
                and est.padrao_caractere.get(campo) == antes.get(campo):
            est.padrao_caractere[campo] = depois[campo]
            resumo.padrao = True


def _sem_ligacao(est: Estilos, cores_v: dict, cores_n: dict, fontes_v: dict, fontes_n: dict,
                 resumo: Resumo) -> None:
    def marcar(estilo) -> None:
        resumo.ids.add(estilo.id)
        if estilo.no_arquivo:
            estilo.alterado = True  # o escritor so' regrava o estilo que mudou

    for sid, (nome, sombra) in _COR_LEGADA.items():
        estilo = est.itens.get(sid)
        if estilo is None:
            continue
        atual = estilo.caractere.get("cor_hex")
        antes = mod.cor_do_tema(cores_v, nome, None, sombra)
        depois = mod.cor_do_tema(cores_n, nome, None, sombra)
        if atual and depois and antes != depois and mod.quase_igual(atual, antes):
            estilo.caractere["cor_hex"] = depois
            marcar(estilo)
    if fontes_v["major"].lower() != fontes_n["major"].lower():
        for sid in _FONTE_LEGADA:
            estilo = est.itens.get(sid)
            if estilo is not None and (estilo.caractere.get("fonte") or "").lower() \
                    == fontes_v["major"].lower():
                estilo.caractere["fonte"] = fontes_n["major"]
                marcar(estilo)
    if fontes_v["minor"].lower() != fontes_n["minor"].lower():
        atual = est.padrao_caractere.get("fonte")
        if atual is None or atual.lower() == fontes_v["minor"].lower():
            est.padrao_caractere["fonte"] = fontes_n["minor"]
            resumo.padrao = True
            est.xml_original = fx_tema.trocar_fonte_literal_do_padrao(
                est.xml_original, atual, fontes_n["minor"])
