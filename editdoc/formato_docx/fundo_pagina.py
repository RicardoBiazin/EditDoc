"""Cor da pagina (0.1.48): o `w:background` do `word/document.xml`. Sem Qt.

O Word guarda a cor de fundo da pagina como `<w:background w:color="FFFF00"/>` antes do `w:body`
(com `w:themeColor`, `w:themeTint` e `w:themeShade` quando a cor e' do tema) e liga a exibicao com
`w:displayBackgroundShape` no `settings.xml`. Gradiente, textura, padrao e imagem vao num filho
`v:background` (VML), que o EditDoc nao edita:

- cor lisa: o valor "RRGGBB" pinta a pagina na tela; nunca no PDF nem na impressao (o Word tambem
  so' imprime o fundo com a opcao "imprimir cores e imagens de plano de fundo");
- filho VML sem relacao (gradiente, padrao): volta intacto ao arquivo, com o aviso
  FUNDO_PAGINA_COMPLEXO, e a tela mostra a cor de base;
- filho VML com `r:id` (textura ou imagem): a relacao nao e' regravada, entao o fundo sai ao salvar,
  com o aviso FUNDO_PAGINA_IMAGEM.

No modelo o fundo e' o texto do elemento em forma canonica (c14n), como os extras de formatacao:
a releitura do arquivo gravado da' os mesmos bytes.
"""

from __future__ import annotations

import functools
import re

from lxml import etree

from editdoc.formato_docx.nomes import R_NS, W, q
from editdoc.formato_docx.opacos import parser_seguro
from editdoc.modelo import temas as mod

#: Maior fundo guardado (texto canonico). Um gradiente do Word tem poucas centenas de bytes.
TAMANHO_MAXIMO = 8192
_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")


def _canonico(el) -> str:
    etree.cleanup_namespaces(el, top_nsmap={"w": W})
    return etree.tostring(el, method="c14n").decode("utf-8")


def ler(raiz_documento, coletor=None) -> str | None:
    """O `w:background` do documento em forma canonica, ou None (sem fundo ou nao preservavel)."""
    el = raiz_documento.find(q("background"))
    if el is None:
        return None
    filhos = [f for f in el if isinstance(f.tag, str)]
    usa_relacao = any(chave.startswith("{%s}" % R_NS) for x in el.iter() if isinstance(x.tag, str)
                      for chave in x.attrib)
    if usa_relacao:
        if coletor is not None:
            coletor.somar("FUNDO_PAGINA_IMAGEM")
        return None
    texto = _canonico(el)
    if len(texto) > TAMANHO_MAXIMO:
        if coletor is not None:
            coletor.somar("FUNDO_PAGINA_IMAGEM")
        return None
    if filhos and coletor is not None:
        coletor.somar("FUNDO_PAGINA_COMPLEXO")
    return texto


def elemento(texto: str | None):
    """O `w:background` pronto para entrar antes do `w:body`; None se o texto nao serve."""
    if not texto:
        return None
    try:
        el = etree.fromstring(texto.encode("utf-8"), parser_seguro())
    except (etree.LxmlError, ValueError):
        return None
    return el if el.tag == q("background") else None


@functools.lru_cache(maxsize=64)
def cor_hex(texto: str | None) -> str | None:
    """"RRGGBB" que pinta a pagina (o `w:color`); None sem cor ("auto", ausente, invalido)."""
    el = elemento(texto)
    if el is None:
        return None
    valor = el.get(q("color"))
    return valor.upper() if valor and _HEX6.fullmatch(valor) else None


def complexo(texto: str | None) -> bool:
    """O fundo tem gradiente, textura ou padrao (filho VML) que o EditDoc so' preserva?"""
    el = elemento(texto)
    return el is not None and any(isinstance(f.tag, str) for f in el)


def tema_do_fundo(texto: str | None) -> str | None:
    """O `w:themeColor` do fundo, ou None."""
    el = elemento(texto)
    return el.get(q("themeColor")) if el is not None else None


def criar(cor: str | None = None, tema: str | None = None, cores: dict | None = None,
          tint: str | None = None, shade: str | None = None) -> str | None:
    """O fundo de cor lisa. `cor` "RRGGBB" fixa; ou `tema` (um slot de `modelo.temas.SLOTS`) com
    o esquema `cores`, que grava tambem `w:themeColor` (e tint/shade). None sem cor."""
    el = etree.Element(q("background"), nsmap={"w": W})
    if tema:
        nome = mod.THEMECOLOR_DO_SLOT.get(tema)
        valor = mod.cor_do_tema(cores or mod.CORES_DO_OFFICE, nome, tint, shade) if nome else None
        if valor is None:
            return None
        el.set(q("color"), valor)
        el.set(q("themeColor"), nome)
        if tint:
            el.set(q("themeTint"), tint.upper())
        if shade:
            el.set(q("themeShade"), shade.upper())
    elif cor and _HEX6.fullmatch(cor):
        el.set(q("color"), cor.upper())
    else:
        return None
    return _canonico(el)


def problemas(raiz_documento) -> list[str]:
    """Para o validador: o `w:background`, se ha, e' o primeiro filho do documento e unico; a cor
    e' um hexadecimal ou "auto"; o tema citado existe."""
    saida: list[str] = []
    fundos = [f for f in raiz_documento if f.tag == q("background")]
    if not fundos:
        return saida
    if len(fundos) > 1:
        saida.append("w:background repetido")
    primeiro = next((f for f in raiz_documento if isinstance(f.tag, str)), None)
    if primeiro is not fundos[0]:
        saida.append("w:background fora do inicio do documento (tem de vir antes do w:body)")
    cor = fundos[0].get(q("color"))
    if cor is not None and cor != "auto" and not _HEX6.fullmatch(cor):
        saida.append(f"w:background com cor invalida: {cor!r}")
    nome = fundos[0].get(q("themeColor"))
    if nome is not None and nome not in mod.SLOT_DO_THEMECOLOR:
        saida.append(f"w:background com themeColor desconhecido: {nome!r}")
    return saida
