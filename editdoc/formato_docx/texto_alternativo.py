"""Texto alternativo de imagem, forma e caixa no XML do .docx (0.1.45). Sem Qt.

O Word guarda o texto alternativo no atributo `descr` do `wp:docPr` do desenho (DrawingML) e, no
VML do `mc:Fallback`, no atributo `alt` da forma. "Marcar como decorativa" grava `descr=""` mais a
extensao `adec:decorative val="1"` (uri C183D7F6-B498-43B3-948B-1728B52AA6E4) dentro do
`a:extLst` do `wp:docPr`, como o Word 365.

- `ler(xml)`: o texto alternativo do objeto preservado (o `ObjetoOpaco.xml`), ou None se o XML nao
  tem desenho nem forma onde o texto possa morar;
- `com_texto(xml, descricao, decorativa)`: o XML com o texto trocado; o resto volta igual;
- `decorativa_de(doc_pr)` e `marcar_decorativa(doc_pr, valor)`: so' o `wp:docPr`, para a imagem na
  linha que o leitor e o escritor montam.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from lxml import etree

from editdoc.formato_docx import flutuantes as fx
from editdoc.formato_docx import opacos
from editdoc.formato_docx.nomes import A_NS, V_NS, WP_NS

#: Extensao do Office 2019: "decorativa". O Word 365 a grava no a:extLst do wp:docPr.
URI_DECORATIVA = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
ADEC_NS = "http://schemas.microsoft.com/office/drawing/2017/decorative"
#: Maior texto alternativo gravado (o Word aceita 2000 caracteres no painel).
TEXTO_MAXIMO = 2000

_DOCPR = "{%s}docPr" % WP_NS
_EXTLST = "{%s}extLst" % A_NS
_EXT = "{%s}ext" % A_NS
_DECORATIVA = "{%s}decorative" % ADEC_NS
_CONTROLE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_VERDADEIRO = ("1", "true", "on")


@dataclass(frozen=True)
class TextoAlternativo:
    descricao: str
    decorativa: bool


def limpar(texto: str) -> str:
    """O texto como vai para o arquivo: sem controle, fim de linha unico, no limite."""
    texto = str(texto or "").replace("\r\n", "\n").replace("\r", "\n")
    return _CONTROLE.sub("", texto).strip()[:TEXTO_MAXIMO]


def decorativa_de(doc_pr) -> bool:
    """O wp:docPr traz a extensao `decorative` ligada?"""
    if doc_pr is None:
        return False
    lista = doc_pr.find(_EXTLST)
    if lista is None:
        return False
    for ext in lista.findall(_EXT):
        if ext.get("uri") != URI_DECORATIVA:
            continue
        marca = ext.find(_DECORATIVA)
        if marca is not None and (marca.get("val") or "1").lower() in _VERDADEIRO:
            return True
    return False


def marcar_decorativa(doc_pr, valor: bool) -> None:
    """Liga ou desliga a extensao `decorative` do wp:docPr, sem mexer nas outras extensoes."""
    lista = doc_pr.find(_EXTLST)
    if lista is not None:
        for ext in list(lista.findall(_EXT)):
            if ext.get("uri") == URI_DECORATIVA:
                lista.remove(ext)
        if not len(lista):
            doc_pr.remove(lista)
            lista = None
    if not valor:
        return
    if lista is None:
        lista = etree.SubElement(doc_pr, _EXTLST)
    ext = etree.SubElement(lista, _EXT, uri=URI_DECORATIVA)
    etree.SubElement(ext, _DECORATIVA, {"val": "1"}, nsmap={"adec": ADEC_NS})


def _parse(xml: bytes):
    return etree.fromstring(xml, opacos.parser_seguro())


def _docprs(raiz) -> list:
    """Os wp:docPr do desenho que o Word mostra (fora do mc:Fallback)."""
    achados = []
    for x in fx._sem_fallback(fx._ramo(raiz)):
        if x.tag == _DOCPR:
            achados.append(x)
    return achados


def _formas_vml(raiz) -> list:
    """As formas VML de cima (com `style`, fora do shapetype e filhas de fora do VML)."""
    saida = []
    for x in raiz.iter():
        if not isinstance(x.tag, str) or etree.QName(x).namespace != V_NS:
            continue
        if etree.QName(x).localname == "shapetype" or x.get("style") is None:
            continue
        pai = x.getparent()
        if pai is not None and isinstance(pai.tag, str) and etree.QName(pai).namespace == V_NS:
            continue
        saida.append(x)
    return saida


def ler(xml: bytes) -> TextoAlternativo | None:
    """O texto alternativo do objeto preservado. None se o XML nao tem onde guardar um."""
    try:
        raiz = _parse(xml)
    except (etree.LxmlError, ValueError):
        return None
    docs = _docprs(raiz)
    if docs:
        return TextoAlternativo((docs[0].get("descr") or "").strip(), decorativa_de(docs[0]))
    formas = _formas_vml(raiz)
    if formas:
        return TextoAlternativo((formas[0].get("alt") or "").strip(), False)
    return None


def com_texto(xml: bytes, descricao: str, decorativa: bool = False) -> bytes:
    """O XML do objeto com o texto alternativo trocado em todo wp:docPr e em toda forma VML.
    Decorativa: `descr` vazio e a extensao ligada. O resto do XML volta igual."""
    raiz = _parse(xml)
    texto = "" if decorativa else limpar(descricao)
    docs = [x for x in raiz.iter(_DOCPR)]
    for doc_pr in docs:
        if texto or decorativa:
            doc_pr.set("descr", texto)
        elif "descr" in doc_pr.attrib:
            del doc_pr.attrib["descr"]
        marcar_decorativa(doc_pr, decorativa)
    for forma in _formas_vml(raiz):
        if texto:
            forma.set("alt", texto)
        elif "alt" in forma.attrib:
            del forma.attrib["alt"]
    return etree.tostring(raiz)
