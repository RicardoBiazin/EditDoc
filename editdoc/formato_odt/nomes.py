"""Namespaces e tipos do OpenDocument. Sem logica."""

from __future__ import annotations

OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
XLINK = "http://www.w3.org/1999/xlink"
DC = "http://purl.org/dc/elements/1.1/"
META = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0"
MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"

#: prefixo -> namespace, na ordem em que as raizes os declaram.
PREFIXOS = {
    "office": OFFICE, "style": STYLE, "text": TEXT, "table": TABLE, "draw": DRAW, "fo": FO,
    "xlink": XLINK, "dc": DC, "meta": META, "svg": SVG,
}

#: Todos os prefixos que `q` conhece (o manifesto tem raiz propria, com so' o seu namespace).
_TODOS = {**PREFIXOS, "manifest": MANIFEST}

VERSAO_ODF = "1.3"
MIMETYPE = "application/vnd.oasis.opendocument.text"
#: Tipos que o leitor aceita: texto e modelo de texto (mesma estrutura de content.xml).
MIMETYPES_ACEITOS = (MIMETYPE, MIMETYPE + "-template")
#: Outros tipos ODF: o arquivo e' valido, mas nao e' documento de texto.
MIMETYPES_OUTROS = ("application/vnd.oasis.opendocument.spreadsheet",
                    "application/vnd.oasis.opendocument.presentation",
                    "application/vnd.oasis.opendocument.graphics",
                    "application/vnd.oasis.opendocument.formula",
                    "application/vnd.oasis.opendocument.chart",
                    "application/vnd.oasis.opendocument.database",
                    "application/vnd.oasis.opendocument.text-master",
                    "application/vnd.oasis.opendocument.text-web")


def q(prefixo: str, local: str) -> str:
    """Nome qualificado no formato de lxml: {ns}local, a partir do prefixo ("text", "p")."""
    return "{%s}%s" % (_TODOS[prefixo], local)


def qn(nome: str) -> str:
    """"text:p" -> "{ns}p"."""
    prefixo, _, local = nome.partition(":")
    return q(prefixo, local)
