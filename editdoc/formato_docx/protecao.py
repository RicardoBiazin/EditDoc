"""Protecao contra edicao do settings.xml (0.1.43). Sem Qt.

O Word guarda "Restringir edicao" em `w:documentProtection` do settings.xml: `w:edit` (o modo) e
`w:enforcement` (ligada ou nao), mais, quando ha' senha, o hash dela (`w:hash` ou `w:hashValue`,
`w:salt`, `w:algorithmName`...). Isso NAO e' criptografia: o conteudo do documento esta' em
claro no arquivo, e o hash so' serve para o Word pedir a senha antes de desligar a protecao.
O EditDoc nunca verifica nem quebra senha: ele le o modo, respeita-o na tela e, se o usuario
escolher "Editar mesmo assim", tira o `w:documentProtection` ao gravar.

Enquanto o usuario nao remover, o settings.xml volta inteiro (`pacote.GravadorPacote`), com o
hash da senha: abrir e salvar uma copia nao tira a protecao.
"""

from __future__ import annotations

from dataclasses import dataclass

from lxml import etree

from editdoc.formato_docx.nomes import q
from editdoc.formato_docx.opacos import parser_seguro

#: Valor de `w:edit` -> modo interno. `none` (so' formatacao restrita) nao restringe a edicao.
MODOS = {"readOnly": "leitura", "comments": "comentarios", "trackedChanges": "alteracoes",
         "forms": "formulario"}
#: Atributos que indicam senha (hash antigo e o de ECMA-376 com algoritmo).
_SENHA = ("hash", "hashValue", "salt", "saltValue", "cryptProviderType", "cryptAlgorithmSid",
          "cryptSpinCount")


@dataclass(frozen=True)
class Protecao:
    #: "leitura", "comentarios", "alteracoes" ou "formulario"
    modo: str
    #: o arquivo tem hash de senha (o EditDoc nao o verifica)
    com_senha: bool = False


def _ligada(valor: str | None) -> bool:
    return (valor or "").strip().lower() in ("1", "true", "on")


def ler(configuracoes: bytes | None) -> Protecao | None:
    """A protecao em vigor no settings.xml, ou None (sem protecao, desligada, ou so' de
    formatacao). XML ilegivel conta como sem protecao: o leitor ja' o trata a parte."""
    if not configuracoes:
        return None
    try:
        raiz = etree.fromstring(configuracoes, parser_seguro())
    except etree.XMLSyntaxError:
        return None
    if raiz.tag != q("settings"):
        return None
    el = raiz.find(q("documentProtection"))
    if el is None or not _ligada(el.get(q("enforcement"))):
        return None
    modo = MODOS.get(el.get(q("edit")) or "")
    if modo is None:
        return None
    return Protecao(modo, any(el.get(q(a)) is not None for a in _SENHA))


def sem_protecao(configuracoes: bytes) -> tuple[bytes, bool]:
    """O settings.xml sem o `w:documentProtection`. (bytes, True se tirou algo)."""
    raiz = etree.fromstring(configuracoes, parser_seguro())
    el = raiz.find(q("documentProtection"))
    if el is None:
        return configuracoes, False
    raiz.remove(el)
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True), True
