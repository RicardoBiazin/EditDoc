"""Mala direta no settings.xml.

O settings.xml de um modelo do Word guarda a ligacao com a fonte de dados (`w:mailMerge`: o tipo, o
`w:dataSource` e a consulta, com o caminho do arquivo numa relacao externa do settings). O EditDoc
preserva isso no modelo, como vem. O documento mesclado nao e' mais um modelo: sem a ligacao, o
Word nao pergunta por uma fonte que nao e' mais necessaria, e o caminho do arquivo de dados nao
vai junto no documento que a pessoa envia.
"""

from __future__ import annotations

from dataclasses import replace

from lxml import etree

from editdoc.formato_docx.nomes import R_NS, q
from editdoc.formato_docx.opacos import parser_seguro


def sem_fonte_de_dados(pacote):
    """O pacote sem o `w:mailMerge` do settings.xml e sem as relacoes que ele citava. O mesmo
    pacote se nao havia nada a tirar (ou se o settings.xml nao pode ser lido)."""
    if pacote is None or not pacote.configuracoes:
        return pacote
    try:
        raiz = etree.fromstring(pacote.configuracoes, parser_seguro())
    except (etree.LxmlError, ValueError):
        return pacote
    achados = raiz.findall(q("mailMerge"))
    if not achados:
        return pacote
    citados: set[str] = set()
    for el in achados:
        for filho in el.iter():
            for nome, valor in filho.attrib.items():
                if nome.startswith("{" + R_NS + "}"):
                    citados.add(valor)
        raiz.remove(el)
    dados = etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)
    relacoes = tuple(r for r in pacote.relacoes_configuracoes if r[0] not in citados)
    return replace(pacote, configuracoes=dados, relacoes_configuracoes=relacoes)
