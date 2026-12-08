"""Erros do .odt. Sem Qt.

`ErroOdt` herda de `ErroDocx`: quem ja captura o erro do leitor de .docx (o gerente de janelas, a
recuperacao) captura este tambem, com codigo estavel e mensagem em portugues. Os codigos de
zip e de XML sao os do leitor de .docx (as defesas sao as mesmas); aqui so' a mensagem muda
quando ela falava de ".docx".
"""

from __future__ import annotations

from editdoc.formato_docx.erros import MENSAGENS as MENSAGENS_DOCX, ErroDocx

MENSAGENS_ODT = {
    "ZIP_INVALIDO": "Este arquivo não é um .odt válido: não é um pacote ZIP.",
    "ZIP_MUITAS_ENTRADAS": "Este arquivo tem mais partes do que um .odt razoável. Ele foi recusado por segurança.",
    "ODT_OUTRO_TIPO": "Este arquivo é do OpenDocument, mas não é um documento de texto (pode ser planilha, "
                      "apresentação ou desenho). O EditDoc abre só documentos de texto (.odt).",
    "ODT_CRIPTOGRAFADO": "Este arquivo está protegido por senha, e o EditDoc não abre arquivos criptografados.",
    "ODT_SEM_CONTEUDO": "Falta o texto do documento no arquivo (content.xml). Ele não pode ser lido.",
    "ODT_ESTRUTURA": "O arquivo não tem o corpo de texto de um documento OpenDocument.",
    "XML_ESTRUTURA": "O documento não tem o corpo de texto esperado.",
    "XML_DOCTYPE_PROIBIDO": "O arquivo declara DTD ou entidades XML, que não são aceitos por segurança.",
    "XML_CODIFICACAO_NAO_SUPORTADA": "O arquivo usa uma codificação de caracteres que o EditDoc não lê. "
                                     "Salve-o de novo no programa de origem.",
}


class ErroOdt(ErroDocx):
    def __init__(self, codigo: str, mensagem: str = "") -> None:
        texto = mensagem or MENSAGENS_ODT.get(codigo) or MENSAGENS_DOCX.get(
            codigo, "Arquivo não pôde ser lido.")
        super().__init__(codigo, texto)
