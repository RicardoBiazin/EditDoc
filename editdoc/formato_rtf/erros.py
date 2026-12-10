"""Erros do .rtf. Sem Qt.

`ErroRtf` herda de `ErroDocx`: quem ja captura o erro do leitor de .docx (o gerente de janelas, a
recuperacao) captura este tambem, com codigo estavel e mensagem em portugues.
"""

from __future__ import annotations

from editdoc.formato_docx.erros import MENSAGENS as MENSAGENS_DOCX, ErroDocx

MENSAGENS_RTF = {
    "RTF_INVALIDO": "Este arquivo não é um documento Rich Text Format (.rtf) válido: ele não começa "
                    "como um arquivo RTF.",
    "RTF_PROFUNDIDADE": "O conteúdo do arquivo está aninhado de forma excessiva (grupos dentro de "
                        "grupos). Ele foi recusado por segurança.",
    "RTF_GRUPOS": "O arquivo tem grupos demais para um documento de texto. Ele foi recusado por "
                  "segurança.",
    "ARQUIVO_GRANDE": "O arquivo é grande demais para um documento de texto. Ele foi recusado por "
                      "segurança.",
}


class ErroRtf(ErroDocx):
    def __init__(self, codigo: str, mensagem: str = "") -> None:
        texto = mensagem or MENSAGENS_RTF.get(codigo) or MENSAGENS_DOCX.get(
            codigo, "Arquivo não pôde ser lido.")
        super().__init__(codigo, texto)
