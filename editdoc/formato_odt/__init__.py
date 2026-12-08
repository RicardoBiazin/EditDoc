"""Leitura e escrita de OpenDocument Texto (.odt, ODF 1.3) com lxml e zipfile. Sem Qt.

`escritor.escrever` leva o `Documento` do modelo para um .odt (Arquivo > Exportar > OpenDocument);
`leitor.ler` faz o caminho de volta, para abrir um .odt como documento sem caminho (o Salvar pede
"Salvar como .docx"). So' a especificacao OASIS serve de referencia: nada copiado de outro programa.

O .odt de terceiros e' dado, nunca codigo: o leitor reaproveita as defesas do leitor de .docx
(`formato_docx.leitor`: DOCTYPE recusado, sem entidades, sem rede, profundidade e tamanho
limitados, zip-bomb, nome de parte com `..`) e nao le arquivo nenhum de fora do pacote.
"""
