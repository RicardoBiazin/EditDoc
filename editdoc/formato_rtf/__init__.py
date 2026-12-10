"""Leitura e escrita de Rich Text Format (.rtf, RTF 1.9) com o Python puro. Sem Qt, sem lxml.

`escritor.escrever` leva o `Documento` do modelo para um .rtf (Arquivo > Exportar > Rich Text
Format); `leitor.ler` faz o caminho de volta, para abrir um .rtf como documento sem caminho (o
Salvar pede "Salvar como .docx"). A referencia e' a especificacao publica do RTF (1.9.1).

O .rtf de terceiros e' dado, nunca codigo: o leitor e' um analisador proprio, de uma passada e
sem recursao (a pilha de grupos e' uma lista), com limite de tamanho do arquivo, de profundidade
e de numero de grupos, de tamanho de palavra de controle e de parametro, e de imagem. Objeto
incorporado (OLE), modelo (`\\template`), fonte de dados e qualquer destino ignoravel que o leitor
nao conhece nunca sao lidos nem executados.
"""
