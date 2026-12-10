"""Exportar para a web: HTML de arquivo unico e Markdown. Sem Qt.

`escritor_html.escrever` leva o `Documento` do modelo para uma pagina .html (Arquivo > Exportar >
Pagina da web) e `escritor_md.escrever` para um .md (Arquivo > Exportar > Markdown). As duas
devolvem `(bytes, avisos)`, como o `formato_odt.escritor`: o que o formato nao leva vira aviso,
nunca perda em silencio (`avisos.py`). `comum.py` e' a parte que as duas dividem: o modelo vira
uma arvore neutra (titulos, paragrafos com trechos, itens de lista, tabelas, notas).

So' escrita: o EditDoc nao abre .html nem .md. O texto do documento e' dado: tudo que vai para o
HTML e' escapado, nenhum script nem endereco de rede e' gerado, e o link so' sai se o endereco
for http, https, mailto ou tel.
"""
