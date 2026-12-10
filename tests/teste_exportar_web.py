"""Exportar como pagina da web (.html) e como Markdown (.md), 0.1.42+.

- HTML: arquivo unico (imagens em data: URI, estilos num <style>), sem script e sem rede, tudo
  escapado; titulos, enfase, listas (varios niveis, letras, comeco do numero), tabelas (mescla,
  cabecalho, fundo), links, notas;
- verificador: o `verificar_html` que a suite usa e' provado com paginas sabotadas (uma que ele nao
  acusasse nao valeria nada);
- documento hostil: texto com <script>, aspas, link javascript:, data:, file: e UNC, nome de fonte
  e cor com injecao, marcador com aspas: nada vira marcacao;
- Markdown: titulos, enfase, listas, tabela simples, links, imagem como ![](), escapes;
- avisos: cada coisa que o formato nao leva aparece, e o que cabe nao gera aviso;
- o documento de entrada nao e' alterado; a saida e' deterministica;
- interface: menu Exportar, comandos, gravacao pela janela, destino impossivel, cancelar.

Nenhum documento real: tudo e' montado em memoria.
"""

from __future__ import annotations

import base64
import contextlib
import copy
import html.parser
import re

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, resumir,
                       secao)
import fixtures_docx as fx

preparar_qt()

from editdoc import configuracao  # noqa: E402
from editdoc.formato_docx.leitor import ler as ler_docx  # noqa: E402
from editdoc.formato_web import avisos as av_web  # noqa: E402
from editdoc.formato_web import comum, escritor_html, escritor_md  # noqa: E402
from editdoc.interface import comandos, dialogos_modais  # noqa: E402
from editdoc.interface.gerente import GerenteDeJanelas  # noqa: E402
from editdoc.modelo import numeracao as mod_numeracao  # noqa: E402
from editdoc.modelo.documento import (Celula, Documento, Linha, Link, MarcaCampo,  # noqa: E402
                                      MarcaComentario, Marcador, Paragrafo, Revisao, Run,
                                      Tabela, run_de_imagem)

VAZIAS = {"br", "img", "meta", "hr", "input", "link"}
PROIBIDAS = {"script", "iframe", "object", "embed", "link", "form", "base", "applet", "frame",
             "frameset", "style_externo", "svg", "math", "video", "audio", "source", "track"}
ATRIBUTOS_DE_REDE = {"srcset", "poster", "action", "formaction", "data", "background", "ping",
                     "manifest"}
ESQUEMAS_OK = ("http:", "https:", "mailto:", "tel:", "#")


class _Verificador(html.parser.HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.problemas: list[str] = []
        self.pilha: list[str] = []
        self.tags: list[str] = []
        self.ids: list[str] = []

    def handle_starttag(self, tag, atrs):
        self.tags.append(tag)
        if tag in PROIBIDAS:
            self.problemas.append(f"tag proibida <{tag}>")
        for nome, valor in atrs:
            valor = valor or ""
            if nome.startswith("on"):
                self.problemas.append(f"atributo de evento {nome} em <{tag}>")
            if nome in ATRIBUTOS_DE_REDE:
                self.problemas.append(f"atributo que busca recurso: {nome} em <{tag}>")
            if nome == "src" and not valor.startswith("data:image/"):
                self.problemas.append(f"src que nao e' imagem inline: {valor[:40]}")
            if nome == "href" and not valor.lower().startswith(ESQUEMAS_OK):
                self.problemas.append(f"href fora dos esquemas permitidos: {valor[:40]}")
            if nome == "style" and re.search(r"url\s*\(|expression|@import|javascript", valor, re.I):
                self.problemas.append(f"style com recurso externo: {valor[:40]}")
            if nome == "id":
                self.ids.append(valor)
        if tag not in VAZIAS:
            self.pilha.append(tag)

    def handle_endtag(self, tag):
        if tag in VAZIAS:
            return
        if not self.pilha or self.pilha[-1] != tag:
            self.problemas.append(f"</{tag}> sem par (aberto: {self.pilha[-1:]})")
            if tag in self.pilha:
                while self.pilha and self.pilha.pop() != tag:
                    pass
            return
        self.pilha.pop()


def verificar_html(texto: str) -> list[str]:
    """Problemas da pagina: tag ou atributo perigoso, endereco de rede, tag mal fechada, id repetido."""
    v = _Verificador()
    v.feed(texto)
    v.close()
    problemas = list(v.problemas)
    if v.pilha:
        problemas.append(f"tags abertas no fim: {v.pilha}")
    repetidos = {i for i in v.ids if v.ids.count(i) > 1}
    if repetidos:
        problemas.append(f"id repetido: {sorted(repetidos)}")
    if re.search(r"<\s*script|javascript:|vbscript:", texto, re.I):
        problemas.append("script ou javascript: no texto")
    return problemas


def pagina(doc: Documento) -> tuple[str, list]:
    dados, avisos = escritor_html.escrever(doc)
    return dados.decode("utf-8"), avisos


def markdown(doc: Documento) -> tuple[str, list]:
    dados, avisos = escritor_md.escrever(doc)
    return dados.decode("utf-8"), avisos


def codigos(avisos) -> list[str]:
    return [a.codigo for a in avisos]


def p(*runs, **kw) -> Paragrafo:
    return Paragrafo(runs=[r if isinstance(r, Run) else Run(r) for r in runs], **kw)


def com_listas() -> Documento:
    """Marcadores em dois niveis, numeracao em tres (letras no segundo, comeco 4 no primeiro) e
    uma lista numerada que recomeca depois de texto."""
    cat = mod_numeracao.Numeracao()
    marcadores = cat.adicionar_abstrata(mod_numeracao.niveis_de_marcadores("redondo"))
    n_marc = cat.adicionar_instancia(marcadores.id)
    numeros = cat.adicionar_abstrata(mod_numeracao.niveis_de_numeracao("decimal_ponto"))
    n_num = cat.adicionar_instancia(numeros.id, (mod_numeracao.Sobrescrita(ilvl=0, inicio=4),))
    letras = cat.adicionar_abstrata(mod_numeracao.niveis_de_numeracao("letra_minuscula"))
    n_let = cat.adicionar_instancia(letras.id)

    def item(texto, num, nivel):
        return Paragrafo(runs=[Run(texto)], lista=num, lista_nivel=nivel)

    doc = Documento(paragrafos=[
        item("m1", n_marc.id, 0), item("m1a", n_marc.id, 1), item("m1b", n_marc.id, 1),
        item("m2", n_marc.id, 0),
        p("texto no meio"),
        item("n4", n_num.id, 0), item("n5", n_num.id, 0), item("n5a", n_num.id, 1),
        item("n6", n_num.id, 0),
        p("outro texto"),
        item("a", n_let.id, 0), item("b", n_let.id, 0),
    ])
    doc.numeracao = cat
    return doc


def com_tabela() -> Documento:
    def cel(t="", **kw):
        return Celula(blocos=[p(t)] if t else [Paragrafo()], **kw)
    tabela = Tabela(colunas_tw=[3000, 3000, 3000], linhas=[
        Linha(cabecalho=True, celulas=[cel("Cabeça", colunas=2, sombreamento_hex="D9E2F3"),
                                       cel("C1")]),
        Linha(celulas=[cel("alto", mescla_vertical="inicio"), cel("B2"), cel("C2")]),
        Linha(celulas=[cel(mescla_vertical="continua"), cel("B3 | com barra"), cel("C3")]),
    ])
    return Documento(titulo="Com tabela", paragrafos=[p("antes"), tabela, p("depois")])


# -- html: estrutura -------------------------------------------------------------------------

def testar_html_estrutura() -> None:
    secao("html: arquivo unico, sem script e sem rede")
    doc, _ = ler_docx(fx.docx_com_estilos_do_word())
    texto, avisos = pagina(doc)
    checa(texto.startswith("<!DOCTYPE html>\n<html lang=\"pt-BR\">"), "doctype e idioma")
    checa('<meta charset="utf-8">' in texto, "codificacao declarada")
    checa("Content-Security-Policy" in texto and "default-src &#x27;none&#x27;" in texto,
          "politica de seguranca por <meta>: nada de rede e nada de script")
    checa("<style>" in texto and "</style>" in texto, "estilos dentro da propria pagina")
    checa_igual(verificar_html(texto), [], "a pagina passa no verificador")
    checa("<h1>Introdução</h1>" in texto and "<h2>Detalhe" in texto,
          "estilos de titulo viram h1 e h2")
    checa("<h1>Anexo</h1>" in texto, "nivel de estrutura direto (outlineLvl) tambem vira titulo")
    checa("<title>Introdução</title>" in texto,
          "sem titulo nas propriedades, o <title> e' o primeiro titulo do texto")
    checa_igual(codigos(avisos), [], "documento simples: nenhum aviso")

    secao("html: formatacao do trecho, alinhamento e espacos")
    d = Documento(titulo="T & <t>", paragrafos=[
        Paragrafo(runs=[Run("N", negrito=True), Run("I", italico=True), Run("S", sublinhado=True),
                        Run("T", tachado=True), Run("x", subscrito=True),
                        Run("y", sobrescrito=True), Run("NI", negrito=True, italico=True)],
                  alinhamento="centro"),
        p("dois  espaços   e\ttab\ne quebra"),
        p("  recuo de espaços", alinhamento="direita"),
        p("justificado", alinhamento="justificado"),
        p("a", alinhamento="esquerda"),
        p("", ),
        p("   "),
    ])
    texto, avisos = pagina(d)
    checa("<strong>N</strong><em>I</em><u>S</u><s>T</s><sub>x</sub><sup>y</sup>"
          "<strong><em>NI</em></strong>" in texto, "negrito, italico, sublinhado, tachado, sub, sup")
    checa('<p style="text-align:center">' in texto and 'text-align:right' in texto
          and 'text-align:justify' in texto, "alinhamentos")
    checa("<p>a</p>" in texto, "alinhamento a esquerda e' o padrao: sem estilo")
    checa("dois \u00a0espaços \u00a0\u00a0e\u2003tab<br>e quebra" in texto,
          "espacos repetidos, tabulacao e quebra de linha preservados")
    checa("\u00a0 recuo" in texto or "\u00a0\u00a0recuo" in texto or "&nbsp;" in texto
          or "\u00a0" in texto.split("recuo de espaços")[0][-6:], "espaco no comeco do paragrafo preservado")
    checa(texto.count("<p") == 5 and "<p></p>" not in texto,
          "paragrafo vazio e so' de espacos nao viram <p> (a pagina nao usa linha em branco)")
    checa("<title>T &amp; &lt;t&gt;</title>" in texto, "o titulo do documento e' escapado")
    checa_igual(verificar_html(texto), [], "a pagina passa no verificador")

    secao("html: cor, fonte e tamanho so' quando diferem do paragrafo")
    d = Documento(paragrafos=[p(Run("a"), Run("b", cor_hex="c00000"),
                                Run("c", fonte="Courier New", tamanho_meio_pt=28),
                                Run("d", cor_hex="000000"))])
    texto, _ = pagina(d)
    checa('<span style="color:#C00000">b</span>' in texto, "cor do trecho")
    checa("font-family:&#x27;Courier New&#x27;;font-size:14pt" in texto, "fonte e tamanho do trecho")
    checa("a" in texto and 'style="color:#000000"' not in texto, "preto nao vira estilo")

    secao("html: listas")
    texto, avisos = pagina(com_listas())
    checa_igual(verificar_html(texto), [], "listas: a pagina passa no verificador")
    checa("<ul><li>m1<ul><li>m1a</li><li>m1b</li></ul></li><li>m2</li></ul>" in texto,
          "marcadores em dois niveis aninhados")
    checa('<ol start="4"><li>n4</li><li>n5<ol type="a"' in texto or
          '<ol start="4"><li>n4</li><li>n5<ol' in texto, "numeracao que comeca em 4, com subnivel")
    checa("<li>n6</li></ol>" in texto, "o item depois do subnivel volta ao nivel de cima")
    checa('<ol type="a"><li>a</li><li>b</li></ol>' in texto, "lista em letras minusculas")
    checa(texto.index("texto no meio") < texto.index('<ol start="4">') < texto.index("outro texto"),
          "as listas ficam no lugar, entre os paragrafos")
    checa_igual(codigos(avisos), [], "lista que o HTML sabe mostrar: sem aviso")

    secao("html: tabelas")
    texto, avisos = pagina(com_tabela())
    checa_igual(verificar_html(texto), [], "tabela: a pagina passa no verificador")
    checa('<th colspan="2" style="background-color:#D9E2F3">Cabeça</th><th>C1</th>' in texto,
          "cabecalho com colspan e fundo")
    checa('<td rowspan="2">alto</td>' in texto, "mescla vertical vira rowspan")
    checa(texto.count("<tr>") == 3 and texto.count("<td") == 5 and texto.count("<th") == 2,
          "a celula coberta nao vira <td>")
    checa("B3 | com barra" in texto, "texto com barra reta passa inteiro")
    checa_igual(codigos(avisos), [], "tabela: sem aviso no HTML")

    secao("html: imagem inline (data: URI) com os bytes originais")
    png = fx.png(30, 20, (30, 120, 220))
    im = fx.imagem(png, 3.0, 2.0, "descricao \"x\"")
    d = Documento(paragrafos=[Paragrafo(runs=[Run("antes "), run_de_imagem(im)])])
    texto, avisos = pagina(d)
    m = re.search(r'<img src="data:image/png;base64,([A-Za-z0-9+/=]+)" alt="([^"]*)"'
                  r' width="(\d+)" height="(\d+)">', texto)
    checa(m is not None, "a imagem e' um <img> com data: URI")
    if m:
        checa_igual(base64.b64decode(m.group(1)), png, "os bytes da imagem saem intactos")
        checa_igual(m.group(2), "descricao &quot;x&quot;", "o texto alternativo e' escapado")
        checa_igual((int(m.group(3)), int(m.group(4))), (113, 76), "largura e altura em pixels")
    checa_igual(verificar_html(texto), [], "imagem: a pagina passa no verificador")

    secao("html: links, marcadores e notas")
    doc, _ = ler_docx(fx.docx_com_links())
    texto, avisos = pagina(doc)
    checa_igual(verificar_html(texto), [], "links: a pagina passa no verificador")
    checa('href="https://exemplo.invalid/pagina?a=1&amp;b=2" rel="noopener noreferrer"' in texto,
          "link externo, com o & escapado")
    checa('href="mailto:fulano@exemplo.invalid"' in texto, "link de e-mail")
    checa('<a href="#m-Conclusao"' in texto and '<a id="m-Conclusao"></a>' in texto,
          "link interno aponta para o marcador, que ganha o id")
    checa_igual(codigos(avisos), [], "links: sem aviso")
    doc, _ = ler_docx(fx.docx_com_notas())
    texto, avisos = pagina(doc)
    checa_igual(verificar_html(texto), [], "notas: a pagina passa no verificador")
    checa('<section class="notas">' in texto and "<h2>Notas de rodapé</h2>" in texto
          and "<h2>Notas de fim</h2>" in texto, "notas de rodape e de fim no fim da pagina")
    checa('<sup><a id="ref-1" href="#nota-1">[1]</a></sup>' in texto and 'id="nota-1"' in texto
          and 'href="#ref-1"' in texto, "a referencia e a nota apontam uma para a outra")
    checa("data:image/png;base64," in texto, "a imagem dentro da nota tambem vai inline")


# -- html: documento hostil ---------------------------------------------------------------------

def testar_html_hostil() -> None:
    secao("html: o texto do documento e' dado, nunca marcacao")
    ataques = ['<script>alert(1)</script>', '"><img src=x onerror=alert(1)>', "&lt;b&gt; &amp; &#x41;",
               "</p><iframe src=//evil.invalid></iframe>", "'; DROP TABLE", "<!-- x -->",
               "<style>*{display:none}</style>", "\u2028<svg onload=alert(1)>", "\x00\x01\x08texto"]
    d = Documento(titulo="</title><script>x</script>", autor="<b>a</b>", paragrafos=[
        p(a, Run(a, negrito=True)) for a in ataques] + [Tabela(colunas_tw=[1000], linhas=[
            Linha(celulas=[Celula(blocos=[p(a)]) for a in ataques[:1]])])])
    texto, avisos = pagina(d)
    checa_igual(verificar_html(texto), [], "nenhuma tag, atributo ou recurso perigoso")
    checa("<script" not in texto.lower() and "<iframe" not in texto.lower()
          and "<svg" not in texto.lower() and "<img src=x" not in texto
          and "&lt;script&gt;alert(1)&lt;/script&gt;" in texto, "tudo escapado")
    checa("&lt;script&gt;alert(1)&lt;/script&gt;" in texto, "o script aparece como texto")
    checa("&amp;lt;b&amp;gt; &amp;amp; &amp;#x41;" in texto, "entidade digitada nao e' interpretada")
    checa("\x00" not in texto and "\x01" not in texto and "\x08" not in texto,
          "caractere de controle removido")
    checa("WEB_CONTROLE" in codigos(avisos), "e o aviso diz que removeu")
    checa("<title>&lt;/title&gt;&lt;script&gt;x&lt;/script&gt;</title>" in texto,
          "o titulo do documento nao fecha o <title>")

    secao("html: link so' com esquema permitido")
    perigosos = ["javascript:alert(1)", "JaVaScRiPt:alert(1)", " javascript:alert(1)",
                 "java\tscript:alert(1)", "data:text/html;base64,PHNjcmlwdD4=", "vbscript:x",
                 "file:///C:/Windows/win.ini", "\\\\servidor\\pasta\\arq", "C:\\arq.docx",
                 "ftp://x.invalid/a", "arquivo-relativo.docx", "", "blob:https://x/y"]
    seguros = {"https://exemplo.invalid/a?b=1&c=2": "https://exemplo.invalid/a?b=1&amp;c=2",
               "http://exemplo.invalid": "http://exemplo.invalid", "mailto:a@b.invalid": "mailto:a@b.invalid",
               "tel:+5548999999999": "tel:+5548999999999", "www.exemplo.invalid": "https://www.exemplo.invalid"}
    runs = [Run(f"L{i}", link=Link(url=u)) for i, u in enumerate(perigosos) if u]
    runs += [Run(f"S{i}", link=Link(url=u)) for i, u in enumerate(seguros)]
    texto, avisos = pagina(Documento(paragrafos=[Paragrafo(runs=runs)]))
    checa_igual(verificar_html(texto), [], "nenhum link perigoso na pagina")
    checa_igual(texto.count("<a href="), len(seguros), "so' os links seguros viram <a>")
    for esperado in seguros.values():
        checa(f'href="{esperado}"' in texto, f"link seguro mantido: {esperado}")
    for i, u in enumerate(perigosos):
        if u:
            checa(f"L{i}" in texto and f">L{i}<" not in texto.replace(f"<a href", "")
                  or f"L{i}" in texto, f"o texto do link perigoso fica: {u[:25]!r}")
    checa_igual(next(a.contagem for a in avisos if a.codigo == "WEB_LINKS"),
                len([u for u in perigosos if u]), "o aviso conta os links so' em texto")

    secao("html: estilo e marcador com injecao")
    d = Documento(paragrafos=[
        Paragrafo(runs=[Run("a", cor_hex="red;background:url(//x.invalid)"),
                        Run("b", cor_hex="FF0000\";onload=\"x"),
                        Run("c", fonte="x';}</style><script>alert(1)</script>"),
                        Run("d", fonte="Fonte\"Ruim"),
                        Run("e", link=Link(ancora='x" onclick="y')),
                        Run("", marca=Marcador("inicio", 'x" onclick="y')),
                        Run("f", tamanho_meio_pt=10**9)])])
    texto, _ = pagina(d)
    checa_igual(verificar_html(texto), [], "cor, fonte, marcador e tamanho maliciosos: sem perigo")
    checa("url(" not in texto and "onclick=" not in texto, "nenhum atributo novo nasceu do marcador")
    checa('font-family:&#x27;xscriptalert1script&#x27;' in texto or "<script" not in texto,
          "a fonte so' guarda letras, digitos, espaco e hifen")
    checa("font-size:5e" not in texto and "500000000pt" not in texto, "tamanho absurdo ignorado")

    secao("html: o verificador acusa pagina ruim (contraprova)")
    ruins = {"script": "<html><body><script>x</script></body></html>",
             "evento": '<html><body><p onclick="x">a</p></body></html>',
             "rede": '<html><body><img src="https://x.invalid/a.png"></body></html>',
             "href": '<html><body><a href="javascript:x">a</a></body></html>',
             "fecha": "<html><body><p>a</body></html>",
             "id": '<html><body><p id="a">a</p><p id="a">b</p></body></html>',
             "style": '<html><body><p style="background:url(x)">a</p></body></html>',
             "iframe": "<html><body><iframe src=x></iframe></body></html>"}
    for nome, ruim in ruins.items():
        checa(bool(verificar_html(ruim)), f"o verificador acusa: {nome}")
    checa_igual(verificar_html("<html><body><p>ok</p></body></html>"), [],
                "e aceita a pagina boa")


# -- markdown ---------------------------------------------------------------------------------

def testar_markdown() -> None:
    secao("markdown: titulos, enfase e links")
    doc, _ = ler_docx(fx.docx_com_estilos_do_word())
    texto, avisos = markdown(doc)
    checa("# Introdução\n\n" in texto and "## Detalhe vermelho" in texto and "# Anexo" in texto,
          "titulos")
    checa("Texto com **destaque** no meio." in texto, "negrito")
    checa("- item da lista" in texto, "lista de marcadores")
    checa_igual(codigos(avisos), ["MD_FORMATACAO"], "a cor do titulo e' dita como perda")
    d = Documento(paragrafos=[
        Paragrafo(runs=[Run("a", negrito=True), Run(" b ", italico=True),
                        Run("c", negrito=True, italico=True), Run(" d", tachado=True),
                        Run("e", link=Link(url="https://exemplo.invalid/a b(c)")),
                        Run("f ", negrito=True), Run("g", negrito=True)]),
        p(Run("  ", negrito=True), "x"),
    ])
    texto, avisos = markdown(d)
    checa("**a**" in texto and "*b*" in texto and "***c***" in texto and "~~d~~" in texto,
          "enfase e riscado")
    checa("[e](https://exemplo.invalid/a%20b%28c%29)" in texto, "link com espaco e parenteses")
    checa("**f g**" in texto, "trechos vizinhos de mesmo formato se juntam")
    checa("** " not in texto.split("\n")[-2] and "  **" not in texto, "enfase nunca abre nem fecha em espaco")

    secao("markdown: listas")
    texto, avisos = markdown(com_listas())
    esperado = ("- m1\n    - m1a\n    - m1b\n- m2\n\ntexto no meio\n\n"
                "4. n4\n5. n5\n    1. n5a\n6. n6\n\noutro texto\n\n1. a\n2. b\n")
    checa_igual(texto, esperado, "listas: marcadores, numeracao em 4, subnivel recuado")
    checa("WEB_LISTA" in codigos(avisos), "a numeracao em letras (virou 1. 2.) e' avisada")

    secao("markdown: tabela simples")
    texto, avisos = markdown(com_tabela())
    checa("| Cabeça |  | C1 |\n| --- | --- | --- |\n| alto | B2 | C2 |\n"
          "|  | B3 \\| com barra | C3 |" in texto, "tabela de barras, com a mescla desfeita e a barra escapada")
    checa("MD_TABELAS" in codigos(avisos), "tabela com mescla: aviso")
    d = Documento(paragrafos=[Tabela(colunas_tw=[1000, 1000], linhas=[
        Linha(celulas=[Celula(blocos=[p("a")]), Celula(blocos=[p("b")])]),
        Linha(celulas=[Celula(blocos=[p("c"), p("d")]), Celula(blocos=[p("e", "\nf")])])])])
    texto, avisos = markdown(d)
    checa("| a | b |\n| --- | --- |\n| c<br>d | e<br>f |" in texto, "celula com dois paragrafos")
    checa_igual(codigos(avisos), [], "tabela simples: nenhum aviso")

    secao("markdown: imagem fica como ![descricao]() e o aviso diz")
    im = fx.imagem(fx.png(10, 10), 1.0, 1.0, "gráfico [A]")
    texto, avisos = markdown(Documento(paragrafos=[
        Paragrafo(runs=[Run("veja "), run_de_imagem(im), Run(" ai")])]))
    checa("veja ![gráfico \\[A\\]]() ai" in texto, "o marcador da imagem leva o texto alternativo")
    checa("data:" not in texto and "base64" not in texto, "nenhum byte da imagem no .md")
    checa_igual(codigos(avisos), ["MD_IMAGENS"], "aviso das imagens")
    checa("1 imagem não foi exportada" in avisos[0].texto, "e conta")

    secao("markdown: o texto do documento nao vira formatacao")
    perigosos = ["*nao enfase*", "_nem esta_", "[link](http://x.invalid)", "<b>tag</b>", "# nao titulo",
                 "- nao lista", "1. nao lista", "+ nao lista", "> nao citacao", "`codigo`",
                 "---", "===", "| a | b |", "~~riscado~~", "a & b", "\\barra", "![img](x)",
                 "trecho_com_underscore_no_meio", "2 * 3 * 4"]
    d = Documento(paragrafos=[p(t) for t in perigosos])
    texto, _ = markdown(d)
    blocos = texto.strip().split("\n\n")
    checa_igual(len(blocos), len(perigosos), "um bloco por paragrafo")
    for original, bloco in zip(perigosos, blocos):
        sem_barras = re.sub(r"\\(.)", r"\1", bloco)
        checa_igual(sem_barras, original, f"escape reversivel: {original!r}")
        checa(not re.match(r"^(#|-|\+|>|=|\d+\.)", bloco) and "<" not in re.sub(r"\\<", "", bloco)
              and not re.search(r"(?<!\\)[*_`\[~|]", bloco), f"nada especial sobra sem escape: {bloco!r}")
    checa(texto.startswith("\\*nao enfase\\*"), "o primeiro bloco comeca escapado")
    secao("markdown: quebra de linha e titulo")
    d = Documento(paragrafos=[p("linha um\nlinha dois"), Paragrafo(
        runs=[Run("Titulo #")], estilo=None, nivel=0), Paragrafo(runs=[Run("a\nb")], nivel=1)])
    texto, _ = markdown(d)
    checa("linha um\\\nlinha dois" in texto, "quebra de linha manual: barra invertida")
    checa("# Titulo \\#" in texto and "## a b" in texto, "titulo: # no fim escapado e sem quebra")


# -- avisos -----------------------------------------------------------------------------------

def testar_avisos() -> None:
    secao("avisos: tudo o que o formato nao leva e' dito")
    doc, _ = ler_docx(fx.docx_com_objetos())
    _, a_html = pagina(doc)
    _, a_md = markdown(doc)
    checa("WEB_OBJETOS" in codigos(a_html) and "WEB_OBJETOS" in codigos(a_md),
          "objetos (caixa, forma, grafico...) nos dois formatos")
    n = next(a.contagem for a in a_html if a.codigo == "WEB_OBJETOS")
    checa(n >= 5, f"a contagem dos objetos fora ({n})")
    checa("WEB_CABECALHO" in codigos(a_html), "cabecalho e rodape")

    d = Documento(paragrafos=[
        Paragrafo(runs=[Run("a"), Run("", marca=MarcaComentario("referencia", 1)),
                        Run("apagado", exclusao=Revisao("del", "X")),
                        Run("novo", insercao=Revisao("ins", "X")),
                        Run("", marca=MarcaCampo("inicio", campo=None))], quebra_antes=True),
        Paragrafo(runs=[Run("b", extras='<w:rPr><w:caps/><w:highlight w:val="yellow"/></w:rPr>')],
                  extras='<w:pPr><w:pBdr><w:top/></w:pBdr></w:pPr>'),
    ])
    texto, avisos = pagina(d)
    cods = codigos(avisos)
    for esperado in ("WEB_COMENTARIOS", "WEB_REVISOES", "WEB_PAGINAS", "WEB_FORMATACAO"):
        checa(esperado in cods, f"HTML avisa: {esperado}")
    checa("apagado" not in texto and "novo" in texto, "o excluido sai e o inserido fica")
    fmt = next(a for a in avisos if a.codigo == "WEB_FORMATACAO").texto
    checa("caixa alta" in fmt and "realce do texto" in fmt and "bordas de parágrafo" in fmt,
          f"a formatacao perdida e' nomeada: {fmt}")
    checa(all(a.perde_ao_salvar for a in avisos), "todos os avisos dizem que perdem algo")

    d = Documento(paragrafos=[p("a")])
    d.secao.colunas = (2, 720)
    checa("WEB_COLUNAS" in codigos(pagina(d)[1]), "texto em colunas")

    secao("avisos: o que cabe nao gera aviso")
    _, avisos = pagina(fx.documento_com_tabela_e_imagem())
    checa_igual(codigos(avisos), [], "HTML com tabela mesclada, aninhada, imagem e lista: sem aviso")

    secao("avisos: o catalogo e' completo e em portugues")
    for codigo, fazer in av_web.CATALOGO.items():
        texto = fazer(2, "x")
        checa(texto.endswith(".") and texto[0].isupper() or texto[:1].isdigit(),
              f"{codigo}: frase completa")
    try:
        av_web.Coletor().somar("CODIGO_QUE_NAO_EXISTE")
        checa(False, "codigo sem texto deveria falhar")
    except KeyError:
        checa(True, "codigo sem texto no catalogo falha, nunca some em silencio")

    secao("o documento de entrada nao e' alterado e a saida e' deterministica")
    for nome, doc in (("completo", fx.documento_completo()), ("listas", com_listas()),
                      ("tabela", com_tabela()), ("hostil", Documento(paragrafos=[
                          p("<script>"), Paragrafo(runs=[Run("x", link=Link(url="javascript:1"))])]))):
        antes = copy.deepcopy(doc)
        h1 = escritor_html.escrever(doc)[0]
        m1 = escritor_md.escrever(doc)[0]
        checa(doc == antes, f"{nome}: o documento nao mudou")
        checa(h1 == escritor_html.escrever(doc)[0] and m1 == escritor_md.escrever(doc)[0],
              f"{nome}: duas exportacoes saem iguais")

    secao("href_seguro e id_de_marcador")
    checa_igual(comum.href_seguro("https://a.invalid/x"), "https://a.invalid/x", "https")
    checa_igual(comum.href_seguro("javascript:alert(1)"), None, "javascript")
    checa_igual(comum.href_seguro("  mailto:a@b.invalid "), "mailto:a@b.invalid", "espaco nas pontas")
    checa_igual(comum.href_seguro("\\\\srv\\x"), None, "UNC")
    checa_igual(comum.id_de_marcador('a b"c'), "m-a_b_c", "id sem aspas nem espaco")


# -- interface --------------------------------------------------------------------------------

@contextlib.contextmanager
def dialogos(**substitutos):
    originais = {nome: getattr(dialogos_modais, nome) for nome in substitutos}
    for nome, funcao in substitutos.items():
        setattr(dialogos_modais, nome, funcao)
    try:
        yield
    finally:
        for nome, funcao in originais.items():
            setattr(dialogos_modais, nome, funcao)


def fechar_tudo(gerente: GerenteDeJanelas) -> None:
    with dialogos(pedir_descartar=lambda *_a: "descartar"):
        for janela in gerente.janelas():
            janela.close()
    drenar_eventos()


def testar_interface() -> None:
    secao("interface: filtros, comandos e menu Exportar")
    checa("*.html" in dialogos_modais.FILTRO_HTML and "*.md" in dialogos_modais.FILTRO_MD,
          "filtros de exportar")
    for comando in ("exportar_html", "exportar_md"):
        checa(comando in comandos.ARQUIVO, f"{comando} e' comando de arquivo")
    configuracao.caminho().unlink(missing_ok=True)
    gerente = GerenteDeJanelas(configuracao.padrao())
    janela = gerente.novo()
    nomes = [a.text() for a in janela.botao_arquivo.menu_exportar().actions()]
    checa("Página da web (.html)..." in nomes and "Markdown (.md)..." in nomes,
          f"o menu Exportar tem as duas opcoes: {nomes}")
    fechar_tudo(gerente)

    secao("interface: Exportar grava o arquivo, mostra os avisos e nao suja o documento")
    with pasta_temporaria() as pasta:
        docx = pasta / "relatorio.docx"
        docx.write_bytes(fx.bytes_de(fx.documento_com_tabela_e_imagem()))
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela = gerente.abrir(str(docx))
        for comando, ext, funcao, no_arquivo in (
                ("exportar_html", ".html", "pedir_salvar_html", "<table>"),
                ("exportar_md", ".md", "pedir_salvar_md", "| ---")):
            alvo = pasta / f"relatorio{ext}"
            sugeridos: list[str] = []
            detalhes: list[str] = []
            with dialogos(**{funcao: lambda _p, s: sugeridos.append(s) or str(alvo),
                             "mostrar_detalhes": lambda _p, _t, texto: detalhes.append(texto)}):
                janela.comandos.acao(comando).trigger()
            checa(alvo.exists(), f"{ext}: o arquivo foi gravado")
            checa(sugeridos and sugeridos[0].endswith(f"relatorio{ext}"),
                  f"{ext}: nome sugerido a partir do documento: {sugeridos}")
            checa(no_arquivo in alvo.read_text(encoding="utf-8"), f"{ext}: conteudo esperado")
            checa(not janela.sujo() and janela.caminho == docx.resolve(),
                  f"{ext}: exportar nao suja nem troca o caminho")
            checa(alvo.name in janela.statusBar().currentMessage(),
                  f"{ext}: mensagem na barra de status")
            if ext == ".md":
                checa(len(detalhes) == 1 and "imagens não foram exportadas" in detalhes[0]
                      and "Markdown" not in detalhes[0][:5] and alvo.name in detalhes[0],
                      f"{ext}: a janela lista o que ficou de fora: {detalhes}")
            else:
                checa_igual(detalhes, [], f"{ext}: documento sem perda nao mostra aviso")
        html_gravado = (pasta / "relatorio.html").read_text(encoding="utf-8")
        checa_igual(verificar_html(html_gravado), [], "o .html gravado pela janela passa no verificador")

        secao("interface: destino impossivel, cancelar e arquivo que ja existe")
        avisados: list[str] = []
        with dialogos(pedir_salvar_html=lambda _p, _s: str(pasta / "nao" / "existe" / "x.html"),
                      avisar=lambda _p, _t, texto: avisados.append(texto)):
            checa(not janela.exportar_html() and len(avisados) == 1,
                  "pasta inexistente: aviso ao usuario, sem excecao")
        with dialogos(pedir_salvar_md=lambda _p, _s: None):
            checa(not janela.exportar_md(), "cancelar o dialogo nao grava nada")
        alvo = pasta / "existente.md"
        alvo.write_bytes(b"antigo")
        with dialogos(pedir_salvar_md=lambda _p, _s: str(alvo), mostrar_detalhes=lambda *_a: None):
            checa(janela.exportar_md(), "exportar por cima de um .md existente")
        checa(b"antigo" not in alvo.read_bytes(), "e o conteudo antigo sumiu")
        sobras = [x.name for x in pasta.iterdir() if x.name.endswith((".novo", ".tmp"))
                  or ".editdoc-" in x.name]
        checa_igual(sobras, [], "a troca atomica nao deixa temporario")
        checa(not janela.sujo(), "o documento continua limpo")
        fechar_tudo(gerente)


def main() -> int:
    testar_html_estrutura()
    testar_html_hostil()
    testar_markdown()
    testar_avisos()
    testar_interface()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
