"""Colar especial: o HTML da area de transferencia (de navegador, Word, e-mail) e os modos de colar.

O HTML de fora e' dado hostil. `limpar_html` NAO o repassa ao Qt: le a pagina, descarta o que nao
e' texto (script, estilo, quadros, objetos, formularios, imagens), e escreve de novo so' o que o
EditDoc entende: negrito, italico, sublinhado, tachado, sobrescrito, subscrito, titulos,
paragrafos, listas, tabelas simples, citacao, texto pre-formatado e links http, https, mailto e
tel. Nada de rede (o Qt nem chega a ver um <img> ou um <link>), nada de CSS alem de negrito,
italico, sublinhado, tachado e posicao do texto, que o Google Docs e o Word usam em vez das tags.
Cor, fonte, tamanho, classe, id e eventos nunca passam. Pagina grande demais, funda demais ou com
tags demais volta como `None`: quem cola usa o texto puro.

Os modos (`MODOS`):

* "manter": o texto como veio (o HTML limpo, ou o do proprio EditDoc, que e' de confianca);
* "mesclar": o texto usa a fonte, o tamanho e a cor do ponto de colagem e mantem so' o que e'
  enfase (negrito, italico, sublinhado, tachado, sobrescrito, subscrito), links, listas e tabelas;
* "texto": so' o texto, na formatacao do ponto de colagem.
"""

from __future__ import annotations

import html
import re
from html.parser import HTMLParser

from PySide6.QtGui import QTextCharFormat, QTextCursor, QTextFormat

from editdoc.ponte_qt import estilos as pq
from editdoc.ponte_qt import propriedades as pq_props
from editdoc.ponte_qt.estilos import PROP_ESTILO_CAR, TIPO_OPACO

P = QTextFormat.Property
MODOS = ("manter", "mesclar", "texto")
NOMES_DOS_MODOS = {"manter": "Manter a formatação de origem",
                   "mesclar": "Mesclar a formatação",
                   "texto": "Manter somente o texto"}
#: Maior HTML aceito, de tags aninhadas e de tags no total (acima disso: texto puro).
MAXIMO_DE_CARACTERES = 4_000_000
MAXIMO_DE_PROFUNDIDADE = 64
MAXIMO_DE_TAGS = 100_000

_DESCARTA = frozenset({
    "script", "style", "head", "title", "noscript", "template", "svg", "math", "iframe", "object",
    "embed", "applet", "frameset", "frame", "select", "textarea", "button", "audio", "video",
    "canvas", "map", "datalist", "xml", "noembed", "noframes", "plaintext"})
_VAZIAS = frozenset({"br", "hr", "img", "input", "meta", "link", "col", "wbr", "area", "base",
                     "source", "track", "param", "embed", "basefont", "bgsound", "keygen"})
#: Tag -> marca de enfase.
_MARCA_DA_TAG = {"b": "b", "strong": "b", "i": "i", "em": "i", "cite": "i", "dfn": "i", "var": "i",
                 "u": "u", "ins": "u", "s": "s", "strike": "s", "del": "s", "sub": "sub",
                 "sup": "sup"}
_ORDEM_DAS_MARCAS = ("b", "i", "u", "s", "sub", "sup")
#: Caixas sem formato proprio: viram <div> (o Qt as trata como bloco).
_CAIXAS = frozenset({"div", "section", "article", "header", "footer", "main", "nav", "aside",
                     "figure", "figcaption", "address", "fieldset", "details", "summary", "dl",
                     "dt", "dd", "center", "hgroup", "caption"})
_BLOCOS = frozenset({"p", "h1", "h2", "h3", "h4", "h5", "h6", "blockquote", "pre", "ul", "ol",
                     "li", "table", "thead", "tbody", "tfoot", "tr", "th", "td"})
_ESQUEMAS_DE_LINK = ("http", "https", "mailto", "tel")
_CONTROLE = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f  ￼﻿]")
_ESPACOS = re.compile(r"[ \t\r\n\f]+")
#: A ultima coisa escrita foi fronteira de bloco: o espaco logo depois nao conta.
_FRONTEIRA = re.compile(r"</?(?:p|div|li|ul|ol|table|thead|tbody|tfoot|tr|td|th|h[1-6]|"
                        r"blockquote|pre)\b|<br>$")
_CSS_PESO = re.compile(r"font-weight\s*:\s*([a-z0-9]+)", re.I)
_CSS_ESTILO = re.compile(r"font-style\s*:\s*([a-z]+)", re.I)
_CSS_DECORACAO = re.compile(r"text-decoration(?:-line)?\s*:\s*([a-z \-]+)", re.I)
_CSS_ALINHAMENTO_VERTICAL = re.compile(r"vertical-align\s*:\s*([a-z\-]+)", re.I)


def href_seguro(href: str | None) -> str | None:
    """O endereco do link, se for http, https, mailto ou tel; senao None (relativo, javascript:,
    data:, file:, vbscript:... nao viram link)."""
    if not href:
        return None
    limpo = re.sub(r"[\x00-\x20\x7f-\x9f]+", "", href)
    if not limpo or len(limpo) > 2048:
        return None
    esquema, dois_pontos, _resto = limpo.partition(":")
    if not dois_pontos or esquema.lower() not in _ESQUEMAS_DE_LINK:
        return None
    return limpo


def _inteiro(valor: str | None, minimo: int, maximo: int) -> int | None:
    try:
        n = int((valor or "").strip())
    except ValueError:
        return None
    return n if minimo <= n <= maximo else None


def _marcas_do_estilo(estilo: str | None, marcas: set[str]) -> None:
    """Negrito, italico, sublinhado, tachado e posicao que o CSS inline pede (muda `marcas`)."""
    if not estilo:
        return
    m = _CSS_PESO.search(estilo)
    if m:
        peso = m.group(1).lower()
        if peso in ("bold", "bolder") or (peso.isdigit() and int(peso) >= 600):
            marcas.add("b")
        elif peso in ("normal", "lighter") or peso.isdigit():
            marcas.discard("b")  # o <b style="font-weight:normal"> que o Google Docs poe em volta
    m = _CSS_ESTILO.search(estilo)
    if m:
        if m.group(1).lower() in ("italic", "oblique"):
            marcas.add("i")
        elif m.group(1).lower() == "normal":
            marcas.discard("i")
    m = _CSS_DECORACAO.search(estilo)
    if m:
        palavras = m.group(1).lower().split()
        if "underline" in palavras:
            marcas.add("u")
        if "line-through" in palavras:
            marcas.add("s")
        if "none" in palavras:
            marcas.discard("u")
            marcas.discard("s")
    m = _CSS_ALINHAMENTO_VERTICAL.search(estilo)
    if m and m.group(1).lower() in ("sub", "super"):
        marcas.add("sub" if m.group(1).lower() == "sub" else "sup")


class _Recusado(Exception):
    """A pagina passou de um limite: o chamador cola o texto puro."""


class _Limpador(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.saida: list[str] = []
        #: (nome da tag, tags a fechar). Descartar tem o nome e nada a fechar.
        self.pilha: list[tuple[str, list[str]]] = []
        self.descartando = 0
        self.pre = 0
        self.tags = 0

    # -- tags
    def handle_starttag(self, tag: str, atrs) -> None:
        tag = tag.lower()
        self.tags += 1
        if self.tags > MAXIMO_DE_TAGS:
            raise _Recusado
        if self.descartando:
            if tag in _DESCARTA and tag not in _VAZIAS:
                self.descartando += 1
                self.pilha.append((tag, []))
            return
        if tag in _VAZIAS:
            if tag == "br":
                self.saida.append("<br>")
            return
        if tag in _DESCARTA:
            self.descartando = 1
            self.pilha.append((tag, []))
            return
        if len(self.pilha) >= MAXIMO_DE_PROFUNDIDADE:
            raise _Recusado
        atributos = {nome.lower(): (valor or "") for nome, valor in atrs}
        abrir, fechar = self._traduzir(tag, atributos)
        self.saida.extend(abrir)
        self.pilha.append((tag, fechar))
        if tag == "pre":
            self.pre += 1

    def handle_startendtag(self, tag: str, atrs) -> None:
        self.handle_starttag(tag, atrs)
        if tag.lower() not in _VAZIAS:
            self.handle_endtag(tag)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in _VAZIAS or not any(nome == tag for nome, _ in self.pilha):
            return
        while self.pilha:
            nome, fechar = self.pilha.pop()
            if nome in _DESCARTA:
                self.descartando -= 1
            else:
                self.saida.extend(fechar)
                if nome == "pre":
                    self.pre -= 1
            if nome == tag:
                break

    def _traduzir(self, tag: str, atributos: dict[str, str]) -> tuple[list[str], list[str]]:
        """(o que escrever ao abrir, o que escrever ao fechar)."""
        marcas = {m for t, m in _MARCA_DA_TAG.items() if t == tag}
        _marcas_do_estilo(atributos.get("style"), marcas)
        abrir = [f"<{m}>" for m in _ORDEM_DAS_MARCAS if m in marcas]
        fechar = [f"</{m}>" for m in reversed(_ORDEM_DAS_MARCAS) if m in marcas]
        if tag == "a":
            alvo = href_seguro(atributos.get("href"))
            if alvo is not None:
                abrir.insert(0, f'<a href="{html.escape(alvo, quote=True)}">')
                fechar.append("</a>")
        elif tag in ("h1", "h2", "h3", "h4", "h5", "h6", "p", "blockquote", "pre", "li", "tr",
                     "thead", "tbody", "tfoot", "ul"):
            abrir.insert(0, f"<{tag}>")
            fechar.append(f"</{tag}>")
        elif tag == "ol":
            inicio = _inteiro(atributos.get("start"), 0, 99999)
            abrir.insert(0, "<ol>" if inicio is None else f'<ol start="{inicio}">')
            fechar.append("</ol>")
        elif tag == "table":
            abrir.insert(0, '<table border="1" cellspacing="0" cellpadding="4">')
            fechar.append("</table>")
        elif tag in ("td", "th"):
            extra = ""
            for nome in ("colspan", "rowspan"):
                n = _inteiro(atributos.get(nome), 2, 200)
                if n is not None:
                    extra += f' {nome}="{n}"'
            abrir.insert(0, f"<{tag}{extra}>")
            fechar.append(f"</{tag}>")
        elif tag in _CAIXAS:
            abrir.insert(0, "<div>")
            fechar.append("</div>")
        return abrir, fechar

    # -- texto
    def handle_data(self, dado: str) -> None:
        if self.descartando:
            return
        dado = _CONTROLE.sub("", dado)
        if not dado:
            return
        if not self.pre:
            dado = _ESPACOS.sub(" ", dado)
            if dado == " " and (not self.saida or _FRONTEIRA.match(self.saida[-1])):
                return  # espaco solto entre blocos
        self.saida.append(html.escape(dado, quote=False))

    def handle_comment(self, dado: str) -> None:  # comentarios e marcadores de fragmento
        return

    def handle_decl(self, decl: str) -> None:
        return

    def handle_pi(self, dado: str) -> None:
        return

    def unknown_decl(self, dado: str) -> None:
        return

    def resultado(self) -> str:
        while self.pilha:
            nome, fechar = self.pilha.pop()
            if nome not in _DESCARTA:
                self.saida.extend(fechar)
        return "".join(self.saida)


def limpar_html(bruto: str) -> str | None:
    """O HTML so' com o que o EditDoc entende, pronto para `QTextDocumentFragment.fromHtml`.
    None se a pagina passa de algum limite (o chamador usa o texto puro)."""
    if len(bruto) > MAXIMO_DE_CARACTERES:
        return None
    limpador = _Limpador()
    try:
        limpador.feed(bruto)
        limpador.close()
        corpo = limpador.resultado()
    except (_Recusado, RecursionError):
        return None
    return f"<html><body>{corpo}</body></html>"


def texto_da_area(md) -> str:
    """O texto puro da area de transferencia: o que o outro programa deu como texto e, na falta,
    o do HTML limpo (sem imagens, estilos nem scripts)."""
    texto = md.text() if md.hasText() else ""
    if texto.strip():
        return _CONTROLE.sub("", texto)
    if md.hasHtml():
        from PySide6.QtGui import QTextDocumentFragment
        limpo = limpar_html(md.html())
        if limpo is not None:
            return _CONTROLE.sub("", QTextDocumentFragment.fromHtml(limpo).toPlainText())
    return ""


# -- formato do ponto de colagem --------------------------------------------------------

#: O que o texto herda do ponto de colagem quando se mescla.
_DO_DESTINO = (P.FontFamilies, P.FontFamily, P.FontPointSize, P.ForegroundBrush)
_ENFASE = (P.FontWeight, P.FontItalic, P.TextUnderlineStyle, P.FontUnderline, P.FontStrikeOut,
           P.TextVerticalAlignment)


def formato_do_destino(cf: QTextCharFormat) -> QTextCharFormat:
    """So' a formatacao do formato do ponto de colagem (sem link, marca, nota nem campo)."""
    novo = QTextCharFormat()
    for prop in (*pq.PROPS_QT_CARACTERE, *pq_props.PROPS_APARENCIA_CARACTERE, PROP_ESTILO_CAR,
                 pq_props.PROP_RPR_EXTRA):
        if cf.hasProperty(prop):
            novo.setProperty(prop, cf.property(prop))
    return novo


def aplicar_destino(doc, inicio: int, fim: int, destino: QTextCharFormat, so_texto: bool) -> None:
    """O colado em [inicio, fim) passa a ter a formatacao do ponto de colagem.

    `so_texto`: toda a formatacao e' a do destino. Sem ele (mesclar): fonte, tamanho, cor e estilo
    de caractere sao do destino; negrito, italico, sublinhado, tachado, posicao, links e extras do
    texto ficam. Imagens e objetos nao mudam. Quem chama abre e fecha o bloco de edicao.
    """
    todas = (*pq.PROPS_QT_CARACTERE, *pq_props.PROPS_APARENCIA_CARACTERE, PROP_ESTILO_CAR,
             pq_props.PROP_RPR_EXTRA)
    props = todas if so_texto else (*_DO_DESTINO, PROP_ESTILO_CAR)
    trechos = []
    bloco = doc.findBlock(inicio)
    while bloco.isValid() and bloco.position() < fim:
        for a, b, cf in pq.trechos_do_bloco(bloco):
            a, b = max(a, inicio), min(b, fim)
            if a < b and not cf.isImageFormat() and cf.objectType() != TIPO_OPACO:
                trechos.append((a, b, cf))
        bloco = bloco.next()
    for a, b, cf in trechos:
        novo = QTextCharFormat(cf)
        if so_texto:
            novo.setAnchor(False)
            novo.setAnchorHref("")
        for prop in props:
            if prop == P.ForegroundBrush and cf.isAnchor() and not so_texto:
                continue  # o link guarda a cor de link
            novo.clearProperty(prop)
            if destino.hasProperty(prop):
                novo.setProperty(prop, destino.property(prop))
        if novo != cf:
            c = QTextCursor(doc)
            c.setPosition(a)
            c.setPosition(b, QTextCursor.MoveMode.KeepAnchor)
            c.setCharFormat(novo)
