"""Documento -> pagina .html de arquivo unico. Sem Qt.

Arquivo unico: estilos num `<style>` e imagens em `data:` URI (base64), sem arquivo ao lado. Estilos
minimos (largura de leitura, tabela com grade, imagem que cabe). A pagina nao tem script, nao busca
nada na rede (`Content-Security-Policy` por `<meta>`: `default-src 'none'; img-src data:`) e todo
texto do documento passa por `html.escape`. O link so' sai para http, https, mailto e tel
(`comum.href_seguro`); o numero, a cor e a fonte que entram em `style` so' saem depois de validados.

Vai: titulos (h1 a h6), paragrafos com negrito, italico, sublinhado, tachado, sobrescrito,
subscrito, cor, fonte e tamanho do trecho, alinhamento do paragrafo, listas de marcadores e de
numeracao (varios niveis, letras e romanos, comeco do numero), tabelas (mescla, cabecalho, fundo),
imagens na linha, links, marcadores usados por link, notas de rodape e de fim (numeradas no fim).
O que nao vai fica nos avisos (`avisos.py`).
"""

from __future__ import annotations

import base64
import html as _html
import re

from editdoc import VERSAO
from editdoc.formato_web import comum
from editdoc.formato_web.comum import (Item, NoNota, NoParagrafo, NoTabela, Resultado, Trecho)

_MIDIA = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp"}
_TIPO_OL = {"lowerLetter": "a", "upperLetter": "A", "lowerRoman": "i", "upperRoman": "I"}
_ESPACOS = re.compile(r" {2,}")
_EMU_POR_PX = 9525
_PX_MAXIMO = 20000
CSS = (
    "body{font-family:Calibri,'Segoe UI',Arial,sans-serif;line-height:1.5;max-width:50rem;"
    "margin:2rem auto;padding:0 1rem;color:#222}"
    "h1,h2,h3,h4,h5,h6{line-height:1.25}"
    "table{border-collapse:collapse;margin:1rem 0}"
    "td,th{border:1px solid #999;padding:.3rem .6rem;vertical-align:top}"
    "th{background:#f0f0f0;text-align:left}"
    "img{max-width:100%;height:auto}"
    "section.notas{border-top:1px solid #999;margin-top:2rem;font-size:.9em}"
)
#: Sem script e sem rede: so' o que a pagina traz dentro dela.
POLITICA = "default-src 'none'; img-src data:; style-src 'unsafe-inline'"


def _t(texto: str) -> str:
    return _html.escape(texto, quote=True)


def _texto(texto: str) -> str:
    """Texto do documento: escapado, com os espacos repetidos e a quebra de linha preservados."""
    saida = _ESPACOS.sub(lambda m: " " + " " * (len(m.group()) - 1), _t(texto))
    return saida.replace("\t", " ").replace("\n", "<br>")


def _estilo_do_trecho(t: Trecho) -> str:
    partes = []
    if t.cor:
        partes.append(f"color:#{t.cor}")
    if t.fonte:
        partes.append(f"font-family:'{t.fonte}'")
    if t.tamanho_pt:
        partes.append(f"font-size:{t.tamanho_pt:g}pt")
    return ";".join(partes)


def _imagem(im) -> str:
    dados = base64.b64encode(im.dados).decode("ascii")
    midia = _MIDIA.get(im.formato, "application/octet-stream")
    atrs = f'src="data:{midia};base64,{dados}" alt="{_t(im.descricao or "")}"'
    if im.largura_emu > 0 and im.altura_emu > 0:
        w = min(max(round(im.largura_emu / _EMU_POR_PX), 1), _PX_MAXIMO)
        h = min(max(round(im.altura_emu / _EMU_POR_PX), 1), _PX_MAXIMO)
        atrs += f' width="{w}" height="{h}"'
    return f"<img {atrs}>"


def _inline(trechos: list[Trecho]) -> str:
    partes: list[str] = []
    for t in trechos:
        if t.ancora is not None:
            partes.append(f'<a id="{_t(t.ancora)}"></a>')
            continue
        if t.nota is not None:
            ordem, rotulo = t.nota
            partes.append(f'<sup><a id="ref-{ordem}" href="#nota-{ordem}">[{_t(rotulo)}]</a></sup>')
            continue
        if t.imagem is not None:
            saida = _imagem(t.imagem)
        else:
            saida = _texto(t.texto)
            estilo = _estilo_do_trecho(t)
            if estilo:
                saida = f'<span style="{_t(estilo)}">{saida}</span>'
            for ligado, marca in ((t.subscrito, "sub"), (t.sobrescrito, "sup"),
                                  (t.tachado, "s"), (t.sublinhado, "u"), (t.italico, "em"),
                                  (t.negrito, "strong")):
                if ligado:
                    saida = f"<{marca}>{saida}</{marca}>"
        if t.link:
            saida = f'<a href="{_t(t.link)}" rel="noopener noreferrer">{saida}</a>'
        partes.append(saida)
    texto = "".join(partes)
    return " " + texto[1:] if texto.startswith(" ") else texto


class _Pagina:
    def __init__(self) -> None:
        self.partes: list[str] = []
        #: listas abertas: (ilvl, num, tag)
        self.pilha: list[tuple] = []

    def fechar_listas(self, ate: int = -1) -> None:
        """Fecha as listas ate' sobrar `ate` delas abertas."""
        while len(self.pilha) > max(ate, 0):
            _ilvl, _num, tag = self.pilha.pop()
            self.partes.append(f"</li></{tag}>")
            if not self.pilha:
                self.partes.append("\n")

    def item(self, no: NoParagrafo) -> None:
        it: Item = no.item
        while self.pilha and self.pilha[-1][0] > it.ilvl:
            self.fechar_listas(len(self.pilha) - 1)
        if self.pilha and self.pilha[-1][0] == it.ilvl:
            if self.pilha[-1][1] == it.num:
                self.partes.append("</li><li>")
                self.partes.append(_inline(no.trechos))
                return
            self.fechar_listas(len(self.pilha) - 1)
        tag = "ol" if it.ordenada else "ul"
        atrs = ""
        if it.ordenada:
            tipo = _TIPO_OL.get(it.formato)
            if tipo:
                atrs += f' type="{tipo}"'
            if it.valor != 1:
                atrs += f' start="{int(it.valor)}"'
        self.partes.append(f"<{tag}{atrs}><li>" + _inline(no.trechos))
        self.pilha.append((it.ilvl, it.num, tag))

    def bloco(self, no) -> None:
        if isinstance(no, NoParagrafo) and no.item is not None:
            self.item(no)
            return
        self.fechar_listas()
        self.partes.append(_bloco(no))
        self.partes.append("\n")


_ALINHA = {"centro": "center", "direita": "right", "justificado": "justify"}


def _bloco(no) -> str:
    if isinstance(no, NoTabela):
        return _tabela(no)
    estilo = f' style="text-align:{_ALINHA[no.alinhamento]}"' if no.alinhamento in _ALINHA else ""
    marca = f"h{no.titulo}" if no.titulo else "p"
    return f"<{marca}{estilo}>{_inline(no.trechos)}</{marca}>"


def _conteudo_celula(blocos: list) -> str:
    """Um paragrafo so' vai direto na celula; mais de um (ou lista, tabela) vai em blocos."""
    if len(blocos) == 1 and isinstance(blocos[0], NoParagrafo) and blocos[0].item is None \
            and blocos[0].alinhamento is None:
        return _inline(blocos[0].trechos)
    return _corpo(blocos)


def _tabela(t: NoTabela) -> str:
    saida = ["<table>"]
    for linha in t.linhas:
        saida.append("<tr>")
        for c in linha:
            marca = "th" if c.cabecalho else "td"
            atrs = ""
            if c.colunas > 1:
                atrs += f' colspan="{int(c.colunas)}"'
            if c.linhas > 1:
                atrs += f' rowspan="{int(c.linhas)}"'
            if c.fundo:
                atrs += f' style="background-color:#{c.fundo}"'
            saida.append(f"<{marca}{atrs}>{_conteudo_celula(c.blocos)}</{marca}>")
        saida.append("</tr>")
    saida.append("</table>")
    return "".join(saida)


def _corpo(blocos: list) -> str:
    pagina = _Pagina()
    for no in blocos:
        pagina.bloco(no)
    pagina.fechar_listas()
    return "".join(pagina.partes).rstrip("\n")


def _notas(notas: list[NoNota]) -> str:
    if not notas:
        return ""
    saida = ['<section class="notas">']
    for tipo, titulo in (("rodape", "Notas de rodapé"), ("fim", "Notas de fim")):
        do_tipo = [n for n in notas if n.tipo == tipo]
        if not do_tipo:
            continue
        saida.append(f"<h2>{titulo}</h2>")
        for n in do_tipo:
            corpo = n.blocos or [NoParagrafo()]
            primeiro, *resto = corpo
            texto = _inline(primeiro.trechos) if isinstance(primeiro, NoParagrafo) else ""
            saida.append(f'<p id="nota-{n.ordem}"><sup>[{_t(n.rotulo)}]</sup> {texto} '
                         f'<a href="#ref-{n.ordem}">↩</a></p>')
            if resto:
                saida.append(_corpo(resto))
    saida.append("</section>")
    return "\n".join(saida)


def montar(resultado: Resultado) -> str:
    corpo = _corpo(resultado.blocos)
    partes = [
        "<!DOCTYPE html>",
        '<html lang="pt-BR">',
        "<head>",
        '<meta charset="utf-8">',
        f'<meta http-equiv="Content-Security-Policy" content="{_t(POLITICA)}">',
        '<meta name="viewport" content="width=device-width, initial-scale=1">',
        f'<meta name="generator" content="EditDoc {_t(VERSAO)}">',
        f"<title>{_t(resultado.titulo)}</title>",
        f"<style>{CSS}</style>",
        "</head>",
        "<body>",
    ]
    if corpo:
        partes.append(corpo)
    notas = _notas(resultado.notas)
    if notas:
        partes.append(notas)
    partes += ["</body>", "</html>", ""]
    return "\n".join(partes)


def escrever(doc) -> tuple[bytes, list]:
    """Devolve (bytes da pagina em UTF-8, avisos da exportacao). O documento nao e' alterado."""
    resultado = comum.converter(doc)
    return montar(resultado).encode("utf-8"), resultado.coletor.avisos()
