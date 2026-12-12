"""Documento -> bytes de .odt (OpenDocument Texto 1.3). Sem Qt.

Pacote: `mimetype` PRIMEIRO e sem compressao (o ODF exige, e e' como os programas reconhecem o tipo
sem abrir o resto), `META-INF/manifest.xml`, `content.xml`, `styles.xml` e `meta.xml`. So' zipfile e
lxml; a referencia e' a especificacao OASIS (ODF 1.3), nada mais.

O que vai: paragrafos com estilos de paragrafo e de caractere, titulos (text:h), negrito, italico,
sublinhado, tachado, sobrescrito, subscrito, cor, fonte e tamanho; alinhamento, recuos, espacamento
antes, depois e entre linhas; quebra de pagina antes; listas de marcadores e de numeracao (varios
niveis, continuacao e reinicio); tabelas (grade, mescla horizontal e vertical, bordas, fundo,
alinhamento vertical, altura de linha, linha de cabecalho); imagens na linha (os bytes ficam
intactos em Pictures/); hiperlinks e marcadores; PAGE e NUMPAGES como campos; cabecalho e rodape
(padrao, primeira pagina e paginas pares); notas de rodapé e de fim; papel e margens; titulo,
autor e datas.

O que NAO vai fica nos avisos devolvidos junto (`avisos.py`), nunca em silencio: objetos opacos
(caixa de texto, forma, grafico, equacao, imagem flutuante), comentarios, alteracoes controladas
(vao aceitas), campos alem de PAGE e NUMPAGES (viram o texto que mostravam), secoes (viram quebras
de pagina), colunas e a formatacao avancada que o modelo guarda so' como XML do Word.

Os estilos automaticos de cada parte (content.xml e styles.xml, que tem os de cabecalho e rodape)
sao registrados em `_Parte`: um estilo usado no styles.xml tem de estar definido nele.
"""

from __future__ import annotations

import datetime as _dt
import hashlib
import io
import re
import zipfile
from dataclasses import dataclass, field

from lxml import etree

from editdoc import VERSAO
from editdoc.formato_docx.escritor import texto_gravavel
from editdoc.formato_odt import avisos as av
from editdoc.formato_odt.nomes import (MANIFEST, MIMETYPE, PREFIXOS, VERSAO_ODF, q, qn)
from editdoc.modelo import notas as mod_notas
from editdoc.modelo import numeracao as mod_numeracao
from editdoc.modelo.documento import (Bloco, Celula, Documento, Imagem, MarcaCampo,
                                      MarcaComentario, MarcaConteudo, Marcador, MarcaMovimento,
                                      MarcaNota, MarcaQuebra, Paragrafo, Run, Tabela, normalizar)
from editdoc.modelo.estilos import (CAMPOS_PARAGRAFO, Estilo, Estilos, catalogo_sem_catalogo,
                                    nivel_de_titulo)
from editdoc.modelo.numeracao import NIVEIS, Nivel, lista_efetiva
from editdoc.modelo.pagina import Pagina
from editdoc.modelo.texto_plano import run_da_equacao

#: Papel A4 e margens, se o documento nao trouxer pagina valida (nao deve acontecer).
_ESTILO_BORDA = {"simples": "solid", "dupla": "double", "pontilhada": "dotted",
                 "tracejada": "dashed"}
_ALINHAMENTO = {"esquerda": "start", "centro": "center", "direita": "end",
                "justificado": "justify"}
_FORMATO_NUMERO = {"decimal": "1", "lowerLetter": "a", "upperLetter": "A", "lowerRoman": "i",
                   "upperRoman": "I"}
_VALIGN = {"topo": "top", "centro": "middle", "base": "bottom"}
_MIDIA = {"png": "image/png", "jpeg": "image/jpeg", "gif": "image/gif", "bmp": "image/bmp"}
_PADRAO_PAGINA = Pagina()

# O que `extras` (XML do Word guardado pelo modelo) diz e o .odt exportado nao leva.
_EXTRAS_RUN = {
    "caps": "caixa alta", "smallCaps": "versalete", "highlight": "realce do texto",
    "shd": "sombreamento do texto", "spacing": "espaçamento entre letras",
    "w": "escala das letras", "kern": "espaçamento entre letras", "position": "posição do texto",
    "dstrike": "tachado duplo", "emboss": "relevo", "imprint": "baixo-relevo",
    "outline": "contorno do texto", "shadow": "sombra do texto", "vanish": "texto oculto",
    "bdr": "borda do texto", "em": "marca de ênfase",
}
_EXTRAS_PAR = {
    "tabs": "tabulações", "pBdr": "bordas de parágrafo", "shd": "sombreamento de parágrafo",
    "keepNext": "controle de quebra de página", "keepLines": "controle de quebra de página",
    "pageBreakBefore": "controle de quebra de página", "widowControl": "controle de quebra de página",
    "framePr": "quadros de texto", "contextualSpacing": "espaçamento contextual",
    "suppressAutoHyphens": "hifenização",
}
_NOME_ELEMENTO = re.compile(r"<w:([A-Za-z]+)")


def _tw(valor: float) -> str:
    """Twips em pontos, com unidade ("720" -> "36pt")."""
    return f"{valor / 20:g}pt"


def _cm(emu: int) -> str:
    return f"{emu / 360000:.3f}cm"


def _nome_odf(texto: str) -> str:
    """Nome de estilo do ODF: o que nao e' letra, digito, "-" ou "." vira _xx_ (como o LibreOffice
    escreve), e comeca por letra ou "_"."""
    saida = "".join(c if (c.isascii() and (c.isalnum() or c in "-.")) else f"_{ord(c):x}_"
                    for c in texto)
    return saida if saida and (saida[0].isalpha() or saida[0] == "_") else "_" + saida


@dataclass
class _Parte:
    """Estilos automaticos de uma parte (content.xml ou styles.xml): o mesmo estilo uma vez so'."""
    itens: list = field(default_factory=list)
    _por_chave: dict = field(default_factory=dict)
    _contagem: dict = field(default_factory=dict)

    def obter(self, prefixo: str, chave, construir, tag: str = "style:style") -> str:
        existente = self._por_chave.get((prefixo, chave))
        if existente is not None:
            return existente
        n = self._contagem[prefixo] = self._contagem.get(prefixo, 0) + 1
        nome = f"{prefixo}{n}"
        el = etree.Element(qn(tag))
        el.set(q("style", "name"), nome)
        construir(el)
        self.itens.append(el)
        self._por_chave[(prefixo, chave)] = nome
        return nome


def _sub(pai, nome: str, atrs: dict | None = None, texto: str | None = None):
    el = etree.SubElement(pai, qn(nome))
    for chave, valor in (atrs or {}).items():
        el.set(qn(chave), str(valor))
    if texto is not None:
        el.text = texto
    return el


def _anexar_texto(alvo, texto: str) -> None:
    """Texto no fim do conteudo de `alvo` (antes dele, o ultimo filho leva o texto no `tail`)."""
    if len(alvo):
        ultimo = alvo[-1]
        ultimo.tail = (ultimo.tail or "") + texto
    else:
        alvo.text = (alvo.text or "") + texto


class _Estado:
    """Espaco em branco do paragrafo: o ODF colapsa espacos, entao o espaco logo apos outro, apos
    tabulacao, apos quebra de linha ou no inicio vai como `text:s`."""

    def __init__(self) -> None:
        self.espaco = True


class _Pilha:
    """Os `text:list` abertos de uma lista, do mais externo para o mais interno."""

    def __init__(self, esc: "_Escritor", pai, num: int) -> None:
        self.esc, self.pai, self.num = esc, pai, num
        self.listas: list = []  # (text:list, ultimo text:list-item ou None)

    def item(self, nivel: int):
        while len(self.listas) > nivel + 1:
            self.listas.pop()
        while len(self.listas) < nivel + 1:
            if not self.listas:
                el = self.esc._abrir_lista(self.pai, self.num)
            else:
                lista, ultimo = self.listas[-1]
                if ultimo is None:
                    ultimo = _sub(lista, "text:list-item")
                    self.listas[-1] = (lista, ultimo)
                el = _sub(ultimo, "text:list")
            self.listas.append((el, None))
        lista, _ = self.listas[nivel]
        item = _sub(lista, "text:list-item")
        self.listas[nivel] = (lista, item)
        return item


class _Escritor:
    def __init__(self, doc: Documento, agora: str) -> None:
        self.doc = doc
        self.agora = agora
        self.estilos: Estilos = doc.estilos if doc.estilos is not None else catalogo_sem_catalogo()
        self.numeracao = doc.numeracao
        self.coletor = av.Coletor()
        self.fontes: dict[str, str] = {}
        self.midias: dict[str, tuple] = {}  # sha -> (nome no pacote, bytes, tipo)
        self.conteudo = _Parte()
        self.estilos_auto = _Parte()
        self.parte = self.conteudo
        self.em_tabela = 0
        self.em_nota = False
        self.no_corpo = True
        self.quebra_pendente = False
        self.listas_vistas: set = set()
        self.notas_n = {"rodape": 0, "fim": 0}
        self.tabelas_n = 0
        self.imagens_n = 0
        self.nomes_estilo: dict[str, str] = {}
        self._nomear_estilos()

    # -- estilos nomeados ------------------------------------------------------------------
    def _nomear_estilos(self) -> None:
        usados: set[str] = set()
        for e in self.estilos.itens.values():
            if e.tipo not in ("paragrafo", "caractere") or e.virtual:
                continue
            titulo = nivel_de_titulo(e.nome)
            if e.tipo == "paragrafo" and (e.padrao or e.id == "Normal"):
                nome = "Standard"
            elif titulo is not None and e.tipo == "paragrafo":
                nome = f"Heading_20_{titulo + 1}"
            else:
                nome = _nome_odf(e.id)
            base, n = nome, 1
            while nome in usados:
                n += 1
                nome = f"{base}_{n}"
            usados.add(nome)
            self.nomes_estilo[e.id] = nome

    def _nome_do_estilo(self, sid: str | None, tipo: str) -> str | None:
        if sid is None:
            return None
        e = self.estilos.itens.get(sid)
        if e is None or e.tipo != tipo or e.virtual:
            return None
        return self.nomes_estilo.get(sid)

    def _fonte(self, nome: str) -> str:
        if nome not in self.fontes:
            self.fontes[nome] = f"'{nome}'" if re.search(r"[\s,]", nome) else nome
        return nome

    def _atrs_car(self, d: dict) -> dict:
        a: dict = {}
        if d.get("negrito") is not None:
            a["fo:font-weight"] = "bold" if d["negrito"] else "normal"
        if d.get("italico") is not None:
            a["fo:font-style"] = "italic" if d["italico"] else "normal"
        if d.get("sublinhado") is not None:
            if d["sublinhado"]:
                a["style:text-underline-style"] = "solid"
                a["style:text-underline-width"] = "auto"
                a["style:text-underline-color"] = "font-color"
            else:
                a["style:text-underline-style"] = "none"
        if d.get("tachado") is not None:
            a["style:text-line-through-style"] = "solid" if d["tachado"] else "none"
        if d.get("sobrescrito"):
            a["style:text-position"] = "super 58%"
        elif d.get("subscrito"):
            a["style:text-position"] = "sub 58%"
        elif d.get("sobrescrito") is False or d.get("subscrito") is False:
            a["style:text-position"] = "0% 100%"
        if d.get("tamanho_meio_pt"):
            a["fo:font-size"] = f"{d['tamanho_meio_pt'] / 2:g}pt"
        if d.get("fonte"):
            a["style:font-name"] = self._fonte(d["fonte"])
        if d.get("cor_hex"):
            a["fo:color"] = "#" + d["cor_hex"].upper()
        return a

    @staticmethod
    def _atrs_par(d: dict) -> dict:
        a: dict = {}
        if d.get("alinhamento"):
            a["fo:text-align"] = _ALINHAMENTO.get(d["alinhamento"], "start")
        if d.get("recuo_esquerdo_tw") is not None:
            a["fo:margin-left"] = _tw(d["recuo_esquerdo_tw"])
        if d.get("recuo_direito_tw") is not None:
            a["fo:margin-right"] = _tw(d["recuo_direito_tw"])
        if d.get("recuo_primeira_linha_tw") is not None:
            a["fo:text-indent"] = _tw(d["recuo_primeira_linha_tw"])
        if d.get("espaco_antes_tw") is not None:
            a["fo:margin-top"] = _tw(d["espaco_antes_tw"])
        if d.get("espaco_depois_tw") is not None:
            a["fo:margin-bottom"] = _tw(d["espaco_depois_tw"])
        if d.get("espacamento_linha_pct") is not None:
            a["fo:line-height"] = f"{d['espacamento_linha_pct']}%"
        if d.get("quebra_antes"):
            a["fo:break-before"] = "page"
        return a

    def _estilo_nomeado(self, e: Estilo) -> etree._Element:
        familia = "paragraph" if e.tipo == "paragrafo" else "text"
        el = etree.Element(qn("style:style"))
        el.set(qn("style:name"), self.nomes_estilo[e.id])
        el.set(qn("style:family"), familia)
        nome_exibido = e.nome_exibido()
        titulo = nivel_de_titulo(e.nome)
        if titulo is not None and e.tipo == "paragrafo":
            nome_exibido = f"Heading {titulo + 1}"
        if nome_exibido != el.get(qn("style:name")):
            el.set(qn("style:display-name"), nome_exibido)
        pai = self._nome_do_estilo(e.baseado_em, e.tipo)
        if pai and pai != self.nomes_estilo[e.id]:
            el.set(qn("style:parent-style-name"), pai)
        if e.tipo == "paragrafo":
            prox = self._nome_do_estilo(e.proximo, e.tipo)
            if prox and prox != self.nomes_estilo[e.id]:
                el.set(qn("style:next-style-name"), prox)
            el.set(qn("style:class"), "text")
            if e.nivel is not None and e.nivel < 9:
                el.set(qn("style:default-outline-level"), str(e.nivel + 1))
            atrs = self._atrs_par({k: v for k, v in e.paragrafo.items() if v is not None})
            if "keepNext" in e.extras:
                atrs["fo:keep-with-next"] = "always"
            if "keepLines" in e.extras:
                atrs["fo:keep-together"] = "always"
            if atrs:
                _sub(el, "style:paragraph-properties", atrs)
        atrs = self._atrs_car({k: v for k, v in e.caractere.items() if v is not None})
        if atrs:
            _sub(el, "style:text-properties", atrs)
        return el

    # -- estilos automaticos ---------------------------------------------------------------
    def _estilo_de_run(self, r: Run) -> str | None:
        """O span do run: estilo de caractere e formatacao direta. None = texto sem span."""
        pai = self._nome_do_estilo(r.estilo, "caractere")
        direto = {k: getattr(r, k) for k in ("negrito", "italico", "sublinhado", "tachado",
                                             "subscrito", "sobrescrito", "tamanho_meio_pt",
                                             "fonte", "cor_hex")}
        atrs = self._atrs_car(direto)
        if not atrs and not pai:
            return None
        if not atrs:
            return pai

        def construir(el):
            el.set(qn("style:family"), "text")
            if pai:
                el.set(qn("style:parent-style-name"), pai)
            _sub(el, "style:text-properties", atrs)
        return self.parte.obter("T", (pai, tuple(sorted(atrs.items()))), construir)

    def _estilo_de_paragrafo(self, p: Paragrafo, extra: dict) -> str:
        pai = self._nome_do_estilo(p.estilo, "paragrafo") or \
            self._nome_do_estilo(self.estilos.id_padrao(), "paragrafo") or "Standard"
        direto = {k: getattr(p, k) for k in CAMPOS_PARAGRAFO}
        direto["quebra_antes"] = p.quebra_antes or extra.get("quebra_antes", False)
        for k, v in extra.items():
            if k != "quebra_antes" and direto.get(k) is None:
                direto[k] = v
        atrs = self._atrs_par(direto)
        if not atrs:
            return pai

        def construir(el):
            el.set(qn("style:family"), "paragraph")
            el.set(qn("style:parent-style-name"), pai)
            _sub(el, "style:paragraph-properties", atrs)
        return self.parte.obter("P", (pai, tuple(sorted(atrs.items()))), construir)

    # -- extras do Word que o .odt nao leva ---------------------------------------------------
    def _avisar_extras(self, xml: str | None, tabela: dict, o_que: str) -> None:
        if not xml:
            return
        for nome in _NOME_ELEMENTO.findall(xml):
            rotulo = tabela.get(nome)
            if rotulo:
                self.coletor.tipo("ODT_EXP_FORMATACAO", rotulo)

    # -- corpo -----------------------------------------------------------------------------
    def blocos(self, pai, blocos: list[Bloco]) -> None:
        pilha: _Pilha | None = None
        for bloco in blocos:
            if isinstance(bloco, Tabela):
                pilha = None
                self._tabela(pai, bloco)
                continue
            efetiva = lista_efetiva(bloco.lista, bloco.lista_nivel, bloco.estilo, self.estilos,
                                    self.numeracao)
            if efetiva is None:
                pilha = None
                self._paragrafo(pai, bloco)
                continue
            if pilha is None or pilha.num != efetiva[0]:
                pilha = _Pilha(self, pai, efetiva[0])
            self._paragrafo(pilha.item(efetiva[1]), bloco)

    def _abrir_lista(self, pai, num: int):
        nome, chave = self._estilo_de_lista(num)
        atrs = {"text:style-name": nome}
        if chave in self.listas_vistas:
            atrs["text:continue-numbering"] = "true"
        self.listas_vistas.add(chave)
        return _sub(pai, "text:list", atrs)

    def _paragrafo(self, pai, p: Paragrafo) -> None:
        extra: dict = {}
        if self.quebra_pendente and self.no_corpo and not self.em_tabela:
            extra["quebra_antes"] = True
            self.quebra_pendente = False
        if self.em_tabela:
            # O docDefaults de paragrafo nao vale dentro da tabela (modelo/documento.py): sem
            # isto o .odt poria o espaco depois do texto em cada celula.
            padrao = self.estilos.padrao_paragrafo
            do_estilo = self.estilos.resolver_paragrafo(p.estilo or self.estilos.id_padrao())[0]
            for chave, neutro in (("espaco_antes_tw", 0), ("espaco_depois_tw", 0),
                                  ("espacamento_linha_pct", 100)):
                if padrao.get(chave) is not None and getattr(p, chave) is None \
                        and do_estilo.get(chave) is None:
                    extra[chave] = neutro
        nome = self._estilo_de_paragrafo(p, extra)
        nivel = p.nivel if p.nivel is not None else \
            self.estilos.resolver_paragrafo(p.estilo or self.estilos.id_padrao())[0].get("nivel")
        if nivel is not None and nivel < 9 and self.no_corpo and not self.em_nota:
            el = _sub(pai, "text:h", {"text:style-name": nome, "text:outline-level": nivel + 1})
        else:
            el = _sub(pai, "text:p", {"text:style-name": nome})
        self._avisar_extras(p.extras, _EXTRAS_PAR, "paragrafo")
        self._runs(el, p)
        if p.secao is not None:
            self.coletor.somar("ODT_EXP_SECOES")
            if p.secao.tipo != "continuous":
                self.quebra_pendente = True

    def _runs(self, el, p: Paragrafo) -> None:
        estado = _Estado()
        destino = el
        link_atual = None
        for r in p.runs:
            if r.exclusao is not None:
                self.coletor.somar("ODT_EXP_REVISOES")
                continue
            if r.link != link_atual:
                link_atual = r.link
                destino = el
                if link_atual is not None:
                    destino = _sub(el, "text:a", {"xlink:type": "simple",
                                                  "xlink:href": link_atual.href()})
            if r.marca is not None:
                self._marca(destino, r.marca)
                continue
            self._avisar_extras(r.extras, _EXTRAS_RUN, "run")
            r = run_da_equacao(r)  # 0.1.49: a equacao sai como texto linear
            if r.objeto is not None:
                self.coletor.somar("ODT_EXP_OBJETOS")
                continue
            if r.imagem is not None:
                self._imagem(destino, r.imagem)
                estado.espaco = False
                continue
            span = self._estilo_de_run(r)
            alvo = _sub(destino, "text:span", {"text:style-name": span}) if span else destino
            if r.campo is not None:
                tipo = r.campo.split()[0].upper() if r.campo.split() else ""
                texto = texto_gravavel(r.texto)[0] or "1"
                _sub(alvo, "text:page-count" if tipo == "NUMPAGES" else "text:page-number",
                     {"text:select-page": "current"} if tipo != "NUMPAGES" else None, texto)
                estado.espaco = False
                continue
            self._texto(alvo, r.texto, estado)

    def _marca(self, destino, m) -> None:
        if isinstance(m, Marcador):
            _sub(destino, "text:bookmark-start" if m.tipo == "inicio" else "text:bookmark-end",
                 {"text:name": m.nome})
        elif isinstance(m, MarcaNota):
            if not m.propria:
                self._nota(destino, m)
        elif isinstance(m, MarcaComentario):
            if m.tipo == "referencia":
                self.coletor.somar("ODT_EXP_COMENTARIOS")
        elif isinstance(m, MarcaCampo):
            if m.tipo == "inicio" and m.campo is not None:
                self.coletor.somar("ODT_EXP_CAMPOS")
        elif isinstance(m, MarcaQuebra):
            self.coletor.tipo("ODT_EXP_FORMATACAO", "quebra de coluna")
        elif isinstance(m, (MarcaConteudo, MarcaMovimento)):
            pass  # o texto de dentro vai; o controle ou o movimento em si nao existe no .odt

    def _texto(self, alvo, texto: str, estado: _Estado) -> None:
        limpo, removidos = texto_gravavel(texto)
        if removidos:
            self.coletor.somar("ODT_EXP_CONTROLE", removidos)
        for m in re.finditer(r" +|\t|\n|[^ \t\n]+", limpo):
            token = m.group()
            if token[0] == " ":
                k = len(token)
                if estado.espaco:
                    _sub(alvo, "text:s", {"text:c": k} if k > 1 else None)
                else:
                    _anexar_texto(alvo, " ")
                    if k > 1:
                        _sub(alvo, "text:s", {"text:c": k - 1} if k > 2 else None)
                estado.espaco = True
            elif token == "\t":
                _sub(alvo, "text:tab")
                estado.espaco = True
            elif token == "\n":
                _sub(alvo, "text:line-break")
                estado.espaco = True
            else:
                _anexar_texto(alvo, token)
                estado.espaco = False

    # -- imagens ---------------------------------------------------------------------------
    def _imagem(self, destino, im: Imagem) -> None:
        sha = hashlib.sha256(im.dados).hexdigest()
        if sha not in self.midias:
            ext = {"jpeg": "jpg"}.get(im.formato, im.formato)
            self.midias[sha] = (f"Pictures/imagem{len(self.midias) + 1}.{ext}", im.dados,
                                _MIDIA.get(im.formato, "application/octet-stream"))
        caminho = self.midias[sha][0]
        self.imagens_n += 1
        estilo = self.parte.obter("fr", "imagem", self._construir_quadro, "style:style")
        quadro = _sub(destino, "draw:frame", {
            "draw:style-name": estilo, "draw:name": f"Imagem{self.imagens_n}",
            "text:anchor-type": "as-char", "svg:width": _cm(im.largura_emu),
            "svg:height": _cm(im.altura_emu)})
        _sub(quadro, "draw:image", {"xlink:href": caminho, "xlink:type": "simple",
                                    "xlink:show": "embed", "xlink:actuate": "onLoad"})
        if im.descricao:
            _sub(quadro, "svg:desc", texto=texto_gravavel(im.descricao)[0])
        if im.recorte and any(im.recorte):
            self.coletor.tipo("ODT_EXP_FORMATACAO", "recorte de imagem")

    @staticmethod
    def _construir_quadro(el) -> None:
        el.set(qn("style:family"), "graphic")
        _sub(el, "style:graphic-properties", {
            "style:vertical-pos": "top", "style:vertical-rel": "baseline",
            "fo:margin-left": "0pt", "fo:margin-right": "0pt", "fo:margin-top": "0pt",
            "fo:margin-bottom": "0pt", "fo:border": "none", "style:wrap": "none"})

    # -- notas -----------------------------------------------------------------------------
    def _nota(self, destino, m: MarcaNota) -> None:
        cat = self.doc.notas
        nota = cat.obter(m.tipo, m.id) if cat is not None else None
        if nota is None:
            return
        if self.em_nota or not self.no_corpo or self.em_tabela > 1:
            self.coletor.somar("ODT_EXP_NOTAS")
            return
        self.notas_n[m.tipo] += 1
        n = self.notas_n[m.tipo]
        classe = "footnote" if m.tipo == "rodape" else "endnote"
        el = _sub(destino, "text:note", {"text:id": f"{'ftn' if m.tipo == 'rodape' else 'edn'}{n}",
                                         "text:note-class": classe})
        props = cat.propriedades(m.tipo)
        _sub(el, "text:note-citation", texto=mod_notas.formatar(n, props.formato))
        corpo = _sub(el, "text:note-body")
        self.em_nota = True
        try:
            self.blocos(corpo, list(nota.paragrafos))
        finally:
            self.em_nota = False

    # -- tabelas ---------------------------------------------------------------------------
    def _tabela(self, pai, t: Tabela) -> None:
        self.tabelas_n += 1
        linhas = t.linhas
        ncols = max([sum(max(1, c.colunas) for c in ln.celulas) for ln in linhas] + [len(t.colunas_tw), 1])
        larguras = list(t.colunas_tw[:ncols])
        corpo_tw = max(1, self.doc.pagina.corpo_largura_tw())
        while len(larguras) < ncols:
            falta = ncols - len(larguras)
            sobra = max(corpo_tw - sum(larguras), 720 * falta)
            larguras.append(max(360, sobra // falta))
        total = sum(larguras)
        tipo_l, valor_l = t.largura or ("auto", 0)

        def construir_tabela(el):
            el.set(qn("style:family"), "table")
            atrs = {"style:width": _tw(total), "table:align": {
                "centro": "center", "direita": "right"}.get(t.alinhamento or "", "left")}
            if tipo_l == "pct" and valor_l:
                atrs["style:rel-width"] = f"{valor_l / 50:g}%"
            elif tipo_l == "dxa" and valor_l:
                atrs["style:width"] = _tw(valor_l)
            if t.recuo_tw and (t.alinhamento in (None, "esquerda")):
                atrs["fo:margin-left"] = _tw(t.recuo_tw)
            atrs["fo:margin-top"] = "0pt"
            atrs["fo:margin-bottom"] = "0pt"
            _sub(el, "style:table-properties", atrs)
        estilo_t = self.parte.obter("Tbl", (total, tipo_l, valor_l, t.alinhamento, t.recuo_tw),
                                    construir_tabela)
        el = _sub(pai, "table:table", {"table:name": f"Tabela{self.tabelas_n}",
                                       "table:style-name": estilo_t})
        for w in larguras:
            def construir_col(c, w=w):
                c.set(qn("style:family"), "table-column")
                _sub(c, "style:table-column-properties", {"style:column-width": _tw(w)})
            _sub(el, "table:table-column", {"table:style-name": self.parte.obter(
                "Col", w, construir_col)})

        # A grade: (linha, coluna) -> (celula, span); a mescla vertical conta as celulas "continua".
        grade: dict = {}
        for r, ln in enumerate(linhas):
            col = 0
            for c in ln.celulas:
                span = max(1, c.colunas)
                grade[(r, col)] = (c, span)
                col += span
        altura_de: dict = {}
        for (r, col), (c, span) in grade.items():
            if c.mescla_vertical == "inicio":
                n = 1
                while grade.get((r + n, col), (None,))[0] is not None and \
                        grade[(r + n, col)][0].mescla_vertical == "continua":
                    n += 1
                altura_de[(r, col)] = n
        cabecalho = 0
        while cabecalho < len(linhas) and linhas[cabecalho].cabecalho:
            cabecalho += 1
        destino = _sub(el, "table:table-header-rows") if cabecalho else el
        for r, ln in enumerate(linhas):
            if r == cabecalho and cabecalho:
                destino = el

            def construir_linha(c, ln=ln):
                c.set(qn("style:family"), "table-row")
                if ln.altura_tw and not ln.altura_auto:
                    _sub(c, "style:table-row-properties", {
                        ("style:row-height" if ln.altura_exata else "style:min-row-height"):
                            _tw(ln.altura_tw)})
            if ln.altura_tw and not ln.altura_auto:
                tr = _sub(destino, "table:table-row", {"table:style-name": self.parte.obter(
                    "Ro", (ln.altura_tw, ln.altura_exata), construir_linha)})
            else:
                tr = _sub(destino, "table:table-row")
            col = 0
            for c in ln.celulas:
                span = max(1, c.colunas)
                if c.mescla_vertical == "continua":
                    for _ in range(span):
                        _sub(tr, "table:covered-table-cell")
                    col += span
                    continue
                linhas_span = altura_de.get((r, col), 1)
                self._celula(tr, t, c, r, col, span, linhas_span, ncols, len(linhas))
                for _ in range(span - 1):
                    _sub(tr, "table:covered-table-cell")
                col += span

    def _borda(self, b) -> str:
        if b is None or b.estilo == "nenhuma":
            return "none"
        cor = "#" + (b.cor_hex or "000000").upper()
        return f"{max(b.oitavos_pt, 2) / 8:g}pt {_ESTILO_BORDA.get(b.estilo, 'solid')} {cor}"

    def _celula(self, tr, t: Tabela, c: Celula, r: int, col: int, span: int, linhas_span: int,
                ncols: int, nlinhas: int) -> None:
        from editdoc.modelo.documento import bordas_padrao
        base = t.bordas if t.bordas is not None else bordas_padrao()
        propria = c.bordas
        lados = {
            "top": (propria.sup if propria else None) or (base.sup if r == 0 else base.horizontal),
            "bottom": (propria.inf if propria else None) or (
                base.inf if r + linhas_span >= nlinhas else base.horizontal),
            "left": (propria.esq if propria else None) or (base.esq if col == 0 else base.vertical),
            "right": (propria.dir if propria else None) or (
                base.dir if col + span >= ncols else base.vertical),
        }
        bordas = tuple((lado, self._borda(b)) for lado, b in lados.items())
        margens = t.margens_celula_tw or (0, 108, 0, 108)
        fundo = c.sombreamento_hex or c.fundo_estilo
        valign = _VALIGN.get(c.alinhamento_vertical or "topo", "top")

        def construir(el):
            el.set(qn("style:family"), "table-cell")
            atrs = {"fo:padding-top": _tw(margens[0]), "fo:padding-left": _tw(margens[1]),
                    "fo:padding-bottom": _tw(margens[2]), "fo:padding-right": _tw(margens[3]),
                    "style:vertical-align": valign}
            for lado, valor in bordas:
                atrs[f"fo:border-{lado}"] = valor
            if fundo:
                atrs["fo:background-color"] = "#" + fundo.upper()
            _sub(el, "style:table-cell-properties", atrs)
        nome = self.parte.obter("Ce", (bordas, margens, fundo, valign), construir)
        atrs = {"table:style-name": nome, "office:value-type": "string"}
        if span > 1:
            atrs["table:number-columns-spanned"] = span
        if linhas_span > 1:
            atrs["table:number-rows-spanned"] = linhas_span
        celula = _sub(tr, "table:table-cell", atrs)
        self.em_tabela += 1
        try:
            self.blocos(celula, c.blocos or [Paragrafo()])
        finally:
            self.em_tabela -= 1

    # -- listas ----------------------------------------------------------------------------
    def _estilo_de_lista(self, num: int) -> tuple[str, tuple]:
        cat = self.numeracao
        inst = cat.instancias[num]
        chave = ("abs", inst.abstrata) if not inst.sobrescritas else ("num", num)
        niveis = [cat.nivel_de(num, k, self.estilos) for k in range(NIVEIS)]

        def construir(el):
            for k, nivel in enumerate(niveis):
                self._nivel_de_lista(el, k, nivel)
        nome = self.parte.obter("L", chave, construir, "text:list-style")
        return nome, (self.parte is self.conteudo, chave)

    def _nivel_de_lista(self, lista, k: int, n: Nivel | None) -> None:
        n = n or Nivel(ilvl=k, inicio=1, formato="decimal", texto=f"%{k + 1}.")
        esq = n.recuo_esquerdo_tw or 0
        indent = n.recuo_primeira_linha_tw or 0
        sufixo = {"tab": "listtab", "space": "space", "nothing": "nothing"}.get(n.sufixo, "listtab")
        if n.eh_marcador():
            simbolo = mod_numeracao.texto_visivel(n.texto or "")[:1] or "•"
            el = _sub(lista, "text:list-level-style-bullet", {
                "text:level": k + 1, "text:bullet-char": simbolo})
        else:
            formato = _FORMATO_NUMERO.get(n.formato)
            if formato is None and n.formato != "none":
                self.coletor.somar("ODT_EXP_LISTA")
            atrs = {"text:level": k + 1, "style:num-format": formato or ("" if n.formato == "none" else "1")}
            texto = n.texto if n.texto is not None else ""
            fichas = list(re.finditer(r"%([1-9])", texto))
            if fichas:
                niveis = [int(m.group(1)) for m in fichas]
                consecutivos = niveis == list(range(k + 2 - len(niveis), k + 2))
                atrs["text:display-levels"] = len(niveis) if consecutivos else 1
                if not consecutivos or any(texto[a.end():b.start()] not in (".", "")
                                           for a, b in zip(fichas, fichas[1:])):
                    self.coletor.somar("ODT_EXP_LISTA")
                prefixo = texto[:fichas[0].start()]
                sufixo_txt = texto[fichas[-1].end():]
            else:
                prefixo, sufixo_txt = texto, ""
                atrs["style:num-format"] = ""
            if prefixo:
                atrs["style:num-prefix"] = prefixo
            if sufixo_txt:
                atrs["style:num-suffix"] = sufixo_txt
            if n.inicio and n.inicio != 1:
                atrs["text:start-value"] = n.inicio
            el = _sub(lista, "text:list-level-style-number", atrs)
        props = _sub(el, "style:list-level-properties", {
            "text:list-level-position-and-space-mode": "label-alignment"})
        alinha = {"text:label-followed-by": sufixo, "fo:text-indent": _tw(indent),
                  "fo:margin-left": _tw(esq)}
        if sufixo == "listtab":
            alinha["text:list-tab-stop-position"] = _tw(max(esq, 0))
        _sub(props, "style:list-level-label-alignment", alinha)

    # -- pagina, cabecalho e rodape ------------------------------------------------------------
    def _faixa(self, pai, blocos: list[Bloco]) -> None:
        self.no_corpo = False
        try:
            self.blocos(pai, blocos or [Paragrafo()])
        finally:
            self.no_corpo = True

    def mestre(self) -> tuple[etree._Element, etree._Element]:
        """(page-layout, master-page): o papel e as margens, mais cabecalho e rodape."""
        doc = self.doc
        pg = doc.pagina if doc.pagina.valida() else _PADRAO_PAGINA
        cab, rod = doc.cabecalhos, doc.rodapes
        layout = etree.Element(qn("style:page-layout"))
        layout.set(qn("style:name"), "pm1")
        atrs = {"fo:page-width": _tw(pg.largura_tw), "fo:page-height": _tw(pg.altura_tw),
                "style:print-orientation": "landscape" if pg.paisagem else "portrait",
                "fo:margin-top": _tw(pg.cabecalho_tw if cab else pg.margem_sup_tw),
                "fo:margin-bottom": _tw(pg.rodape_tw if rod else pg.margem_inf_tw),
                "fo:margin-left": _tw(pg.margem_esq_tw),
                "fo:margin-right": _tw(pg.margem_dir_tw),
                "style:writing-mode": "lr-tb"}
        _sub(layout, "style:page-layout-properties", atrs)
        if cab:
            estilo = _sub(layout, "style:header-style")
            _sub(estilo, "style:header-footer-properties", {
                "fo:min-height": _tw(max(0, pg.margem_sup_tw - pg.cabecalho_tw)),
                "fo:margin-bottom": "0pt"})
        if rod:
            estilo = _sub(layout, "style:footer-style")
            _sub(estilo, "style:header-footer-properties", {
                "fo:min-height": _tw(max(0, pg.margem_inf_tw - pg.rodape_tw)),
                "fo:margin-top": "0pt"})
        mestre = etree.Element(qn("style:master-page"))
        mestre.set(qn("style:name"), "Standard")
        mestre.set(qn("style:page-layout-name"), "pm1")
        for lado, faixas in (("header", cab), ("footer", rod)):
            if not faixas:
                continue
            if "padrao" in faixas:
                self._faixa(_sub(mestre, f"style:{lado}"), faixas["padrao"])
            if pg.pares_impares and "par" in faixas:
                self._faixa(_sub(mestre, f"style:{lado}-left"), faixas["par"])
            if pg.primeira_diferente:
                self._faixa(_sub(mestre, f"style:{lado}-first"), faixas.get("primeira", []))
        return layout, mestre

    # -- partes do pacote ----------------------------------------------------------------------
    def _raiz(self, nome: str) -> etree._Element:
        raiz = etree.Element(qn(nome), nsmap=dict(PREFIXOS))
        raiz.set(qn("office:version"), VERSAO_ODF)
        return raiz

    def _decl_fontes(self, raiz) -> None:
        decl = _sub(raiz, "office:font-face-decls")
        for nome, familia in self.fontes.items():
            _sub(decl, "style:font-face", {"style:name": nome, "svg:font-family": familia})

    def montar(self) -> tuple[bytes, bytes, bytes, bytes]:
        doc = self.doc
        # content.xml: o corpo.
        corpo_el = etree.Element("corpo")
        self.parte = self.conteudo
        self.blocos(corpo_el, doc.paragrafos)
        # styles.xml: o mestre (cabecalho e rodape usam os estilos automaticos do styles.xml).
        self.parte = self.estilos_auto
        self.no_corpo = False
        layout, mestre = self.mestre()
        self.no_corpo = True
        self.parte = self.conteudo
        if doc.pagina.valida() is False:
            self.coletor.tipo("ODT_EXP_FORMATACAO", "papel e margens inválidos (saiu A4)")
        if doc.secao.colunas[0] > 1:
            self.coletor.somar("ODT_EXP_COLUNAS")

        conteudo = self._raiz("office:document-content")
        auto = _sub(conteudo, "office:automatic-styles")
        for el in self.conteudo.itens:
            auto.append(el)
        texto = _sub(_sub(conteudo, "office:body"), "office:text")
        _sub(texto, "text:sequence-decls")
        for filho in list(corpo_el):
            texto.append(filho)
        if len(texto) == 1:
            _sub(texto, "text:p", {"text:style-name": "Standard"})

        estilos = self._raiz("office:document-styles")
        nomeados = _sub(estilos, "office:styles")
        self._padroes(nomeados)
        _sub(nomeados, "style:style", {"style:name": "Standard", "style:family": "paragraph",
                                       "style:class": "text"})
        for e in self.estilos.itens.values():
            if e.tipo in ("paragrafo", "caractere") and not e.virtual and                     self.nomes_estilo.get(e.id) != "Standard":
                nomeados.append(self._estilo_nomeado(e))
        auto_s = _sub(estilos, "office:automatic-styles")
        auto_s.append(layout)
        for el in self.estilos_auto.itens:
            auto_s.append(el)
        _sub(estilos, "office:master-styles").append(mestre)

        # As fontes so' se conhecem agora (estilos nomeados, automaticos e mestre): a declaracao
        # entra no comeco das duas partes, como o esquema pede.
        for raiz in (conteudo, estilos):
            self._decl_fontes(raiz)
            raiz.insert(0, raiz[-1])

        meta = self._raiz("office:document-meta")
        m = _sub(meta, "office:meta")
        _sub(m, "meta:generator", texto=f"EditDoc/{VERSAO}")
        if doc.titulo:
            _sub(m, "dc:title", texto=texto_gravavel(doc.titulo)[0])
        if doc.autor:
            _sub(m, "meta:initial-creator", texto=texto_gravavel(doc.autor)[0])
            _sub(m, "dc:creator", texto=texto_gravavel(doc.autor)[0])
        _sub(m, "meta:creation-date", texto=doc.criado_em or self.agora)
        _sub(m, "dc:date", texto=doc.modificado_em or self.agora)
        return tuple(etree.tostring(r, xml_declaration=True, encoding="UTF-8", standalone=True)
                     for r in (conteudo, estilos, meta)) + (self._manifesto(),)

    def _padroes(self, nomeados) -> None:
        """default-style: o docDefaults do catalogo (fonte, tamanho e espacamento do documento)."""
        par = {k: v for k, v in self.estilos.padrao_paragrafo.items()
               if k in CAMPOS_PARAGRAFO and v is not None}
        car = {k: v for k, v in self.estilos.padrao_caractere.items() if v is not None}
        if par:
            d = _sub(nomeados, "style:default-style", {"style:family": "paragraph"})
            _sub(d, "style:paragraph-properties", self._atrs_par(par))
        if car:
            d = _sub(nomeados, "style:default-style", {"style:family": "text"})
            atrs = self._atrs_car(car)
            if atrs:
                _sub(d, "style:text-properties", atrs)
        if par or car:
            # Ordem do esquema: default-style antes dos estilos nomeados (ja' e' assim).
            pass

    def _manifesto(self) -> bytes:
        raiz = etree.Element(q("manifest", "manifest"), nsmap={"manifest": MANIFEST})
        raiz.set(q("manifest", "version"), VERSAO_ODF)

        def entrada(caminho: str, tipo: str = "") -> None:
            el = etree.SubElement(raiz, q("manifest", "file-entry"))
            el.set(q("manifest", "full-path"), caminho)
            el.set(q("manifest", "media-type"), tipo)
            if caminho == "/":
                el.set(q("manifest", "version"), VERSAO_ODF)
        entrada("/", MIMETYPE)
        entrada("content.xml", "text/xml")
        entrada("styles.xml", "text/xml")
        entrada("meta.xml", "text/xml")
        for nome, _dados, tipo in self.midias.values():
            entrada(nome, tipo)
        return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def escrever(doc: Documento, agora: str | None = None) -> tuple[bytes, list]:
    """Devolve (bytes do .odt, avisos da exportacao). O documento dado nao e' alterado."""
    if agora is None:
        agora = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).strftime(
            "%Y-%m-%dT%H:%M:%SZ")
    doc = normalizar(mod_notas.preparar(doc))
    esc = _Escritor(doc, agora)
    conteudo, estilos, meta, manifesto = esc.montar()
    saida = io.BytesIO()
    data = (1980, 1, 1, 0, 0, 0)
    with zipfile.ZipFile(saida, "w") as z:
        # mimetype primeiro, sem compressao e sem campo extra (ODF 1.3, 3.3).
        info = zipfile.ZipInfo("mimetype", data)
        info.compress_type = zipfile.ZIP_STORED
        z.writestr(info, MIMETYPE.encode("ascii"))
        partes = [("META-INF/manifest.xml", manifesto), ("content.xml", conteudo),
                  ("styles.xml", estilos), ("meta.xml", meta)]
        partes += [(nome, dados) for nome, dados, _t in esc.midias.values()]
        for nome, dados in partes:
            info = zipfile.ZipInfo(nome, data)
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, dados)
    return saida.getvalue(), esc.coletor.avisos()
