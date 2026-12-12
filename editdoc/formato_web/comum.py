"""O documento como arvore neutra, para o HTML e o Markdown. Sem Qt.

`converter(doc)` percorre o modelo uma vez e devolve titulos, paragrafos (com os trechos de texto ja'
com a formatacao efetiva), itens de lista (com o numero que a tela mostra), tabelas e notas. Os dois
escritores so' decidem como escrever isso. Tudo que e' texto do documento sai daqui como string
pura: quem escreve escapa.

O que nao tem lugar no formato vira aviso (`avisos.py`): objetos, comentarios, alteracoes
controladas (o excluido sai, o inserido fica), campos (o ultimo resultado), cabecalho e rodape,
quebras de pagina e de secao, colunas, e a formatacao avancada que o modelo guarda so' como XML do
Word.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from editdoc.formato_docx.escritor import texto_gravavel
from editdoc.formato_odt.escritor import _EXTRAS_PAR, _EXTRAS_RUN, _NOME_ELEMENTO
from editdoc.formato_web import avisos as av
from editdoc.modelo import notas as mod_notas
from editdoc.modelo.documento import (CARACTERE_OBJETO, Documento, Imagem, MarcaCampo,
                                      MarcaComentario, Marcador, MarcaNota, MarcaQuebra,
                                      Paragrafo, Tabela, historias_de_faixa, normalizar,
                                      paragrafos_de)
from editdoc.modelo.estilos import NIVEL_CORPO, catalogo_sem_catalogo
from editdoc.modelo.numeracao import lista_efetiva, rotulos_do_documento
from editdoc.modelo.texto_plano import run_da_equacao

#: Esquemas de endereco que o link exportado pode ter. O resto vira texto.
ESQUEMAS_LINK = ("http", "https", "mailto", "tel")
#: Cor ou fundo: seis digitos hexadecimais, nada mais entra num atributo de estilo.
_HEX = re.compile(r"[0-9A-Fa-f]{6}")
_ESQUEMA = re.compile(r"^([A-Za-z][A-Za-z0-9+.\-]*):")
_FONTE_INVALIDA = re.compile(r"[^A-Za-z0-9 \-]")
#: Tabela dentro de tabela dentro de tabela...: passando disso o resto vira texto corrido.
PROFUNDIDADE_MAXIMA = 12
#: Formatos de numero que `<ol type=...>` e o Markdown sabem mostrar sem aproximar.
_FORMATOS_NUMERO = {"decimal", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman"}
_FICHA = re.compile(r"%([1-9])")


@dataclass(frozen=True)
class Trecho:
    """Um pedaco de texto com a mesma formatacao (ou uma imagem, uma nota ou uma ancora)."""
    texto: str = ""
    negrito: bool = False
    italico: bool = False
    sublinhado: bool = False
    tachado: bool = False
    subscrito: bool = False
    sobrescrito: bool = False
    #: "RRGGBB" validado, ou None (so' quando difere do paragrafo)
    cor: str | None = None
    #: nome de fonte so' com letras, digitos, espaco e hifen, ou None
    fonte: str | None = None
    tamanho_pt: float | None = None
    #: endereco ja' validado (externo) ou "#nome" (marcador do mesmo documento)
    link: str | None = None
    imagem: Imagem | None = None
    #: (numero de ordem da nota, rotulo que a tela mostra)
    nota: tuple | None = None
    #: nome do marcador que comeca aqui (so' os que algum link do documento usa)
    ancora: str | None = None

    def chave(self) -> tuple:
        """Tudo menos o texto: trechos vizinhos de mesma chave se juntam."""
        return (self.negrito, self.italico, self.sublinhado, self.tachado, self.subscrito,
                self.sobrescrito, self.cor, self.fonte, self.tamanho_pt, self.link)

    def so_texto(self) -> bool:
        return self.imagem is None and self.nota is None and self.ancora is None


@dataclass(frozen=True)
class Item:
    """O que um paragrafo de lista diz da lista dele."""
    num: int
    ilvl: int
    ordenada: bool
    #: o `numFmt` do nivel ("decimal", "lowerLetter"...)
    formato: str
    #: o numero do item como a tela mostra (3 em "1.3.")
    valor: int


@dataclass
class NoParagrafo:
    trechos: list[Trecho] = field(default_factory=list)
    #: 1 a 6, ou None
    titulo: int | None = None
    #: "centro", "direita", "justificado" ou None
    alinhamento: str | None = None
    item: Item | None = None


@dataclass
class NoCelula:
    blocos: list = field(default_factory=list)
    colunas: int = 1
    linhas: int = 1
    cabecalho: bool = False
    fundo: str | None = None
    #: a coluna da grade onde a celula comeca (a coberta pela mescla vertical nao existe aqui)
    coluna: int = 0


@dataclass
class NoTabela:
    #: so' as celulas que existem (a coberta pela mescla nao entra)
    linhas: list[list[NoCelula]] = field(default_factory=list)
    #: quantas linhas do alto sao cabecalho
    cabecalho: int = 0
    #: colunas da grade
    colunas: int = 0
    #: ha' mescla de celulas, ou tabela dentro de tabela
    complexa: bool = False


@dataclass
class NoNota:
    ordem: int
    tipo: str
    rotulo: str
    blocos: list = field(default_factory=list)


@dataclass
class Resultado:
    titulo: str
    blocos: list
    notas: list[NoNota]
    coletor: av.Coletor
    #: (numId, ilvl) dos niveis de lista que ja' geraram WEB_LISTA (o Markdown nao conta de novo)
    niveis_avisados: set = field(default_factory=set)


def href_seguro(url: str | None) -> str | None:
    """O endereco do link se for de um esquema permitido; None se nao for (sai so' o texto).
    Sem esquema, "www." vira https; o resto (caminho de arquivo, `\\\\servidor`) nao serve."""
    if not url:
        return None
    limpo = "".join(c for c in url.strip() if c.isprintable() and c not in "\r\n\t")
    if not limpo or "\\" in limpo:
        return None
    m = _ESQUEMA.match(limpo)
    if m is None:
        return "https://" + limpo if limpo.lower().startswith("www.") else None
    return limpo if m.group(1).lower() in ESQUEMAS_LINK else None


def id_de_marcador(nome: str) -> str:
    """Id de HTML (`id` e `#`) a partir do nome do marcador."""
    return "m-" + re.sub(r"[^A-Za-z0-9_.\-]", "_", nome)[:100]


class _Conversor:
    def __init__(self, doc: Documento) -> None:
        self.doc = doc
        self.estilos = doc.estilos if doc.estilos is not None else catalogo_sem_catalogo()
        self.numeracao = doc.numeracao
        self.coletor = av.Coletor()
        self.rotulos = rotulos_do_documento(doc)
        self._bases: dict = {}
        self._pares: dict = {}
        self._niveis_vistos: set = set()
        self.niveis_avisados: set = set()
        self.ancoras = self._ancoras_usadas()
        self.numeros_notas = self._numeros_das_notas()
        self.notas: list[NoNota] = []
        self._nota_de: dict = {}

    # -- preparo ---------------------------------------------------------------------------
    def _ancoras_usadas(self) -> set:
        """Marcadores que algum link interno do corpo aponta: so' esses ganham `id`."""
        usados = set()
        for p in paragrafos_de(self.doc.paragrafos):
            for r in p.runs:
                if r.link is not None and r.link.interno() and r.link.ancora:
                    usados.add(r.link.ancora)
        return usados

    def _numeros_das_notas(self) -> dict:
        cat = self.doc.notas
        if cat is None:
            return {}
        refs = [(r.marca.tipo, r.marca.id, r.marca.personalizada)
                for _p, r in mod_notas.referencias_do_corpo(self.doc.paragrafos)]
        return mod_notas.numeros(refs, {t: cat.propriedades(t) for t in ("rodape", "fim")})

    # -- estilos ---------------------------------------------------------------------------
    def _base(self, sid_par: str | None, sid_car: str | None) -> dict:
        chave = (sid_par, sid_car)
        if chave not in self._bases:
            base = dict(self.estilos.padrao_caractere)
            base.update(self.estilos.base_de_caractere(sid_par or self.estilos.id_padrao(),
                                                       sid_car))
            self._bases[chave] = base
        return self._bases[chave]

    def _par(self, sid: str | None, em_tabela: bool) -> dict:
        chave = (sid, em_tabela)
        if chave not in self._pares:
            self._pares[chave] = self.estilos.resolver_paragrafo(
                sid or self.estilos.id_padrao(), com_padrao=not em_tabela)[0]
        return self._pares[chave]

    # -- avisos de formatacao do Word ---------------------------------------------------------
    def _extras(self, xml: str | None, tabela: dict) -> None:
        if not xml:
            return
        for nome in _NOME_ELEMENTO.findall(xml):
            rotulo = tabela.get(nome)
            if rotulo:
                self.coletor.tipo("WEB_FORMATACAO", rotulo)

    # -- blocos ----------------------------------------------------------------------------
    def blocos(self, blocos: list, em_tabela: bool = False, em_nota: bool = False,
               fundo: int = 0) -> list:
        saida: list = []
        for bloco in blocos:
            if isinstance(bloco, Tabela):
                if fundo >= PROFUNDIDADE_MAXIMA:
                    saida.extend(self._tabela_achatada(bloco))
                else:
                    saida.append(self._tabela(bloco, em_nota, fundo))
                continue
            no = self._paragrafo(bloco, em_tabela, em_nota)
            if no is not None:
                saida.append(no)
        return saida

    def _tabela_achatada(self, t: Tabela) -> list:
        saida = []
        for linha in t.linhas:
            for c in linha.celulas:
                saida.extend(self.blocos(c.blocos, em_tabela=True, fundo=PROFUNDIDADE_MAXIMA))
        return saida

    def _paragrafo(self, p: Paragrafo, em_tabela: bool, em_nota: bool) -> NoParagrafo | None:
        sid = p.estilo or self.estilos.id_padrao()
        par = self._par(sid, em_tabela)
        self._extras(p.extras, _EXTRAS_PAR)
        if p.quebra_antes or (p.secao is not None and p.secao.tipo != "continuous"):
            self.coletor.somar("WEB_PAGINAS")
        no = NoParagrafo()
        alinhamento = p.alinhamento or par.get("alinhamento")
        if alinhamento in ("centro", "direita", "justificado"):
            no.alinhamento = alinhamento
        efetiva = None if em_nota else lista_efetiva(p.lista, p.lista_nivel, p.estilo,
                                                     self.estilos, self.numeracao)
        rotulo = self.rotulos.get(id(p)) if efetiva is not None else None
        if rotulo is not None:
            nivel = rotulo.nivel
            ordenada = not nivel.eh_marcador() and nivel.formato != "none"
            no.item = Item(num=rotulo.num, ilvl=rotulo.ilvl, ordenada=ordenada,
                           formato=nivel.formato, valor=rotulo.valor)
            if ordenada:
                self._avisar_lista(rotulo)
        else:
            nivel_t = p.nivel if p.nivel is not None else par.get("nivel")
            if nivel_t is not None and nivel_t < NIVEL_CORPO and not em_tabela and not em_nota:
                no.titulo = min(nivel_t + 1, 6)
        no.trechos = self._trechos(p, sid, no.titulo is not None)
        if not any(t.imagem is not None or t.nota is not None or t.texto.strip()
                   for t in no.trechos):
            return None  # paragrafo vazio: so' espaco entre blocos, que a pagina da web nao usa
        return no

    def _avisar_lista(self, rotulo) -> None:
        """O formato de numero que a lista da web nao sabe mostrar (letras sim; "1.1." nao)."""
        chave = (rotulo.num, rotulo.ilvl)
        if chave in self._niveis_vistos:
            return
        self._niveis_vistos.add(chave)
        nivel = rotulo.nivel
        fichas = _FICHA.findall(nivel.texto or "")
        texto = nivel.texto or ""
        simples = (len(fichas) == 1 and int(fichas[0]) == rotulo.ilvl + 1
                   and _FICHA.sub("", texto) in ("", ".", ")"))
        if nivel.formato not in _FORMATOS_NUMERO or not simples:
            self.coletor.somar("WEB_LISTA")
            self.niveis_avisados.add(chave)

    # -- trechos ---------------------------------------------------------------------------
    def _trechos(self, p: Paragrafo, sid_par: str | None, titulo: bool) -> list[Trecho]:
        saida: list[Trecho] = []
        base_par = self._base(sid_par, None)
        for r in p.runs:
            if r.exclusao is not None:
                self.coletor.somar("WEB_REVISOES")
                continue
            if r.marca is not None:
                self._marca(r.marca, saida)
                continue
            self._extras(r.extras, _EXTRAS_RUN)
            r = run_da_equacao(r)  # 0.1.49: a equacao sai como texto linear
            if r.objeto is not None:
                self.coletor.somar("WEB_OBJETOS")
                continue
            link = self._link(r.link)
            if r.imagem is not None:
                saida.append(Trecho(imagem=r.imagem, link=link))
                continue
            limpo, removidos = texto_gravavel(r.texto)
            if removidos:
                self.coletor.somar("WEB_CONTROLE", removidos)
            # U+2028 e' a quebra de linha manual que o Qt usa; "\n" e' a do modelo.
            limpo = limpo.replace(" ", "\n").replace(CARACTERE_OBJETO, "")
            if not limpo:
                continue
            ef = self._base(sid_par, r.estilo)

            def valor(campo):
                v = getattr(r, campo)
                return ef.get(campo) if v is None else v
            negrito = bool(valor("negrito"))
            if titulo and base_par.get("negrito"):
                negrito = False  # o titulo ja' e' negrito na pagina
            cor = fonte = tamanho = None
            sublinhado = bool(valor("sublinhado"))
            if link is None:  # o link tem a aparencia dele: sublinhado e azul sao do estilo
                cor_ef = valor("cor_hex")
                if cor_ef and _HEX.fullmatch(cor_ef) and cor_ef.upper() != "000000" \
                        and cor_ef.upper() != (base_par.get("cor_hex") or "").upper():
                    cor = cor_ef.upper()
                if titulo:
                    sublinhado = sublinhado and not base_par.get("sublinhado")
            else:
                sublinhado = False
            fonte_ef = valor("fonte")
            if fonte_ef and fonte_ef != base_par.get("fonte"):
                limpa = _FONTE_INVALIDA.sub("", fonte_ef).strip()[:60]
                fonte = limpa or None
            tam = valor("tamanho_meio_pt")
            if tam and tam != base_par.get("tamanho_meio_pt") and 2 <= tam <= 1000:
                tamanho = tam / 2
            saida.append(Trecho(
                texto=limpo, negrito=negrito, italico=bool(valor("italico")),
                sublinhado=sublinhado, tachado=bool(valor("tachado")),
                subscrito=bool(valor("subscrito")), sobrescrito=bool(valor("sobrescrito")),
                cor=cor, fonte=fonte, tamanho_pt=tamanho, link=link))
        return _unir(saida)

    def _link(self, link) -> str | None:
        if link is None:
            return None
        if link.interno():
            return "#" + id_de_marcador(link.ancora or "")
        seguro = href_seguro(link.href())
        if seguro is None:
            self.coletor.somar("WEB_LINKS")
        return seguro

    def _marca(self, m, saida: list) -> None:
        if isinstance(m, Marcador):
            if m.tipo == "inicio" and m.nome in self.ancoras:
                saida.append(Trecho(ancora=id_de_marcador(m.nome)))
        elif isinstance(m, MarcaNota):
            if not m.propria:
                self._referencia_de_nota(m, saida)
        elif isinstance(m, MarcaComentario):
            if m.tipo == "referencia":
                self.coletor.somar("WEB_COMENTARIOS")
        elif isinstance(m, MarcaCampo):
            if m.tipo == "inicio" and m.campo is not None:
                self.coletor.somar("WEB_CAMPOS")
        elif isinstance(m, MarcaQuebra):
            self.coletor.tipo("WEB_FORMATACAO", "quebra de coluna")

    def _referencia_de_nota(self, m: MarcaNota, saida: list) -> None:
        cat = self.doc.notas
        nota = cat.obter(m.tipo, m.id) if cat is not None else None
        if nota is None:
            return
        chave = (m.tipo, m.id)
        if chave not in self._nota_de:
            rotulo = (mod_notas.texto_do_simbolo(m.simbolo) or "*") if m.personalizada \
                else self.numeros_notas.get(chave, "?")
            ordem = len(self._nota_de) + 1
            self._nota_de[chave] = ordem
            blocos = self.blocos(list(nota.paragrafos), em_nota=True)
            _sem_espaco_no_comeco(blocos)
            self.notas.append(NoNota(ordem=ordem, tipo=m.tipo, rotulo=rotulo, blocos=blocos))
        ordem = self._nota_de[chave]
        saida.append(Trecho(nota=(ordem, self.notas[ordem - 1].rotulo)))

    # -- tabelas ---------------------------------------------------------------------------
    def _tabela(self, t: Tabela, em_nota: bool, fundo: int) -> NoTabela:
        grade: dict = {}
        ncols = 0
        for r, linha in enumerate(t.linhas):
            col = 0
            for c in linha.celulas:
                span = max(1, c.colunas)
                grade[(r, col)] = (c, span)
                col += span
            ncols = max(ncols, col)
        no = NoTabela(colunas=ncols)
        while no.cabecalho < len(t.linhas) and t.linhas[no.cabecalho].cabecalho:
            no.cabecalho += 1
        for r, linha in enumerate(t.linhas):
            celulas: list[NoCelula] = []
            col = 0
            for c in linha.celulas:
                span = max(1, c.colunas)
                if c.mescla_vertical == "continua":
                    no.complexa = True
                    col += span
                    continue
                linhas = 1
                if c.mescla_vertical == "inicio":
                    while True:
                        abaixo = grade.get((r + linhas, col))
                        if abaixo is None or abaixo[0].mescla_vertical != "continua":
                            break
                        linhas += 1
                cor = c.sombreamento_hex or c.fundo_estilo
                blocos = self.blocos(c.blocos, em_tabela=True, em_nota=em_nota, fundo=fundo + 1)
                if span > 1 or linhas > 1 or any(isinstance(b, NoTabela) for b in blocos):
                    no.complexa = True
                celulas.append(NoCelula(
                    blocos=blocos, colunas=span, linhas=linhas, cabecalho=r < no.cabecalho,
                    fundo=cor.upper() if cor and _HEX.fullmatch(cor) else None, coluna=col))
                col += span
            no.linhas.append(celulas)
        return no

    # -- o documento -----------------------------------------------------------------------
    def converter(self) -> Resultado:
        doc = self.doc
        corpo = self.blocos(doc.paragrafos)
        if doc.secao.colunas[0] > 1:
            self.coletor.somar("WEB_COLUNAS")
        if any(self._tem_conteudo(blocos) for blocos in historias_de_faixa(doc)):
            self.coletor.somar("WEB_CABECALHO")
        titulo = (doc.titulo or "").strip()
        if not titulo:
            for no in corpo:
                if isinstance(no, NoParagrafo) and no.titulo is not None:
                    titulo = "".join(t.texto for t in no.trechos).strip()
                    break
        return Resultado(titulo=titulo[:200] or "Documento", blocos=corpo, notas=self.notas,
                         coletor=self.coletor, niveis_avisados=self.niveis_avisados)

    @staticmethod
    def _tem_conteudo(blocos) -> bool:
        for p in paragrafos_de(blocos):
            for r in p.runs:
                if r.imagem is not None or r.objeto is not None:
                    return True
                if r.marca is None and r.campo is None and r.texto.strip():
                    return True
        return False


def _sem_espaco_no_comeco(blocos: list) -> None:
    """O Word poe um espaco depois do numero da nota: na pagina o numero e' outro elemento."""
    if blocos and isinstance(blocos[0], NoParagrafo) and blocos[0].trechos:
        t = blocos[0].trechos[0]
        if t.so_texto() and t.texto != t.texto.lstrip():
            blocos[0].trechos[0] = Trecho(
                texto=t.texto.lstrip(), negrito=t.negrito, italico=t.italico,
                sublinhado=t.sublinhado, tachado=t.tachado, subscrito=t.subscrito,
                sobrescrito=t.sobrescrito, cor=t.cor, fonte=t.fonte, tamanho_pt=t.tamanho_pt,
                link=t.link)


def _unir(trechos: list[Trecho]) -> list[Trecho]:
    """Trechos vizinhos de texto com a mesma formatacao viram um so'."""
    saida: list[Trecho] = []
    for t in trechos:
        if saida and t.so_texto() and saida[-1].so_texto() and saida[-1].chave() == t.chave():
            ant = saida[-1]
            saida[-1] = Trecho(texto=ant.texto + t.texto, negrito=ant.negrito, italico=ant.italico,
                               sublinhado=ant.sublinhado, tachado=ant.tachado,
                               subscrito=ant.subscrito, sobrescrito=ant.sobrescrito, cor=ant.cor,
                               fonte=ant.fonte, tamanho_pt=ant.tamanho_pt, link=ant.link)
        else:
            saida.append(t)
    return saida


def converter(doc: Documento) -> Resultado:
    """O documento (que nao e' alterado) como arvore neutra, com os avisos do que nao cabe."""
    return _Conversor(normalizar(mod_notas.preparar(doc))).converter()
