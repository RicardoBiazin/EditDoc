"""Bytes ou caminho de .rtf -> (Documento, avisos). Sem Qt, sem lxml.

O .rtf de terceiros e' DADO (e um vetor classico de ataque). O leitor e' um analisador proprio,
de UMA passada, em tempo linear e SEM recursao: a pilha de grupos e' uma lista, e o estado de cada
grupo e' copiado a cada `{`. Defesas, em ordem:

- arquivo grande demais e arquivo que nao comeca por `{\\rtf` sao recusados antes de qualquer
  analise (`ARQUIVO_GRANDE`, `RTF_INVALIDO`);
- profundidade de grupos (64) e numero de grupos (1 milhao) acima do limite recusam o arquivo
  (`RTF_PROFUNDIDADE`, `RTF_GRUPOS`);
- palavra de controle acima de 32 letras e parametro acima de 10 digitos sao ignorados (aviso);
- `\\binN` pula N bytes crus, sem olhar o que ha' dentro (uma chave dentro dele nao abre grupo);
- imagem em hexadecimal acima do limite de tamanho, ou acima do total, e' ignorada (aviso);
- destino ignoravel (`\\*`) que o leitor nao conhece e todo destino de objeto (`\\object`,
  `\\objdata`, `\\shp`, `\\do`), de modelo (`\\*\\template`), de fonte de dados e de macro sao
  PULADOS inteiros: nada neles e' decodificado, aberto ou executado;
- hiperlink e' dado: o endereco fica no `Link`, e a ponte pergunta antes de abrir o que nao e'
  de esquema seguro. Nenhum caminho de arquivo, UNC ou URL e' aberto na leitura;
- tabela e lista acima dos limites do leitor de .docx viram paragrafos ou sao recusadas com aviso.

Converte para o modelo do EditDoc (o mesmo que o leitor de .docx devolve): paragrafos e titulos
(`\\outlinelevel`), folha de estilos (`\\stylesheet`: estilos de paragrafo e de caractere),
formatacao direta (a repetida do estilo e' descartada), fontes (`\\fonttbl`, com a pagina de codigos
de cada uma), cores, `\\'hh` na pagina de codigos (`\\ansicpg`), `\\uN` com `\\ucN`, listas
(`\\listtable` e `\\listoverridetable`), tabelas (`\\trowd`, `\\cellx`, mescla horizontal e vertical,
bordas, fundo, alinhamento vertical, altura de linha, linha de cabecalho), imagens PNG e JPEG
(`\\pict`), hiperlinks (campo HYPERLINK), marcadores, PAGE e NUMPAGES, quebra de pagina, cabecalho e
rodape (`\\header`, `\\headerf`, `\\headerl`, `\\footer`...), papel e margens, titulo, autor e datas.

O que nao e' convertido vira aviso com contagem (`avisos.py`), nunca perda em silencio: objetos
e formas, imagens em outro formato (EMF, WMF, bitmap), notas, comentarios, alteracoes controladas
(excluidos saem), campos (viram o texto que mostravam), secoes (viram quebras de pagina), colunas,
tabela dentro de tabela (vira paragrafos) e a formatacao que o modelo nao representa.
"""

from __future__ import annotations

import bisect
import re
from dataclasses import replace

from editdoc.formato_docx import leitor as lx
from editdoc.formato_docx.erros import ErroDocx
from editdoc.formato_rtf import avisos as av
from editdoc.formato_rtf.erros import ErroRtf
from editdoc.modelo import imagem as mod_imagem
from editdoc.modelo import numeracao as mod_numeracao
from editdoc.modelo.documento import (Borda, BordasCelula, BordasTabela, CARACTERE_OBJETO,
                                      Celula, Documento, Imagem, Linha, Link, Marcador, Paragrafo,
                                      Run, Tabela, normalizar)
from editdoc.modelo.estilos import (CAMPOS_PARAGRAFO, Estilo, Estilos, catalogo_sem_estilos,
                                    nome_canonico)
from editdoc.modelo.numeracao import NIVEIS, Nivel, Numeracao, Sobrescrita, recuos_do_nivel
from editdoc.modelo.pagina import Pagina
from editdoc.modelo.unidades import EMU_POR_PX

LIMITES_PADRAO = {
    **lx.LIMITES_PADRAO,
    #: tamanho do .rtf em disco; acima disto e' recusado antes de ler
    "arquivo_bytes": 128 * 1024 * 1024,
    "rtf_profundidade": 64,
    "rtf_grupos": 1_000_000,
    "rtf_palavra": 32,
    "rtf_parametro_digitos": 10,
    #: caracteres hexadecimais de uma imagem, e o total de bytes das imagens do documento
    "rtf_imagem_hex": 48 * 1024 * 1024,
    "rtf_imagens": 2000,
    "rtf_imagens_bytes": 256 * 1024 * 1024,
    "rtf_fontes": 4096,
    "rtf_cores": 4096,
    "rtf_estilos": 4000,
    "rtf_nome": 256,
    "rtf_texto_grande": 1 << 20,
}

_EMU_MAXIMO = 100000 * 635
_PARAMETRO_MAXIMO = 2**31 - 1
_TOKEN = re.compile(
    rb"(?P<pal>\\(?P<nome>[A-Za-z]+)(?P<num>-?[0-9]+)? ?)"
    rb"|(?P<hex>\\'[0-9A-Fa-f]{2})"
    rb"|(?P<sim>\\[^A-Za-z0-9\r\n])"
    rb"|(?P<abre>\{)|(?P<fecha>\})"
    rb"|(?P<txt>[^\\{}\r\n]+)"
    rb"|(?P<nl>[\r\n]+)"
    rb"|(?P<par>\\(?:\r\n|\r|\n))")
_NAO_HEX = re.compile(rb"[^0-9A-Fa-f]+")
_CONTROLES = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f￼]")
_ARGUMENTO = re.compile(r'"([^"]*)"|(\S+)')
_HEX6 = re.compile(r"[0-9A-Fa-f]{6}$")
_NOME_TITULO = re.compile(r"heading ([1-9])$")

#: Pagina de codigos de cada \\fcharset (so' as que o Python sabe decodificar).
_CHARSET_CP = {0: None, 1: None, 77: 10000, 128: 932, 129: 949, 130: 1361, 134: 936, 136: 950,
               161: 1253, 162: 1254, 163: 1258, 177: 1255, 178: 1256, 186: 1257, 204: 1251,
               222: 874, 238: 1250, 255: 437}
_CODECS = {437: "cp437", 850: "cp850", 874: "cp874", 932: "cp932", 936: "cp936", 949: "cp949",
           950: "cp950", 1250: "cp1250", 1251: "cp1251", 1252: "cp1252", 1253: "cp1253",
           1254: "cp1254", 1255: "cp1255", 1256: "cp1256", 1257: "cp1257", 1258: "cp1258",
           1361: "johab", 10000: "mac_roman", 65001: "utf-8"}
_SIMBOLOS = {"emdash": "—", "endash": "–", "bullet": "•", "lquote": "‘",
             "rquote": "’", "ldblquote": "“", "rdblquote": "”",
             "enspace": " ", "emspace": " ", "qmspace": " ", "zwj": "‍",
             "zwnj": "‌", "ltrmark": "‎", "rtlmark": "‏", "tab": "\t",
             "line": "\n"}
_NFC = {0: "decimal", 1: "upperRoman", 2: "lowerRoman", 3: "upperLetter", 4: "lowerLetter",
        5: "ordinal", 6: "cardinalText", 7: "ordinalText", 14: "decimalFullWidth",
        18: "decimalEnclosedCircle", 22: "decimalZero", 23: "bullet", 255: "none"}
_ESTILO_BORDA = {"s": "simples", "th": "simples", "db": "dupla", "dot": "pontilhada",
                 "dash": "tracejada", "nil": "nenhuma", "none": "nenhuma"}
_VALIGN = {"clvertalt": "topo", "clvertalc": "centro", "clvertalb": "base"}
_ALINHA = {"ql": "esquerda", "qc": "centro", "qr": "direita", "qj": "justificado"}
#: Destinos (sem `\\*`) que o leitor pula inteiros, sem contar nada: nao tem texto do documento.
_PULAR = {"private", "rsidtbl", "revtbl", "xmlnstbl", "themedata", "colorschememapping",
          "latentstyles", "datastore", "pgdsctbl", "listpicture", "filetbl", "wgrffmtfilter",
          "docvar", "nonshppict", "upr", "xe", "tc", "tcn", "txe", "rxe", "fchars", "lchars",
          "nextfile", "mailmerge", "background", "stylesheet_", "userprops", "defchp",
          "defpap", "pnseclvl", "pn", "pntxta", "pntxtb", "fontemb", "fontfile", "falt",
          "panose", "ftnsep", "ftnsepc", "ftncn", "aftnsep", "aftnsepc", "aftncn", "listname",
          "levelnumbers", "listtemplateid", "dgmap", "oleclsid", "result", "field_"}
#: Destino -> aviso (contado uma vez por grupo) e pulado inteiro.
_CONTAR = {"footnote": "RTF_NOTAS", "annotation": "RTF_COMENTARIOS", "object": "RTF_OBJETOS",
           "shp": "RTF_OBJETOS", "do": "RTF_OBJETOS", "mmath": "RTF_OBJETOS",
           "template": "RTF_EXTERNO", "mailmerge": "RTF_EXTERNO", "datafield": "RTF_EXTERNO",
           "atnid": None, "atnauthor": None}
#: Destinos que `\\*` nao faz pular: o leitor os entende.
_CONHECIDOS = {"fldinst", "listtable", "listoverridetable", "bkmkstart", "bkmkend", "picprop",
               "shppict", "ud", "cs", "listtext", "pntext", "falt", "listtemplateid"}
#: Formatacao de caractere que o modelo nao representa: palavra -> rotulo.
_PERDAS_CAR = {"caps": "caixa alta", "scaps": "versalete", "highlight": "realce do texto",
               "expnd": "espaçamento entre letras", "expndtw": "espaçamento entre letras",
               "charscalex": "escala das letras", "up": "posição do texto",
               "dn": "posição do texto", "v": "texto oculto", "shad": "sombra do texto",
               "outl": "contorno do texto", "embo": "relevo", "impr": "baixo-relevo",
               "cb": "realce do texto"}
_PERDAS_PAR = {"tx": "tabulações", "tqr": "tabulações", "tqc": "tabulações", "tqdec": "tabulações",
               "brdrt": "bordas de parágrafo", "brdrb": "bordas de parágrafo",
               "brdrl": "bordas de parágrafo", "brdrr": "bordas de parágrafo",
               "box": "bordas de parágrafo", "shading": "sombreamento de parágrafo",
               "cbpat": "sombreamento de parágrafo"}


class _G:
    """O estado de um grupo: copiado inteiro ao abrir `{`, descartado ao fechar `}`."""
    __slots__ = ("dest", "ctx", "abre", "hist", "link", "uc", "skip",
                 "b", "i", "ul", "st", "sobre", "sub", "fs", "f", "cf", "cs", "apagado",
                 "al", "li", "ri", "fi", "antes", "depois", "sl", "slmult", "pagebb", "outline",
                 "s", "ls", "ilvl", "intbl", "itap", "keepn", "keep")

    def __init__(self) -> None:
        self.dest = "doc"
        self.ctx = None
        self.abre = None
        self.hist = None
        self.link = None
        self.uc = 1
        self.skip = 0
        self.plain()
        self.pard()

    def plain(self) -> None:
        self.b = self.i = self.ul = self.st = self.sobre = self.sub = None
        self.fs = self.f = self.cf = None
        self.cs = 0
        self.apagado = False

    def pard(self) -> None:
        self.al = self.li = self.ri = self.fi = self.antes = self.depois = None
        self.sl = self.slmult = None
        self.pagebb = False
        self.outline = None
        self.s = 0
        self.ls = 0
        self.ilvl = 0
        self.intbl = False
        self.itap = 0
        self.keepn = self.keep = False

    def filho(self) -> "_G":
        n = _G.__new__(_G)
        (n.dest, n.ctx, n.hist, n.link, n.uc, n.skip, n.b, n.i, n.ul, n.st, n.sobre, n.sub,
         n.fs, n.f, n.cf, n.cs, n.apagado, n.al, n.li, n.ri, n.fi, n.antes, n.depois, n.sl,
         n.slmult, n.pagebb, n.outline, n.s, n.ls, n.ilvl, n.intbl, n.itap, n.keepn,
         n.keep) = (
            self.dest, self.ctx, self.hist, self.link, self.uc, self.skip, self.b, self.i,
            self.ul, self.st, self.sobre, self.sub, self.fs, self.f, self.cf, self.cs,
            self.apagado, self.al, self.li, self.ri, self.fi, self.antes, self.depois, self.sl,
            self.slmult, self.pagebb, self.outline, self.s, self.ls, self.ilvl, self.intbl,
            self.itap, self.keepn, self.keep)
        n.abre = None
        return n


class _R:
    """Um trecho do paragrafo em construcao: formatacao CRUA (indices da fonte e da cor)."""
    __slots__ = ("chave", "link", "partes", "imagem", "marca", "campo")

    def __init__(self, chave, link, partes=None, imagem=None, marca=None, campo=None) -> None:
        self.chave, self.link, self.partes = chave, link, partes if partes is not None else []
        self.imagem, self.marca, self.campo = imagem, marca, campo


class _CelDef:
    __slots__ = ("direita", "hm", "vm", "bordas", "fundo", "valign")

    def __init__(self) -> None:
        self.direita = 0
        self.hm = self.vm = None
        self.bordas: dict = {}
        self.fundo: int | None = None
        self.valign: str | None = None


class _Linha:
    __slots__ = ("defs", "celulas", "esq", "gaph", "hdr", "altura", "alinha", "bordas")

    def __init__(self) -> None:
        self.defs: list[_CelDef] = []
        self.celulas: list[list] = []
        self.esq = 0
        self.gaph = 108
        self.hdr = False
        self.altura = 0
        self.alinha = None
        self.bordas: dict = {}


class _Hist:
    """Uma historia de texto: o corpo, ou um cabecalho ou rodape."""
    __slots__ = ("blocos", "runs", "tabela", "linha", "celula", "quebra", "cd", "aninhadas")

    def __init__(self) -> None:
        self.blocos: list = []
        self.runs: list[_R] = []
        self.tabela: list[_Linha] | None = None
        self.linha: _Linha | None = None
        self.celula: list = []
        self.quebra = False
        self.cd: _CelDef | None = None
        self.aninhadas = 0

    def add(self, g: "_G", s: str) -> None:
        chave = (g.b, g.i, g.ul, g.st, g.sobre, g.sub, g.fs, g.f, g.cf, g.cs)
        runs = self.runs
        if runs:
            r = runs[-1]
            if r.chave == chave and r.link is g.link and r.imagem is None and r.marca is None \
                    and r.campo is None:
                r.partes.append(s)
                return
        runs.append(_R(chave, g.link, [s]))


class _Fontes:
    def __init__(self) -> None:
        self.nomes: dict[int, str] = {}
        self.charset: dict[int, int] = {}
        self.cp: dict[int, int] = {}
        self.atual = 0
        self.buf: list[str] = []


class _Cores:
    def __init__(self) -> None:
        self.itens: list[str | None] = []
        self.r = self.g = self.b = None


class _DefEstilo:
    def __init__(self) -> None:
        self.tipo: str | None = None
        self.num = 0
        self.nome = ""
        self.base: int | None = None
        self.prox: int | None = None
        self.estado: _G | None = None
        self.buf: list[str] = []
        self.aditivo = False


class _Folha:
    def __init__(self) -> None:
        self.defs: list[_DefEstilo] = []


class _NivelDef:
    def __init__(self, destino) -> None:
        self.destino = destino
        self.nfc = 0
        self.inicio = 1
        self.follow = 0
        self.jc = 0
        self.legal = False
        self.partes: list[tuple] = []
        self.estado: _G | None = None
        self.comprimento = False


class _ListaDef:
    def __init__(self) -> None:
        self.id = 0
        self.niveis: list[_NivelDef] = []


class _Override:
    def __init__(self) -> None:
        self.listid = 0
        self.ls = 0
        self.niveis: list = []


class _LfoNivel:
    def __init__(self) -> None:
        self.inicio: int | None = None
        self.nivel: _NivelDef | None = None


class _Pict:
    def __init__(self) -> None:
        self.formato: str | None = None
        self.picw = self.pich = self.goalw = self.goalh = 0
        self.sx = self.sy = 100
        self.hex: list[bytes] = []
        self.tam = 0
        self.binario: list[bytes] = []
        self.descricao = ""
        self.grande = False
        self.sn = ""
        self.sv: list[str] = []
        self.recorte = False


class _Campo:
    def __init__(self) -> None:
        self.inst: list[str] = []
        self.tipo = ""
        self.link: Link | None = None
        self.contado = False


class _Valor:
    """Texto de um destino pequeno (titulo, autor, nome de marcador...)."""
    def __init__(self, tipo: str) -> None:
        self.tipo = tipo
        self.partes: list[str] = []
        self.num: dict = {}


class _Faixa:
    def __init__(self, lado: str, tipo: str) -> None:
        self.lado, self.tipo = lado, tipo


class _Resultado:
    def __init__(self, campo: str, g: _G) -> None:
        self.campo = campo
        self.partes: list[str] = []
        self.estado = g


def _int(num: bytes | None, limite_digitos: int) -> tuple[int | None, bool]:
    """(valor, grande demais). Sem numero: (None, False)."""
    if num is None:
        return None, False
    if len(num) > limite_digitos + (1 if num[:1] == b"-" else 0):
        return 0, True
    v = int(num)
    return max(-_PARAMETRO_MAXIMO, min(_PARAMETRO_MAXIMO, v)), False


class _Leitor:
    def __init__(self, dados: bytes, lim: dict) -> None:
        self.dados = dados
        self.lim = lim
        self.coletor = av.Coletor()
        self.cp = 1252
        self.cp_nome = _CODECS[1252]
        self.deff = 0
        self.fontes = _Fontes()
        self.cores = _Cores()
        self.estilos: Estilos = catalogo_sem_estilos()
        self.estilos.padrao_paragrafo = {}
        self._bases: dict[tuple, dict] = {}
        self._padrao_posto = False
        self.ids_par: dict[int, str] = {}
        self.ids_car: dict[int, str] = {}
        self.numeracao = Numeracao()
        self.listas_def: dict[int, _ListaDef] = {}
        self.abstratas: dict[int, int] = {}
        self.ls_para_inst: dict[int, int] = {}
        self.corpo = _Hist()
        self.faixas: dict[tuple, list] = {}
        self.pg: dict = {}
        self.info = {"titulo": "", "autor": "", "criado": {}, "modificado": {}}
        self.marcadores: dict[str, int] = {}  # nome -> 1 aberto, 2 fechado
        self.pend = bytearray()
        self.alta: int | None = None
        self.estrela = False
        self.alvo_borda: dict | None = None
        self.paragrafos = 0
        self.imagens = 0
        self.imagens_bytes = 0
        self.links = 0
        self.campos = 0
        self.secoes = 0
        self.substituidos = 0
        self.truncado = False
        self.ignorados = 0
        self.tabela_grande = False
        self.cd_alvo = None

    # -- laco principal ----------------------------------------------------------------------
    def correr(self) -> None:
        dados, n, lim = self.dados, len(self.dados), self.lim
        casa = _TOKEN.match
        pilha: list[_G] = []
        g = _G()
        g.hist = self.corpo
        grupos = 0
        pos = 0
        maxprof, maxgrupos = lim["rtf_profundidade"], lim["rtf_grupos"]
        maxpalavra, maxdigitos = lim["rtf_palavra"], lim["rtf_parametro_digitos"]
        raiz_fechada = False
        while pos < n:
            m = casa(dados, pos)
            if m is None:
                pos += 1
                continue
            pos = m.end()
            tipo = m.lastgroup
            if tipo == "txt":
                if g.dest == "ign":
                    continue
                self._acumular(g, m.group())
            elif tipo == "pal":
                if g.dest == "ign" and m.group("nome") != b"bin":
                    continue
                nome = m.group("nome")
                if len(nome) > maxpalavra:
                    self.ignorados += 1
                    continue
                valor, grande = _int(m.group("num"), maxdigitos)
                if grande:
                    self.ignorados += 1
                if nome == b"bin":
                    if valor and valor > 0:
                        bloco = dados[pos:pos + valor]
                        pos += valor
                        if g.dest == "pict" and isinstance(g.ctx, _Pict):
                            self._pict_binario(g.ctx, bloco)
                    continue
                self._flush(g)
                self._palavra(g, nome.decode("ascii"), valor)
            elif tipo == "hex":
                if g.dest == "ign":
                    continue
                if g.skip > 0:
                    g.skip -= 1
                else:
                    self.pend.append(int(m.group()[2:], 16))
            elif tipo == "abre":
                if g.dest == "ign":
                    if len(pilha) >= maxprof:
                        raise ErroRtf("RTF_PROFUNDIDADE")
                    grupos += 1
                    if grupos > maxgrupos:
                        raise ErroRtf("RTF_GRUPOS")
                    pilha.append(g)
                    continue
                self._flush(g)
                if len(pilha) >= maxprof:
                    raise ErroRtf("RTF_PROFUNDIDADE")
                grupos += 1
                if grupos > maxgrupos:
                    raise ErroRtf("RTF_GRUPOS")
                pilha.append(g)
                g = g.filho()
                self._abrir(g, pilha[-1])
            elif tipo == "fecha":
                if g.dest != "ign":
                    self._flush(g)
                    self._fechar(g)
                if not pilha:
                    self.truncado = True
                    continue
                g = pilha.pop()
                if not pilha:
                    raiz_fechada = True
                    break
            elif tipo == "sim":
                if g.dest == "ign":
                    continue
                c = m.group()[1:2]
                if c == b"*":
                    self.estrela = True
                elif c in (b"\\", b"{", b"}"):
                    self._acumular_texto(g, c.decode("ascii"))
                elif c == b"~":
                    self._flush(g)
                    self._emitir(g, " ")
                elif c == b"_":
                    self._flush(g)
                    self._emitir(g, "‑")
                elif c == b"-":
                    self._flush(g)
                    self._emitir(g, "­")
                elif c == b"'":
                    pass
            elif tipo == "par":
                if g.dest == "ign":
                    continue
                self._flush(g)
                self._palavra(g, "par", None)
            # "nl": fim de linha dentro do arquivo nao e' texto
        if not raiz_fechada:
            self.truncado = True
            self._flush(g)
            while True:  # grupos sem fechar: os ganchos de fechamento rodam, do de dentro p/ fora
                if g.dest != "ign":
                    self._fechar(g)
                if not pilha:
                    break
                g = pilha.pop()
        elif dados[pos:].strip(b" \t\r\n\x00\x1a"):
            self.truncado = True
        self._terminar_historia(g, self.corpo)

    # -- texto ---------------------------------------------------------------------------------
    def _acumular(self, g: _G, bruto: bytes) -> None:
        if g.skip > 0:
            corte = min(g.skip, len(bruto))
            g.skip -= corte
            bruto = bruto[corte:]
        if bruto:
            self.pend += bruto

    def _acumular_texto(self, g: _G, s: str) -> None:
        self._flush(g)
        if g.skip > 0:
            g.skip -= 1
            return
        self._emitir(g, s)

    def _cp_da_fonte(self, g: _G) -> tuple[str, int | None]:
        if g.f is not None:
            charset = self.fontes.charset.get(g.f)
            cp = self.fontes.cp.get(g.f)
            if cp is None and charset is not None:
                cp = _CHARSET_CP.get(charset)
            if charset == 2:
                return "simbolo", charset
            if cp is not None and cp in _CODECS:
                return _CODECS[cp], charset
        return self.cp_nome, None

    def _flush(self, g: _G) -> None:
        if not self.pend:
            return
        bruto = bytes(self.pend)
        self.pend.clear()
        if bruto.isascii():
            self._emitir(g, bruto.decode("ascii"))
            return
        codec, _cs = self._cp_da_fonte(g)
        if codec == "simbolo":
            s = "".join(chr(0xF000 + b) if b >= 0x80 else chr(b) for b in bruto)
        else:
            s = bruto.decode(codec, "replace")
            falhas = s.count("�")
            if falhas:
                self.substituidos += falhas
                s = s.replace("�", "?")
        self._emitir(g, s)

    def _emitir(self, g: _G, s: str) -> None:
        """Texto ja' decodificado, no destino do grupo."""
        dest = g.dest
        if dest == "doc":
            if g.apagado:
                return
            s = _CONTROLES.sub("", s)
            if s:
                g.hist.add(g, s)
        elif dest == "ign":
            return
        elif dest == "fonttbl":
            self._texto_fonte(g.ctx, s)
        elif dest == "colortbl":
            for c in s:
                if c == ";":
                    self._fechar_cor(g.ctx)
        elif dest == "estilo":
            self._texto_estilo(g, s)
        elif dest in ("valor", "fldinst", "bkmk"):
            ctx = g.ctx
            if dest == "fldinst" and isinstance(ctx, _Campo):
                if sum(len(x) for x in ctx.inst) < 8192:
                    ctx.inst.append(s)
            elif isinstance(ctx, _Valor) and sum(len(x) for x in ctx.partes) < 4096:
                ctx.partes.append(s)
        elif dest == "pict":
            ctx = g.ctx
            if isinstance(ctx, _Pict):
                self._pict_hex(ctx, s.encode("latin-1", "ignore"))
        elif dest == "pictprop":
            ctx = g.ctx
            if isinstance(ctx, _Pict) and sum(len(x) for x in ctx.sv) < 4096:
                (ctx.sv if ctx.sn == "wzDescription" else []).append(s)
        elif dest == "sn":
            if isinstance(g.ctx, _Pict):
                g.ctx.sn += s
        elif dest == "leveltext":
            nd = g.ctx
            if isinstance(nd, _NivelDef):
                for c in s:
                    if not nd.comprimento:  # o 1o caractere e' o tamanho do modelo (\'NN)
                        nd.comprimento = True
                    elif c != ";" and len(nd.partes) < 64:
                        nd.partes.append(("t", c))
        elif dest == "campo_res":
            if isinstance(g.ctx, _Resultado):
                g.ctx.partes.append(s)

    # -- abrir e fechar grupo ------------------------------------------------------------------
    def _abrir(self, g: _G, pai: _G) -> None:
        """Um `{` acabou de copiar o estado do pai para `g`."""
        d = pai.dest
        if d == "stylesheet":
            g.dest = "estilo"
            g.ctx = g.abre = _DefEstilo()
            if isinstance(pai.ctx, _Folha) and len(pai.ctx.defs) < self.lim["rtf_estilos"] * 2:
                pai.ctx.defs.append(g.ctx)
            g.plain()
            g.pard()
        elif d == "info":
            g.dest = "info_sub"
        elif d == "listtable":
            g.dest = "lista"
            ld = _ListaDef()
            g.ctx = g.abre = ld
        elif d == "lista":
            pass  # {\listname}, {\listlevel ...}: o `\\listlevel` vira o destino "nivel"
        elif d == "lfolevel":
            pass
        elif d == "listoverridetable":
            g.dest = "lfo"
            g.ctx = g.abre = _Override()
        elif d == "lfo":
            g.dest = "lfolevel"
            ov = pai.ctx
            lv = _LfoNivel()
            if isinstance(ov, _Override):
                ov.niveis.append(lv)
            g.ctx = g.abre = lv
        elif d == "nivel":
            pass
        elif d == "pict" or d == "pictprop":
            pass
        self.estrela_pendente = False

    def _fechar(self, g: _G) -> None:
        abre = g.abre
        if abre is None:
            return
        g.abre = None
        dest = g.dest
        if isinstance(abre, _Faixa):  # cabecalho ou rodape: o texto corre como o do corpo
            self._concluir_faixa(g, abre)
        elif dest == "pict" and isinstance(abre, _Pict):
            self._concluir_pict(g, abre)
        elif dest == "estilo":
            if abre.tipo is None:  # o Word omite o `\\s0` do Normal
                abre.tipo, abre.num = "par", 0
            if abre.estado is None:
                abre.estado = g
        elif dest == "stylesheet":
            self._montar_estilos(abre)
        elif dest == "lista" and isinstance(abre, _ListaDef):
            if abre.id:
                self.listas_def[abre.id] = abre
        elif dest == "nivel" and isinstance(abre, _NivelDef):
            abre.estado = g
            abre.destino(abre)
        elif dest == "lfo" and isinstance(abre, _Override):
            self._montar_override(abre)
        elif dest == "bkmk" and isinstance(abre, _Valor):
            self._concluir_marcador(g, abre)
        elif dest == "valor" and isinstance(abre, _Valor):
            texto = "".join(abre.partes).strip()
            if abre.tipo == "title":
                self.info["titulo"] = texto[:1000]
            elif abre.tipo == "author":
                self.info["autor"] = texto[:500]
        elif dest == "data" and isinstance(abre, _Valor):
            self.info[abre.tipo] = dict(abre.num)
        elif dest == "campo_res" and isinstance(abre, _Resultado):
            self._concluir_resultado(g, abre)
        elif dest == "colortbl":
            pass
        elif dest == "fonttbl":
            self._concluir_fontes(abre)

    # -- palavras de controle ---------------------------------------------------------------------
    def _palavra(self, g: _G, nome: str, p: int | None) -> None:
        estrela, self.estrela = self.estrela, False
        dest = g.dest
        if estrela and dest != "estilo":
            if nome in _CONTAR and _CONTAR[nome]:
                self.coletor.somar(_CONTAR[nome])
                g.dest = "ign"
                return
            if nome not in _CONHECIDOS:
                g.dest = "ign"
                return
        if dest == "estilo":
            if self._palavra_estilo(g, nome, p):
                return
        elif dest in ("fonttbl",) and self._palavra_fonte(g, nome, p):
            return
        elif dest == "colortbl":
            self._palavra_cor(g, nome, p)
            return
        elif dest in ("lista", "nivel", "leveltext", "lfo", "lfolevel", "listtable",
                      "listoverridetable"):
            if self._palavra_lista(g, nome, p):
                return
        elif dest == "pict" or dest == "pictprop":
            if self._palavra_pict(g, nome, p):
                return
        elif dest == "info_sub":
            if nome in ("title", "author"):
                g.dest = "valor"
                g.ctx = g.abre = _Valor(nome)
            elif nome in ("creatim", "revtim"):
                g.dest = "data"
                g.ctx = g.abre = _Valor("criado" if nome == "creatim" else "modificado")
            return
        elif dest == "data":
            if nome in ("yr", "mo", "dy", "hr", "min", "sec") and p is not None:
                g.ctx.num[nome] = p
            return
        elif dest in ("valor", "fldinst", "bkmk", "sn", "campo_res"):
            if nome == "par" or nome == "tab" or nome == "line":
                if dest == "fldinst":
                    return
            if nome in _SIMBOLOS and dest in ("campo_res",):
                self._emitir(g, _SIMBOLOS[nome])
                return
            if dest != "campo_res":
                if dest == "fldinst" and nome in ("fldrslt",):
                    pass
                else:
                    return
        if dest == "ign":
            return
        fn = _TABELA.get(nome)
        if fn is not None:
            fn(self, g, p)
            return
        # destinos conhecidos e a formatacao que o modelo nao tem
        if nome in _CONTAR:
            if _CONTAR[nome]:
                self.coletor.somar(_CONTAR[nome])
            g.dest = "ign"
            return
        if nome in _PULAR:
            g.dest = "ign"
            return
        rotulo = _PERDAS_CAR.get(nome)
        if rotulo is not None and (p is None or p != 0) and dest in ("doc", "estilo"):
            if nome == "cb" and p == 0:
                return
            self.coletor.tipo("RTF_FORMATACAO", rotulo)
            return
        rotulo = _PERDAS_PAR.get(nome)
        if rotulo is not None and dest in ("doc", "estilo"):
            if nome in ("brdrt", "brdrb", "brdrl", "brdrr", "box"):
                self.alvo_borda = {}
            self.coletor.tipo("RTF_FORMATACAO", rotulo)

    # Cada palavra de controle conhecida e' um metodo; a tabela `_TABELA` as liga (no fim do arquivo).

    def _p_rtf(self, g, p): pass

    def _p_ansicpg(self, g, p):
        if p in _CODECS:
            self.cp, self.cp_nome = p, _CODECS[p]
        elif p is not None:
            self.cp, self.cp_nome = 1252, _CODECS[1252]

    @staticmethod
    def _p_charset(cp):
        def f(self, g, p):
            self.cp, self.cp_nome = cp, _CODECS[cp]
        return f

    def _p_deff(self, g, p):
        self.deff = p or 0

    def _p_uc(self, g, p):
        g.uc = max(0, min(p if p is not None else 1, 8))

    def _p_u(self, g, p):
        if p is None:
            return
        n = p + 65536 if p < 0 else p
        if g.dest == "ign":
            return
        if 0xD800 <= n <= 0xDBFF:
            self.alta = n
            g.skip = g.uc
            return
        if 0xDC00 <= n <= 0xDFFF:
            if self.alta is not None:
                n = 0x10000 + ((self.alta - 0xD800) << 10) + (n - 0xDC00)
            else:
                n = 0xFFFD
        elif self.alta is not None:
            self._emitir(g, "�")
        self.alta = None
        if n > 0x10FFFF:
            n = 0xFFFD
        g.skip = g.uc
        self._emitir(g, chr(n))

    @staticmethod
    def _p_simbolo(nome):
        def f(self, g, p):
            if g.dest == "doc" and g.apagado:
                return
            if g.skip > 0:
                return
            self._emitir(g, _SIMBOLOS[nome])
        return f

    @staticmethod
    def _p_destino(nome):
        """Destinos conhecidos que viram um grupo proprio."""
        def f(self, g, p):
            if nome == "fonttbl":
                g.dest = "fonttbl"
                g.ctx = g.abre = _Fontes()
                self.fontes = g.ctx
            elif nome == "colortbl":
                g.dest = "colortbl"
                g.ctx = _Cores()
                self.cores = g.ctx
            elif nome == "stylesheet":
                g.dest = "stylesheet"
                g.ctx = g.abre = _Folha()
            elif nome == "info":
                g.dest = "info"
            elif nome == "listtable":
                g.dest = "listtable"
            elif nome == "listoverridetable":
                g.dest = "listoverridetable"
            elif nome == "pict":
                if g.dest != "doc":
                    g.dest = "ign"
                    return
                g.dest = "pict"
                g.ctx = g.abre = _Pict()
            elif nome == "field":
                g.ctx = _Campo()
                self.campos += 1
            elif nome == "fldinst":
                if isinstance(g.ctx, _Campo):
                    g.dest = "fldinst"
                else:
                    g.dest = "ign"
            elif nome == "fldrslt":
                self._abrir_resultado(g)
            elif nome in ("bkmkstart", "bkmkend"):
                g.dest = "bkmk"
                g.ctx = g.abre = _Valor(nome)
            elif nome == "picprop":
                g.dest = "pictprop"
            elif nome in ("listtext", "pntext"):
                if g.ls and g.ls in self.ls_para_inst:
                    g.dest = "ign"
            elif nome in ("header", "headerr", "headerl", "headerf", "footer", "footerr",
                          "footerl", "footerf"):
                if g.dest != "doc" or g.hist is not self.corpo:
                    g.dest = "ign"
                    return
                lado = "header" if nome.startswith("header") else "footer"
                tipo = {"": "padrao", "r": "padrao", "l": "par", "f": "primeira"}[
                    nome[len(lado):]]
                g.dest = "doc"
                g.hist = _Hist()
                g.abre = _Faixa(lado, tipo)
                g.ctx = g.abre
                g.pard()
                g.plain()
        return f

    def _p_pard(self, g, p):
        g.pard()

    def _p_plain(self, g, p):
        g.plain()

    def _p_par(self, g, p):
        if g.dest != "doc":
            return
        self._fim_paragrafo(g, g.hist)

    def _p_sect(self, g, p):
        if g.dest != "doc":
            return
        if g.hist.runs:
            self._fim_paragrafo(g, g.hist)
        g.hist.quebra = True
        self.secoes += 1

    def _p_sbkcont(self, g, p):
        """`\\sbkcont` e `\\sbknone`: a secao que comeca agora segue na mesma pagina."""
        if g.dest == "doc" and not g.hist.runs and g.hist.quebra:
            g.hist.quebra = False
            self.secoes = max(0, self.secoes - 1)

    def _p_page(self, g, p):
        if g.dest != "doc":
            return
        if g.hist.runs:
            self._fim_paragrafo(g, g.hist)
        g.hist.quebra = True

    def _p_column(self, g, p):
        pass

    def _p_cols(self, g, p):
        if p is not None and p > 1:
            self.coletor.somar("RTF_COLUNAS")

    # formatacao de caractere ------------------------------------------------------------------
    @staticmethod
    def _p_liga(campo):
        def f(self, g, p):
            setattr(g, campo, p != 0)
        return f

    def _p_sobre(self, g, p):
        g.sobre = p != 0
        if g.sobre:
            g.sub = False

    def _p_sub(self, g, p):
        g.sub = p != 0
        if g.sub:
            g.sobre = False

    def _p_nosuper(self, g, p):
        g.sobre = g.sub = False

    def _p_fs(self, g, p):
        if p is not None and 0 < p <= 3276:
            g.fs = p

    def _p_f(self, g, p):
        g.f = p

    def _p_cf(self, g, p):
        g.cf = p if p is not None else 0

    def _p_cs(self, g, p):
        g.cs = p or 0

    def _p_deleted(self, g, p):
        if g.dest == "doc":
            g.apagado = True
            self.coletor.somar("RTF_REVISOES")

    # formatacao de paragrafo --------------------------------------------------------------------
    @staticmethod
    def _p_alinha(nome):
        def f(self, g, p):
            g.al = _ALINHA[nome]
        return f

    @staticmethod
    def _p_campo_int(campo):
        def f(self, g, p):
            if p is not None:
                setattr(g, campo, max(-1_000_000, min(1_000_000, p)))
        return f

    def _p_sl(self, g, p):
        g.sl = p

    def _p_slmult(self, g, p):
        g.slmult = p

    def _p_pagebb(self, g, p):
        g.pagebb = True

    def _p_outline(self, g, p):
        if p is not None and 0 <= p <= 9:
            g.outline = p

    def _p_s(self, g, p):
        g.s = p or 0

    def _p_ls(self, g, p):
        g.ls = p or 0

    def _p_ilvl(self, g, p):
        g.ilvl = min(max(p or 0, 0), NIVEIS - 1)

    def _p_intbl(self, g, p):
        g.intbl = True

    def _p_itap(self, g, p):
        g.itap = max(0, min(p or 0, 63))

    def _p_keepn(self, g, p):
        g.keepn = True

    def _p_keep(self, g, p):
        g.keep = True

    # tabelas -----------------------------------------------------------------------------------------
    def _linha_aberta(self, g: _G) -> _Linha:
        h = g.hist
        if h.linha is None:
            h.linha = _Linha()
            h.cd = _CelDef()
        return h.linha

    def _p_trowd(self, g, p):
        if g.dest != "doc" or g.itap >= 2:
            return
        h = g.hist
        if h.linha is not None and (h.linha.celulas or h.celula):
            self._fechar_linha(g, h)
        h.linha = _Linha()
        h.cd = _CelDef()
        self.alvo_borda = None

    @staticmethod
    def _p_linha(campo):
        def f(self, g, p):
            if g.dest != "doc" or g.itap >= 2:
                return
            ln = self._linha_aberta(g)
            if campo == "esq":
                ln.esq = max(-100000, min(100000, p or 0))
            elif campo == "gaph":
                ln.gaph = max(0, min(p or 0, 5000))
            elif campo == "hdr":
                ln.hdr = True
            elif campo == "altura":
                ln.altura = max(-100000, min(100000, p or 0))
            elif campo in ("qc", "qr", "ql"):
                ln.alinha = {"qc": "centro", "qr": "direita", "ql": "esquerda"}[campo]
        return f

    @staticmethod
    def _p_cel(campo):
        def f(self, g, p):
            if g.dest != "doc" or g.itap >= 2:
                return
            self._linha_aberta(g)
            cd = g.hist.cd
            if campo in ("clmgf", "clmrg"):
                cd.hm = "first" if campo == "clmgf" else "cont"
            elif campo in ("clvmgf", "clvmrg"):
                cd.vm = "first" if campo == "clvmgf" else "cont"
            elif campo in _VALIGN:
                cd.valign = _VALIGN[campo]
            elif campo == "clcbpat":
                cd.fundo = p
            elif campo == "clshdng":
                pass
        return f

    def _p_cellx(self, g, p):
        if g.dest != "doc" or g.itap >= 2:
            return
        ln = self._linha_aberta(g)
        cd = g.hist.cd
        cd.direita = max(-1_000_000, min(1_000_000, p or 0))
        ln.defs.append(cd)
        g.hist.cd = _CelDef()
        self.alvo_borda = None

    @staticmethod
    def _p_clbrdr(lado):
        def f(self, g, p):
            if g.dest != "doc" or g.itap >= 2:
                return
            self._linha_aberta(g)
            alvo = {}
            g.hist.cd.bordas[lado] = alvo
            self.alvo_borda = alvo
        return f

    @staticmethod
    def _p_trbrdr(lado):
        def f(self, g, p):
            if g.dest != "doc" or g.itap >= 2:
                return
            ln = self._linha_aberta(g)
            alvo = {}
            ln.bordas[lado] = alvo
            self.alvo_borda = alvo
        return f

    @staticmethod
    def _p_brdr(estilo):
        def f(self, g, p):
            if self.alvo_borda is not None and not self.alvo_borda.get("estilo"):
                self.alvo_borda["estilo"] = estilo
        return f

    def _p_brdrw(self, g, p):
        if self.alvo_borda is not None and p is not None:
            self.alvo_borda["w"] = p

    def _p_brdrcf(self, g, p):
        if self.alvo_borda is not None and p is not None:
            self.alvo_borda["cf"] = p

    def _p_cell(self, g, p):
        self._fechar_celula(g, True)

    def _fechar_celula(self, g: _G, termina_paragrafo: bool) -> None:
        """`\\cell` e' a marca de fim do ultimo paragrafo da celula: `b\\par\\cell` sao dois
        paragrafos (o ultimo vazio), como no Word."""
        if g.dest != "doc":
            return
        h = g.hist
        if h.linha is None:
            self._fim_paragrafo(g, h)
            return
        if h.runs:
            self._fim_paragrafo(g, h)
        elif termina_paragrafo or not h.celula:
            self.paragrafos += 1
            if self.paragrafos > lx.PARAGRAFOS_MAXIMOS:
                raise ErroDocx("XML_PARAGRAFOS_EXCEDIDOS")
            h.celula.append(self._paragrafo(g, h, []))
        h.linha.celulas.append(h.celula)
        h.celula = []

    def _p_nestcell(self, g, p):
        if g.dest != "doc":
            return
        if g.hist.runs:
            self._fim_paragrafo(g, g.hist)

    def _p_nestrow(self, g, p):
        if g.dest != "doc":
            return
        h = g.hist
        if h.runs:
            self._fim_paragrafo(g, h)
        self.coletor.somar("RTF_TABELA_ANINHADA")

    def _p_row(self, g, p):
        if g.dest != "doc" or g.itap >= 2:
            return
        h = g.hist
        if h.linha is None:
            return
        if h.runs or h.celula:
            self._fechar_celula(g, False)
        self._fechar_linha(g, h)

    def _fechar_linha(self, g: _G, h: _Hist) -> None:
        ln = h.linha
        h.linha = None
        if h.runs:
            self._fim_paragrafo(g, h)
        if h.celula:
            ln.celulas.append(h.celula)
            h.celula = []
        if ln.celulas or ln.defs:
            if h.tabela is None:
                h.tabela = []
            h.tabela.append(ln)

    # -- paragrafos --------------------------------------------------------------------------------
    def _fim_paragrafo(self, g: _G, h: _Hist) -> None:
        runs, h.runs = h.runs, []
        p = self._paragrafo(g, h, runs)
        self.paragrafos += 1
        if self.paragrafos > lx.PARAGRAFOS_MAXIMOS:
            raise ErroDocx("XML_PARAGRAFOS_EXCEDIDOS")
        if (g.intbl or g.itap >= 1) and h.linha is not None:
            h.celula.append(p)
            return
        self._fechar_tabela(h)
        h.blocos.append(p)

    def _estilo_ids(self, g: _G) -> str | None:
        return self.ids_par.get(g.s) if g.s else None

    def _paragrafo(self, g: _G, h: _Hist, runs: list[_R]) -> Paragrafo:
        sid = self._estilo_ids(g)
        p = Paragrafo(estilo=sid)
        resolvido = dict(self.estilos.resolver_paragrafo(
            sid or self.estilos.id_padrao(), com_padrao=False)[0])
        efetiva = None
        if g.ls and g.ls in self.ls_para_inst:
            num = self.ls_para_inst[g.ls]
            p.lista, p.lista_nivel = num, g.ilvl
            efetiva = self.numeracao.nivel_de(num, g.ilvl, self.estilos)
            resolvido.update(recuos_do_nivel(efetiva))

        def padrao(campo):
            return {"alinhamento": "esquerda", "espacamento_linha_pct": 100}.get(campo, 0)

        def define(campo, valor):
            if valor is None:
                return
            atual = resolvido.get(campo)
            if (atual if atual is not None else padrao(campo)) != valor:
                setattr(p, campo, valor)
        define("alinhamento", g.al)
        define("recuo_esquerdo_tw", g.li)
        define("recuo_direito_tw", g.ri)
        define("recuo_primeira_linha_tw", g.fi)
        define("espaco_antes_tw", g.antes)
        define("espaco_depois_tw", g.depois)
        if g.sl is not None:
            if g.slmult == 1 and g.sl > 0:
                define("espacamento_linha_pct", min(max(round(g.sl * 100 / 240), 10), 1000))
            elif g.sl != 0 and g.slmult != 1:
                self.coletor.tipo("RTF_FORMATACAO", "espaçamento exato entre linhas")
        if g.outline is not None and g.outline != resolvido.get("nivel", 9):
            p.nivel = g.outline
        if g.keepn or g.keep:
            extras = {x for e in self.estilos.cadeia(sid or self.estilos.id_padrao())
                      for x in e.extras}
            if (g.keepn and "keepNext" not in extras) or (g.keep and "keepLines" not in extras):
                self.coletor.tipo("RTF_FORMATACAO", "controle de quebra de página")
        if g.pagebb or h.quebra:
            p.quebra_antes = True
            h.quebra = False
        p.runs = [self._run(r, sid) for r in runs]
        return p

    def _run(self, r: _R, sid_par: str | None) -> Run:
        b, i, ul, st, sobre, sub, fs, f, cf, cs = r.chave
        sid_car = self.ids_car.get(cs) if cs else None
        base = self._base(sid_par, sid_car)
        run = Run(texto="".join(r.partes) if r.imagem is None else CARACTERE_OBJETO)
        if r.imagem is not None:
            run.imagem = r.imagem
        run.marca = r.marca
        run.campo = r.campo
        run.link = r.link
        run.estilo = sid_car
        if r.imagem is not None or r.marca is not None:
            return run

        def liga(campo, v):
            if v is not None and bool(v) != bool(base.get(campo)):
                setattr(run, campo, bool(v))
        liga("negrito", b)
        liga("italico", i)
        liga("sublinhado", ul)
        liga("tachado", st)
        liga("sobrescrito", sobre)
        liga("subscrito", sub)
        if fs is not None and fs != (base.get("tamanho_meio_pt") or 0):
            run.tamanho_meio_pt = fs
        if f is not None:
            nome = self.fontes.nomes.get(f)
            if nome and nome != base.get("fonte"):
                run.fonte = nome
        if cf is not None:
            cor = self._cor(cf)
            if cor is None and base.get("cor_hex"):
                cor = "000000"
            if cor != base.get("cor_hex"):
                run.cor_hex = cor
        return run

    def _base(self, sid_par: str | None, sid_car: str | None) -> dict:
        chave = (sid_par, sid_car)
        cache = self._bases
        if not self._padrao_posto:
            self._postar_padrao()
        if chave not in cache:
            base = dict(self.estilos.padrao_caractere)
            base.update(self.estilos.base_de_caractere(sid_par or self.estilos.id_padrao(),
                                                       sid_car))
            cache[chave] = base
        return cache[chave]

    def _cor(self, indice: int) -> str | None:
        itens = self.cores.itens
        if 0 < indice < len(itens):
            return itens[indice]
        return None

    # -- tabelas: fechar e converter -----------------------------------------------------------------
    def _terminar_historia(self, g: _G, h: _Hist) -> list:
        if h.linha is not None:
            self._fechar_linha(g, h)
        if h.runs:
            self._fim_paragrafo(g, h)
        self._fechar_tabela(h)
        return h.blocos

    def _fechar_tabela(self, h: _Hist) -> None:
        linhas, h.tabela = h.tabela, None
        if not linhas:
            return
        t = self._tabela(linhas)
        if isinstance(t, Tabela):
            h.blocos.append(t)
        else:
            h.blocos.extend(t)

    def _achatar(self, linhas: list[_Linha]) -> list:
        saida = []
        for ln in linhas:
            for c in ln.celulas:
                saida.extend(c)
        return saida

    def _borda(self, d: dict | None) -> Borda | None:
        if not d:
            return None
        estilo = d.get("estilo")
        if estilo is None:
            return None
        e = _ESTILO_BORDA.get(estilo, "simples")
        if e == "nenhuma":
            return Borda(estilo="nenhuma")
        oitavos = 4 if d.get("w") is None else min(max(round(d["w"] * 8 / 20), 2), 96)
        cor = self._cor(d["cf"]) if d.get("cf") else None
        return Borda(estilo=e, oitavos_pt=oitavos, cor_hex=None if cor in (None, "000000") else cor)

    def _tabela(self, linhas: list[_Linha]):
        lim = self.lim
        if len(linhas) > lim["tabela_linhas"] or sum(len(ln.celulas) for ln in linhas) > \
                lim["tabela_celulas"]:
            self.coletor.somar("TABELA")
            return self._achatar(linhas)
        # 1) as celulas logicas de cada linha (mescla horizontal juntada), com as bordas
        logicas: list[list[tuple]] = []
        arestas: list[int] = []
        for ln in linhas:
            defs = list(ln.defs)
            n = max(len(defs), len(ln.celulas))
            ultima = defs[-1].direita if defs else ln.esq
            while len(defs) < n:
                ultima += 1440
                d = _CelDef()
                d.direita = ultima
                defs.append(d)
            cels = list(ln.celulas) + [[] for _ in range(n - len(ln.celulas))]
            saida = []
            esq = ln.esq
            i = 0
            while i < n:
                d = defs[i]
                direita = max(d.direita, esq + 1)
                blocos = cels[i]
                j = i + 1
                if d.hm == "first":
                    while j < n and defs[j].hm == "cont":
                        direita = max(defs[j].direita, direita + 1)
                        extra = cels[j]
                        if any(isinstance(x, Tabela) or x.runs for x in extra):
                            blocos = blocos + extra
                        j += 1
                saida.append((esq, direita, blocos, d))
                arestas += [esq, direita]
                esq = direita
                i = j
            logicas.append(saida)
        # 2) a grade: as arestas, juntando as que diferem por poucos twips
        unicas = sorted(set(arestas))
        grade: list[int] = []
        for a in unicas:
            if not grade or a - grade[-1] > 6:
                grade.append(a)
        ncols = len(grade) - 1
        if ncols < 1 or ncols > lim["tabela_colunas"]:
            self.coletor.somar("TABELA")
            return self._achatar(linhas)

        def indice(x: int) -> int:
            k = bisect.bisect_left(grade, x)
            if k >= len(grade):
                return len(grade) - 1
            if k > 0 and abs(grade[k - 1] - x) <= abs(grade[k] - x):
                return k - 1
            return k
        tabela_linhas: list[Linha] = []
        bordas_de_celula: list = []
        matriz: list[list[tuple]] = []  # por linha: (coluna, span, celula, vm)
        for r, (ln, saida) in enumerate(zip(linhas, logicas)):
            celulas: list[Celula] = []
            posicoes: list[tuple] = []
            col = 0
            for esq, direita, blocos, d in saida:
                c0 = max(col, indice(esq)) if posicoes or celulas else indice(esq)
                if c0 > col:
                    celulas.append(Celula(colunas=c0 - col, blocos=[Paragrafo()]))
                    posicoes.append((col, c0 - col, None, None))
                    bordas_de_celula.append(None)
                    col = c0
                c1 = min(max(indice(direita), c0 + 1), ncols)
                if c0 >= ncols:
                    break
                celula = Celula(colunas=c1 - c0, blocos=list(blocos) or [Paragrafo()])
                fundo = self._cor(d.fundo) if d.fundo else None
                if fundo:
                    celula.sombreamento_hex = fundo
                if d.valign and d.valign != "topo":
                    celula.alinhamento_vertical = d.valign
                lados = []
                for lado, rl in (("t", "t"), ("b", "b"), ("l", "l"), ("r", "r")):
                    b = self._borda(d.bordas.get(lado))
                    if b is None:
                        chave = lado
                        if lado == "t" and r > 0:
                            chave = "h"
                        elif lado == "b" and r < len(linhas) - 1:
                            chave = "h"
                        elif lado == "l" and c0 > 0:
                            chave = "v"
                        elif lado == "r" and c1 < ncols:
                            chave = "v"
                        b = self._borda(ln.bordas.get(chave))
                    lados.append(b)
                bordas_de_celula.append(tuple(lados) if any(x is not None for x in lados) else None)
                celulas.append(celula)
                posicoes.append((c0, c1 - c0, celula, d.vm))
                col = c1
            if col < ncols:
                celulas.append(Celula(colunas=ncols - col, blocos=[Paragrafo()]))
                posicoes.append((col, ncols - col, None, None))
                bordas_de_celula.append(None)
            linha = Linha(celulas=celulas)
            if ln.altura:
                linha.altura_tw = abs(ln.altura)
                linha.altura_exata = ln.altura < 0
            tabela_linhas.append(linha)
            matriz.append(posicoes)
        # 3) mescla vertical: so' vale com a celula de cima na mesma coluna
        for r, posicoes in enumerate(matriz):
            for c0, span, celula, vm in posicoes:
                if celula is None or vm is None:
                    continue
                if vm == "first":
                    abaixo = any(p[0] == c0 and p[1] == span and p[3] == "cont"
                                 for p in (matriz[r + 1] if r + 1 < len(matriz) else []))
                    celula.mescla_vertical = "inicio" if abaixo else None
                else:
                    acima = [p for p in (matriz[r - 1] if r > 0 else [])
                             if p[0] == c0 and p[1] == span and p[2] is not None
                             and p[2].mescla_vertical in ("inicio", "continua")]
                    if acima:
                        celula.mescla_vertical = "continua"
                        celula.blocos = [Paragrafo()]
        cabecalho = True
        for ln, linha in zip(linhas, tabela_linhas):
            cabecalho = cabecalho and ln.hdr
            linha.cabecalho = cabecalho
        larguras = [grade[k + 1] - grade[k] for k in range(ncols)]
        t = Tabela(linhas=tabela_linhas, colunas_tw=larguras)
        primeira = linhas[0]
        if primeira.alinha in ("centro", "direita"):
            t.alinhamento = primeira.alinha
        recuo = primeira.esq + primeira.gaph
        if recuo and t.alinhamento is None:
            t.recuo_tw = recuo
        if primeira.gaph != 108:
            t.margens_celula_tw = (0, primeira.gaph, 0, primeira.gaph)
        self._bordas_da_tabela(t, bordas_de_celula)
        return t

    def _bordas_da_tabela(self, tabela: Tabela, bordas_de_celula: list) -> None:
        """Se toda celula traz as mesmas quatro bordas, sao da tabela; senao, de cada celula. Sem
        nenhuma, a tabela fica sem bordas (o modelo poria a grade padrao no lugar do None)."""
        sem = Borda(estilo="nenhuma")
        lidas = [b for b in bordas_de_celula if b is not None]
        if not lidas:
            tabela.bordas = BordasTabela(sup=sem, inf=sem, esq=sem, dir=sem, horizontal=sem,
                                         vertical=sem)
            return
        todas_iguais = len(lidas) == len(bordas_de_celula) and len(set(map(repr, lidas))) == 1 \
            and all(b is not None for b in lidas[0]) and len(set(map(repr, lidas[0]))) == 1
        if todas_iguais:
            b = lidas[0][0]
            tabela.bordas = BordasTabela(sup=b, inf=b, esq=b, dir=b, horizontal=b, vertical=b)
            return
        tabela.bordas = BordasTabela(sup=sem, inf=sem, esq=sem, dir=sem, horizontal=sem,
                                     vertical=sem)
        i = 0
        for linha in tabela.linhas:
            for celula in linha.celulas:
                if i < len(bordas_de_celula) and bordas_de_celula[i] is not None:
                    sup, inf, esq, dir_ = bordas_de_celula[i]
                    celula.bordas = BordasCelula(sup=sup, inf=inf, esq=esq, dir=dir_)
                i += 1

    # -- fontes e cores -------------------------------------------------------------------------------
    def _palavra_fonte(self, g: _G, nome: str, p: int | None) -> bool:
        fonts = g.ctx
        if not isinstance(fonts, _Fontes):
            return False
        if nome == "f" and p is not None:
            if len(fonts.nomes) < self.lim["rtf_fontes"]:
                fonts.atual = p
            else:
                self.ignorados += 1
            return True
        if nome == "fcharset" and p is not None:
            fonts.charset[fonts.atual] = p
            return True
        if nome == "cpg" and p is not None:
            fonts.cp[fonts.atual] = p
            return True
        if nome in _SIMBOLOS:
            return True
        if nome in ("falt", "panose", "fontemb", "fontfile"):
            g.dest = "ign"
            return True
        return True

    def _texto_fonte(self, fonts, s: str) -> None:
        if not isinstance(fonts, _Fontes):
            return
        for c in s:
            if c == ";":
                nome = "".join(fonts.buf).strip()[:self.lim["rtf_nome"]]
                fonts.buf.clear()
                if nome and len(fonts.nomes) < self.lim["rtf_fontes"]:
                    fonts.nomes[fonts.atual] = nome
            elif len(fonts.buf) < 512:
                fonts.buf.append(c)

    def _concluir_fontes(self, fonts) -> None:
        nome = "".join(fonts.buf).strip()  # nome sem `;` no fim
        if nome and fonts.atual not in fonts.nomes:
            fonts.nomes[fonts.atual] = nome[:self.lim["rtf_nome"]]

    def _palavra_cor(self, g: _G, nome: str, p: int | None) -> bool:
        cores = g.ctx
        if not isinstance(cores, _Cores):
            return True
        if nome in ("red", "green", "blue") and p is not None:
            setattr(cores, {"red": "r", "green": "g", "blue": "b"}[nome], max(0, min(p, 255)))
        return True

    def _fechar_cor(self, cores) -> None:
        if not isinstance(cores, _Cores) or len(cores.itens) >= self.lim["rtf_cores"]:
            return
        if cores.r is None and cores.g is None and cores.b is None:
            cores.itens.append(None)  # a cor automatica
        else:
            cores.itens.append("%02X%02X%02X" % (cores.r or 0, cores.g or 0, cores.b or 0))
        cores.r = cores.g = cores.b = None

    # -- folha de estilos --------------------------------------------------------------------------
    def _palavra_estilo(self, g: _G, nome: str, p: int | None) -> bool:
        d = g.ctx
        if not isinstance(d, _DefEstilo):
            return False
        if nome == "s":
            d.tipo, d.num = "par", p or 0
            return True
        if nome == "cs":
            d.tipo, d.num = "car", p or 0
            return True
        if nome in ("ds", "ts"):
            d.tipo = "outro"
            return True
        if nome == "sbasedon":
            d.base = p
            return True
        if nome == "snext":
            d.prox = p
            return True
        if nome == "additive":
            d.aditivo = True
            return True
        return False

    def _texto_estilo(self, g: _G, s: str) -> None:
        d = g.ctx
        if not isinstance(d, _DefEstilo):
            return
        for c in s:
            if c == ";":
                if d.estado is None:
                    d.estado = g.filho()
                    d.nome = "".join(d.buf).strip()[:self.lim["rtf_nome"]]
            elif d.estado is None and len(d.buf) < 512:
                d.buf.append(c)

    def _montar_estilos(self, folha: _Folha) -> None:
        defs = [d for d in folha.defs if d.tipo in ("par", "car")]
        if len(defs) > self.lim["rtf_estilos"]:
            self.ignorados += len(defs) - self.lim["rtf_estilos"]
            defs = defs[:self.lim["rtf_estilos"]]
        est = self.estilos
        usados = set(est.itens)
        mapa: dict[tuple, str] = {}
        for d in defs:
            if d.estado is None:
                continue
            chave = (d.tipo, d.num)
            nome = d.nome or ("Normal" if d.tipo == "par" and d.num == 0 else f"Estilo{d.num}")
            if d.tipo == "par" and d.num == 0:
                sid = est.id_padrao() or "Normal"
            else:
                m = _NOME_TITULO.match(nome.lower()) if d.tipo == "par" else None
                if m:
                    sid = f"Heading{m.group(1)}"
                else:
                    achado = est.por_nome(nome)
                    if achado is not None and achado.tipo == ("paragrafo" if d.tipo == "par"
                                                              else "caractere") \
                            and achado.id not in mapa.values():
                        sid = achado.id
                    else:
                        sid = est.novo_id(nome)
                        while sid in mapa.values():
                            sid = est.novo_id(sid)
            mapa[chave] = sid
            (self.ids_par if d.tipo == "par" else self.ids_car)[d.num] = sid
        del usados
        for d in defs:
            if d.estado is None or (d.tipo, d.num) not in mapa:
                continue
            sid = mapa[(d.tipo, d.num)]
            tipo = "paragrafo" if d.tipo == "par" else "caractere"
            g = d.estado
            nome = d.nome or sid
            canonico = nome_canonico(nome)
            titulo = _NOME_TITULO.match(canonico.lower()) if tipo == "paragrafo" else None
            e = Estilo(sid, canonico, tipo=tipo)
            e.padrao = tipo == "paragrafo" and d.num == 0
            e.personalizado = not (e.padrao or titulo or canonico in (
                "Title", "Subtitle", "Quote"))
            e.rapido = not e.personalizado
            e.prioridade = 0 if e.padrao else 9 if titulo else None
            base = mapa.get((d.tipo, d.base)) if d.base is not None else None
            if tipo == "paragrafo" and base is None and not e.padrao:
                base = est.id_padrao()
            e.baseado_em = base if base != sid else None
            prox = mapa.get((d.tipo, d.prox)) if d.prox is not None else None
            e.proximo = prox if tipo == "paragrafo" else None
            if tipo == "paragrafo" and e.proximo is None:
                e.proximo = sid
            car = {}
            for campo, valor in (("negrito", g.b), ("italico", g.i), ("sublinhado", g.ul),
                                 ("tachado", g.st), ("sobrescrito", g.sobre),
                                 ("subscrito", g.sub)):
                if valor is not None:
                    car[campo] = bool(valor)
            if g.fs:
                car["tamanho_meio_pt"] = g.fs
            if g.f is not None and self.fontes.nomes.get(g.f):
                car["fonte"] = self.fontes.nomes[g.f]
            if g.cf:
                cor = self._cor(g.cf)
                if cor:
                    car["cor_hex"] = cor
            e.caractere = car
            if tipo == "paragrafo":
                par = {}
                for campo, valor in (("alinhamento", g.al), ("recuo_esquerdo_tw", g.li),
                                     ("recuo_direito_tw", g.ri), ("recuo_primeira_linha_tw", g.fi),
                                     ("espaco_antes_tw", g.antes), ("espaco_depois_tw", g.depois)):
                    if valor is not None:
                        par[campo] = valor
                if g.sl is not None and g.slmult == 1 and g.sl > 0:
                    par["espacamento_linha_pct"] = min(max(round(g.sl * 100 / 240), 10), 1000)
                e.paragrafo = par
                if g.outline is not None and g.outline < 9:
                    e.nivel = g.outline
                elif titulo:
                    e.nivel = int(titulo.group(1)) - 1
                extras = []
                if g.keepn:
                    extras.append("keepNext")
                if g.keep:
                    extras.append("keepLines")
                e.extras = tuple(extras)
            est.itens[sid] = e
        if "Normal" not in est.itens:
            est.itens["Normal"] = Estilo("Normal", "Normal", padrao=True, rapido=True,
                                         prioridade=0, proximo="Normal")

    # -- listas -----------------------------------------------------------------------------------------
    def _palavra_lista(self, g: _G, nome: str, p: int | None) -> bool:
        dest = g.dest
        ctx = g.ctx
        if nome == "listlevel":
            if dest in ("lista", "lfolevel"):
                def destino(nd, pai=ctx):
                    if isinstance(pai, _ListaDef):
                        if len(pai.niveis) < NIVEIS * 2:
                            pai.niveis.append(nd)
                    elif isinstance(pai, _LfoNivel):
                        pai.nivel = nd
                g.dest = "nivel"
                g.ctx = g.abre = _NivelDef(destino)
                g.plain()
                g.pard()
            return True
        if dest == "lista" and isinstance(ctx, _ListaDef):
            if nome == "listid" and p is not None:
                ctx.id = p
            return True
        if dest == "nivel" and isinstance(ctx, _NivelDef):
            if nome in ("levelnfc", "levelnfcn") and p is not None:
                ctx.nfc = p
            elif nome == "levelstartat" and p is not None:
                ctx.inicio = max(0, min(p, 32767))
            elif nome == "levelfollow" and p is not None:
                ctx.follow = p
            elif nome == "leveljc" and p is not None:
                ctx.jc = p
            elif nome == "levellegal":
                ctx.legal = p != 0
            elif nome == "leveltext":
                g.dest = "leveltext"
                ctx.partes = []
                ctx.comprimento = False
            elif nome in ("levelnumbers", "levelpicture"):
                g.dest = "ign"
            else:
                return False
            return True
        if dest == "leveltext" and isinstance(ctx, _NivelDef):
            if nome == "u":
                self._p_u(g, p)
                return True
            if nome in _SIMBOLOS:
                return True
            return True
        if dest == "lfo" and isinstance(ctx, _Override):
            if nome == "listid" and p is not None:
                ctx.listid = p
            elif nome == "ls" and p is not None:
                ctx.ls = p
            return True
        if dest == "lfolevel" and isinstance(ctx, _LfoNivel):
            if nome == "levelstartat" and p is not None:
                ctx.inicio = max(0, min(p, 32767))
            return True
        return dest in ("listtable", "listoverridetable")

    def _montar_override(self, ov: _Override) -> None:
        lista = self.listas_def.get(ov.listid)
        if lista is None or not ov.ls or ov.ls in self.ls_para_inst:
            return
        if len(self.numeracao.instancias) >= self.lim["listas_instancias"]:
            return
        aid = self.abstratas.get(ov.listid)
        if aid is None:
            if len(self.numeracao.abstratas) >= self.lim["listas_abstratas"]:
                return
            niveis = []
            for k in range(NIVEIS):
                nd = lista.niveis[k] if k < len(lista.niveis) else None
                niveis.append(self._nivel(nd, k) if nd is not None else Nivel(
                    ilvl=k, inicio=1, formato="decimal", texto=f"%{k + 1}.",
                    recuo_esquerdo_tw=720 * (k + 1), recuo_primeira_linha_tw=-360))
            aid = self.numeracao.adicionar_abstrata(tuple(niveis)).id
            self.abstratas[ov.listid] = aid
        sobrescritas = []
        for k, lv in enumerate(ov.niveis[:NIVEIS]):
            if lv.nivel is not None:
                sobrescritas.append(Sobrescrita(ilvl=k, nivel=self._nivel(lv.nivel, k)))
            elif lv.inicio is not None:
                sobrescritas.append(Sobrescrita(ilvl=k, inicio=lv.inicio))
        if not sobrescritas and aid in self.ls_usadas():
            inst = self.numeracao.adicionar_instancia(aid)
        elif not sobrescritas:
            inst = self.numeracao.instancia_simples(aid)
        else:
            inst = self.numeracao.adicionar_instancia(aid, tuple(sobrescritas))
        self.ls_para_inst[ov.ls] = inst.id

    def ls_usadas(self) -> set:
        """Abstratas que ja' tem uma instancia sem sobrescrita (a segunda ganha a sua)."""
        return {self.numeracao.instancias[i].abstrata for i in self.ls_para_inst.values()
                if not self.numeracao.instancias[i].sobrescritas}

    def _nivel(self, nd: _NivelDef, k: int) -> Nivel:
        formato = _NFC.get(nd.nfc)
        if formato is None:
            self.coletor.somar("RTF_LISTA")
            formato = "decimal"
        texto = ""
        for tipo, valor in nd.partes:
            if tipo == "t":
                texto += valor
        # \'00 a \'08 no texto sao as fichas dos niveis; chegam aqui como bytes 0 a 8
        partes = []
        for c in texto:
            o = ord(c)
            partes.append(f"%{o + 1}" if o < 9 else c)
        texto = "".join(partes)[:250]
        if formato == "bullet":
            texto = (texto or "•")[:1]
            if nd.estado is not None and self.fontes.charset.get(nd.estado.f) == 2 \
                    and "\u00a0" <= texto <= "\u00ff":
                texto = chr(0xF000 + ord(texto))  # byte da fonte Symbol/Wingdings, como no .docx
        elif not texto and formato != "none":
            texto = f"%{k + 1}."
        e = nd.estado
        caractere = []
        if e is not None:
            if e.f is not None and self.fontes.nomes.get(e.f):
                caractere.append(("fonte", self.fontes.nomes[e.f]))
            if e.fs:
                caractere.append(("tamanho_meio_pt", e.fs))
            if e.b:
                caractere.append(("negrito", True))
            if e.i:
                caractere.append(("italico", True))
            if e.cf:
                cor = self._cor(e.cf)
                if cor:
                    caractere.append(("cor_hex", cor))
        nivel = Nivel(
            ilvl=k, inicio=nd.inicio, formato=formato, texto=texto,
            alinhamento={0: "left", 1: "center", 2: "right"}.get(nd.jc, "left"),
            sufixo={0: "tab", 1: "space", 2: "nothing"}.get(nd.follow, "tab"),
            legal=nd.legal, recuo_esquerdo_tw=e.li if e is not None else None,
            recuo_primeira_linha_tw=e.fi if e is not None else None, caractere=tuple(caractere))
        return mod_numeracao.sanear_nivel(nivel)

    # -- imagens -----------------------------------------------------------------------------------------
    def _palavra_pict(self, g: _G, nome: str, p: int | None) -> bool:
        ctx = g.ctx
        if not isinstance(ctx, _Pict):
            return False
        if g.dest == "pictprop":
            if nome == "sn":
                g.dest = "sn"
                ctx.sn = ""
            elif nome == "sv":
                g.dest = "pictprop"
            else:
                return nome not in ("u", "uc")  # `\\u` no valor da propriedade conta como texto
            return True
        if nome in ("pngblip", "jpegblip", "emfblip", "wmetafile", "macpict", "pmmetafile",
                    "dibitmap", "wbitmap"):
            ctx.formato = {"pngblip": "png", "jpegblip": "jpeg"}.get(nome, nome)
        elif nome == "picw":
            ctx.picw = p or 0
        elif nome == "pich":
            ctx.pich = p or 0
        elif nome == "picwgoal":
            ctx.goalw = p or 0
        elif nome == "pichgoal":
            ctx.goalh = p or 0
        elif nome == "picscalex":
            ctx.sx = p if p else 100
        elif nome == "picscaley":
            ctx.sy = p if p else 100
        elif nome in ("piccropl", "piccropr", "piccropt", "piccropb"):
            if p:
                ctx.recorte = True
        elif nome == "picprop":
            g.dest = "pictprop"
        else:
            return False
        return True

    def _pict_hex(self, pict: _Pict, bruto: bytes) -> None:
        limpo = _NAO_HEX.sub(b"", bruto)
        if not limpo or pict.grande:
            return
        pict.tam += len(limpo)
        if pict.tam > self.lim["rtf_imagem_hex"]:
            pict.grande = True
            pict.hex.clear()
            return
        pict.hex.append(limpo)

    def _pict_binario(self, pict: _Pict, bloco: bytes) -> None:
        pict.tam += len(bloco) * 2
        if pict.tam > self.lim["rtf_imagem_hex"] or pict.grande:
            pict.grande = True
            pict.binario.clear()
            return
        pict.binario.append(bloco)

    def _concluir_pict(self, g: _G, pict: _Pict) -> None:
        if g.hist is None:
            return
        if pict.sv:
            pict.descricao = "".join(pict.sv).strip()[:2000]
        if pict.formato not in ("png", "jpeg") or pict.grande:
            self.coletor.somar("RTF_IMAGEM")
            return
        if self.imagens >= self.lim["rtf_imagens"]:
            self.coletor.somar("RTF_IMAGEM")
            return
        hexa = b"".join(pict.hex)
        if len(hexa) % 2:
            hexa = hexa[:-1]
        dados = bytes.fromhex(hexa.decode("ascii")) if hexa else b""
        if pict.binario:
            dados += b"".join(pict.binario)
        self.imagens_bytes += len(dados)
        formato = mod_imagem.formato_de(dados) if dados else None
        dims = mod_imagem.dimensoes(dados, formato) if formato else None
        if (formato not in ("png", "jpeg") or dims is None or dims[0] <= 0 or dims[1] <= 0
                or self.imagens_bytes > self.lim["rtf_imagens_bytes"]):
            self.coletor.somar("RTF_IMAGEM")
            return
        if not mod_imagem.decodificavel(*dims):
            self.coletor.somar("IMAGEM_GRANDE")
        self.imagens += 1
        if pict.goalw > 0 and pict.goalh > 0:
            cx = round(pict.goalw * 635 * pict.sx / 100)
            cy = round(pict.goalh * 635 * pict.sy / 100)
            # `\\picw` e `\\pich` (0,01 mm) medem mais fino que os twips do `\\picwgoal`: valem
            # quando concordam com ele (escala 100%), e a imagem volta com o tamanho exato.
            if pict.sx == 100 and pict.picw > 0 and abs(pict.picw * 360 - cx) <= 635:
                cx = pict.picw * 360
            if pict.sy == 100 and pict.pich > 0 and abs(pict.pich * 360 - cy) <= 635:
                cy = pict.pich * 360
        else:
            cx = round(dims[0] * EMU_POR_PX * pict.sx / 100)
            cy = round(dims[1] * EMU_POR_PX * pict.sy / 100)
        cx, cy = min(max(cx, 1), _EMU_MAXIMO), min(max(cy, 1), _EMU_MAXIMO)
        imagem = Imagem(dados=dados, formato=formato, largura_emu=cx, altura_emu=cy,
                        descricao=pict.descricao)
        if pict.recorte:
            self.coletor.tipo("RTF_FORMATACAO", "recorte de imagem")
        h = g.hist
        h.runs.append(_R((None,) * 10, g.link, imagem=imagem))

    # -- campos, marcadores e historias ------------------------------------------------------------------
    def _abrir_resultado(self, g: _G) -> None:
        campo = g.ctx
        if not isinstance(campo, _Campo):
            return
        instrucao = "".join(campo.inst).strip()
        partes = [m.group(1) if m.group(1) is not None else m.group(2)
                  for m in _ARGUMENTO.finditer(instrucao[:4096])]
        tipo = partes[0].upper() if partes else ""
        if tipo == "HYPERLINK" and self.links < self.lim["hiperlinks"]:
            url = ancora = None
            i = 1
            while i < len(partes):
                a = partes[i]
                if a.lower() == "\\l" and i + 1 < len(partes):
                    ancora = partes[i + 1][:self.lim["link_tamanho"]]
                    i += 2
                    continue
                if a.startswith("\\"):
                    i += 2 if a.lower() in ("\\o", "\\t") else 1  # \o e \t levam um argumento
                    continue
                if url is None:
                    url = a[:self.lim["link_tamanho"]]
                i += 1
            if url or ancora:
                self.links += 1
                g.link = Link(url=url, ancora=ancora)
                return
        if tipo in ("PAGE", "NUMPAGES"):
            g.dest = "campo_res"
            g.ctx = g.abre = _Resultado(tipo, g.filho())
            return
        if not campo.contado:
            campo.contado = True
            self.coletor.somar("RTF_CAMPOS")

    def _concluir_resultado(self, g: _G, res: _Resultado) -> None:
        texto = _CONTROLES.sub("", "".join(res.partes)) or "1"
        e = res.estado
        h = g.hist
        h.runs.append(_R((e.b, e.i, e.ul, e.st, e.sobre, e.sub, e.fs, e.f, e.cf, e.cs), g.link,
                         [texto], campo=res.campo))

    def _concluir_marcador(self, g: _G, v: _Valor) -> None:
        nome = "".join(v.partes).strip()[:100]
        if not nome or g.hist is None or len(self.marcadores) >= self.lim["marcadores"]:
            return
        if v.tipo == "bkmkstart" and nome not in self.marcadores:
            self.marcadores[nome] = 1
            g.hist.runs.append(_R((None,) * 10, g.link, marca=Marcador("inicio", nome)))
        elif v.tipo == "bkmkend" and self.marcadores.get(nome) == 1:
            self.marcadores[nome] = 2
            g.hist.runs.append(_R((None,) * 10, g.link, marca=Marcador("fim", nome)))

    def _concluir_faixa(self, g: _G, faixa: _Faixa) -> None:
        blocos = self._terminar_historia(g, g.hist)
        self.faixas[(faixa.lado, faixa.tipo)] = blocos or [Paragrafo()]

    # -- pagina ---------------------------------------------------------------------------------------------
    @staticmethod
    def _p_pagina(campo):
        def f(self, g, p):
            if p is not None and g.dest == "doc":
                self.pg[campo] = p
        return f

    @staticmethod
    def _p_flag(campo):
        def f(self, g, p):
            if g.dest == "doc":
                self.pg[campo] = True
        return f

    def _p_ignorar(self, g, p):
        pass

    def _montar_pagina(self) -> Pagina:
        pg = self.pg
        padrao = Pagina()
        pagina = Pagina(
            largura_tw=pg.get("w", padrao.largura_tw), altura_tw=pg.get("h", padrao.altura_tw),
            margem_sup_tw=pg.get("mt", padrao.margem_sup_tw),
            margem_inf_tw=pg.get("mb", padrao.margem_inf_tw),
            margem_esq_tw=pg.get("ml", padrao.margem_esq_tw),
            margem_dir_tw=pg.get("mr", padrao.margem_dir_tw),
            cabecalho_tw=pg.get("hy", padrao.cabecalho_tw),
            rodape_tw=pg.get("fy", padrao.rodape_tw), medianiz_tw=pg.get("gutter", 0),
            paisagem=bool(pg.get("landscape")), primeira_diferente=bool(pg.get("titlepg")),
            pares_impares=bool(pg.get("facingp")), numero_inicial=pg.get("pgnstart"))
        if pagina.paisagem and pagina.largura_tw < pagina.altura_tw:
            pagina = replace(pagina, largura_tw=pagina.altura_tw, altura_tw=pagina.largura_tw)
        if not pagina.valida():
            self.coletor.somar("RTF_PAPEL")
            return replace(padrao, primeira_diferente=pagina.primeira_diferente,
                           pares_impares=pagina.pares_impares)
        return pagina

    def _data(self, d: dict) -> str | None:
        try:
            a, m, dia = int(d.get("yr", 0)), int(d.get("mo", 0)), int(d.get("dy", 0))
            hr, mi, sg = int(d.get("hr", 0)), int(d.get("min", 0)), int(d.get("sec", 0))
        except (TypeError, ValueError):
            return None
        if not (1900 <= a <= 2999 and 1 <= m <= 12 and 1 <= dia <= 31 and 0 <= hr <= 23
                and 0 <= mi <= 59 and 0 <= sg <= 59):
            return None
        return f"{a:04d}-{m:02d}-{dia:02d}T{hr:02d}:{mi:02d}:{sg:02d}Z"

    def _postar_padrao(self) -> None:
        """O docDefaults de caractere do RTF: a fonte `\\deff` e 12 pt (o padrao da especificacao).
        Vale a partir da primeira vez que o corpo precisa dele (a tabela de fontes ja' veio)."""
        self._padrao_posto = True
        padrao = self.fontes.nomes.get(self.deff)
        self.estilos.padrao_caractere = {"tamanho_meio_pt": 24}
        if padrao:
            self.estilos.padrao_caractere["fonte"] = padrao

    def documento(self) -> Documento:
        pagina = self._montar_pagina()
        cab: dict = {}
        rod: dict = {}
        for (lado, tipo), blocos in self.faixas.items():
            (cab if lado == "header" else rod)[tipo] = blocos
        self._postar_padrao()
        corpo = list(self.corpo.blocos) or [Paragrafo()]
        num = self.numeracao if self.numeracao.instancias else None
        doc = normalizar(Documento(
            paragrafos=corpo, pagina=pagina, cabecalhos=cab, rodapes=rod, estilos=self.estilos,
            numeracao=num, titulo=self.info["titulo"], autor=self.info["autor"],
            criado_em=self._data(self.info["criado"]),
            modificado_em=self._data(self.info["modificado"])))
        doc.notas = None
        mod_numeracao.tipos_dos_paragrafos(doc)
        return doc


# Tabela das palavras de controle -> metodo. As de formatacao de caractere e de paragrafo mais
# comuns primeiro; o resto (centenas de palavras que o Word grava e o modelo nao usa) e' ignorado
# sem aviso, como manda a especificacao.
def _montar_tabela_de_palavras() -> dict:
    L = _Leitor
    t: dict = {
        "rtf": L._p_rtf, "ansicpg": L._p_ansicpg, "deff": L._p_deff, "uc": L._p_uc, "u": L._p_u,
        "ansi": L._p_charset(1252), "mac": L._p_charset(10000), "pc": L._p_charset(437),
        "pca": L._p_charset(850),
        "pard": L._p_pard, "plain": L._p_plain, "par": L._p_par, "sect": L._p_sect,
        "sbkcont": L._p_sbkcont, "sbknone": L._p_sbkcont, "page": L._p_page,
        "column": L._p_column, "cols": L._p_cols, "colsx": L._p_ignorar,
        "b": L._p_liga("b"), "i": L._p_liga("i"), "strike": L._p_liga("st"),
        "striked1": L._p_liga("st"), "ul": L._p_liga("ul"), "uld": L._p_liga("ul"),
        "uldb": L._p_liga("ul"), "ulw": L._p_liga("ul"), "ulth": L._p_liga("ul"),
        "ulwave": L._p_liga("ul"), "uldash": L._p_liga("ul"), "uldashd": L._p_liga("ul"),
        "uldashdd": L._p_liga("ul"), "uldotted": L._p_liga("ul"),
        "ulnone": lambda self, g, p: setattr(g, "ul", False),
        "super": L._p_sobre, "sub": L._p_sub, "nosupersub": L._p_nosuper,
        "fs": L._p_fs, "f": L._p_f, "cf": L._p_cf, "cs": L._p_cs, "deleted": L._p_deleted,
        "ql": L._p_alinha("ql"), "qc": L._p_alinha("qc"), "qr": L._p_alinha("qr"),
        "qj": L._p_alinha("qj"),
        "li": L._p_campo_int("li"), "ri": L._p_campo_int("ri"), "fi": L._p_campo_int("fi"),
        "lin": L._p_campo_int("li"), "rin": L._p_campo_int("ri"),
        "sb": L._p_campo_int("antes"), "sa": L._p_campo_int("depois"), "sl": L._p_sl,
        "slmult": L._p_slmult, "pagebb": L._p_pagebb, "outlinelevel": L._p_outline,
        "s": L._p_s, "ls": L._p_ls, "ilvl": L._p_ilvl, "intbl": L._p_intbl, "itap": L._p_itap,
        "keepn": L._p_keepn, "keep": L._p_keep,
        "trowd": L._p_trowd, "trgaph": L._p_linha("gaph"), "trleft": L._p_linha("esq"),
        "trhdr": L._p_linha("hdr"), "trrh": L._p_linha("altura"), "trqc": L._p_linha("qc"),
        "trqr": L._p_linha("qr"), "trql": L._p_linha("ql"),
        "clmgf": L._p_cel("clmgf"), "clmrg": L._p_cel("clmrg"), "clvmgf": L._p_cel("clvmgf"),
        "clvmrg": L._p_cel("clvmrg"), "clvertalt": L._p_cel("clvertalt"),
        "clvertalc": L._p_cel("clvertalc"), "clvertalb": L._p_cel("clvertalb"),
        "clcbpat": L._p_cel("clcbpat"), "cellx": L._p_cellx,
        "clbrdrt": L._p_clbrdr("t"), "clbrdrb": L._p_clbrdr("b"), "clbrdrl": L._p_clbrdr("l"),
        "clbrdrr": L._p_clbrdr("r"), "trbrdrt": L._p_trbrdr("t"), "trbrdrb": L._p_trbrdr("b"),
        "trbrdrl": L._p_trbrdr("l"), "trbrdrr": L._p_trbrdr("r"), "trbrdrh": L._p_trbrdr("h"),
        "trbrdrv": L._p_trbrdr("v"),
        "brdrs": L._p_brdr("s"), "brdrth": L._p_brdr("th"), "brdrdb": L._p_brdr("db"),
        "brdrdot": L._p_brdr("dot"), "brdrdash": L._p_brdr("dash"), "brdrnil": L._p_brdr("nil"),
        "brdrnone": L._p_brdr("none"), "brdrw": L._p_brdrw, "brdrcf": L._p_brdrcf,
        "cell": L._p_cell, "row": L._p_row, "nestcell": L._p_nestcell, "nestrow": L._p_nestrow,
        "paperw": L._p_pagina("w"), "paperh": L._p_pagina("h"), "margl": L._p_pagina("ml"),
        "margr": L._p_pagina("mr"), "margt": L._p_pagina("mt"), "margb": L._p_pagina("mb"),
        "pgwsxn": L._p_pagina("w"), "pghsxn": L._p_pagina("h"), "marglsxn": L._p_pagina("ml"),
        "margrsxn": L._p_pagina("mr"), "margtsxn": L._p_pagina("mt"),
        "margbsxn": L._p_pagina("mb"), "headery": L._p_pagina("hy"),
        "footery": L._p_pagina("fy"), "gutter": L._p_pagina("gutter"),
        "pgnstart": L._p_pagina("pgnstart"), "landscape": L._p_flag("landscape"),
        "lndscpsxn": L._p_flag("landscape"), "facingp": L._p_flag("facingp"),
        "titlepg": L._p_flag("titlepg"),
        "chftn": L._p_ignorar, "chpgn": L._p_ignorar, "pnlvlblt": L._p_ignorar,
    }
    for nome in _SIMBOLOS:
        t[nome] = L._p_simbolo(nome)
    for nome in ("fonttbl", "colortbl", "stylesheet", "info", "listtable", "listoverridetable",
                 "pict", "field", "fldinst", "fldrslt", "bkmkstart", "bkmkend", "picprop",
                 "listtext", "pntext", "header", "headerr", "headerl", "headerf", "footer", "footerr",
                 "footerl", "footerf"):
        t[nome] = L._p_destino(nome)
    return t


_TABELA = _montar_tabela_de_palavras()


def _ler(dados: bytes, lim: dict) -> tuple[Documento, list]:
    inicio = dados[:64].lstrip(b"\xef\xbb\xbf \t\r\n\x00")
    if not inicio.startswith(b"{\\rtf"):
        raise ErroRtf("RTF_INVALIDO")
    leitor = _Leitor(dados, lim)
    leitor.correr()
    doc = leitor.documento()
    c = leitor.coletor
    if leitor.secoes:
        c.somar("RTF_SECOES", leitor.secoes)
    if leitor.truncado:
        c.somar("RTF_TRUNCADO")
    if leitor.substituidos:
        c.somar("RTF_CODIFICACAO", leitor.substituidos)
    if leitor.ignorados:
        c.somar("RTF_ELEMENTOS", leitor.ignorados)
    return doc, [av.construir("RTF_IMPORTADO", 1)] + c.avisos()


def ler(origem, limites: dict | None = None) -> tuple[Documento, list]:
    """Le um .rtf de bytes ou de caminho. Devolve (Documento, avisos).

    Qualquer falha levanta `ErroDocx` (`ErroRtf` quando o erro e' deste formato), com codigo.
    Nenhuma outra excecao sai daqui."""
    lim = {**LIMITES_PADRAO, **(limites or {})}
    try:
        return _ler(lx._bytes_de(origem, lim), lim)
    except ErroDocx:
        raise
    except RecursionError:
        raise ErroRtf("RTF_PROFUNDIDADE") from None
    except MemoryError:
        raise ErroRtf("ARQUIVO_GRANDE") from None
    except Exception:  # fronteira: quem chama nunca ve traceback
        raise ErroRtf("ERRO_INTERNO") from None
