"""Bytes ou caminho de .odt -> (Documento, avisos). Sem Qt.

O .odt de terceiros e' DADO. Ordem das defesas (as mesmas do leitor de .docx, 0.1.39): arquivo
grande demais, pacote ZIP (entradas, nomes com `..`, criptografia, metodo, tamanho declarado, razao de
compressao, total), DOCTYPE recusado antes do parse, UTF-8 so', lxml sem entidades, sem rede, sem
DTD e com profundidade limitada, tabela e elementos acima dos limites. Macros e scripts nunca sao
executados nem copiados. Nenhum link vira leitura de arquivo: so' o que esta' DENTRO do pacote
(Pictures/...) e' lido, por nome validado; imagem vinculada a arquivo externo e' aviso.

Converte para o modelo do EditDoc (o mesmo que o leitor de .docx devolve): paragrafos e titulos
(estilos de paragrafo e de caractere, formatacao direta, alinhamento, recuos, espacamento), listas
(`text:list-style` vira abstrata e instancia da numeracao; continuar e reiniciar), tabelas (mescla
horizontal e vertical, bordas, fundo, alinhamento vertical, altura de linha, linha de cabecalho),
imagens na linha, hiperlinks, marcadores, notas de rodape e de fim, PAGE e NUMPAGES, quebra de
pagina, cabecalho e rodape (padrao, primeira, pares), papel e margens, titulo, autor e datas.

O que nao e' convertido vira aviso com contagem (`avisos.py`), nunca perda em silencio: caixas de
texto, formas e objetos incorporados, imagens vinculadas ou em outro formato, comentarios,
alteracoes controladas (aceitas), campos (viram o texto que mostravam), indices (viram texto) e a
formatacao que o modelo nao representa (a lista sai no aviso ODT_FORMATACAO).

Convencao do estilo: no modelo, `Paragrafo.estilo` e `Run.estilo` apontam para o catalogo e os
campos de formatacao sao so' a formatacao DIRETA. No .odt o estilo automatico (P1, T1...) e' a
formatacao direta e o `style:parent-style-name` dele e' o estilo nomeado. O padrao do documento
(`style:default-style`) vai para a fonte padrao do catalogo e para os estilos que nao herdam de
outro (a regra do ODF), nunca para o docDefaults de paragrafo (que nao vale dentro da tabela).
"""

from __future__ import annotations

import base64
import binascii
import io
import posixpath
import re
import zipfile
import zlib
from dataclasses import dataclass

from lxml import etree

from editdoc.formato_docx import leitor as lx
from editdoc.formato_docx.erros import ErroDocx
from editdoc.formato_odt import avisos as av
from editdoc.formato_odt.erros import ErroOdt
from editdoc.formato_odt.nomes import (DRAW, MIMETYPES_ACEITOS, MIMETYPES_OUTROS, OFFICE, STYLE,
                                       TABLE, TEXT, q)
from editdoc.modelo import imagem as mod_imagem
from editdoc.modelo import notas as mod_notas
from editdoc.modelo import numeracao as mod_numeracao
from editdoc.modelo.documento import (Bloco, Borda, BordasCelula, BordasTabela, Celula, Documento,
                                      Imagem, Linha, Link, Marcador, MarcaNota, Paragrafo, Run,
                                      Tabela, normalizar, run_de_imagem)
from editdoc.modelo.estilos import (CAMPOS_CARACTERE, CAMPOS_PARAGRAFO, Estilo, Estilos,
                                    nome_canonico)
from editdoc.modelo.numeracao import NIVEIS, Nivel, Numeracao, Sobrescrita
from editdoc.modelo.pagina import Pagina
from editdoc.modelo.unidades import EMU_POR_PX

LIMITES_PADRAO = {
    **lx.LIMITES_PADRAO,
    #: profundidade de blocos e de texto em linha que o leitor segue (a pilha do Python)
    "odt_profundidade_blocos": 24,
    "odt_profundidade_inline": 40,
    #: estilos nomeados lidos
    "odt_estilos": 4000,
    #: tamanho do texto de uma imagem em base64 dentro do XML
    "odt_binario_bytes": 8 * 1024 * 1024,
}

_EMU_MAXIMO = 100000 * 635  # o maior papel, como no leitor de .docx
_UNIDADES_TW = {"cm": 1440 / 2.54, "mm": 144 / 2.54, "in": 1440.0, "pt": 20.0, "pc": 240.0,
                "px": 15.0}
_UNIDADES_EMU = {"cm": 360000.0, "mm": 36000.0, "in": 914400.0, "pt": 12700.0, "pc": 152400.0,
                 "px": float(EMU_POR_PX)}
_COMPRIMENTO = re.compile(r"\s*(-?\d+(?:\.\d+)?)\s*(cm|mm|in|pt|pc|px)\s*$")
_HEX6 = re.compile(r"#([0-9A-Fa-f]{6})$")
_CODIFICADO = re.compile(r"_([0-9a-fA-F]{2,4})_")
_DATA = re.compile(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}")
_TITULO = re.compile(r"Heading (\d+)$")
_DIGITOS = re.compile(r"\d+")

#: Campos que mostram um texto calculado: viram o texto que mostravam (aviso ODT_CAMPOS).
_CAMPOS = {
    "date", "time", "title", "subject", "author-name", "author-initials", "file-name",
    "initial-creator", "creation-date", "creation-time", "creator", "modification-date",
    "modification-time", "print-date", "print-time", "printed-by", "description", "keywords",
    "editing-duration", "editing-cycles", "word-count", "paragraph-count", "character-count",
    "table-count", "image-count", "object-count", "page-variable-get", "page-variable-set",
    "variable-get", "variable-set", "user-field-get", "user-field-input", "expression",
    "sequence", "chapter", "sender-firstname", "sender-lastname", "sender-company",
    "sender-email", "text-input", "conditional-text", "hidden-text", "placeholder",
    "database-display", "bookmark-ref", "reference-ref", "sequence-ref", "note-ref",
    "script", "template-name", "user-defined", "page-continuation", "dde-connection",
    "measure", "table-formula", "execute-macro", "initial-creator", "page-number-continuation",
}
#: Marcadores sem texto: nada se perde ao ignorar.
_MARCAS_SEM_TEXTO = {
    "reference-mark", "reference-mark-start", "reference-mark-end", "index-mark",
    "index-mark-start", "index-mark-end", "toc-mark", "toc-mark-start", "toc-mark-end",
    "user-index-mark", "user-index-mark-start", "user-index-mark-end", "alphabetical-index-mark",
    "alphabetical-index-mark-start", "alphabetical-index-mark-end", "bibliography-mark",
    "soft-page-break", "change-start", "change-end", "change", "tracked-changes",
    "sequence-decls", "variable-decls", "user-field-decls", "dde-connection-decls",
    "alphabetical-index-auto-mark-file", "bibliography-configuration", "number",
}
_INDICES = {"table-of-content", "illustration-index", "table-index", "object-index",
            "user-index", "alphabetical-index", "bibliography"}
_CONTEINERES_DE_BLOCO = {"section", "index-body", "index-title", "numbered-paragraph",
                         "table-of-content-source-never"}
_ESTILO_BORDA = {"solid": "simples", "double": "dupla", "dotted": "pontilhada",
                 "dashed": "tracejada", "none": "nenhuma", "hidden": "nenhuma",
                 "groove": "simples", "ridge": "simples", "inset": "simples",
                 "outset": "simples"}
_FORMATOS_NUMERO = {"1": "decimal", "a": "lowerLetter", "A": "upperLetter", "i": "lowerRoman",
                    "I": "upperRoman", "01": "decimalZero"}
_VALIGN = {"top": "topo", "middle": "centro", "bottom": "base"}
_ALINHAMENTO = {"start": "esquerda", "left": "esquerda", "center": "centro", "end": "direita",
                "right": "direita", "justify": "justificado"}


def _local(el) -> tuple[str | None, str | None]:
    return lx._local(el)


def _a(el, prefixo: str, nome: str) -> str | None:
    return el.get(q(prefixo, nome))


def _comprimento_tw(valor: str | None) -> int | None:
    """Comprimento do ODF ("0.5cm", "12pt", "1in"...) em twips. Percentual e outra coisa: None."""
    if not valor:
        return None
    m = _COMPRIMENTO.match(valor)
    if m is None:
        return None
    tw = float(m.group(1)) * _UNIDADES_TW[m.group(2)]
    if abs(tw) > 1_000_000:
        return None
    return round(tw)


def _comprimento_emu(valor: str | None) -> int | None:
    if not valor:
        return None
    m = _COMPRIMENTO.match(valor)
    if m is None:
        return None
    emu = float(m.group(1)) * _UNIDADES_EMU[m.group(2)]
    return round(emu) if 0 < emu <= _EMU_MAXIMO else None


def _decodificar(nome: str) -> str:
    """O nome de estilo do ODF tem _20_ no lugar do espaco (e outros _xx_ para o que nao e' letra)."""
    return _CODIFICADO.sub(lambda m: chr(int(m.group(1), 16)), nome)


def _sem_aspas(familia: str) -> str:
    primeira = familia.split(",")[0].strip()
    return primeira.strip("'\"").strip()


def _cor(valor: str | None) -> str | None:
    m = _HEX6.match(valor or "")
    return m.group(1).upper() if m else None


@dataclass
class _Estado:
    """Espaco do paragrafo: o ODF colapsa espacos em branco, e o inicio do paragrafo, a
    tabulacao e a quebra de linha comem o espaco seguinte."""
    espaco: bool = True


class _Grande(Exception):
    """A tabela passa dos limites: vira paragrafos."""


@dataclass
class _Pacote:
    z: zipfile.ZipFile
    nomes: set
    lim: dict
    consumido: int = 0

    def ler(self, nome: str) -> bytes:
        lim = self.lim
        if nome not in self.nomes:
            raise ErroOdt("ZIP_PARTE_AUSENTE", nome[:80])
        try:
            with self.z.open(self.z.getinfo(nome)) as fh:
                conteudo = fh.read(lim["parte_bytes"] + 1)
        except (zipfile.BadZipFile, zlib.error, EOFError, OSError, ValueError,
                NotImplementedError, RuntimeError, OverflowError):
            raise ErroOdt("ZIP_CORROMPIDO", nome[:80]) from None
        if len(conteudo) > lim["parte_bytes"]:
            raise ErroOdt("ZIP_TAMANHO_EXCEDIDO", f"{nome} descompactado")
        self.consumido += len(conteudo)
        if self.consumido > lim["total_bytes"]:
            raise ErroOdt("ZIP_TOTAL_EXCEDIDO", "descompactado")
        return conteudo


def _abrir_pacote(dados: bytes, lim: dict) -> _Pacote:
    try:
        z = zipfile.ZipFile(io.BytesIO(dados))
    except (zipfile.BadZipFile, OSError, EOFError, ValueError):
        raise ErroOdt("ZIP_INVALIDO") from None
    infos = z.infolist()
    if len(infos) > lim["entradas"]:
        raise ErroOdt("ZIP_MUITAS_ENTRADAS", str(len(infos)))
    nomes: set[str] = set()
    brutos: set[str] = set()
    total = 0
    for info in infos:
        bruto = info.orig_filename
        lx._validar_nome(bruto)
        lx._validar_nome(info.filename)
        if bruto in brutos:
            raise ErroOdt("ZIP_NOME_DUPLICADO", bruto[:80])
        brutos.add(bruto)
        nomes.add(info.filename)
        if info.flag_bits & 0x1:
            raise ErroOdt("ZIP_CRIPTOGRAFADO", info.filename[:80])
        if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise ErroOdt("ZIP_COMPRESSAO_NAO_SUPORTADA", info.filename[:60])
        if info.file_size > lim["parte_bytes"]:
            raise ErroOdt("ZIP_TAMANHO_EXCEDIDO", f"{info.filename[:60]} declarado={info.file_size}")
        if info.file_size >= lim["razao_min_bytes"] and (
                info.compress_size == 0 or info.file_size / info.compress_size > lim["razao_max"]):
            raise ErroOdt("ZIP_RAZAO_ABSURDA", info.filename[:60])
        total += info.file_size
        if total > lim["total_bytes"]:
            raise ErroOdt("ZIP_TOTAL_EXCEDIDO", str(total))
    return _Pacote(z, nomes, lim)


class _Leitor:
    def __init__(self, pacote: _Pacote, lim: dict) -> None:
        self.pac = pacote
        self.lim = lim
        self.coletor = av.Coletor()
        self.faces: dict[str, str] = {}
        self.nomeados: dict[tuple, etree._Element] = {}
        self.auto_conteudo: dict[tuple, etree._Element] = {}
        self.auto_estilos: dict[tuple, etree._Element] = {}
        self.auto = self.auto_conteudo
        self.listas_el: dict[str, etree._Element] = {}
        self.ids: dict[tuple, str] = {}
        self.estilos = Estilos()
        self.padrao_par: dict = {}
        self.numeracao = Numeracao()
        self.abstratas: dict[str, int] = {}
        self.instancias: dict[str, int] = {}
        self.abstratas_usadas: set[int] = set()
        self.midias: dict[str, bytes | None] = {}
        self.notas: dict[str, list] = {"rodape": [], "fim": []}
        self.em_nota = False
        self.em_faixa = False
        self.marcadores: set[str] = set()
        self.total_links = 0
        self.nivel_tabela = 0
        self.prof_blocos = 0
        self.perdas_cache: dict[tuple, set] = {}

    # -- XML ---------------------------------------------------------------------------------
    def _xml(self, nome: str):
        raiz = lx._parse(self.pac.ler(nome), nome, self.lim["profundidade"])
        if lx._profundidade(raiz) > self.lim["profundidade"]:
            raise ErroOdt("XML_PROFUNDIDADE_EXCEDIDA", nome)
        return raiz

    # -- estilos -------------------------------------------------------------------------------
    def _ler_fontes(self, raiz) -> None:
        decl = raiz.find(q("office", "font-face-decls"))
        if decl is None:
            return
        for f in decl:
            nome = _a(f, "style", "name")
            familia = _a(f, "svg", "font-family")
            if nome and familia:
                self.faces[nome] = _sem_aspas(familia)

    def _indexar(self, raiz_estilos, raiz_conteudo) -> None:
        self._ler_fontes(raiz_estilos)
        self._ler_fontes(raiz_conteudo)
        nom = raiz_estilos.find(q("office", "styles"))
        if nom is not None:
            for e in nom:
                if _local(e) == (STYLE, "style"):
                    fam, nome = _a(e, "style", "family"), _a(e, "style", "name")
                    if fam and nome:
                        self.nomeados[(fam, nome)] = e
                elif _local(e) == (TEXT, "list-style"):
                    nome = _a(e, "style", "name")
                    if nome:
                        self.listas_el[nome] = e
        for raiz, alvo in ((raiz_estilos, self.auto_estilos), (raiz_conteudo, self.auto_conteudo)):
            auto = raiz.find(q("office", "automatic-styles"))
            if auto is None:
                continue
            for e in auto:
                if _local(e) == (STYLE, "style"):
                    fam, nome = _a(e, "style", "family"), _a(e, "style", "name")
                    if fam and nome:
                        alvo[(fam, nome)] = e
                elif _local(e) == (TEXT, "list-style"):
                    nome = _a(e, "style", "name")
                    if nome and nome not in self.listas_el:
                        self.listas_el[nome] = e

    def _achar(self, fam: str, nome: str | None):
        """O estilo `nome` da familia: o automatico da parte atual, senao o nomeado."""
        if not nome:
            return None
        e = self.auto.get((fam, nome))
        return e if e is not None else self.nomeados.get((fam, nome))

    def _props(self, el, nome: str):
        return el.find(q("style", nome)) if el is not None else None

    def _car_de(self, el) -> tuple[dict, set]:
        """(campos de Run, tipos de formatacao perdida) de um style:text-properties."""
        saida: dict = {}
        perdas: set = set()
        if el is None:
            return saida, perdas
        g = lambda prefixo, n: el.get(q(prefixo, n))  # noqa: E731
        peso = g("fo", "font-weight")
        if peso is not None:
            saida["negrito"] = peso == "bold" or (peso.isdigit() and int(peso) >= 600)
        estilo = g("fo", "font-style")
        if estilo is not None:
            saida["italico"] = estilo in ("italic", "oblique")
        sub = g("style", "text-underline-style")
        if sub is not None:
            saida["sublinhado"] = sub != "none"
        ris = g("style", "text-line-through-style")
        if ris is not None:
            saida["tachado"] = ris != "none"
        pos = g("style", "text-position")
        if pos is not None:
            primeiro = pos.split()[0] if pos.split() else ""
            valor = None
            if primeiro == "super":
                valor = 1
            elif primeiro == "sub":
                valor = -1
            elif primeiro.endswith("%"):
                try:
                    n = float(primeiro[:-1])
                    valor = 1 if n > 0 else -1 if n < 0 else 0
                except ValueError:
                    valor = None
            if valor == 1:
                saida["sobrescrito"], saida["subscrito"] = True, False
            elif valor == -1:
                saida["subscrito"], saida["sobrescrito"] = True, False
            elif valor == 0:
                saida["sobrescrito"], saida["subscrito"] = False, False
        tam = _comprimento_tw(g("fo", "font-size"))
        if tam is not None and 0 < tam <= 20 * 1638:
            saida["tamanho_meio_pt"] = max(1, round(tam / 10))
        fonte = g("style", "font-name")
        if fonte:
            saida["fonte"] = self.faces.get(fonte, fonte)
        elif g("fo", "font-family"):
            saida["fonte"] = _sem_aspas(g("fo", "font-family"))
        cor = _cor(g("fo", "color"))
        if cor:
            saida["cor_hex"] = cor
        fundo = g("fo", "background-color")
        if fundo and fundo != "transparent":
            perdas.add("realce ou cor de fundo do texto")
        if g("text", "display") == "none":
            perdas.add("texto oculto")
        if (g("fo", "text-transform") or "none") not in ("none", "") or \
                (g("fo", "font-variant") or "normal") != "normal":
            perdas.add("caixa alta, versalete ou maiúsculas automáticas")
        if (g("fo", "letter-spacing") or "normal") not in ("normal", "0cm", "0pt", "0in"):
            perdas.add("espaçamento entre letras")
        if (g("style", "text-scale") or "100%") != "100%":
            perdas.add("escala das letras")
        if (g("fo", "text-shadow") or "none") != "none" or g("style", "text-outline") == "true":
            perdas.add("sombra ou contorno do texto")
        if (g("style", "text-emphasize") or "none") != "none":
            perdas.add("marca de ênfase")
        return saida, perdas

    def _par_de(self, el) -> tuple[dict, set]:
        saida: dict = {}
        perdas: set = set()
        if el is None:
            return saida, perdas
        g = lambda prefixo, n: el.get(q(prefixo, n))  # noqa: E731
        alin = g("fo", "text-align")
        if alin in _ALINHAMENTO:
            saida["alinhamento"] = _ALINHAMENTO[alin]
        for chave, attr in (("recuo_esquerdo_tw", "margin-left"), ("recuo_direito_tw", "margin-right"),
                            ("espaco_antes_tw", "margin-top"), ("espaco_depois_tw", "margin-bottom")):
            v = _comprimento_tw(g("fo", attr))
            if v is not None and abs(v) <= 31680:
                saida[chave] = max(0, v) if chave.startswith("espaco") else v
        v = _comprimento_tw(g("fo", "text-indent"))
        if v is not None and abs(v) <= 31680:
            saida["recuo_primeira_linha_tw"] = v
        altura = g("fo", "line-height")
        if altura:
            if altura.endswith("%"):
                try:
                    pct = round(float(altura[:-1]))
                    if 10 <= pct <= 1000:
                        saida["espacamento_linha_pct"] = pct
                except ValueError:
                    pass
            elif _comprimento_tw(altura):
                perdas.add("espaçamento de linha fixo")
        if g("style", "line-height-at-least") or g("style", "line-spacing"):
            perdas.add("espaçamento de linha fixo")
        if g("fo", "break-before") == "page":
            saida["quebra_antes"] = True
        if g("style", "master-page-name"):
            saida["quebra_antes"] = True
            perdas.add("estilos de página alternativos (primeira página, por exemplo)")
        for lado in ("border", "border-top", "border-bottom", "border-left", "border-right"):
            valor = g("fo", lado)
            if valor and valor.split()[0:1] != ["none"] and valor != "none":
                perdas.add("bordas de parágrafo")
        fundo = g("fo", "background-color")
        if fundo and fundo != "transparent":
            perdas.add("fundo de parágrafo")
        tabs = el.find(q("style", "tab-stops"))
        if tabs is not None and len(tabs):
            perdas.add("tabulações")
        if (g("style", "writing-mode") or "lr-tb") not in ("lr-tb", "page", "lr"):
            perdas.add("texto da direita para a esquerda")
        return saida, perdas

    def _montar_estilos(self, raiz_estilos) -> None:
        """O catalogo: um `Estilo` por estilo nomeado de paragrafo e de caractere."""
        padrao_car: dict = {}
        padrao_par: dict = {}
        for d in raiz_estilos.iter(q("style", "default-style")):
            fam = _a(d, "style", "family")
            if fam == "paragraph":
                padrao_par, _ = self._par_de(self._props(d, "paragraph-properties"))
                padrao_par.pop("quebra_antes", None)
                car, _ = self._car_de(self._props(d, "text-properties"))
                padrao_car = {**padrao_car, **car}
            elif fam == "text":
                car, _ = self._car_de(self._props(d, "text-properties"))
                padrao_car = {**padrao_car, **car}
        self.padrao_par = padrao_par
        self.estilos.padrao_caractere = {k: v for k, v in padrao_car.items()
                                         if k in ("fonte", "tamanho_meio_pt")}
        elementos = [(chave, e) for chave, e in self.nomeados.items()
                     if chave[0] in ("paragraph", "text")]
        if len(elementos) > self.lim["odt_estilos"]:
            self.coletor.somar("ODT_ELEMENTOS", len(elementos) - self.lim["odt_estilos"])
            elementos = elementos[:self.lim["odt_estilos"]]
        if ("paragraph", "Standard") not in self.nomeados:
            self.estilos.itens["Normal"] = Estilo("Normal", "Normal", padrao=True, rapido=True,
                                                  prioridade=0, proximo="Normal")
            self.ids[("paragraph", "Standard")] = "Normal"
        # Primeiro os ids (os pais e os "proximo" apontam para eles), depois o resto.
        for (fam, nome), e in elementos:
            tipo = "paragrafo" if fam == "paragraph" else "caractere"
            legivel = _decodificar(nome)
            exibido = _a(e, "style", "display-name") or legivel
            if tipo == "paragrafo" and nome == "Standard":
                sid, nome_estilo = "Normal", "Normal"
            else:
                m = _TITULO.match(legivel) if tipo == "paragrafo" else None
                if m and 1 <= int(m.group(1)) <= 9:
                    sid, nome_estilo = f"Heading{m.group(1)}", f"heading {m.group(1)}"
                else:
                    nome_estilo = nome_canonico(exibido)
                    sid = self.estilos.novo_id(exibido)
            if sid in self.estilos.itens:
                sid = self.estilos.novo_id(sid)
            self.ids[(fam, nome)] = sid
            self.estilos.itens[sid] = Estilo(sid, nome_estilo, tipo=tipo)
        for (fam, nome), e in elementos:
            sid = self.ids[(fam, nome)]
            est = self.estilos.itens[sid]
            pai = _a(e, "style", "parent-style-name")
            pai_id = self.ids.get((fam, pai)) if pai else None
            est.baseado_em = pai_id if pai_id != sid else None
            prox = _a(e, "style", "next-style-name")
            est.proximo = self.ids.get((fam, prox)) if prox else None
            if est.tipo == "paragrafo" and est.proximo is None:
                est.proximo = sid
            est.padrao = sid == "Normal" and fam == "paragraph"
            canonico = sid == "Normal" or re.fullmatch(r"Heading[1-9]", sid) is not None or \
                nome in ("Title", "Subtitle")
            est.personalizado = not canonico
            est.rapido = canonico or nome in ("Title", "Subtitle")
            est.prioridade = 0 if sid == "Normal" else 9 if sid.startswith("Heading") else None
            car, _p = self._car_de(self._props(e, "text-properties"))
            est.caractere = {k: v for k, v in car.items() if k in CAMPOS_CARACTERE}
            if est.tipo == "paragrafo":
                par, _p = self._par_de(self._props(e, "paragraph-properties"))
                par.pop("quebra_antes", None)
                est.paragrafo = {k: v for k, v in par.items() if k in CAMPOS_PARAGRAFO}
                if pai_id is None:
                    # Sem pai o ODF herda direto do default-style: o catalogo o leva consigo.
                    est.paragrafo = {**{k: v for k, v in padrao_par.items()
                                        if k in CAMPOS_PARAGRAFO}, **est.paragrafo}
                nivel = _a(e, "style", "default-outline-level")
                if nivel and nivel.isdigit() and 1 <= int(nivel) <= 9:
                    est.nivel = int(nivel) - 1
                elif re.fullmatch(r"Heading[1-9]", sid):
                    est.nivel = int(sid[-1]) - 1
        if "Normal" not in self.estilos.itens:
            self.estilos.itens["Normal"] = Estilo("Normal", "Normal", padrao=True, rapido=True,
                                                  prioridade=0, proximo="Normal",
                                                  paragrafo=dict(padrao_par))

    def _perdas_do_estilo(self, fam: str, nome: str) -> set:
        """O que o estilo (e os pais dele) tem e o modelo nao representa; lido uma vez."""
        chave = (fam, nome)
        if chave in self.perdas_cache:
            return self.perdas_cache[chave]
        self.perdas_cache[chave] = set()
        automatico = self.auto.get(chave)
        e = automatico if automatico is not None else self.nomeados.get(chave)
        saida: set = set()
        vistos = 0
        while e is not None and vistos < 16:
            vistos += 1
            _c, perdas = self._car_de(self._props(e, "text-properties"))
            saida |= perdas
            if fam == "paragraph":
                par, perdas = self._par_de(self._props(e, "paragraph-properties"))
                saida |= perdas
                if par.get("quebra_antes") and e is not automatico:
                    saida.add("quebra de página definida no estilo")
            pai = _a(e, "style", "parent-style-name")
            e = self.nomeados.get((fam, pai)) if pai else None
        self.perdas_cache[chave] = saida
        return saida

    def _registrar_perdas(self, fam: str, nome: str | None) -> None:
        if not nome:
            return
        for rotulo in self._perdas_do_estilo(fam, nome):
            self.coletor.tipo("ODT_FORMATACAO", rotulo)

    def _estilo_de(self, fam: str, nome: str | None) -> tuple[str | None, dict, dict]:
        """(estilo do catalogo, formatacao direta de paragrafo, de caractere) do estilo citado.

        Estilo automatico: a formatacao direta e' a dele, o estilo e' o pai. Nomeado: so' o estilo."""
        if not nome:
            return None, {}, {}
        self._registrar_perdas(fam, nome)
        auto = self.auto.get((fam, nome))
        if auto is not None:
            pai = _a(auto, "style", "parent-style-name")
            sid = self.ids.get((fam, pai)) if pai else None
            car, _p = self._car_de(self._props(auto, "text-properties"))
            par: dict = {}
            if fam == "paragraph":
                par, _p = self._par_de(self._props(auto, "paragraph-properties"))
            return self._tirar_padrao(sid, fam), par, car
        return self._tirar_padrao(self.ids.get((fam, nome)), fam), {}, {}

    @staticmethod
    def _tirar_padrao(sid: str | None, fam: str) -> str | None:
        return None if (sid == "Normal" and fam == "paragraph") else sid

    # -- texto em linha ----------------------------------------------------------------------
    def _texto(self, s: str, est: _Estado) -> str:
        s = re.sub(r"[ \t\r\n]+", " ", s)
        if est.espaco and s.startswith(" "):
            s = s[1:]
        if s:
            est.espaco = s.endswith(" ")
        return s

    def _run(self, runs: list, texto: str, fmt: dict) -> None:
        if not texto:
            return
        runs.append(Run(texto=texto, estilo=fmt.get("estilo"), link=fmt.get("link"),
                        **{k: fmt[k] for k in CAMPOS_CARACTERE if k in fmt}))

    def _inline(self, el, runs: list, fmt: dict, est: _Estado, prof: int) -> None:
        if prof > self.lim["odt_profundidade_inline"]:
            # Aninhado fundo demais (arquivo hostil): so' o texto, sem recursao.
            self.coletor.somar("ODT_ELEMENTOS")
            self._run(runs, self._texto("".join(el.itertext()), est), fmt)
            return
        if el.text:
            self._run(runs, self._texto(el.text, est), fmt)
        for f in el:
            self._filho_inline(f, runs, fmt, est, prof)
            if f.tail:
                self._run(runs, self._texto(f.tail, est), fmt)

    def _formato_do_estilo(self, f, fmt: dict) -> dict:
        nome = _a(f, "text", "style-name")
        sid, _par, car = self._estilo_de("text", nome)
        novo = dict(fmt)
        if sid is not None:
            novo["estilo"] = sid
        novo.update(car)
        return novo

    def _filho_inline(self, f, runs: list, fmt: dict, est: _Estado, prof: int) -> None:
        ns, loc = _local(f)
        if loc is None:
            return
        if ns == TEXT:
            if loc == "span":
                self._inline(f, runs, self._formato_do_estilo(f, fmt), est, prof + 1)
            elif loc == "a":
                link = self._link(f)
                novo = self._formato_do_estilo(f, fmt)
                if link is not None:
                    novo["link"] = link
                self._inline(f, runs, novo, est, prof + 1)
            elif loc == "s":
                try:
                    n = int(_a(f, "text", "c") or "1")
                except ValueError:
                    n = 1
                self._run(runs, " " * max(0, min(n, 10000)), fmt)
                est.espaco = False
            elif loc == "tab":
                self._run(runs, "\t", fmt)
                est.espaco = True
            elif loc == "line-break":
                self._run(runs, "\n", fmt)
                est.espaco = True
            elif loc in ("bookmark", "bookmark-start", "bookmark-end"):
                self._marcador(f, loc, runs)
            elif loc == "note":
                self._nota(f, runs, fmt)
            elif loc in ("page-number", "page-count"):
                texto = "".join(f.itertext()).strip() or "1"
                runs.append(Run(texto=texto[:20], campo="PAGE" if loc == "page-number" else "NUMPAGES",
                                estilo=fmt.get("estilo")))
                est.espaco = False
            elif loc in _CAMPOS:
                self.coletor.somar("ODT_CAMPOS")
                self._run(runs, self._texto("".join(f.itertext()), est), fmt)
            elif loc in _MARCAS_SEM_TEXTO:
                return
            elif loc in ("meta", "meta-field", "ruby-base"):
                self._inline(f, runs, fmt, est, prof + 1)
            elif loc == "ruby":
                for g in f:
                    if _local(g) == (TEXT, "ruby-base"):
                        self._inline(g, runs, fmt, est, prof + 1)
                    elif _local(g) == (TEXT, "ruby-text"):
                        self.coletor.tipo("ODT_FORMATACAO", "anotação de texto (ruby)")
            elif loc in ("p", "h", "list"):
                self.coletor.somar("ODT_ELEMENTOS")
            else:
                self.coletor.somar("ODT_ELEMENTOS")
                self._inline(f, runs, fmt, est, prof + 1)
        elif ns == DRAW:
            self._desenho(f, runs, fmt, est)
        elif ns == OFFICE:
            if loc == "annotation":
                self.coletor.somar("ODT_COMENTARIOS")
            elif loc == "annotation-end":
                return
            else:
                self.coletor.somar("ODT_ELEMENTOS")
        else:
            self.coletor.somar("ODT_ELEMENTOS")

    def _link(self, f) -> Link | None:
        href = f.get(q("xlink", "href"))
        if not href:
            return None
        tamanho = self.lim["link_tamanho"]
        if (len(href) > tamanho or any(ord(c) < 32 for c in href)
                or self.total_links >= self.lim["hiperlinks"]):
            self.coletor.somar("HIPERLINK")
            return None
        self.total_links += 1
        dica = _a(f, "office", "title")
        if href.startswith("#"):
            return Link(ancora=href[1:] or None, dica=dica or None) if len(href) > 1 else None
        return Link(url=href, dica=dica or None)

    def _marcador(self, f, loc: str, runs: list) -> None:
        nome = _a(f, "text", "name")
        if not nome or len(nome) > 255 or any(ord(c) < 32 for c in nome):
            return
        if loc in ("bookmark", "bookmark-start"):
            if nome in self.marcadores or len(self.marcadores) >= self.lim["marcadores"]:
                self.coletor.somar("MARCADOR")
                return
            self.marcadores.add(nome)
            runs.append(Run(marca=Marcador("inicio", nome)))
        if loc in ("bookmark", "bookmark-end"):
            runs.append(Run(marca=Marcador("fim", nome)))

    # -- imagens e desenhos ------------------------------------------------------------------
    def _imagem(self, quadro, im) -> Imagem | None:
        dados = None
        href = im.get(q("xlink", "href")) or ""
        bin_el = im.find(q("office", "binary-data"))
        if bin_el is not None and bin_el.text:
            texto = re.sub(r"\s+", "", bin_el.text)
            if len(texto) > self.lim["odt_binario_bytes"]:
                return None
            try:
                dados = base64.b64decode(texto, validate=True)
            except (binascii.Error, ValueError):
                return None
        elif href:
            nome = posixpath.normpath(href[2:] if href.startswith("./") else href)
            if (href.startswith(("/", "#")) or "\\" in href or ":" in href.split("/")[0]
                    or nome.startswith("..") or nome not in self.pac.nomes or nome.endswith("/")):
                return None  # externa (http, file, ../): nunca lida
            if nome not in self.midias:
                try:
                    self.midias[nome] = self.pac.ler(nome)
                except ErroDocx:
                    self.midias[nome] = None
            dados = self.midias[nome]
        if not dados:
            return None
        formato = mod_imagem.formato_de(dados)
        dims = mod_imagem.dimensoes(dados, formato) if formato else None
        if formato is None or dims is None or dims[0] <= 0 or dims[1] <= 0:
            return None
        if not mod_imagem.decodificavel(*dims):
            self.coletor.somar("IMAGEM_GRANDE")
        cx = _comprimento_emu(_a(quadro, "svg", "width"))
        cy = _comprimento_emu(_a(quadro, "svg", "height"))
        if cx is None and cy is None:
            cx, cy = dims[0] * EMU_POR_PX, dims[1] * EMU_POR_PX
        elif cx is None:
            cx = max(1, round(cy * dims[0] / dims[1]))
        elif cy is None:
            cy = max(1, round(cx * dims[1] / dims[0]))
        cx, cy = min(cx, _EMU_MAXIMO), min(cy, _EMU_MAXIMO)
        descricao = ""
        for rotulo in ("desc", "title"):
            d = quadro.find(q("svg", rotulo))
            if d is not None and d.text:
                descricao = d.text.strip()[:2000]
                break
        return Imagem(dados=dados, formato=formato, largura_emu=cx, altura_emu=cy,
                      descricao=descricao)

    def _desenho(self, f, runs: list, fmt: dict, est: _Estado) -> None:
        _ns, loc = _local(f)
        if loc != "frame":
            self.coletor.somar("ODT_FORMAS")
            return
        filhos = [_local(g)[1] for g in f if _local(g)[0] == DRAW]
        if "image" in filhos:
            im = f.find(q("draw", "image"))
            imagem = self._imagem(f, im)
            if imagem is None:
                self.coletor.somar("ODT_IMAGEM")
                return
            if (_a(f, "text", "anchor-type") or "as-char") != "as-char":
                self.coletor.somar("ODT_IMAGEM_ANCORADA")
            runs.append(run_de_imagem(imagem))
            est.espaco = False
        elif "text-box" in filhos:
            self.coletor.somar("ODT_CAIXAS")
        else:
            self.coletor.somar("ODT_FORMAS")

    # -- notas -------------------------------------------------------------------------------
    def _nota(self, f, runs: list, fmt: dict) -> None:
        classe = _a(f, "text", "note-class")
        tipo = "fim" if classe == "endnote" else "rodape"
        if self.em_nota or self.em_faixa or len(self.notas[tipo]) >= self.lim["notas"]:
            self.coletor.somar("ODT_NOTAS")
            return
        corpo = f.find(q("text", "note-body"))
        if corpo is None:
            return
        ident = len(self.notas[tipo]) + 1
        self.em_nota = True
        try:
            blocos: list = []
            self._blocos(corpo, blocos)
        finally:
            self.em_nota = False
        primeiro = next((b for b in blocos if isinstance(b, Paragrafo)), None)
        if primeiro is None:
            primeiro = Paragrafo()
            blocos.insert(0, primeiro)
        primeiro.runs.insert(0, Run(marca=MarcaNota(tipo, 0, propria=True)))
        self.notas[tipo].append(mod_notas.Nota(tipo, ident, tuple(blocos)))
        runs.append(Run(marca=MarcaNota(tipo, ident)))

    # -- paragrafos --------------------------------------------------------------------------
    def _paragrafos(self, el, lista: int | None = None, nivel_lista: int = 0) -> list[Paragrafo]:
        nome = _a(el, "text", "style-name")
        sid, direto, car = self._estilo_de("paragraph", nome)
        runs: list = []
        self._inline(el, runs, dict(car), _Estado(), 0)
        p = Paragrafo(runs=runs, estilo=sid, **{k: v for k, v in direto.items()
                                                if k in CAMPOS_PARAGRAFO or k == "quebra_antes"})
        if _local(el)[1] == "h":
            try:
                nivel = int(_a(el, "text", "outline-level") or "1")
            except ValueError:
                nivel = 1
            nivel = min(max(nivel, 1), 9)
            efetivo = self.estilos.resolver_paragrafo(sid or self.estilos.id_padrao())[0].get("nivel")
            if efetivo != nivel - 1:
                p.nivel = nivel - 1
        if lista is not None:
            p.lista, p.lista_nivel = lista, min(nivel_lista, NIVEIS - 1)
        return [p]

    # -- listas ------------------------------------------------------------------------------
    def _nivel_de_lista(self, el, k: int) -> Nivel:
        """O `text:list-level-style-*` do nivel k (0 a 8) como `Nivel` do modelo."""
        _ns, loc = _local(el)
        nivel = k + 1
        props = el.find(q("style", "list-level-properties"))
        esq = indent = None
        sufixo = "tab"
        if props is not None:
            alinha = props.find(q("style", "list-level-label-alignment"))
            if alinha is not None:
                esq = _comprimento_tw(_a(alinha, "fo", "margin-left"))
                indent = _comprimento_tw(_a(alinha, "fo", "text-indent"))
                sufixo = {"listtab": "tab", "space": "space", "nothing": "nothing"}.get(
                    _a(alinha, "text", "label-followed-by") or "listtab", "tab")
            else:
                antes = _comprimento_tw(_a(props, "text", "space-before")) or 0
                largura = _comprimento_tw(_a(props, "text", "min-label-width")) or 0
                esq, indent = antes + largura, -largura
        esq = esq if esq is not None and abs(esq) <= 31680 else 720 * nivel
        indent = indent if indent is not None and abs(indent) <= 31680 else -360
        if loc == "list-level-style-number":
            fmt_odf = _a(el, "style", "num-format") or ""
            formato = _FORMATOS_NUMERO.get(fmt_odf)
            if formato is None:
                formato = "none" if fmt_odf == "" else "decimal"
                if fmt_odf != "":
                    self.coletor.somar("ODT_LISTA")
            try:
                exibidos = int(_a(el, "text", "display-levels") or "1")
            except ValueError:
                exibidos = 1
            exibidos = min(max(exibidos, 1), nivel)
            prefixo = _a(el, "style", "num-prefix") or ""
            sufixo_txt = _a(el, "style", "num-suffix") or ""
            fichas = ".".join(f"%{j}" for j in range(nivel - exibidos + 1, nivel + 1))
            texto = prefixo + (fichas if formato != "none" else "") + sufixo_txt
            try:
                inicio = int(_a(el, "text", "start-value") or "1")
            except ValueError:
                inicio = 1
            return Nivel(ilvl=k, inicio=min(max(inicio, 0), 32767), formato=formato,
                         texto=texto[:250], sufixo=sufixo, recuo_esquerdo_tw=esq,
                         recuo_primeira_linha_tw=indent)
        simbolo = (_a(el, "text", "bullet-char") or "•")[:1]
        return Nivel(ilvl=k, inicio=1, formato="bullet", texto=simbolo, sufixo=sufixo,
                     recuo_esquerdo_tw=esq, recuo_primeira_linha_tw=indent)

    def _abstrata_da_lista(self, nome: str) -> int | None:
        if nome in self.abstratas:
            return self.abstratas[nome]
        el = self.listas_el.get(nome)
        if el is None or len(self.numeracao.abstratas) >= self.lim["listas_abstratas"]:
            return None
        definidos: dict[int, etree._Element] = {}
        for f in el:
            _ns, loc = _local(f)
            if loc in ("list-level-style-number", "list-level-style-bullet", "list-level-style-image"):
                try:
                    k = int(_a(f, "text", "level") or "0") - 1
                except ValueError:
                    continue
                if 0 <= k < NIVEIS:
                    definidos[k] = f
        niveis = []
        for k in range(NIVEIS):
            if k in definidos:
                niveis.append(self._nivel_de_lista(definidos[k], k))
            else:
                niveis.append(Nivel(ilvl=k, inicio=1, formato="decimal", texto=f"%{k + 1}.",
                                    recuo_esquerdo_tw=720 * (k + 1), recuo_primeira_linha_tw=-360))
        abstrata = self.numeracao.adicionar_abstrata(tuple(niveis))
        self.abstratas[nome] = abstrata.id
        return abstrata.id

    def _instancia_da_lista(self, el, nome: str) -> int | None:
        """O numId de um `text:list` de nivel mais alto: continua a lista de mesmo estilo, ou
        reinicia (instancia nova com o inicio de cada nivel)."""
        abstrata = self._abstrata_da_lista(nome)
        if abstrata is None:
            return None
        continua = _a(el, "text", "continue-numbering") == "true" or bool(
            _a(el, "text", "continue-list"))
        anterior = self.instancias.get(nome)
        if anterior is not None and continua:
            return anterior
        if len(self.numeracao.instancias) >= self.lim["listas_instancias"]:
            return None
        if anterior is None and abstrata not in self.abstratas_usadas:
            inst = self.numeracao.instancia_simples(abstrata)
        else:
            niveis = self.numeracao.abstratas[abstrata].niveis
            inst = self.numeracao.adicionar_instancia(
                abstrata, tuple(Sobrescrita(ilvl=n.ilvl, inicio=n.inicio) for n in niveis))
        self.abstratas_usadas.add(abstrata)
        self.instancias[nome] = inst.id
        return inst.id

    def _lista(self, el, saida: list, nivel: int, num: int | None, atual: str | None = None) -> None:
        if self.prof_blocos > self.lim["odt_profundidade_blocos"]:
            self.coletor.somar("ODT_ELEMENTOS")
            return
        nome = _a(el, "text", "style-name")
        if nome and (nivel == 0 or nome != atual):
            num = self._instancia_da_lista(el, nome)
            atual = nome
        self.prof_blocos += 1
        try:
            for item in el:
                ns, loc = _local(item)
                if ns != TEXT or loc not in ("list-item", "list-header"):
                    self.coletor.somar("ODT_ELEMENTOS")
                    continue
                for f in item:
                    ns2, loc2 = _local(f)
                    if ns2 == TEXT and loc2 in ("p", "h"):
                        saida.extend(self._paragrafos(
                            f, num if loc == "list-item" else None, nivel))
                    elif ns2 == TEXT and loc2 == "list":
                        self._lista(f, saida, nivel + 1, num, atual)
                    else:
                        self._bloco(f, saida)
        finally:
            self.prof_blocos -= 1

    # -- blocos ------------------------------------------------------------------------------
    def _blocos(self, el, saida: list) -> None:
        if self.prof_blocos > self.lim["odt_profundidade_blocos"]:
            self.coletor.somar("ODT_ELEMENTOS")
            return
        self.prof_blocos += 1
        try:
            for f in el:
                self._bloco(f, saida)
        finally:
            self.prof_blocos -= 1

    def _bloco(self, f, saida: list) -> None:
        ns, loc = _local(f)
        if loc is None:
            return
        if ns == TEXT:
            if loc in ("p", "h"):
                saida.extend(self._paragrafos(f))
            elif loc == "list":
                self._lista(f, saida, 0, None)
            elif loc in _CONTEINERES_DE_BLOCO:
                self._blocos(f, saida)
            elif loc in _INDICES:
                self.coletor.somar("ODT_INDICE")
                self._blocos(f, saida)
            elif loc == "tracked-changes":
                n = sum(1 for g in f if _local(g)[1] == "changed-region")
                if n:
                    self.coletor.somar("ODT_REVISOES", n)
            elif loc in _MARCAS_SEM_TEXTO or loc in ("index-title-template", "index-source"):
                return
            else:
                self.coletor.somar("ODT_ELEMENTOS")
        elif ns == TABLE:
            if loc == "table":
                self._tabela(f, saida)
            elif loc in ("tracked-changes", "content-validations", "calculation-settings",
                         "named-expressions"):
                return
            else:
                self.coletor.somar("ODT_ELEMENTOS")
        elif ns == DRAW:
            runs: list = []
            self._desenho(f, runs, {}, _Estado())
            if runs:
                saida.append(Paragrafo(runs=runs))
        elif ns == OFFICE:
            if loc == "forms" and len(f) == 0:
                return
            if loc == "annotation":
                self.coletor.somar("ODT_COMENTARIOS")
            elif loc in ("forms", "scripts", "event-listeners", "font-face-decls"):
                if loc == "forms":
                    self.coletor.somar("ODT_FORMAS")
            else:
                self.coletor.somar("ODT_ELEMENTOS")
        else:
            self.coletor.somar("ODT_ELEMENTOS")

    # -- tabelas -----------------------------------------------------------------------------
    @staticmethod
    def _repetido(el, nome: str, maximo: int) -> int:
        try:
            n = int(_a(el, "table", nome) or "1")
        except ValueError:
            n = 1
        return min(max(n, 1), maximo + 1)

    def _linhas_e_colunas(self, el, cab: bool, linhas: list, colunas: list) -> None:
        lim = self.lim
        for f in el:
            ns, loc = _local(f)
            if ns != TABLE:
                continue
            if loc == "table-column":
                n = self._repetido(f, "number-columns-repeated", lim["tabela_colunas"])
                _fam, estilo = "table-column", _a(f, "table", "style-name")
                largura = None
                e = self._achar(_fam, estilo)
                if e is not None:
                    p = self._props(e, "table-column-properties")
                    largura = _comprimento_tw(_a(p, "style", "column-width")) if p is not None else None
                for _ in range(n):
                    colunas.append(largura)
                    if len(colunas) > lim["tabela_colunas"]:
                        raise _Grande
            elif loc in ("table-columns", "table-header-columns", "table-column-group"):
                self._linhas_e_colunas(f, cab, linhas, colunas)
            elif loc == "table-header-rows":
                self._linhas_e_colunas(f, True, linhas, colunas)
            elif loc in ("table-rows", "table-row-group"):
                self._linhas_e_colunas(f, cab, linhas, colunas)
            elif loc == "table-row":
                n = self._repetido(f, "number-rows-repeated", lim["tabela_linhas"])
                for _ in range(n):
                    linhas.append((f, cab))
                    if len(linhas) > lim["tabela_linhas"]:
                        raise _Grande

    def _borda(self, valor: str | None) -> Borda | None:
        if not valor:
            return None
        partes = valor.split()
        if not partes:
            return None
        if partes[0] == "none":
            return Borda(estilo="nenhuma")
        largura, estilo, cor = None, "solid", None
        for token in partes:
            tw = _comprimento_tw(token)
            if tw is not None:
                largura = tw
            elif token in _ESTILO_BORDA:
                estilo = token
            elif _cor(token):
                cor = _cor(token)
        oitavos = 4 if largura is None else min(max(round(largura / 20 * 8), 2), 96)
        return Borda(estilo=_ESTILO_BORDA.get(estilo, "simples"), oitavos_pt=oitavos,
                     cor_hex=None if cor == "000000" else cor)

    def _estilo_da_celula(self, nome: str | None):
        return self._props(self._achar("table-cell", nome), "table-cell-properties")

    def _tabela(self, el, saida: list) -> None:
        lim = self.lim
        if self.nivel_tabela >= lim["tabela_profundidade"]:
            self._achatar(el, saida)
            return
        try:
            tabela = self._montar_tabela(el)
        except _Grande:
            self._achatar(el, saida)
            return
        saida.append(tabela)

    def _achatar(self, el, saida: list) -> None:
        self.coletor.somar("TABELA")
        for celula in el.iter(q("table", "table-cell")):
            # So' as celulas deste nivel: a de uma tabela aninhada sera' achatada na sua vez.
            self.prof_blocos += 1
            try:
                for f in celula:
                    ns, loc = _local(f)
                    if ns == TEXT and loc in ("p", "h"):
                        saida.extend(self._paragrafos(f))
                    elif ns == TEXT and loc == "list":
                        self._lista(f, saida, 0, None)
            finally:
                self.prof_blocos -= 1

    def _montar_tabela(self, el) -> Tabela:
        lim = self.lim
        colunas: list = []
        linhas_el: list = []
        self._linhas_e_colunas(el, False, linhas_el, colunas)
        if not linhas_el:
            raise _Grande
        total_celulas = 0
        linhas: list[Linha] = []
        vert: dict[int, list] = {}  # coluna da grade -> [linhas que faltam, span]
        largura_grade = len(colunas)
        bordas_de_celula: list = []
        margens = None
        self.nivel_tabela += 1
        try:
            for tr, cab in linhas_el:
                linha = Linha(cabecalho=cab)
                auto = self._achar("table-row", _a(tr, "table", "style-name"))
                pr = self._props(auto, "table-row-properties")
                if pr is not None:
                    fixa = _comprimento_tw(_a(pr, "style", "row-height"))
                    minima = _comprimento_tw(_a(pr, "style", "min-row-height"))
                    otima = _a(pr, "style", "use-optimal-row-height") == "true"
                    if minima and 0 < minima <= 100000:
                        linha.altura_tw = minima
                    elif fixa and 0 < fixa <= 100000 and not otima:
                        linha.altura_tw, linha.altura_exata = fixa, True
                col = 0
                saltar = 0  # celulas cobertas que ja' estao dentro do span da celula anterior
                for c in tr:
                    ns, loc = _local(c)
                    if ns != TABLE or loc not in ("table-cell", "covered-table-cell"):
                        continue
                    repete = self._repetido(c, "number-columns-repeated", lim["tabela_colunas"])
                    try:
                        span = int(_a(c, "table", "number-columns-spanned") or "1")
                        linhas_span = int(_a(c, "table", "number-rows-spanned") or "1")
                    except ValueError:
                        span = linhas_span = 1
                    span = min(max(span, 1), lim["tabela_colunas"])
                    linhas_span = min(max(linhas_span, 1), lim["tabela_linhas"])
                    for _ in range(repete):
                        total_celulas += 1
                        if total_celulas > lim["tabela_celulas"] or col > lim["tabela_colunas"]:
                            raise _Grande
                        if loc == "covered-table-cell":
                            pendente = vert.get(col)
                            if saltar > 0:
                                saltar -= 1
                            elif pendente and pendente[0] > 0:
                                pendente[0] -= 1
                                linha.celulas.append(Celula(colunas=pendente[1],
                                                            mescla_vertical="continua",
                                                            blocos=[Paragrafo()]))
                                col += pendente[1]
                                saltar = pendente[1] - 1
                            else:
                                # Coberta sem dono (arquivo estranho): celula vazia mantem a grade.
                                linha.celulas.append(Celula(blocos=[Paragrafo()]))
                                col += 1
                            continue
                        saltar = span - 1
                        celula = self._celula(c, span)
                        if linhas_span > 1:
                            celula.mescla_vertical = "inicio"
                            vert[col] = [linhas_span - 1, span]
                        else:
                            vert.pop(col, None)
                        propriedades = self._estilo_da_celula(_a(c, "table", "style-name"))
                        bordas_de_celula.append(self._bordas_da_celula(celula, propriedades))
                        if margens is None and propriedades is not None:
                            margens = self._margens(propriedades)
                        linha.celulas.append(celula)
                        col += span
                largura_grade = max(largura_grade, col)
                linhas.append(linha)
        finally:
            self.nivel_tabela -= 1
        # As celulas cobertas pela mescla horizontal nao viram celula do modelo: a coluna conta
        # so' o span. Mas o modelo exige a soma dos spans igual a' grade em todas as linhas.
        for linha in linhas:
            falta = largura_grade - sum(max(1, c.colunas) for c in linha.celulas)
            if falta > 0:
                linha.celulas.extend(Celula(blocos=[Paragrafo()]) for _ in range(falta))
        larguras = [w for w in colunas[:largura_grade]]
        conhecidas = [w for w in larguras if w]
        corpo = 9000
        medio = (sum(conhecidas) // len(conhecidas)) if conhecidas else max(
            720, corpo // max(1, largura_grade))
        larguras = [(w if w else medio) for w in larguras] + [medio] * (largura_grade - len(larguras))
        tabela = Tabela(linhas=linhas, colunas_tw=larguras)
        self._propriedades_da_tabela(el, tabela, bordas_de_celula, margens)
        return tabela

    def _margens(self, p) -> tuple | None:
        todos = _comprimento_tw(_a(p, "fo", "padding"))
        lados = [_comprimento_tw(_a(p, "fo", f"padding-{n}")) for n in ("top", "left", "bottom", "right")]
        if todos is None and all(v is None for v in lados):
            return None
        return tuple(max(0, v if v is not None else (todos or 0)) for v in lados)

    def _bordas_da_celula(self, celula: Celula, p) -> tuple | None:
        """Aplica as propriedades da celula (fundo, alinhamento vertical) e devolve as quatro
        bordas (sup, inf, esq, dir) lidas dela, ou None."""
        if p is None:
            return None
        fundo = _a(p, "fo", "background-color")
        if fundo and fundo != "transparent" and _cor(fundo):
            celula.sombreamento_hex = _cor(fundo)
        valign = _a(p, "style", "vertical-align")
        if valign in _VALIGN:
            celula.alinhamento_vertical = _VALIGN[valign]
        todos = _a(p, "fo", "border")
        lados = []
        for lado in ("top", "bottom", "left", "right"):
            lados.append(self._borda(_a(p, "fo", f"border-{lado}") or todos))
        if all(b is None for b in lados):
            return None
        return tuple(lados)

    def _propriedades_da_tabela(self, el, tabela: Tabela, bordas_de_celula: list, margens) -> None:
        nome = _a(el, "table", "style-name") or ""
        e = self._achar("table", nome)
        p = self._props(e, "table-properties")
        if p is not None:
            largura = _comprimento_tw(_a(p, "style", "width"))
            rel = _a(p, "style", "rel-width")
            if rel and rel.endswith("%"):
                try:
                    tabela.largura = ("pct", round(float(rel[:-1]) * 50))
                except ValueError:
                    pass
            elif largura and largura > 0:
                tabela.largura = ("dxa", largura)
            alinha = _a(p, "table", "align")
            tabela.alinhamento = {"center": "centro", "right": "direita", "left": "esquerda"}.get(alinha or "")
            recuo = _comprimento_tw(_a(p, "fo", "margin-left"))
            if recuo:
                tabela.recuo_tw = recuo
            fundo = _a(p, "fo", "background-color")
            if fundo and fundo != "transparent":
                self.coletor.tipo("ODT_FORMATACAO", "fundo da tabela")
        if margens is not None:
            tabela.margens_celula_tw = margens
        # Bordas: se toda celula traz as mesmas quatro, e' da tabela; senao, de cada celula. Sem
        # nenhuma, a tabela fica sem bordas (o modelo poria a grade padrao no lugar do None).
        lidas = [b for b in bordas_de_celula if b is not None]
        sem = Borda(estilo="nenhuma")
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
                if celula.mescla_vertical == "continua":
                    continue
                if i < len(bordas_de_celula) and bordas_de_celula[i] is not None:
                    sup, inf, esq, dir_ = bordas_de_celula[i]
                    celula.bordas = BordasCelula(sup=sup, inf=inf, esq=esq, dir=dir_)
                i += 1

    def _celula(self, c, span: int) -> Celula:
        celula = Celula(colunas=span)
        blocos: list = []
        self._blocos(c, blocos)
        celula.blocos = blocos
        return celula

    # -- pagina, cabecalho e rodape ----------------------------------------------------------------
    def _pagina(self, raiz_estilos) -> tuple[Pagina, dict, dict]:
        """O papel e as margens da pagina mestra (a "Standard", ou a primeira) e os cabecalhos e
        rodapes dela: padrao, primeira pagina (`style:header-first`) e paginas pares
        (`style:header-left`). A margem de cima do ODF e' a distancia do cabecalho; a do modelo e' a
        do corpo, entao o cabecalho (altura minima e espaco) soma na margem."""
        mestres = raiz_estilos.find(q("office", "master-styles"))
        mestre = None
        for m in (mestres if mestres is not None else []):
            if _local(m) == (STYLE, "master-page") and (
                    mestre is None or _a(m, "style", "name") == "Standard"):
                mestre = m
        if mestre is None:
            return Pagina(), {}, {}
        nome = _a(mestre, "style", "page-layout-name")
        layout = None
        auto = raiz_estilos.find(q("office", "automatic-styles"))
        for e in (auto if auto is not None else []):
            if _local(e) == (STYLE, "page-layout") and _a(e, "style", "name") == nome:
                layout = e
        faixas = {lado: {"padrao": mestre.find(q("style", lado)),
                         "par": mestre.find(q("style", f"{lado}-left")),
                         "primeira": mestre.find(q("style", f"{lado}-first"))}
                  for lado in ("header", "footer")}
        pagina = Pagina()
        p = self._props(layout, "page-layout-properties")
        if p is not None:
            padrao = Pagina()

            def medida(n: str, valor: int) -> int:
                v = _comprimento_tw(_a(p, "fo", n))
                return valor if v is None else v

            todas = _comprimento_tw(_a(p, "fo", "margin"))

            def margem(n: str) -> int:
                v = _comprimento_tw(_a(p, "fo", f"margin-{n}"))
                return v if v is not None else (todas if todas is not None else 1440)

            largura = medida("page-width", padrao.largura_tw)
            altura = medida("page-height", padrao.altura_tw)
            sup, inf, esq, dir_ = margem("top"), margem("bottom"), margem("left"), margem("right")
            cab_tw, rod_tw = sup, inf

            def somar(lado: str, estilo: str, atributo: str) -> int:
                if all(v is None for v in faixas[lado].values()) or layout is None:
                    return 0
                hp = self._props(layout.find(q("style", estilo)), "header-footer-properties")
                if hp is None:
                    return 0
                return max(0, (_comprimento_tw(_a(hp, "fo", "min-height")) or 0)
                           + (_comprimento_tw(_a(hp, "fo", atributo)) or 0))

            sup += somar("header", "header-style", "margin-bottom")
            inf += somar("footer", "footer-style", "margin-top")
            candidata = Pagina(
                largura_tw=largura, altura_tw=altura, margem_sup_tw=sup, margem_inf_tw=inf,
                margem_esq_tw=esq, margem_dir_tw=dir_, cabecalho_tw=min(max(cab_tw, 0), 20000),
                rodape_tw=min(max(rod_tw, 0), 20000),
                paisagem=_a(p, "style", "print-orientation") == "landscape" or largura > altura,
                primeira_diferente=any(faixas[l]["primeira"] is not None for l in faixas),
                pares_impares=any(faixas[l]["par"] is not None for l in faixas))
            if candidata.valida():
                pagina = candidata
            else:
                self.coletor.somar("ODT_PAPEL")
        cabecalhos: dict = {}
        rodapes: dict = {}
        self.auto = self.auto_estilos
        self.em_faixa = True
        try:
            for lado, destino in (("header", cabecalhos), ("footer", rodapes)):
                for tipo, f in faixas[lado].items():
                    if f is None:
                        continue
                    blocos: list = []
                    self._blocos(f, blocos)
                    if blocos:
                        destino[tipo] = blocos
        finally:
            self.em_faixa = False
            self.auto = self.auto_conteudo
        return pagina, cabecalhos, rodapes


def _meta(raiz) -> dict:
    saida = {"titulo": "", "autor": "", "criado_em": None, "modificado_em": None}
    if raiz is None:
        return saida
    meta = raiz.find(q("office", "meta"))
    if meta is None:
        return saida
    for f in meta:
        ns, loc = _local(f)
        texto = (f.text or "").strip()
        if loc == "title":
            saida["titulo"] = texto[:1000]
        elif loc in ("creator", "initial-creator") and (not saida["autor"] or loc == "creator"):
            saida["autor"] = texto[:500]
        elif loc == "creation-date" and _DATA.match(texto):
            saida["criado_em"] = texto[:19] + "Z"
        elif loc == "date" and _DATA.match(texto):
            saida["modificado_em"] = texto[:19] + "Z"
    return saida


def _ler(dados: bytes, lim: dict) -> tuple[Documento, list]:
    pac = _abrir_pacote(dados, lim)
    with pac.z:
        if "mimetype" in pac.nomes:
            tipo = pac.ler("mimetype")[:200].decode("ascii", "replace").strip()
            if tipo in MIMETYPES_OUTROS:
                raise ErroOdt("ODT_OUTRO_TIPO")
            if tipo not in MIMETYPES_ACEITOS:
                raise ErroOdt("ODT_ESTRUTURA")
        if "content.xml" not in pac.nomes:
            raise ErroOdt("ODT_SEM_CONTEUDO")
        leitor = _Leitor(pac, lim)
        coletor = leitor.coletor
        if "META-INF/manifest.xml" in pac.nomes:
            try:
                manifesto = leitor._xml("META-INF/manifest.xml")
            except ErroDocx:
                manifesto = None
            if manifesto is not None and any(
                    _local(e)[1] == "encryption-data" for e in manifesto.iter()):
                raise ErroOdt("ODT_CRIPTOGRAFADO")
        conteudo = leitor._xml("content.xml")
        estilos = leitor._xml("styles.xml") if "styles.xml" in pac.nomes else None
        meta = leitor._xml("meta.xml") if "meta.xml" in pac.nomes else None
        if _local(conteudo) != (OFFICE, "document-content"):
            raise ErroOdt("ODT_ESTRUTURA")
        corpo = conteudo.find(q("office", "body"))
        texto = corpo.find(q("office", "text")) if corpo is not None else None
        if texto is None:
            raise ErroOdt("ODT_ESTRUTURA")
        if estilos is None:
            estilos = etree.Element(q("office", "document-styles"))
        # Macros e scripts: nunca executados nem copiados.
        scripts = conteudo.find(q("office", "scripts"))
        if any(n.startswith(("Basic/", "Scripts/")) for n in pac.nomes) or (
                scripts is not None and any(_local(s)[1] == "script" for s in scripts)):
            coletor.somar("ODT_MACROS")
        leitor._indexar(estilos, conteudo)
        leitor._montar_estilos(estilos)
        paras: list[Bloco] = []
        leitor._blocos(texto, paras)
        pagina, cabecalhos, rodapes = leitor._pagina(estilos)
        meta_d = _meta(meta)
    notas = None
    if leitor.notas["rodape"] or leitor.notas["fim"]:
        notas = mod_notas.Notas(itens={t: list(leitor.notas[t]) for t in mod_notas.TIPOS})
    leitor.estilos.padrao_paragrafo = {}
    num = leitor.numeracao if leitor.numeracao.instancias else None
    doc = normalizar(Documento(paragrafos=paras, pagina=pagina, cabecalhos=cabecalhos,
                               rodapes=rodapes, estilos=leitor.estilos, numeracao=num,
                               **meta_d))
    doc.notas = notas
    mod_numeracao.tipos_dos_paragrafos(doc)
    avisos = [av.construir("ODT_IMPORTADO", 1)] + coletor.avisos()
    return doc, avisos


def ler(origem, limites: dict | None = None) -> tuple[Documento, list]:
    """Le um .odt de bytes ou de caminho. Devolve (Documento, avisos).

    Qualquer falha levanta `ErroDocx` (`ErroOdt` quando o erro e' deste formato), com codigo. Nenhuma
    outra excecao sai daqui."""
    lim = {**LIMITES_PADRAO, **(limites or {})}
    try:
        return _ler(lx._bytes_de(origem, lim), lim)
    except ErroDocx:
        raise
    except RecursionError:
        raise ErroOdt("XML_PROFUNDIDADE_EXCEDIDA") from None
    except Exception:  # fronteira: quem chama nunca ve traceback
        raise ErroOdt("ERRO_INTERNO") from None
