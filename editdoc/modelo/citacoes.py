"""Citacoes e bibliografia (Referencias > Citacoes e Bibliografia). Sem Qt e sem lxml.

O que a aba Referencias do Word faz com fontes: o usuario cadastra FONTES (livro, artigo de
periodico, capitulo, site, relatorio, tese), cita uma fonte no texto com um campo
`CITATION Tag \\l 1046` e pede a lista com um campo `BIBLIOGRAPHY \\l 1046`. As fontes ficam numa
parte `customXml/itemN.xml` (`formato_docx/citacoes.py`); aqui ficam o modelo, o texto de cada
estilo e a leitura e escrita da instrucao dos campos.

Estilos (o menu "Estilo de citacao"):

- ABNT (NBR 10520 e NBR 6023): `(SOBRENOME, 2020)`, `(SOBRENOME, 2020, p. 10)`, ate' tres autores
  separados por ponto e virgula, mais de tres com "et al."; sem autor, a primeira palavra do titulo
  em maiusculas e reticencias. Referencia: `SOBRENOME, Nome. **Titulo**: subtitulo. 2. ed. Cidade:
  Editora, 2020.`; o destaque (negrito) e' o titulo da obra (do periodico no artigo, da obra no
  capitulo); faltou o local, a editora ou o ano: `[S. l.]`, `[s. n.]`, `[s. d.]`.
- APA: `(Sobrenome, 2020)`, `(Sobrenome & Sobrenome, 2020, p. 10)`, tres ou mais com "et al."; a
  referencia leva o autor com iniciais e o titulo da obra em italico.
- Numerico: `[1]`, `[1, p. 10]`, `[1, 3]`; o numero e' a ordem da primeira citacao no documento, e a
  bibliografia sai nessa ordem, com `[n]` na frente (corpo da referencia como na ABNT).

Duas fontes do mesmo autor e do mesmo ano ganham letra no ano (`2020a`, `2020b`, na ordem do
titulo), na citacao e na referencia.

A instrucao do CITATION entende `\\l` (idioma), `\\p` (paginas), `\\f` (prefixo), `\\s` (sufixo),
`\\n` (sem autor), `\\y` (sem ano), `\\m` (mais uma fonte), `\\v` (volume) e `\\t` (sem titulo); outra
opcao deixa o campo como veio. O texto vem de teclado ou de arquivo: `limpar` tira o que o XML nao
aceita e corta no limite.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field, replace

from editdoc.modelo.campos_calculados import _tokens
from editdoc.modelo.documento import Campo

LCID = "1046"
ESTILOS = ("abnt", "apa", "numerico")
NOMES_DE_ESTILO = {"abnt": "ABNT", "apa": "APA", "numerico": "Numérico"}
#: Tipos que o dialogo oferece; "outro" so' vem de arquivo (um tipo do Word que o EditDoc nao
#: modela volta como veio, formatado como livro).
TIPOS = ("livro", "artigo", "capitulo", "site", "relatorio", "tese")
NOMES_DE_TIPO = {"livro": "Livro", "artigo": "Artigo de periódico", "capitulo": "Capítulo de livro",
                 "site": "Site", "relatorio": "Relatório", "tese": "Tese ou dissertação",
                 "outro": "Outro"}

#: Limites contra arquivo hostil e texto enorme.
FONTES_MAXIMAS = 5000
AUTORES_MAXIMOS = 100
TEXTO_MAXIMO = 2000
TAG_MAXIMA = 64
#: Estilo de paragrafo da lista (nome canonico do Word).
ESTILO_BIBLIOGRAFIA = "Bibliography"
TITULO_DA_BIBLIOGRAFIA = "Referências"
SEM_FONTES = "Nenhuma fonte citada no documento."

_PROIBIDOS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff￾￿]")
_TAG = re.compile(r'^[^\s\\"{}<>&]{1,%d}$' % TAG_MAXIMA)
_GUID = re.compile(r"^\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}$")
_ARTIGOS = {"a", "o", "as", "os", "um", "uma", "uns", "umas"}
_MESES_ABNT = ("jan.", "fev.", "mar.", "abr.", "maio", "jun.", "jul.", "ago.", "set.", "out.",
               "nov.", "dez.")
_MESES = ("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
          "setembro", "outubro", "novembro", "dezembro")


def limpar(texto: str | None, limite: int = TEXTO_MAXIMO) -> str:
    """O texto como a fonte o guarda: sem caractere proibido no XML, em uma linha, no maximo
    `limite` caracteres."""
    texto = _PROIBIDOS.sub("", texto or "").replace("￼", "")
    return " ".join(texto.split())[:limite]


def sem_acento(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texto) if not unicodedata.combining(c))


def guid_valido(texto: str) -> bool:
    return bool(_GUID.match(texto or ""))


def tag_valida(tag: str) -> bool:
    return bool(_TAG.match(tag or ""))


# -- fontes ---------------------------------------------------------------------------------------

@dataclass(frozen=True)
class Autor:
    """Uma pessoa (sobrenome e nome) ou uma instituicao (`entidade`)."""
    sobrenome: str = ""
    nome: str = ""
    entidade: str = ""

    def vazio(self) -> bool:
        return not (self.sobrenome or self.nome or self.entidade)


@dataclass(frozen=True)
class Fonte:
    """Uma fonte bibliografica. Todo texto e' texto de teclado ou de arquivo (`limpar`).

    `bruto`: o XML original da fonte (so' as fontes lidas do arquivo): uma fonte que o usuario nao
    mudou volta byte a byte, e o que o EditDoc nao modela (um `b:Month`) volta junto da que mudou.
    `tipo_word`: o `b:SourceType` de origem. Os dois ficam fora da comparacao.
    """
    tag: str
    tipo: str = "livro"
    autores: tuple = ()
    titulo: str = ""
    ano: str = ""
    edicao: str = ""
    editora: str = ""
    cidade: str = ""
    periodico: str = ""
    volume: str = ""
    numero: str = ""
    paginas: str = ""
    url: str = ""
    acesso_dia: str = ""
    acesso_mes: str = ""
    acesso_ano: str = ""
    titulo_obra: str = ""
    autores_obra: tuple = ()
    titulo_site: str = ""
    instituicao: str = ""
    tipo_trabalho: str = ""
    guid: str = ""
    tipo_word: str = field(default="", compare=False)
    bruto: bytes = field(default=b"", compare=False, repr=False)

    def com(self, **mudancas) -> "Fonte":
        return replace(self, **mudancas)

    def autores_validos(self) -> tuple:
        return tuple(a for a in self.autores if not a.vazio())

    def descricao(self) -> str:
        """A linha da lista do dialogo: autor, ano e titulo."""
        autor = ", ".join(_sobrenome(a) for a in self.autores_validos()[:3]) or "(sem autor)"
        return f"{autor} ({self.ano or 's.d.'}): {self.titulo}"


def limpar_fonte(f: Fonte) -> Fonte:
    """A fonte com todo texto limpo (o que o dialogo e o leitor entregam passa por aqui)."""
    def autores(lista) -> tuple:
        return tuple(Autor(limpar(a.sobrenome, 200), limpar(a.nome, 200), limpar(a.entidade, 400))
                     for a in list(lista)[:AUTORES_MAXIMOS] if not a.vazio())
    texto = {n: limpar(getattr(f, n)) for n in (
        "titulo", "ano", "edicao", "editora", "cidade", "periodico", "volume", "numero", "paginas",
        "url", "acesso_dia", "acesso_mes", "acesso_ano", "titulo_obra", "titulo_site",
        "instituicao", "tipo_trabalho")}
    return replace(f, tag=limpar(f.tag, TAG_MAXIMA), autores=autores(f.autores),
                   autores_obra=autores(f.autores_obra), **texto)


def gerar_tag(f: Fonte, usadas) -> str:
    """Uma tag livre: o sobrenome do primeiro autor (sem acento) e o ano; `a`, `b`... se ja' existe."""
    usadas = {u.casefold() for u in usadas}
    autores = f.autores_validos()
    base = sem_acento(_sobrenome(autores[0]) if autores else f.titulo)
    base = re.sub(r"[^A-Za-z0-9]", "", base)[:12] or "Fonte"
    base = base[:1].upper() + base[1:] + re.sub(r"\D", "", f.ano)[:4]
    if base.casefold() not in usadas:
        return base
    for letra in "abcdefghijklmnopqrstuvwxyz":
        if (base + letra).casefold() not in usadas:
            return base + letra
    n = 2
    while f"{base}{n}".casefold() in usadas:
        n += 1
    return f"{base}{n}"


def problemas(f: Fonte, catalogo: "Catalogo", nova: bool) -> list[str]:
    """O que impede de gravar a fonte (texto de tela). Lista vazia = pode."""
    saida = []
    if not tag_valida(f.tag):
        saida.append("A etiqueta (tag) não pode ficar vazia nem ter espaços, aspas, barra invertida "
                     "ou os sinais < > & { }.")
    elif nova and catalogo.por_tag(f.tag) is not None:
        saida.append("Já existe outra fonte com esta etiqueta.")
    if not f.titulo:
        saida.append("Escreva o título.")
    if not f.autores_validos() and f.tipo != "site":
        saida.append("Informe ao menos um autor (ou a instituição).")
    if f.ano and not re.fullmatch(r"\d{1,4}", f.ano):
        saida.append("O ano tem de ser um número de até quatro dígitos.")
    if f.tipo == "artigo" and not f.periodico:
        saida.append("Informe o nome do periódico.")
    for dia, minimo, maximo, nome in ((f.acesso_dia, 1, 31, "dia"), (f.acesso_ano, 1, 9999, "ano")):
        if dia and not (dia.isdigit() and minimo <= int(dia) <= maximo):
            saida.append(f"O {nome} da data de acesso não vale.")
    if f.url and (len(f.url) > 1000 or any(c.isspace() for c in f.url)):
        saida.append("O endereço (URL) não pode ter espaços.")
    return saida


class Catalogo:
    """As fontes do documento e o estilo de citacao. Mutavel; `modificado` diz se ha' o que gravar.

    `estilo`: um de `ESTILOS`, ou None quando o arquivo traz um estilo que o EditDoc nao formata
    (Chicago, ISO 690...): nesse caso o F9 deixa citacoes e bibliografia como vieram.
    `restos`: o XML (bytes) do que o EditDoc nao leu e volta intacto. `bloqueio`: o motivo de o
    catalogo nao poder ser mudado (arquivo ilegivel ou grande demais), e nada e' regravado.
    """

    def __init__(self, fontes=(), estilo: str | None = "abnt") -> None:
        self.fontes: list[Fonte] = list(fontes)
        self.estilo: str | None = estilo
        self.estilo_lido: str | None = estilo
        self.estilo_original: str = ""
        self.guid: str = ""
        self.restos: tuple = ()
        self.bloqueio: str = ""
        self.modificado = False
        self.existe = False

    def copia(self) -> "Catalogo":
        c = Catalogo(self.fontes, self.estilo)
        c.estilo_lido, c.estilo_original = self.estilo_lido, self.estilo_original
        c.guid, c.restos, c.bloqueio = self.guid, self.restos, self.bloqueio
        c.modificado, c.existe = self.modificado, self.existe
        return c

    def por_tag(self, tag: str) -> Fonte | None:
        alvo = (tag or "").casefold()
        return next((f for f in self.fontes if f.tag.casefold() == alvo), None)

    def mapa(self) -> dict[str, Fonte]:
        return {f.tag: f for f in self.fontes}

    def adicionar(self, f: Fonte) -> None:
        self.fontes.append(f)
        self.modificado = True

    def substituir(self, tag: str, f: Fonte) -> bool:
        for i, atual in enumerate(self.fontes):
            if atual.tag == tag:
                self.fontes[i] = f
                self.modificado = True
                return True
        return False

    def remover(self, tag: str) -> bool:
        antes = len(self.fontes)
        self.fontes = [f for f in self.fontes if f.tag != tag]
        mudou = len(self.fontes) != antes
        self.modificado = self.modificado or mudou
        return mudou

    def definir_estilo(self, estilo: str) -> bool:
        if estilo not in ESTILOS or estilo == self.estilo:
            return False
        self.estilo = estilo
        self.modificado = True
        return True


# -- nomes ----------------------------------------------------------------------------------------

def _sobrenome(a: Autor) -> str:
    return a.entidade or a.sobrenome or a.nome


def _iniciais(nome: str) -> str:
    saida = []
    for parte in nome.split():
        if "-" in parte:
            saida.append("-".join(p[:1].upper() + "." for p in parte.split("-") if p))
        elif parte[:1].isalpha() and parte.casefold() not in ("de", "da", "do", "das", "dos", "e"):
            saida.append(parte[:1].upper() + ".")
    return " ".join(saida)


def _primeira_palavras(titulo: str) -> tuple[str, bool]:
    """(a primeira palavra do titulo, com o artigo se ele abre o titulo; ha' mais palavras)."""
    palavras = titulo.split()
    if not palavras:
        return "", False
    n = 2 if palavras[0].casefold() in _ARTIGOS and len(palavras) > 1 else 1
    return " ".join(palavras[:n]), len(palavras) > n


# -- a instrucao dos campos -----------------------------------------------------------------------

@dataclass(frozen=True)
class Citacao:
    """O que a instrucao `CITATION Tag ...` pede."""
    tags: tuple
    pagina: str = ""
    sem_autor: bool = False
    sem_ano: bool = False
    sem_titulo: bool = False
    prefixo: str = ""
    sufixo: str = ""
    volume: str = ""
    lcid: str = LCID


_COM_ARGUMENTO = set("lpfsvm")
_SEM_ARGUMENTO = set("nyt")


def eh_citacao(campo: Campo | None) -> bool:
    return campo is not None and campo.tipo() == "CITATION"


def eh_bibliografia(campo: Campo | None) -> bool:
    return campo is not None and campo.tipo() == "BIBLIOGRAPHY"


def ler_citacao(instrucao: str) -> Citacao | None:
    """A citacao da instrucao; None se nao e' CITATION, se nao tem tag ou se tem uma opcao que o
    EditDoc nao entende (o campo fica como veio)."""
    tokens = _tokens(instrucao or "")
    if not tokens or tokens[0][0] != "b" or tokens[0][1].upper() != "CITATION":
        return None
    tags: list[str] = []
    valores = {"l": LCID, "p": "", "f": "", "s": "", "v": ""}
    flags = set()
    k = 1
    primeira = True
    while k < len(tokens):
        especie, valor = tokens[k]
        k += 1
        if especie != "o":
            if not primeira:
                return None
            primeira = False
            tags.append(valor)
            continue
        if valor in _SEM_ARGUMENTO:
            flags.add(valor)
        elif valor in _COM_ARGUMENTO:
            if k >= len(tokens) or tokens[k][0] == "o":
                return None
            arg = tokens[k][1]
            k += 1
            if valor == "m":
                tags.append(arg)
            else:
                valores[valor] = arg
        else:
            return None
    if not tags or any(not tag_valida(t) for t in tags):
        return None
    return Citacao(tuple(tags), limpar(valores["p"], 200), "n" in flags, "y" in flags, "t" in flags,
                   limpar(valores["f"], 200), limpar(valores["s"], 200), limpar(valores["v"], 200),
                   valores["l"])


def _argumento(valor: str) -> str:
    valor = limpar(valor, 200)
    if re.fullmatch(r"[^\s\\\"]+", valor):
        return valor
    return '"' + valor.replace("\\", "\\\\").replace('"', '\\"') + '"'


def instrucao_da_citacao(c: Citacao) -> str:
    """O codigo do campo: ` CITATION Tag \\m Tag2 \\l 1046 \\p 10 \\n \\y `, como o Word."""
    saida = " CITATION " + c.tags[0]
    for extra in c.tags[1:]:
        saida += " \\m " + extra
    saida += " \\l " + (c.lcid if re.fullmatch(r"\d{1,5}", c.lcid or "") else LCID)
    for letra, valor in (("v", c.volume), ("p", c.pagina), ("f", c.prefixo), ("s", c.sufixo)):
        if valor:
            saida += f" \\{letra} " + _argumento(valor)
    for letra, ligado in (("n", c.sem_autor), ("y", c.sem_ano), ("t", c.sem_titulo)):
        if ligado:
            saida += f" \\{letra}"
    return saida + " "


def campo_citacao(c: Citacao) -> Campo:
    return Campo(codigo=(instrucao_da_citacao(c),))


def instrucao_da_bibliografia() -> str:
    return f" BIBLIOGRAPHY \\l {LCID} "


def campo_bibliografia() -> Campo:
    return Campo(codigo=(instrucao_da_bibliografia(),))


def reconstruivel_bibliografia(instrucao: str) -> str:
    """"" se o EditDoc refaz o BIBLIOGRAPHY; senao o motivo (texto de tela). So' `\\l`, `\\f` e `\\m`
    (idioma) sao entendidos: nenhuma muda a lista."""
    tokens = _tokens(instrucao or "")
    if not tokens or tokens[0][0] != "b" or tokens[0][1].upper() != "BIBLIOGRAPHY":
        return "Este campo não é uma bibliografia."
    k = 1
    while k < len(tokens):
        especie, valor = tokens[k]
        k += 1
        if especie == "o" and valor in "lfm":
            k += 1 if k < len(tokens) and tokens[k][0] != "o" else 0
            continue
        return ("A bibliografia tem uma opção que o EditDoc não reconstrói e fica como está. "
                "Atualize-a no Word.")
    return ""


# -- texto da citacao -----------------------------------------------------------------------------

def _autor_abnt(f: Fonte) -> str:
    autores = f.autores_validos()
    if not autores:
        primeira, mais = _primeira_palavras(f.titulo)
        return primeira.upper() + ("..." if mais else "") if primeira else f.tag
    if len(autores) > 3:
        return _sobrenome(autores[0]).upper() + " et al."
    return "; ".join(_sobrenome(a).upper() for a in autores)


def _autor_apa(f: Fonte) -> str:
    autores = f.autores_validos()
    if not autores:
        palavras = f.titulo.split()
        return '"' + " ".join(palavras[:4]) + '"' if palavras else f.tag
    nomes = [_sobrenome(a) for a in autores]
    if len(nomes) > 2:
        return nomes[0] + " et al."
    return " & ".join(nomes)


def _paginas(p: str, estilo: str) -> str:
    if not p:
        return ""
    multiplo = re.search(r"[-–,]", p) is not None
    return ("pp. " if (estilo == "apa" and multiplo) else "p. ") + p


def chave_de_autor(f: Fonte) -> tuple:
    """Quem e' o "mesmo autor" para a letra do ano (a mesma citacao de autor, sem acento nem caixa)."""
    return (sem_acento(_autor_abnt(f)).casefold(),)


def anos_unicos(fontes) -> dict[str, str]:
    """tag -> ano com letra (`2020a`) das fontes do mesmo autor e do mesmo ano; as outras ficam de
    fora (usam o ano como esta'). A letra segue a ordem do titulo."""
    grupos: dict[tuple, list[Fonte]] = {}
    for f in fontes:
        if f.ano:
            grupos.setdefault((chave_de_autor(f), f.ano), []).append(f)
    saida: dict[str, str] = {}
    for grupo in grupos.values():
        if len(grupo) < 2:
            continue
        grupo = sorted(grupo, key=lambda f: (sem_acento(f.titulo).casefold(), f.tag))
        for i, f in enumerate(grupo[:26]):
            saida[f.tag] = f.ano + "abcdefghijklmnopqrstuvwxyz"[i]
    return saida


def texto_da_citacao(c: Citacao, fontes: dict, estilo: str | None, numeros: dict | None = None,
                     anos: dict | None = None) -> str | None:
    """O que a citacao mostra no estilo. None: estilo que o EditDoc nao formata ou tag que nao
    existe (o campo fica como veio). `numeros`: tag -> numero (estilo numerico); `anos`: o
    resultado de `anos_unicos`."""
    if estilo not in ESTILOS:
        return None
    achadas = []
    for tag in c.tags:
        f = fontes.get(tag)
        if f is None:
            f = next((x for k, x in fontes.items() if k.casefold() == tag.casefold()), None)
        if f is None:
            return None
        achadas.append(f)
    anos = anos or {}
    if estilo == "numerico":
        numeros = numeros or {}
        numero = [numeros.get(f.tag) for f in achadas]
        if any(n is None for n in numero):
            return None
        partes = ", ".join(str(n) for n in sorted(set(numero)))
        if c.pagina and len(achadas) == 1:
            partes += ", " + _paginas(c.pagina, "abnt")
        corpo = _com_prefixo_e_sufixo(c, partes)
        return "[" + corpo + "]"

    def item(f: Fonte, inteiro: bool = False) -> str:
        ano = anos.get(f.tag) or f.ano or ("[s.d.]" if estilo == "abnt" else "s.d.")
        autor = _autor_abnt(f) if estilo == "abnt" else _autor_apa(f)
        partes = []
        if inteiro or not c.sem_autor:
            partes.append(autor)
        if inteiro or not c.sem_ano:
            partes.append(ano)
        return ", ".join(partes)

    itens = [item(f) for f in achadas]
    pagina = _paginas(c.pagina, estilo) if len(achadas) == 1 else ""
    if not any(itens) and not pagina:
        itens = [item(f, inteiro=True) for f in achadas]
    separador = "; "
    corpo = separador.join(i for i in itens if i)
    if pagina:
        corpo = f"{corpo}, {pagina}" if corpo else pagina
    return "(" + _com_prefixo_e_sufixo(c, corpo) + ")"


def _com_prefixo_e_sufixo(c: Citacao, corpo: str) -> str:
    return " ".join(x for x in (c.prefixo, corpo, c.sufixo) if x)


def numeros_de_citacao(ordem) -> dict[str, int]:
    """tag -> numero, na ordem da primeira citacao (`ordem`: as tags de cada citacao, em sequencia)."""
    saida: dict[str, int] = {}
    for tag in ordem:
        if tag not in saida:
            saida[tag] = len(saida) + 1
    return saida


# -- referencias ----------------------------------------------------------------------------------

@dataclass(frozen=True)
class Referencia:
    """Uma entrada da bibliografia: trechos (texto, formato), formato "", "negrito" ou "italico"."""
    tag: str
    partes: tuple

    @property
    def texto(self) -> str:
        return "".join(t for t, _f in self.partes)


class _S:
    """Monta os trechos de uma referencia."""

    def __init__(self) -> None:
        self.p: list[tuple[str, str]] = []

    def t(self, texto: str, formato: str = "") -> "_S":
        if texto:
            self.p.append((texto, formato))
        return self

    def ponto(self) -> "_S":
        """Fecha a frase com ponto, se ja' nao termina em ., ? ou !."""
        ultimo = self.p[-1][0] if self.p else ""
        if ultimo and ultimo[-1] not in ".?!":
            self.p.append((".", ""))
        return self

    def espaco(self) -> "_S":
        if self.p and not self.p[-1][0].endswith(" "):
            self.p.append((" ", ""))
        return self

    def pronto(self) -> tuple:
        saida: list[list] = []
        for texto, formato in self.p:
            if saida and saida[-1][1] == formato:
                saida[-1][0] += texto
            else:
                saida.append([texto, formato])
        if saida:
            saida[-1][0] = saida[-1][0].rstrip()
        return tuple((t, f) for t, f in saida if t)


def _edicao(e: str) -> str:
    if not e:
        return ""
    return f"{int(e)}. ed." if e.isdigit() else (e if e.endswith(".") else e + ".")


def _data_de_acesso(f: Fonte, apa: bool = False) -> str:
    if not f.acesso_ano:
        return ""
    mes = f.acesso_mes
    if mes.isdigit() and 1 <= int(mes) <= 12:
        mes = (_MESES if apa else _MESES_ABNT)[int(mes) - 1]
    partes = [f.acesso_dia, mes, f.acesso_ano]
    return (" de " if apa else " ").join(p for p in partes if p)


# ABNT

def _autores_abnt(lista: tuple) -> str:
    autores = [a for a in lista if not a.vazio()]
    if not autores:
        return ""

    def um(a: Autor) -> str:
        if a.entidade:
            return a.entidade.upper()
        if a.sobrenome and a.nome:
            return f"{a.sobrenome.upper()}, {a.nome}"
        return (a.sobrenome or a.nome).upper()
    if len(autores) > 3:
        return um(autores[0]) + " et al."
    return "; ".join(um(a) for a in autores)


def _titulo_abnt(s: _S, titulo: str, destacar: bool, maiuscula: bool = False) -> None:
    """O titulo; a parte antes de ": " e' o titulo e o resto o subtitulo (so' o titulo leva
    destaque, NBR 6023). `maiuscula`: entrada pelo titulo, primeira palavra em maiusculas."""
    principal, sep, resto = titulo.partition(": ")
    if maiuscula:
        palavras = principal.split()
        n = 2 if palavras and palavras[0].casefold() in _ARTIGOS and len(palavras) > 1 else 1
        principal = " ".join([" ".join(palavras[:n]).upper()] + palavras[n:])
    s.t(principal, "negrito" if destacar else "")
    if sep:
        s.t(": " + resto)


def _local_editora_ano(f: Fonte, ano: str, editora: str = "") -> str:
    cidade, editora = f.cidade, editora or f.editora
    if not cidade and not editora:
        return f"[S. l.: s. n.], {ano}"
    return f"{cidade or '[S. l.]'}: {editora or '[s. n.]'}, {ano}"


def _acesso_abnt(s: _S, f: Fonte) -> None:
    if f.url:
        s.espaco().t("Disponível em: " + f.url).ponto()
        data = _data_de_acesso(f)
        if data:
            s.espaco().t("Acesso em: " + data).ponto()


def _referencia_abnt(f: Fonte, ano: str) -> tuple:
    s = _S()
    ano = ano or "[s. d.]"
    autores = _autores_abnt(f.autores)
    sem_autor = not autores
    if autores:
        s.t(autores).ponto().espaco()
    if f.tipo == "artigo":
        _titulo_abnt(s, f.titulo, False, sem_autor)
        s.ponto().espaco().t(f.periodico, "negrito")
        extra = [x for x in (f.cidade, f"v. {f.volume}" if f.volume else "",
                             f"n. {f.numero}" if f.numero else "",
                             f"p. {f.paginas}" if f.paginas else "", ano) if x]
        s.t(", " + ", ".join(extra)).ponto()
        _acesso_abnt(s, f)
    elif f.tipo == "capitulo":
        _titulo_abnt(s, f.titulo, False, sem_autor)
        s.ponto().espaco().t("In: ")
        obra = _autores_abnt(f.autores_obra)
        if obra:
            s.t(obra).ponto().espaco()
        _titulo_abnt(s, f.titulo_obra or f.titulo, True)
        s.ponto()
        if f.edicao:
            s.espaco().t(_edicao(f.edicao))
        s.espaco().t(_local_editora_ano(f, ano)).ponto()
        if f.paginas:
            s.espaco().t(f"p. {f.paginas}").ponto()
        _acesso_abnt(s, f)
    elif f.tipo == "site":
        _titulo_abnt(s, f.titulo, True, sem_autor)
        s.ponto().espaco()
        if f.titulo_site:
            s.t(f.titulo_site + ", ")
        s.t(ano).ponto()
        _acesso_abnt(s, f)
    elif f.tipo == "relatorio":
        _titulo_abnt(s, f.titulo, True, sem_autor)
        s.ponto().espaco().t(_local_editora_ano(f, ano, f.instituicao or f.editora)).ponto()
        _acesso_abnt(s, f)
    elif f.tipo == "tese":
        _titulo_abnt(s, f.titulo, True, sem_autor)
        s.ponto().espaco().t(ano).ponto().espaco()
        tipo = f.tipo_trabalho or "Tese"
        unidade = ", ".join(x for x in (f.instituicao, f.cidade) if x)
        s.t(tipo + (" – " + unidade if unidade else "") + ", " + ano).ponto()
        _acesso_abnt(s, f)
    else:  # livro e o que o EditDoc nao modela
        _titulo_abnt(s, f.titulo, True, sem_autor)
        s.ponto()
        if f.edicao:
            s.espaco().t(_edicao(f.edicao))
        s.espaco().t(_local_editora_ano(f, ano)).ponto()
        _acesso_abnt(s, f)
    return s.pronto()


# APA

def _um_apa(a: Autor) -> str:
    if a.entidade:
        return a.entidade
    iniciais = _iniciais(a.nome)
    return f"{a.sobrenome}, {iniciais}" if a.sobrenome and iniciais else (a.sobrenome or a.nome)


def _autores_apa(lista: tuple, invertido: bool = True) -> str:
    autores = [a for a in lista if not a.vazio()]
    if not autores:
        return ""

    def formato(a: Autor) -> str:
        if invertido or a.entidade:
            return _um_apa(a)
        iniciais = _iniciais(a.nome)
        return f"{iniciais} {a.sobrenome}".strip() if a.sobrenome else a.nome
    nomes = [formato(a) for a in autores]
    if len(nomes) == 1:
        return nomes[0]
    if len(nomes) > 20:
        nomes = nomes[:19] + ["..." + nomes[-1]]
        return ", ".join(nomes[:-1]) + " " + nomes[-1]
    if not invertido:
        return nomes[0] if len(nomes) == 1 else ", ".join(nomes[:-1]) + (", & " if len(nomes) > 2 else " & ") + nomes[-1]
    return ", ".join(nomes[:-1]) + ", & " + nomes[-1]


def _referencia_apa(f: Fonte, ano: str) -> tuple:
    s = _S()
    ano = ano or "s.d."
    autores = _autores_apa(f.autores)
    destaque = "italico"
    data = f"({ano})"
    if f.tipo == "artigo":
        if autores:
            s.t(autores).ponto().espaco().t(data).ponto().espaco()
        else:
            s.t(f.titulo).ponto().espaco().t(data).ponto().espaco()
        if autores:
            s.t(f.titulo).ponto().espaco()
        s.t(f.periodico, destaque)
        if f.volume:
            s.t(", ").t(f.volume, destaque)
            if f.numero:
                s.t(f"({f.numero})")
        if f.paginas:
            s.t(", " + f.paginas)
        s.ponto()
        if f.url:
            s.espaco().t(f.url)
    elif f.tipo == "capitulo":
        if autores:
            s.t(autores).ponto().espaco()
        s.t(data).ponto().espaco().t(f.titulo).ponto().espaco().t("Em ")
        obra = _autores_apa(f.autores_obra, invertido=False)
        if obra:
            s.t(obra + " (Org.), ")
        s.t(f.titulo_obra or f.titulo, destaque)
        detalhes = ", ".join(x for x in (_edicao(f.edicao), f"pp. {f.paginas}" if f.paginas else "") if x)
        if detalhes:
            s.t(f" ({detalhes})")
        s.ponto()
        if f.editora:
            s.espaco().t(f.editora).ponto()
        if f.url:
            s.espaco().t(f.url)
    else:
        if autores:
            s.t(autores).ponto().espaco().t(data).ponto().espaco()
            s.t(f.titulo, destaque)
        else:
            s.t(f.titulo, destaque).ponto().espaco().t(data)
        if f.tipo == "tese":
            tipo = f.tipo_trabalho or "Tese"
            s.t(f" [{tipo}" + (f", {f.instituicao}" if f.instituicao else "") + "]")
        elif f.edicao and f.tipo == "livro":
            s.t(f" ({_edicao(f.edicao)})")
        s.ponto()
        if f.tipo == "site" and f.titulo_site:
            s.espaco().t(f.titulo_site).ponto()
        elif f.tipo == "relatorio" and (f.instituicao or f.editora):
            s.espaco().t(f.instituicao or f.editora).ponto()
        elif f.tipo in ("livro", "outro") and f.editora:
            s.espaco().t(f.editora).ponto()
        if f.url:
            data_acesso = _data_de_acesso(f, apa=True)
            s.espaco().t((f"Recuperado em {data_acesso}, de " if data_acesso else "") + f.url)
    return s.pronto()


def referencia(f: Fonte, estilo: str, ano: str = "", numero: int | None = None) -> Referencia:
    """A entrada da bibliografia da fonte. `ano`: o ano com letra, se houver. `numero`: o `[n]` do
    estilo numerico."""
    if estilo == "apa":
        partes = _referencia_apa(f, ano or f.ano)
    else:
        partes = _referencia_abnt(f, ano or f.ano)
    if estilo == "numerico" and numero is not None:
        partes = ((f"[{numero}] ", ""),) + partes
    return Referencia(f.tag, partes)


def chave_de_ordem(f: Fonte) -> tuple:
    autores = f.autores_validos()
    if autores:
        autor = " ".join(sem_acento(f"{_sobrenome(a)} {a.nome if a.sobrenome else ''}").casefold()
                         for a in autores)
    else:
        autor = sem_acento(f.titulo).casefold()
    return (autor, f.ano or "9999", sem_acento(f.titulo).casefold(), f.tag)


def referencias(citadas, estilo: str | None, numeros: dict | None = None) -> list[Referencia]:
    """As entradas da bibliografia das fontes `citadas`, na ordem do estilo: alfabetica por autor
    (ABNT e APA) ou a da primeira citacao (numerico, `numeros`: tag -> numero). Estilo desconhecido:
    lista vazia."""
    if estilo not in ESTILOS:
        return []
    fontes = list(citadas)
    if estilo == "numerico":
        numeros = numeros or {}
        fontes.sort(key=lambda f: (numeros.get(f.tag, 10 ** 9), f.tag))
        return [referencia(f, estilo, numero=numeros.get(f.tag)) for f in fontes]
    anos = anos_unicos(fontes)
    fontes.sort(key=chave_de_ordem)
    return [referencia(f, estilo, anos.get(f.tag, "")) for f in fontes]
