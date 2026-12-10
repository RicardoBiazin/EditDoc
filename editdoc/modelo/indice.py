"""Indice remissivo (0.1.41): os campos XE (a entrada) e INDEX (a lista). Sem Qt e sem lxml.

`XE "Principal:Sub" \\b \\i \\t "Consulte X" \\r Marcador \\f "t"` marca uma entrada. O campo fica
no texto, oculto (`w:vanish` no rPr das marcas) e sem resultado. Os dois-pontos separam o nivel da
entrada (ate' 9); um dois-pontos que faz parte do texto vai com barra (`\\:`), como as aspas
(`\\"`) e a propria barra (`\\\\`). `\\b` e `\\i` poem a pagina da entrada em negrito e italico; `\\t`
troca a pagina por um texto ("Consulte X"); `\\r` cita um marcador (a pagina vira o trecho dele,
"3-5"); `\\f` e' o tipo da entrada, que so' o `INDEX \\f` do mesmo tipo lista (o `INDEX` sem `\\f` fica
com as entradas sem tipo); `\\y` (leitura em japones) e' lido e ignorado.

`INDEX \\h "A" \\c "2" \\z "1046"` e' a lista: uma linha por entrada, em ordem alfabetica (sem
acento e sem caixa), no estilo "index N" (N e' o nivel), com a letra do grupo antes dele
("index heading") quando o codigo pede `\\h "A"`. Cada linha e' "texto, 3, 5": os numeros de pagina
sao texto simples (o Word tambem grava assim), os mesmos que o layout do EditDoc da' ao XE. Entradas
que so' diferem na caixa viram uma. Opcoes entendidas: `\\h "A"` (letra do grupo) ou `\\h ""` (sem), `\\c`
(colunas: so' lida, quem faz as colunas e' a secao em volta do campo) e `\\z` (idioma). campos2: `\\r`
(subentradas na mesma linha: `Animais, 2: gato, 3; cao, 4`), `\\p "A-C"` (so' as entradas que comecam
por essas letras), `\\f "t"` (so' o XE do tipo t), `\\b marcador` (so' o trecho do marcador) e os
separadores `\\e` (entrada e paginas), `\\l` (entre paginas), `\\g` (intervalo de paginas) e `\\k` (da
referencia cruzada). `\\d \\s \\y` nao: o campo com essas opcoes continua preservado, mas o EditDoc nao o
refaz (`reconstruivel` devolve o motivo).
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field

from editdoc.modelo.documento import Campo, MarcaCampo, Paragrafo, Run

#: A instrucao que o "Inserir indice" grava: letra do grupo e o idioma (portugues do Brasil).
INSTRUCAO_PADRAO = ' INDEX \\h "A" \\z "1046" '
SEM_ENTRADAS = "Nenhuma entrada de índice foi encontrada."
#: O grupo das entradas que nao comecam por letra.
GRUPO_SIMBOLOS = "Símbolos"
#: Niveis de subentrada (o Word tem os estilos "index 1" a "index 9").
NIVEIS_MAXIMOS = 9
#: Mais caracteres numa entrada do que isso: o texto e' cortado (o Word aceita 255 no XE).
TEXTO_MAXIMO = 255
#: Mais linhas do que isso no indice: o resto fica de fora (documento estranho).
LINHAS_MAXIMAS = 5000
#: Ate' esse tanto de XE por documento entra na conta.
MARCAS_MAXIMAS = 20000
#: O que separa a entrada dos numeros de pagina e um numero do outro.
SEPARADOR = ", "
#: O que liga a primeira e a ultima pagina de um trecho (`\\r`).
SEPARADOR_DE_TRECHO = "–"

#: Opcoes do INDEX que o EditDoc nao refaz.
_NAO_ENTENDIDAS = "dsy"
#: O que liga a entrada principal as subentradas na mesma linha (`\\r`).
SEPARADOR_EM_LINHA = ": "
#: O que separa uma subentrada da outra na mesma linha (`\\r`).
SEPARADOR_ENTRE_SUBENTRADAS = "; "
_COM_ARGUMENTO = "trfy"  # opcoes do XE que levam um texto depois


# -- leitura da instrucao -------------------------------------------------------------------------

def _pedacos(instrucao: str) -> list[tuple[str, str]]:
    """("opcao", letra em minusculas) e ("texto", como veio, sem as aspas e com as barras) da
    instrucao. Uma opcao como `\\*` (formato) e' pulada."""
    s, n, i = instrucao, len(instrucao), 0
    saida: list[tuple[str, str]] = []
    while i < n:
        c = s[i]
        if c.isspace():
            i += 1
        elif c == "\\" and i + 1 < n:
            if s[i + 1].isalpha():
                saida.append(("opcao", s[i + 1].lower()))
            i += 2
        elif c == '"':
            j, buf = i + 1, []
            while j < n and s[j] != '"':
                if s[j] == "\\" and j + 1 < n:
                    buf.append(s[j:j + 2])
                    j += 2
                else:
                    buf.append(s[j])
                    j += 1
            saida.append(("texto", "".join(buf)))
            i = j + 1
        else:
            j = i
            while j < n and not s[j].isspace():
                j += 1
            saida.append(("texto", s[i:j]))
            i = j
    return saida


def _desfazer_barras(texto: str) -> str:
    """`a\\"b` -> `a"b`: a barra deixa o caractere seguinte como esta'."""
    return re.sub(r"\\(.)", r"\1", texto, flags=re.DOTALL)


def _niveis_do_texto(bruto: str) -> tuple[str, ...]:
    """Os niveis de `Principal:Sub:Subsub` (dois-pontos com barra nao separa)."""
    niveis: list[str] = []
    atual: list[str] = []
    i = 0
    while i < len(bruto):
        c = bruto[i]
        if c == "\\" and i + 1 < len(bruto):
            atual.append(bruto[i + 1])
            i += 2
            continue
        if c == ":":
            niveis.append("".join(atual))
            atual = []
        else:
            atual.append(c)
        i += 1
    niveis.append("".join(atual))
    limpos = [" ".join(n.replace("\t", " ").split())[:TEXTO_MAXIMO] for n in niveis]
    return tuple(n for n in limpos if n)[:NIVEIS_MAXIMOS]


@dataclass(frozen=True)
class Xe:
    """O que um campo XE pede."""
    niveis: tuple  # ("Principal", "Sub", ...), de 1 a 9 textos
    negrito: bool = False
    italico: bool = False
    consulte: str = ""  # \t: o texto que substitui a pagina
    marcador: str = ""  # \r: o marcador cujo trecho vira o intervalo de paginas
    tipo: str = ""  # \f: o tipo da entrada


def eh_xe(campo: Campo | None) -> bool:
    return campo is not None and campo.tipo() == "XE"


def eh_indice(campo: Campo | None) -> bool:
    return campo is not None and campo.tipo() == "INDEX"


def ler_xe(instrucao: str) -> Xe | None:
    """A entrada do `XE ...`, ou None se nao e' XE ou nao tem texto."""
    partes = _pedacos(instrucao)
    if not partes or partes[0][0] != "texto" or partes[0][1].upper() != "XE":
        return None
    bruto: str | None = None
    negrito = italico = False
    consulte = marcador = tipo = ""
    k = 1
    while k < len(partes):
        especie, valor = partes[k]
        k += 1
        if especie == "texto":
            if bruto is None:
                bruto = valor
            continue
        arg = None
        if valor in _COM_ARGUMENTO and k < len(partes) and partes[k][0] == "texto":
            arg = _desfazer_barras(partes[k][1]).strip()
            k += 1
        if valor == "b":
            negrito = True
        elif valor == "i":
            italico = True
        elif valor == "t" and arg is not None:
            consulte = " ".join(arg.split())[:TEXTO_MAXIMO]
        elif valor == "r" and arg is not None:
            marcador = arg
        elif valor == "f" and arg is not None:
            tipo = arg
    niveis = _niveis_do_texto(bruto or "")
    if not niveis:
        return None
    return Xe(niveis, negrito, italico, consulte, marcador, tipo)


def _escapar(texto: str, dois_pontos: bool) -> str:
    saida = texto.replace("\\", "\\\\").replace('"', '\\"')
    return saida.replace(":", "\\:") if dois_pontos else saida


def limpar_texto(texto: str) -> str:
    """O texto como o XE o guarda: uma linha, sem espacos repetidos, ate' o maximo do Word."""
    limpo = texto.replace("￼", "").replace(" ", " ").replace(" ", " ")
    return " ".join(limpo.replace("\t", " ").split())[:TEXTO_MAXIMO]


def instrucao_xe(principal: str, sub: str = "", negrito: bool = False, italico: bool = False,
                 consulte: str = "", tipo: str = "") -> str:
    """O codigo do XE: ` XE "Principal:Sub" \\b \\i \\t "Consulte X" \\f "tipo" `. Os dois-pontos do
    `principal` vao com barra (fazem parte do texto); no `sub` separam os niveis."""
    principal, sub, consulte = limpar_texto(principal), limpar_texto(sub), limpar_texto(consulte)
    tipo = limpar_texto(tipo)
    texto = _escapar(principal, dois_pontos=True)
    if sub:
        texto += ":" + _escapar(sub, dois_pontos=False)
    saida = f' XE "{texto}"'
    if negrito:
        saida += " \\b"
    if italico:
        saida += " \\i"
    if consulte:
        saida += f' \\t "{_escapar(consulte, dois_pontos=False)}"'
    if tipo:
        saida += f' \\f "{_escapar(tipo, dois_pontos=False)}"'
    return saida + " "


def campo_xe(instrucao: str) -> Campo:
    """O campo XE: sem resultado (o Word nao grava o separate)."""
    return Campo(codigo=(instrucao,), sem_resultado=True)


def campo_indice(instrucao: str = INSTRUCAO_PADRAO) -> Campo:
    return Campo(codigo=(instrucao,))


def instrucao_do_indice(cabecalho: bool = True, tipo: str = "", em_linha: bool = False) -> str:
    """O codigo do INDEX: ` INDEX \\f "t" \\h "A" \\r \\z "1046" `. O padrao e' o do Word."""
    tipo = limpar_texto(tipo)
    saida = " INDEX"
    if tipo:
        saida += f' \\f "{_escapar(tipo, dois_pontos=False)}"'
    if cabecalho:
        saida += ' \\h "A"'
    if em_linha:
        saida += " \\r"
    return saida + ' \\z "1046" '


@dataclass(frozen=True)
class Opcoes:
    """O que a instrucao do INDEX pede."""
    cabecalho: bool = False  # \h "A": a letra do grupo antes dele
    colunas: int | None = None  # \c: so' lida
    tipo: str = ""  # \f: so' o XE desse tipo (sem \f, so' o XE sem tipo)
    em_linha: bool = False  # \r: as subentradas na mesma linha da entrada
    letras: tuple = ()  # \p "A-C": ("A", "C"), as letras de quem entra; () = todas
    marcador: str = ""  # \b: so' o XE dentro do marcador
    sep_entrada: str = SEPARADOR  # \e: entre a entrada e a primeira pagina
    sep_paginas: str = SEPARADOR  # \l: entre uma pagina e outra
    sep_trecho: str = SEPARADOR_DE_TRECHO  # \g: entre o comeco e o fim de um intervalo (\r do XE)
    sep_consulte: str = SEPARADOR  # \k: entre a entrada e a referencia cruzada

    def aceita(self, texto: str) -> bool:
        """A entrada principal `texto` entra no indice (o intervalo de letras do \\p)."""
        if not self.letras:
            return True
        letra = sem_acento(texto)[:1].upper()
        return letra.isalpha() and self.letras[0] <= letra <= self.letras[1]


_LETRAS = re.compile(r"^\s*([A-Za-z])\s*(?:-\s*([A-Za-z])\s*)?$")
#: Opcao do INDEX -> campo de `Opcoes` com o separador que ela traz.
_SEPARADORES = {"e": "sep_entrada", "l": "sep_paginas", "g": "sep_trecho", "k": "sep_consulte"}


def opcoes_da_instrucao(instrucao: str) -> Opcoes:
    partes = _pedacos(instrucao)
    valores: dict = {}
    for k, (especie, valor) in enumerate(partes):
        if especie != "opcao":
            continue
        arg = partes[k + 1][1] if k + 1 < len(partes) and partes[k + 1][0] == "texto" else None
        if valor == "h" and arg is not None:
            valores["cabecalho"] = arg.strip() != ""
        elif valor == "c" and arg is not None and arg.strip().isdigit():
            valores["colunas"] = int(arg.strip())
        elif valor == "f" and arg is not None:
            valores["tipo"] = limpar_texto(_desfazer_barras(arg))
        elif valor == "r":
            valores["em_linha"] = True
        elif valor == "b" and arg is not None:
            valores["marcador"] = arg.strip()
        elif valor == "p" and arg is not None:
            m = _LETRAS.match(_desfazer_barras(arg))
            if m:
                a = m.group(1).upper()
                z = (m.group(2) or m.group(1)).upper()
                valores["letras"] = (min(a, z), max(a, z))
        elif valor in _SEPARADORES and arg is not None:
            valores[_SEPARADORES[valor]] = _desfazer_barras(arg)
    return Opcoes(**valores)


def reconstruivel(instrucao: str) -> str:
    """"" se o EditDoc sabe refazer este indice; senao, o motivo (para a barra de status)."""
    partes = _pedacos(instrucao)
    for k, (especie, valor) in enumerate(partes):
        if especie != "opcao":
            continue
        arg = partes[k + 1][1] if k + 1 < len(partes) and partes[k + 1][0] == "texto" else None
        if valor == "h" and (arg is None or arg.strip().upper() not in ("", "A")):
            return ("Este índice usa um cabeçalho de grupo (\\h) que o EditDoc não reconstrói. "
                    "O índice continua como está.")
        if valor in _NAO_ENTENDIDAS:
            return (f"Este índice usa a opção \\{valor}, que o EditDoc não reconstrói. "
                    "O índice continua como está.")
    return ""


# -- as entradas e a ordem ------------------------------------------------------------------------

def sem_acento(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", texto) if not unicodedata.combining(c))


def chave_de_ordem(texto: str) -> tuple:
    """Como o indice ordena: os que nao comecam por letra antes, depois sem acento e sem caixa."""
    plano = sem_acento(texto).casefold()
    return (0 if not plano[:1].isalpha() else 1, plano, texto)


def letra_do_grupo(texto: str) -> str:
    """A letra do cabecalho do grupo da entrada ("Ágata" -> "A"); GRUPO_SIMBOLOS se nao e' letra."""
    primeira = sem_acento(texto)[:1]
    return primeira.upper() if primeira.isalpha() else GRUPO_SIMBOLOS


@dataclass(frozen=True)
class Marca:
    """Um XE do documento com a pagina onde ele esta' (ou, com `\\r`, o trecho)."""
    xe: Xe
    pagina: str
    pagina_fim: str = ""


@dataclass(frozen=True)
class Pagina:
    texto: str
    negrito: bool = False
    italico: bool = False


@dataclass(frozen=True)
class Linha:
    """Uma linha do indice. `nivel` 0 e' o cabecalho do grupo (so' o texto). Com `\\r`, `subs` sao
    as subentradas que ficam na mesma linha (cada uma com as suas)."""
    nivel: int
    texto: str
    paginas: tuple = ()
    consulte: str = ""
    subs: tuple = ()


@dataclass
class _No:
    texto: str
    filhos: dict = field(default_factory=dict)
    paginas: list = field(default_factory=list)
    consultes: list = field(default_factory=list)


def _texto_da_pagina(m: Marca, separador: str = SEPARADOR_DE_TRECHO) -> str:
    if m.pagina_fim and m.pagina_fim != m.pagina:
        return f"{m.pagina}{separador}{m.pagina_fim}"
    return m.pagina


def _ordenados(filhos: dict) -> list:
    return sorted(filhos.values(), key=lambda n: chave_de_ordem(n.texto))


def _com_subentradas(no: "_No", nivel: int) -> Linha:
    """A linha do no' com as subentradas dentro dela (`\\r`)."""
    return Linha(nivel, no.texto, tuple(no.paginas), "; ".join(no.consultes),
                 tuple(_com_subentradas(f, nivel + 1) for f in _ordenados(no.filhos)))


def _achatar(filhos: dict, nivel: int, saida: list, opcoes: Opcoes, ultimo: list) -> None:
    for no in _ordenados(filhos):
        if nivel == 1 and not opcoes.aceita(no.texto):
            continue
        if nivel == 1 and opcoes.cabecalho:
            letra = letra_do_grupo(no.texto)
            if letra != ultimo[0]:
                saida.append(Linha(0, letra))
                ultimo[0] = letra
        if opcoes.em_linha:
            saida.append(_com_subentradas(no, nivel))
            continue
        saida.append(Linha(nivel, no.texto, tuple(no.paginas), "; ".join(no.consultes)))
        _achatar(no.filhos, nivel + 1, saida, opcoes, ultimo)


def montar_linhas(marcas: list[Marca], opcoes: Opcoes) -> list[Linha]:
    """As linhas do indice: as entradas juntas (pela caixa), com as paginas na ordem do documento
    (sem repetir), em ordem alfabetica, com o cabecalho de cada grupo se pedido. So' o XE do tipo do
    indice (`\\f`; sem ele, o XE sem tipo) entra; `\\p` limita pelas letras; com `\\r` as subentradas
    vao dentro da linha da entrada."""
    raiz: dict = {}
    tipo = opcoes.tipo.casefold()
    for m in marcas[:MARCAS_MAXIMAS]:
        if m.xe.tipo.casefold() != tipo:
            continue
        filhos = raiz
        no = None
        for texto in m.xe.niveis:
            no = filhos.setdefault(texto.casefold(), _No(texto))
            filhos = no.filhos
        if no is None:
            continue
        if m.xe.consulte:
            if m.xe.consulte not in no.consultes:
                no.consultes.append(m.xe.consulte)
            continue
        texto = _texto_da_pagina(m, opcoes.sep_trecho)
        for i, p in enumerate(no.paginas):
            if p.texto == texto:
                no.paginas[i] = Pagina(texto, p.negrito or m.xe.negrito,
                                       p.italico or m.xe.italico)
                break
        else:
            no.paginas.append(Pagina(texto, m.xe.negrito, m.xe.italico))
    saida: list[Linha] = []
    _achatar(raiz, 1, saida, opcoes, [""])
    return saida


def quantas_entradas(linhas) -> int:
    """As entradas (os cabecalhos de grupo nao contam; as subentradas em linha, sim)."""
    return sum(1 + quantas_entradas(x.subs) for x in linhas if x.nivel > 0)


# -- os paragrafos --------------------------------------------------------------------------------

def _runs_da_linha(linha: Linha, o: Opcoes) -> list[Run]:
    """O texto da linha: a entrada, os separadores, as paginas e (`\\r`) as subentradas."""
    runs = [Run(texto=linha.texto)]
    if linha.paginas:
        if o.sep_entrada:
            runs.append(Run(texto=o.sep_entrada))
        for i, p in enumerate(linha.paginas):
            if i and o.sep_paginas:
                runs.append(Run(texto=o.sep_paginas))
            runs.append(Run(texto=p.texto, negrito=True if p.negrito else None,
                            italico=True if p.italico else None))
    if linha.consulte:
        if o.sep_consulte:
            runs.append(Run(texto=o.sep_consulte))
        runs.append(Run(texto=linha.consulte))
    if linha.subs:
        runs.append(Run(texto=SEPARADOR_EM_LINHA))
        for i, sub in enumerate(linha.subs):
            if i:
                runs.append(Run(texto=SEPARADOR_ENTRE_SUBENTRADAS))
            runs += _runs_da_linha(sub, o)
    return runs


def paragrafo_da_linha(linha: Linha, estilos: dict, estilo_cabecalho: str | None,
                       opcoes: Opcoes | None = None) -> Paragrafo:
    """O paragrafo de uma linha (sem a marca do inicio do indice)."""
    if linha.nivel == 0:
        return Paragrafo(runs=[Run(texto=linha.texto)], estilo=estilo_cabecalho)
    return Paragrafo(runs=_runs_da_linha(linha, opcoes or Opcoes()), estilo=estilos.get(linha.nivel))


def niveis_usados(linhas: list[Linha]) -> list[int]:
    return sorted({x.nivel for x in linhas if x.nivel > 0}) or [1]


def paragrafos_do_indice(linhas: list[Linha], estilos: dict, estilo_cabecalho: str | None,
                         estilo_vazio: str | None = None,
                         opcoes: Opcoes | None = None) -> list[Paragrafo]:
    """Os paragrafos das linhas. `estilos`: nivel -> id do estilo "index N". Sem entrada nenhuma,
    um paragrafo com o aviso."""
    if not linhas:
        return [Paragrafo(runs=[Run(texto=SEM_ENTRADAS, negrito=True)], estilo=estilo_vazio)]
    return [paragrafo_da_linha(x, estilos, estilo_cabecalho, opcoes)
            for x in linhas[:LINHAS_MAXIMAS]]


def marca_de_inicio(instrucao: str) -> MarcaCampo:
    return MarcaCampo("inicio", campo_indice(instrucao))
