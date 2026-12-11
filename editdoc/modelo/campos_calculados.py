"""Campos que o F9 recalcula alem de SEQ, REF e PAGEREF (campos2): DATE, TIME, NUMWORDS, NUMCHARS,
NUMPAGES, PAGE e SECTIONPAGES (os que ficaram como campo comum), IF e COMPARE. Sem Qt e sem lxml.

So' o que e' seguro e deterministico (`resultado` devolve None, e o campo fica como veio, em qualquer
duvida):

- DATE e TIME: a data e a hora de agora (o relogio vem de fora, para o teste). `\\@ "formato"`, o
  formato de data e hora do Word em portugues do Brasil: `d dd ddd dddd` (dia, dia da semana), `M MM
  MMM MMMM`, `yy yyyy`, `H HH` (24 h), `h hh` (12 h), `m mm`, `s ss`, `AM/PM am/pm A/P a/p`; texto
  entre aspas simples (`'de'`) ou depois de barra e os separadores (`/ . - : , espaco`) saem como
  estao. Sem `\\@`: `dd/MM/yyyy` (DATE) e `HH:mm` (TIME). Letra que o formato nao conhece, `\\l`, `\\s`,
  `\\u`, `\\h` e `\\*` que nao seja MERGEFORMAT, CHARFORMAT, Upper, Lower, FirstCap ou Caps: o campo
  fica como veio.
- NUMWORDS e NUMCHARS: as palavras e os caracteres (sem espacos) da contagem do EditDoc
  (`edicao/estatisticas.py`); NUMPAGES, PAGE e SECTIONPAGES: o valor do layout, na pagina do campo
  (`modelo/campos.valor_do_campo`, com `\\* roman` etc.).
- IF e COMPARE: `IF expr1 op expr2 "verdadeiro" "falso"` com `= <> < > <= >=` (com numeros nos dois
  lados a conta e' numerica; senao o texto, sem caixa, e `=`/`<>` aceitam `?` e `*`). Os dois lados,
  os textos e os campos de dentro (`{ REF x }`) so' valem se ja' tem resultado: REF, PAGEREF, SEQ,
  MERGEFIELD (nao o «Campo» de antes de mesclar), NUMPAGES, NUMWORDS, NUMCHARS, DATE e TIME.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime
from typing import Callable

from editdoc.modelo.campos import tipo_do_campo
from editdoc.modelo.documento import Campo

#: Os campos que `resultado` sabe calcular.
TIPOS = ("DATE", "TIME", "NUMWORDS", "NUMCHARS", "NUMPAGES", "PAGE", "SECTIONPAGES", "IF",
         "COMPARE", "CITATION")
#: Campos de dentro de um IF cujo resultado guardado vale.
_ALINHADOS = ("REF", "PAGEREF", "SEQ", "MERGEFIELD", "NUMPAGES", "NUMWORDS", "NUMCHARS", "DATE",
              "TIME")
#: Formato de data e de hora do Word, quando o campo nao pede um.
FORMATO_DATA = "dd/MM/yyyy"
FORMATO_HORA = "HH:mm"
MESES = ("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro")
MESES_CURTOS = ("jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez")
DIAS = ("segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado",
        "domingo")
DIAS_CURTOS = ("seg", "ter", "qua", "qui", "sex", "sáb", "dom")
#: Caracteres que o formato deixa passar sem aspas.
_SEPARADORES = set("/.-:,;()[]_  #%&+=<>!?*|~@$^")
#: Instrucao mais longa do que isso nao e' calculada.
INSTRUCAO_MAXIMA = 512
#: No `=` e no `<>`, mais `*` do que isso no padrao: nao se calcula (a busca cresce com eles).
ESTRELAS_MAXIMAS = 3

_FORMATOS_GERAIS = {"mergeformat", "charformat", "upper", "lower", "firstcap", "caps"}
_FORMATOS_DE_NUMERO = {"roman", "alphabetic", "arabic"}


@dataclass
class Contexto:
    """O que o calculo precisa saber do documento. Cada funcao e' chamada so' se o campo a pede."""
    agora: Callable[[], datetime]
    palavras: Callable[[], int]
    caracteres: Callable[[], int]
    #: (instrucao, posicao do campo) -> o valor de PAGE, NUMPAGES ou SECTIONPAGES ali
    valor_de_pagina: Callable[[str, int], str]
    #: o texto de um CITATION (`edicao/citacoes.resolvedor`); None = o editor nao tem fontes
    citacao: Callable[[Campo], str | None] | None = None


# -- leitura da instrucao -------------------------------------------------------------------------

def _tokens(texto: str) -> list[tuple[str, str]] | None:
    """("q", texto entre aspas), ("b", palavra solta) e ("o", letra da opcao `\\x`) da instrucao.
    None se as aspas nao fecham."""
    s, n, i = texto, len(texto), 0
    saida: list[tuple[str, str]] = []
    while i < n:
        c = s[i]
        if c.isspace():
            i += 1
        elif c == "\\" and i + 1 < n and s[i + 1].isalpha() or (c == "\\" and i + 1 < n
                                                                and s[i + 1] in "@*#"):
            saida.append(("o", s[i + 1]))
            i += 2
        elif c == '"':
            j, buf = i + 1, []
            while j < n and s[j] != '"':
                if s[j] == "\\" and j + 1 < n and s[j + 1] in '"\\':
                    buf.append(s[j + 1])
                    j += 2
                else:
                    buf.append(s[j])
                    j += 1
            if j >= n:
                return None
            saida.append(("q", "".join(buf)))
            i = j + 1
        else:
            j = i
            while j < n and not s[j].isspace():
                j += 1
            saida.append(("b", s[i:j]))
            i = j
    return saida


def _opcoes(tokens: list[tuple[str, str]]) -> tuple[dict, list[tuple[str, str]]]:
    """(as opcoes, os tokens que sobram, sem a palavra do campo e sem opcao). As opcoes sao
    {letra: argumento ou None}; o argumento de `\\@`, `\\*` e `\\#` e' o token seguinte, e `\\*` pode vir
    mais de uma vez (a chave "*" guarda a lista)."""
    opcoes: dict = {}
    sobra: list[tuple[str, str]] = []
    k = 1
    while k < len(tokens):
        tipo, valor = tokens[k]
        k += 1
        if tipo != "o":
            sobra.append((tipo, valor))
            continue
        arg = None
        if valor in "@*#" and k < len(tokens) and tokens[k][0] != "o":
            arg = tokens[k][1]
            k += 1
        if valor == "*":
            opcoes.setdefault("*", []).append(arg or "")
        else:
            opcoes[valor] = arg
    return opcoes, sobra


def _formato_geral(opcoes: dict) -> tuple[bool, str]:
    """(entende, o formato geral pedido por `\\*`: "", "upper", "lower", "firstcap" ou "caps"). Todo
    `\\*` tem de ser um dos que o EditDoc conhece."""
    escolhido = ""
    for arg in opcoes.get("*", ()):
        nome = arg.casefold()
        if nome not in _FORMATOS_GERAIS:
            return False, ""
        if nome in ("upper", "lower", "firstcap", "caps") and not escolhido:
            escolhido = nome
    return True, escolhido


def _aplicar_geral(texto: str, formato: str) -> str:
    if formato == "upper":
        return texto.upper()
    if formato == "lower":
        return texto.lower()
    if formato == "caps":
        return " ".join(p[:1].upper() + p[1:].lower() for p in texto.split(" "))
    if formato == "firstcap":
        return texto[:1].upper() + texto[1:].lower()
    return texto


# -- data e hora ----------------------------------------------------------------------------------

def formatar_data(dt: datetime, formato: str) -> str | None:
    """A data e hora no formato do Word, em portugues; None se o formato tem letra que o EditDoc nao
    conhece (o campo fica como veio)."""
    saida: list[str] = []
    i, n = 0, len(formato)
    while i < n:
        c = formato[i]
        if c == "'":
            j = formato.find("'", i + 1)
            if j < 0:
                return None
            saida.append(formato[i + 1:j])
            i = j + 1
            continue
        if c == "\\" and i + 1 < n:
            saida.append(formato[i + 1])
            i += 2
            continue
        if formato[i:i + 5].upper() == "AM/PM":
            meio = "AM" if dt.hour < 12 else "PM"
            saida.append(meio if formato[i] == "A" else meio.lower())
            i += 5
            continue
        if formato[i:i + 3].upper() == "A/P":
            meio = "A" if dt.hour < 12 else "P"
            saida.append(meio if formato[i] == "A" else meio.lower())
            i += 3
            continue
        if c in _SEPARADORES:
            saida.append(c)
            i += 1
            continue
        if not c.isalpha() or c not in "dMyHhmsa":
            return None
        j = i
        while j < n and formato[j] == c:
            j += 1
        k = j - i
        i = j
        if c == "d":
            if k == 1:
                saida.append(str(dt.day))
            elif k == 2:
                saida.append(f"{dt.day:02d}")
            elif k == 3:
                saida.append(DIAS_CURTOS[dt.weekday()])
            elif k == 4:
                saida.append(DIAS[dt.weekday()])
            else:
                return None
        elif c == "M":
            if k == 1:
                saida.append(str(dt.month))
            elif k == 2:
                saida.append(f"{dt.month:02d}")
            elif k == 3:
                saida.append(MESES_CURTOS[dt.month - 1])
            elif k == 4:
                saida.append(MESES[dt.month - 1])
            else:
                return None
        elif c == "y":
            if k == 2:
                saida.append(f"{dt.year % 100:02d}")
            elif k == 4:
                saida.append(f"{dt.year:04d}")
            else:
                return None
        elif c in "Hhms":
            if k > 2:
                return None
            valor = {"H": dt.hour, "h": (dt.hour % 12) or 12, "m": dt.minute, "s": dt.second}[c]
            saida.append(f"{valor:02d}" if k == 2 else str(valor))
        else:
            return None
    return "".join(saida)


def _data_ou_hora(tipo: str, opcoes: dict, ctx: Contexto) -> str | None:
    if any(o in opcoes for o in ("l", "s", "u", "h", "#")):
        return None
    formato = opcoes.get("@") or (FORMATO_DATA if tipo == "DATE" else FORMATO_HORA)
    return formatar_data(ctx.agora(), formato)


# -- IF e COMPARE ---------------------------------------------------------------------------------

_NUMERO = re.compile(r"^[+-]?\d+(?:[.,]\d+)?$")
_OPERADORES = ("=", "<>", "<", ">", "<=", ">=")


def _numero(texto: str) -> float | None:
    texto = texto.strip()
    return float(texto.replace(",", ".")) if _NUMERO.match(texto) else None


def _casa(texto: str, padrao: str) -> bool | None:
    """`texto` e' igual a `padrao` (sem caixa), com `?` por um caractere e `*` por qualquer trecho.
    None se o padrao tem asterisco demais."""
    if padrao.count("*") > ESTRELAS_MAXIMAS or len(padrao) > 255 or len(texto) > 4096:
        return None
    regex = "".join(".*" if c == "*" else "." if c == "?" else re.escape(c) for c in padrao)
    return re.fullmatch(regex, texto, flags=re.IGNORECASE | re.DOTALL) is not None


def comparar(a: str, operador: str, b: str) -> bool | None:
    """O resultado de `a operador b`: numerico se os dois sao numeros, senao de texto (sem caixa).
    None se nao da' para dizer."""
    na, nb = _numero(a), _numero(b)
    if na is not None and nb is not None:
        x, y = na, nb
    elif operador in ("=", "<>"):
        casou = _casa(a, b)
        if casou is None:
            return None
        return casou if operador == "=" else not casou
    else:
        x, y = a.casefold(), b.casefold()
    return {"=": x == y, "<>": x != y, "<": x < y, ">": x > y, "<=": x <= y, ">=": x >= y}[operador]


def _codigo_plano(campo: Campo) -> str | None:
    """A instrucao com cada campo de dentro trocado pelo resultado dele (entre aspas, se esta' fora
    delas). None se algum nao esta' resolvido."""
    saida: list[str] = []
    dentro = False
    for pedaco in campo.codigo:
        if isinstance(pedaco, Campo):
            tipo = pedaco.tipo()
            texto = pedaco.resultado
            if (tipo not in _ALINHADOS or not texto.strip() or '"' in texto or "\n" in texto
                    or texto.lstrip().startswith(("Erro!", "«", "{"))):
                return None
            saida.append(texto if dentro else f'"{texto}"')
            continue
        s = str(pedaco)
        saida.append(s)
        k = 0
        while k < len(s):  # aspas que abrem e fecham (a barra escapa a seguinte)
            if s[k] == "\\" and k + 1 < len(s):
                k += 2
                continue
            if s[k] == '"':
                dentro = not dentro
            k += 1
    return "".join(saida)


def _se_ou_comparar(campo: Campo, tipo: str) -> str | None:
    plano = _codigo_plano(campo)
    if plano is None or len(plano) > INSTRUCAO_MAXIMA:
        return None
    tokens = _tokens(plano)
    if tokens is None:
        return None
    tokens = [t for t in tokens if t[0] != "o" or t[1] == "*"]
    opcoes, sobra = _opcoes(tokens)
    ok, geral = _formato_geral(opcoes)
    if not ok:
        return None
    esperados = 5 if tipo == "IF" else 3
    if len(sobra) != esperados:
        return None
    if sobra[1][0] != "b" or sobra[1][1] not in _OPERADORES:
        return None
    verdade = comparar(sobra[0][1], sobra[1][1], sobra[2][1])
    if verdade is None:
        return None
    if tipo == "COMPARE":
        texto = "1" if verdade else "0"
    else:
        texto = sobra[3][1] if verdade else sobra[4][1]
    return _aplicar_geral(texto, geral)


# -- o resultado ----------------------------------------------------------------------------------

def resultado(campo: Campo, posicao: int, ctx: Contexto) -> str | None:
    """O texto que o campo mostra agora; None se o EditDoc nao calcula este campo (ou nao com
    seguranca): ele fica como veio. `posicao`: onde o campo comeca no documento (a pagina dele)."""
    tipo = campo.tipo()
    if tipo not in TIPOS:
        return None
    instrucao = campo.instrucao()
    if len(instrucao) > INSTRUCAO_MAXIMA:
        return None
    if tipo in ("IF", "COMPARE"):
        return _se_ou_comparar(campo, tipo)
    if tipo == "CITATION":
        return ctx.citacao(campo) if ctx.citacao is not None else None
    if any(not isinstance(p, str) for p in campo.codigo):
        return None  # campo dentro do codigo (so' o IF e o COMPARE entendem)
    tokens = _tokens(instrucao)
    if tokens is None:
        return None
    opcoes, sobra = _opcoes(tokens)
    if tipo in ("PAGE", "NUMPAGES", "SECTIONPAGES"):
        normal = " ".join(instrucao.split())
        if sobra or set(opcoes) - {"*"} or tipo_do_campo(normal) is None:
            return None
        if any(a.casefold() not in _FORMATOS_DE_NUMERO and a.casefold() not in _FORMATOS_GERAIS
               for a in opcoes.get("*", ())):
            return None
        return ctx.valor_de_pagina(normal, posicao)
    if sobra:
        return None
    ok, geral = _formato_geral(opcoes)
    if not ok:
        return None
    if tipo in ("DATE", "TIME"):
        texto = _data_ou_hora(tipo, opcoes, ctx)
    elif tipo == "NUMWORDS" and set(opcoes) <= {"*"}:
        texto = str(ctx.palavras())
    elif tipo == "NUMCHARS" and set(opcoes) <= {"*"}:
        texto = str(ctx.caracteres())
    else:
        return None
    return None if texto is None else _aplicar_geral(texto, geral)
