"""Inserir > Simbolo: os blocos de caracteres do Unicode, a grade e os recentes. Sem Qt.

A grade de cada bloco so' leva caractere atribuido e que se escreve (sem controle, sem substituto,
sem uso privado, sem nao-atribuido). O nome do caractere vem do `unicodedata` (em ingles, o nome
oficial do Unicode) e aparece junto do codigo `U+XXXX`.
"""

from __future__ import annotations

import unicodedata

#: (nome do bloco, primeiro codigo, ultimo codigo), na ordem do dialogo.
BLOCOS = (
    ("Latim básico", 0x20, 0x7E),
    ("Latim-1 suplemento", 0xA0, 0xFF),
    ("Latim estendido-A", 0x100, 0x17F),
    ("Latim estendido-B", 0x180, 0x24F),
    ("Letras gregas", 0x370, 0x3FF),
    ("Cirílico", 0x400, 0x4FF),
    ("Pontuação geral", 0x2000, 0x206F),
    ("Sobrescritos e subscritos", 0x2070, 0x209F),
    ("Símbolos de moeda", 0x20A0, 0x20CF),
    ("Símbolos tipo letra", 0x2100, 0x214F),
    ("Formas numéricas", 0x2150, 0x218F),
    ("Setas", 0x2190, 0x21FF),
    ("Operadores matemáticos", 0x2200, 0x22FF),
    ("Símbolos técnicos diversos", 0x2300, 0x23FF),
    ("Caracteres de desenho de caixa", 0x2500, 0x257F),
    ("Formas geométricas", 0x25A0, 0x25FF),
    ("Símbolos diversos", 0x2600, 0x26FF),
    ("Dingbats", 0x2700, 0x27BF),
)
#: Quantos simbolos recentes o dialogo guarda.
RECENTES_MAXIMO = 16
#: Categorias do Unicode que nao entram na grade: controle, formato, substituto, uso privado,
#: nao atribuido e separadores que nao sao o espaco comum (o espaco inseparavel entra: e' simbolo).
_FORA = {"Cc", "Cs", "Co", "Cn"}


def escrevivel(codigo: int) -> bool:
    if not 0x20 <= codigo <= 0x10FFFF or 0xD800 <= codigo <= 0xDFFF:
        return False
    return unicodedata.category(chr(codigo)) not in _FORA


def caracteres_do_bloco(indice: int) -> list[int]:
    """Os codigos do bloco `indice` (de `BLOCOS`) que se escrevem, na ordem."""
    if not 0 <= indice < len(BLOCOS):
        return []
    _nome, a, b = BLOCOS[indice]
    return [c for c in range(a, b + 1) if escrevivel(c)]


def bloco_do_caractere(codigo: int) -> int | None:
    """O indice do bloco que tem o codigo, ou None."""
    for i, (_n, a, b) in enumerate(BLOCOS):
        if a <= codigo <= b:
            return i
    return None


def nome_do_caractere(codigo: int) -> str:
    """"U+00E9  LATIN SMALL LETTER E WITH ACUTE" (o nome do Unicode, em ingles)."""
    try:
        nome = unicodedata.name(chr(codigo))
    except (ValueError, OverflowError):
        nome = ""
    espaco = "SPACE" if codigo == 0x20 and not nome else ""
    return f"U+{codigo:04X}  {nome or espaco}".rstrip()


def ler_codigo(texto: str) -> int | None:
    """O codigo escrito em hexadecimal ("00E9", "U+00e9", "0x2022"), ou None se nao vale."""
    t = (texto or "").strip().upper().replace("U+", "").replace("0X", "")
    if not t or len(t) > 6:
        return None
    try:
        codigo = int(t, 16)
    except ValueError:
        return None
    return codigo if escrevivel(codigo) else None


def com_recente(recentes: list[int], codigo: int, maximo: int = RECENTES_MAXIMO) -> list[int]:
    """A lista de recentes com `codigo` na frente (sem repetir), no maximo `maximo`."""
    return ([codigo] + [c for c in recentes if c != codigo])[:maximo]


def recentes_validos(valores) -> list[int]:
    """So' os codigos inteiros que se escrevem (a lista vem de um arquivo de configuracao)."""
    saida: list[int] = []
    for v in valores if isinstance(valores, list) else []:
        if type(v) is int and escrevivel(v) and v not in saida:
            saida.append(v)
    return saida[:RECENTES_MAXIMO]
