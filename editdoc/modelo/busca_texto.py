"""Busca em texto (0.1.42): o padrao, os caracteres especiais do Word e os limites. Sem Qt.

O padrao e' sempre uma expressao regular do Python (`re`): no modo simples o texto digitado vira
uma, com os caracteres especiais do Word (`^p` paragrafo, `^t` tabulacao, `^l` quebra de linha,
`^^` o proprio acento circunflexo, `^#` um algarismo, `^$` uma letra); no modo "expressao
regular" o texto vai como esta' (e o `^`/`$` valem por paragrafo).

O texto de busca de um documento e' o dos blocos, com `\\n` no lugar do fim de paragrafo e
`\\x00` onde o fim do bloco nao e' um fim de paragrafo de verdade (fim de celula, de tabela):
assim `^p` e `\\n` nao atravessam celula nem tabela. A busca anda em JANELAS de blocos, nunca
sobre o documento inteiro de uma vez, e confere o prazo entre uma janela e a outra.

Limites contra o backtracking catastrofico (o `re` nao se interrompe no meio de uma chamada):
tamanho do padrao, repeticoes aninhadas e alternativas que comecam igual dentro de uma repeticao
sem limite sao recusadas antes de rodar, com mensagem. E' um filtro do que e' conhecido, nao uma
prova: o prazo vale entre janelas.
"""

from __future__ import annotations

import bisect
import re
import time
from collections.abc import Callable, Iterator
from dataclasses import dataclass

try:  # 3.11+: o analisador do proprio `re`, para olhar a forma do padrao
    from re import _constants as _const
    from re import _parser as _analise
except ImportError:  # pragma: no cover - outra versao do Python: sem o filtro de forma
    _const = None
    _analise = None

TAMANHO_MAXIMO_PADRAO = 500
TAMANHO_MAXIMO_SUBSTITUTO = 5000
#: Repeticao com limite ({n,m}) acima disto e' recusada.
REPETICAO_MAXIMA = 1000
#: Caracteres de uma janela de busca (um bloco maior que isto e' uma janela so').
JANELA_CARACTERES = 60_000
#: Blocos a mais no fim da janela, para um casamento que atravessa paragrafos.
BLOCOS_DE_FOLGA = 3
#: Prazo (s) de uma busca que o usuario espera (Proxima, Anterior, Substituir tudo).
PRAZO_PADRAO_S = 2.0

OBJETO = "\ufffc"
QUEBRA_DE_LINHA = "\u2028"


class ErroDeBusca(Exception):
    """Padrao ou substituto que nao serve. A mensagem e' texto de tela (pt-BR)."""


class TempoEsgotado(Exception):
    """A busca passou do prazo (documento muito grande ou padrao pesado)."""


class Prazo:
    def __init__(self, segundos: float | None = PRAZO_PADRAO_S) -> None:
        self.fim = None if not segundos else time.monotonic() + float(segundos)

    def conferir(self) -> None:
        if self.fim is not None and time.monotonic() > self.fim:
            raise TempoEsgotado()


# -- padrao ---------------------------------------------------------------------------------

_MENSAGENS_DO_RE = (
    ("unterminated character set", "falta o ] que fecha o conjunto de caracteres"),
    ("missing ), unterminated subpattern", "falta o ) que fecha o grupo"),
    ("unbalanced parenthesis", "há um ) sem o ( que o abre"),
    ("nothing to repeat", "não há o que repetir antes do quantificador (*, + ou ?)"),
    ("multiple repeat", "quantificadores repetidos em sequência"),
    ("bad escape", "sequência com \\ inválida"),
    ("invalid group reference", "referência a um grupo que não existe"),
    ("unknown extension", "construção (? desconhecida"),
    ("look-behind requires fixed-width pattern", "o (?<=...) e o (?<!...) exigem largura fixa"),
    ("bad character range", "intervalo de caracteres inválido"),
    ("min repeat greater than max repeat", "o mínimo da repetição é maior que o máximo"),
    ("unterminated name", "falta o > que fecha o nome do grupo"),
    ("bad group name", "nome de grupo inválido"),
    ("redefinition of group name", "nome de grupo repetido"),
    ("missing group name", "falta o nome do grupo"),
    ("unknown group name", "grupo com esse nome não existe"),
    ("cannot refer to an open group", "referência a um grupo que ainda não fechou"),
    ("unexpected end of regular expression", "a expressão termina no meio de uma construção"),
    ("incomplete escape", "sequência \\ incompleta"),
)


def _traduzir(msg: str) -> str:
    for ingles, portugues in _MENSAGENS_DO_RE:
        if msg.startswith(ingles):
            return portugues
    return msg


def _fonte_do_modo_simples(texto: str) -> str:
    """O texto digitado no modo simples, com os caracteres especiais do Word, como fonte de `re`."""
    saida: list[str] = []
    i = 0
    n = len(texto)
    while i < n:
        c = texto[i]
        if c == "^" and i + 1 < n:
            seguinte = texto[i + 1]
            if seguinte == "^":
                saida.append(re.escape("^"))
            elif seguinte == "p":
                saida.append("\n")
            elif seguinte == "t":
                saida.append("\t")
            elif seguinte == "l":
                saida.append(QUEBRA_DE_LINHA)
            elif seguinte == "#":
                saida.append(r"\d")
            elif seguinte == "$":
                saida.append(r"[^\W\d_]")
            else:
                saida.append(re.escape(c + seguinte))
            i += 2
            continue
        saida.append(re.escape(c))
        i += 1
    return "".join(saida)


def _filhos(av) -> Iterator:
    """Os sub-padroes (SubPattern) dentro dos argumentos de um no do analisador do `re`."""
    if _analise is None:
        return
    if isinstance(av, _analise.SubPattern):
        yield av
    elif isinstance(av, (tuple, list)):
        for x in av:
            yield from _filhos(x)


def _primeiro(ramo) -> object:
    """O que o ramo comeca exigindo: o caractere literal, ou None quando pode ser qualquer um."""
    for op, av in ramo:
        if op == _const.LITERAL:
            return av
        if op == _const.SUBPATTERN:
            return _primeiro(av[-1])
        return None
    return None


def _conferir_forma(padrao: str, flags: int) -> None:
    """Recusa as formas conhecidas de backtracking exponencial (ver o topo do modulo)."""
    if _analise is None or _const is None:
        return
    try:
        arvore = _analise.parse(padrao, flags)
    except Exception:  # noqa: BLE001 - quem compila acusa o erro com a mensagem certa
        return
    repeticoes = (_const.MAX_REPEAT, _const.MIN_REPEAT)
    posessivo = getattr(_const, "POSSESSIVE_REPEAT", None)
    if posessivo is not None:
        repeticoes += (posessivo,)

    def andar(no, em_ilimitada: bool) -> None:
        for op, av in no:
            ilimitada = False
            if op in repeticoes:
                minimo, maximo, _sub = av
                if maximo != _const.MAXREPEAT and maximo > REPETICAO_MAXIMA or minimo > REPETICAO_MAXIMA:
                    raise ErroDeBusca(f"Repetição grande demais: use no máximo {REPETICAO_MAXIMA} "
                                      "nas chaves {n,m}.")
                ilimitada = maximo == _const.MAXREPEAT
                if ilimitada and em_ilimitada:
                    raise ErroDeBusca("A expressão repete uma repetição, como (a+)+ ou (.*)*, "
                                      "e pode travar o programa. Simplifique-a.")
            elif op == _const.BRANCH and em_ilimitada:
                ramos = av[1]
                inicios = [_primeiro(r) for r in ramos]
                if len(ramos) > 1 and (None in inicios or len(set(inicios)) < len(inicios)):
                    raise ErroDeBusca("A expressão repete alternativas que podem casar o mesmo "
                                      "texto, como (a|ab)+ ou (\\w|\\s)+, e pode travar o "
                                      "programa. Simplifique-a.")
            for filho in _filhos(av):
                # Cada volta da repeticao que COMECA por um caractere fixo, como (,\d+)*, nao tem
                # como dividir o texto de dois jeitos: nao e' o caso exponencial.
                ambigua = ilimitada and _primeiro(filho) is None
                andar(filho, em_ilimitada or ambigua)

    andar(arvore, False)


@dataclass(frozen=True)
class Padrao:
    """O padrao compilado e o que se precisa para expandir o substituto."""
    re: re.Pattern
    regex: bool

    @property
    def grupos(self) -> int:
        return self.re.groups


def compilar(texto: str, regex: bool = False, maiusculas: bool = False,
             palavra_inteira: bool = False) -> Padrao:
    """O padrao de busca. Levanta `ErroDeBusca` com a mensagem de tela se nao serve."""
    if not texto:
        raise ErroDeBusca("Digite o que localizar.")
    if len(texto) > TAMANHO_MAXIMO_PADRAO:
        raise ErroDeBusca(f"O texto a localizar passa de {TAMANHO_MAXIMO_PADRAO} caracteres.")
    fonte = texto if regex else _fonte_do_modo_simples(texto)
    if palavra_inteira:
        fonte = rf"(?<!\w)(?:{fonte})(?!\w)"
    flags = re.MULTILINE | (0 if maiusculas else re.IGNORECASE)
    if regex:
        _conferir_forma(fonte, flags)
    try:
        compilado = re.compile(fonte, flags)
    except re.error as erro:
        onde = f" (posição {erro.pos})" if getattr(erro, "pos", None) is not None else ""
        raise ErroDeBusca(f"Expressão regular inválida: {_traduzir(str(erro.msg))}{onde}.") from None
    except (RecursionError, OverflowError, ValueError, MemoryError):
        raise ErroDeBusca("Expressão regular complexa demais.") from None
    return Padrao(compilado, regex)


# -- substituto -----------------------------------------------------------------------------

_GRUPO = re.compile(r"\\(?:g<([^>]*)>|(\d{1,2}))")


def compilar_substituto(texto: str, padrao: Padrao) -> list:
    """O substituto em partes `("t", texto)` ou `("g", numero ou nome)`. No modo regex entram `\\1`..`\\99`,
    `\\g<nome>`, `\\0` (o trecho todo), `\\n` (paragrafo), `\\t` e `\\\\`; nos dois modos `^p`, `^t`,
    `^l` e `^^`. Grupo que nao existe e' erro (levanta `ErroDeBusca`)."""
    if len(texto) > TAMANHO_MAXIMO_SUBSTITUTO:
        raise ErroDeBusca(f"O texto de substituição passa de {TAMANHO_MAXIMO_SUBSTITUTO} "
                          "caracteres.")
    partes: list = []
    literal: list[str] = []

    def fechar() -> None:
        if literal:
            partes.append(("t", "".join(literal)))
            literal.clear()

    i, n = 0, len(texto)
    nomes = padrao.re.groupindex
    while i < n:
        c = texto[i]
        if c == "^" and i + 1 < n and texto[i + 1] in "^ptl":
            literal.append({"^": "^", "p": "\n", "t": "\t", "l": QUEBRA_DE_LINHA}[texto[i + 1]])
            i += 2
            continue
        if c == "\\" and padrao.regex and i + 1 < n:
            achado = _GRUPO.match(texto, i)
            if achado is not None:
                ref = achado.group(1) if achado.group(1) is not None else achado.group(2)
                if ref.isdigit():
                    numero = int(ref)
                    if numero > padrao.grupos:
                        raise ErroDeBusca(f"O substituto cita o grupo \\{numero}, mas a "
                                          f"expressão só tem {padrao.grupos}.")
                    fechar()
                    partes.append(("g", numero))
                elif ref in nomes:
                    fechar()
                    partes.append(("g", ref))
                else:
                    raise ErroDeBusca(f"O substituto cita o grupo \\g<{ref}>, que a "
                                      "expressão não define.")
                i = achado.end()
                continue
            seguinte = texto[i + 1]
            if seguinte in "nt\\":
                literal.append({"n": "\n", "t": "\t", "\\": "\\"}[seguinte])
                i += 2
                continue
        literal.append(c)
        i += 1
    fechar()
    return partes


def expandir(partes: list, casamento: re.Match) -> str:
    """O texto que entra no lugar do casamento."""
    saida = []
    for tipo, valor in partes:
        saida.append(valor if tipo == "t" else (casamento.group(valor) or ""))
    return "".join(saida)


# -- blocos e janelas -----------------------------------------------------------------------

class Blocos:
    """O texto de um documento em blocos: `(posicao, texto)` na ordem do documento."""

    __slots__ = ("posicoes", "textos", "fronteiras")

    def __init__(self, pares) -> None:
        """`pares`: `(posicao, texto)` ou `(posicao, texto, fronteira)`; `fronteira` e' True quando
        o fim do bloco e' fim de celula ou de tabela e nao um fim de paragrafo de verdade."""
        self.posicoes: list[int] = []
        self.textos: list[str] = []
        self.fronteiras: list[bool] = []
        for par in pares:
            self.posicoes.append(par[0])
            self.textos.append(par[1])
            self.fronteiras.append(bool(par[2]) if len(par) > 2 else False)

    def __len__(self) -> int:
        return len(self.posicoes)

    def indice_de(self, pos: int) -> int:
        return max(0, bisect.bisect_right(self.posicoes, pos) - 1)

    def separador(self, k: int) -> str:
        """Entre o bloco k e o seguinte: fim de paragrafo, ou `\\x00` no fim de celula e tabela."""
        if k + 1 < len(self.posicoes) and not self.fronteiras[k] and \
                self.posicoes[k + 1] ==self.posicoes[k] + len(self.textos[k]) + 1:
            return "\n"
        return "\x00"


@dataclass
class Casamento:
    ini: int
    fim: int
    m: re.Match


class _Janela:
    def __init__(self, bl: Blocos, a: int, b: int) -> None:
        fim = min(b + BLOCOS_DE_FOLGA, len(bl))
        partes: list[str] = []
        self.offs: list[int] = []
        o = 0
        for k in range(a, fim):
            self.offs.append(o)
            texto = bl.textos[k]
            partes.append(texto)
            o += len(texto)
            if k + 1 < fim:
                partes.append(bl.separador(k))
                o += 1
        self.texto = "".join(partes)
        self.bl, self.a = bl, a
        #: Os casamentos que COMECAM antes deste deslocamento sao desta janela.
        self.limite = self.offs[b - a] if b < fim else len(self.texto) + 1

    def pos(self, deslocamento: int) -> int:
        k = bisect.bisect_right(self.offs, deslocamento) - 1
        return self.bl.posicoes[self.a + k] + deslocamento - self.offs[k]

    def deslocamento(self, pos: int) -> int:
        """O deslocamento do texto da janela para a posicao do documento (dentro do 1o bloco)."""
        return max(0, min(pos - self.bl.posicoes[self.a], len(self.bl.textos[self.a]) + 1))


def _fim_adiante(bl: Blocos, a: int) -> int:
    n, total, b = len(bl), 0, a
    while b < n:
        total += len(bl.textos[b]) + 1
        b += 1
        if total >= JANELA_CARACTERES:
            break
    return b


def _inicio_atras(bl: Blocos, b: int) -> int:
    total, a = 0, b
    while a > 0:
        total += len(bl.textos[a - 1]) + 1
        a -= 1
        if total >= JANELA_CARACTERES:
            break
    return a


def _aceito(j: _Janela, m: re.Match, filtro: Callable[[int, int], bool] | None):
    if m.end() <= m.start() or OBJETO in m.group():
        return None
    ini, fim = j.pos(m.start()), j.pos(m.end())
    if filtro is not None and not filtro(ini, fim):
        return None
    return Casamento(ini, fim, m)


def _da_janela(padrao: Padrao, j: _Janela, de: int, filtro) -> Iterator[Casamento]:
    texto, regex = j.texto, padrao.re
    desloc = de
    while desloc <= len(texto):
        m = regex.search(texto, desloc)
        if m is None or m.start() >= j.limite:
            return
        c = _aceito(j, m, filtro)
        if c is not None:
            yield c
            desloc = max(m.end(), m.start() + 1)
        else:
            desloc = m.start() + 1


def adiante(padrao: Padrao, bl: Blocos, pos: int, prazo: Prazo | None = None,
            filtro: Callable[[int, int], bool] | None = None) -> Casamento | None:
    """O primeiro casamento que comeca em `pos` ou depois."""
    n = len(bl)
    if n == 0:
        return None
    a = bl.indice_de(pos)
    primeira = True
    while a < n:
        b = _fim_adiante(bl, a)
        j = _Janela(bl, a, b)
        for c in _da_janela(padrao, j, j.deslocamento(pos) if primeira else 0, filtro):
            if primeira and c.ini < pos:
                continue
            return c
        primeira = False
        a = b
        if prazo is not None:
            prazo.conferir()
    return None


def atras(padrao: Padrao, bl: Blocos, pos: int, prazo: Prazo | None = None,
          filtro: Callable[[int, int], bool] | None = None) -> Casamento | None:
    """O ultimo casamento que termina em `pos` ou antes."""
    n = len(bl)
    if n == 0:
        return None
    b = bl.indice_de(pos) + 1
    while b > 0:
        a = _inicio_atras(bl, b)
        j = _Janela(bl, a, b)
        ultimo = None
        for c in _da_janela(padrao, j, 0, filtro):
            if c.fim <= pos:
                ultimo = c
            elif c.ini >= pos:
                break
        if ultimo is not None:
            return ultimo
        b = a
        if prazo is not None:
            prazo.conferir()
    return None


def todos(padrao: Padrao, bl: Blocos, a: int = 0, b: int | None = None,
          filtro: Callable[[int, int], bool] | None = None,
          prazo: Prazo | None = None) -> Iterator[Casamento]:
    """Todos os casamentos dos blocos [a, b), na ordem. Gerador: com `prazo`, confere-o entre as
    janelas (levanta `TempoEsgotado`); sem ele, quem o consome fatia o trabalho."""
    n = len(bl) if b is None else min(b, len(bl))
    while a < n:
        fim = min(_fim_adiante(bl, a), n)
        j = _Janela(bl, a, fim)
        yield from _da_janela(padrao, j, 0, filtro)
        a = fim
        if prazo is not None:
            prazo.conferir()


def comeco_da_proxima_janela(bl: Blocos, a: int) -> int:
    """Onde termina a janela que comeca no bloco `a` (para quem fatia a varredura)."""
    return _fim_adiante(bl, a)
