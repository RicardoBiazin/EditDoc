"""Formula de tabela (0.1.48): o campo `=` do Word, como `= SUM(ABOVE) \\# "0,00"`. Sem Qt e sem lxml.

O avaliador e' um parser recursivo proprio: nunca `eval`, `exec` nem compilacao (o documento aberto
e' dado, nunca codigo). O que ele entende:

- numeros (`12`, `1,5`, `.5`, `1.5`; `%` depois do numero ou do parentese divide por 100) e os
  operadores `+ - * / ^`, com parenteses e `=  <>  <  >  <=  >=` (que dao 1 ou 0), `^` associando
  pela direita e mais forte que o sinal de menos da frente;
- referencias de celula como no Word: `A1`, `B3` (coluna em letras, linha a partir de 1) e faixas
  `A1:B3`; a celula vazia ou sem numero vale 0 numa conta e e' ignorada numa funcao;
- direcoes `ABOVE`, `BELOW`, `LEFT` e `RIGHT`, so' como argumento de funcao: percorrem a coluna ou a
  linha a partir da vizinha, pulam a celula de texto e param na primeira celula vazia (o `SUM(ABOVE)`
  do Word);
- funcoes `SUM AVERAGE MIN MAX COUNT PRODUCT` (varios argumentos, separados por `;` ou, quando nao
  ha' numero decimal no meio, por `,`), `ABS INT SIGN MOD ROUND IF`.

Erros viram o texto que o Word mostra no lugar do resultado, nunca excecao: `!Erro de sintaxe`,
`!Divisão por zero` e `!Referência de célula inválida`. A celula da propria formula nao entra nas
somas. `\\# "quadro"` formata o numero com o separador decimal do pt-BR (`0,00`, `#.##0,00`,
`R$ #.##0,00;(R$ #.##0,00)`); sem quadro sai o numero como ele e', ate' 10 casas. Chave que o EditDoc
nao conhece (`\\x`), `\\*` fora de MERGEFORMAT e CHARFORMAT, funcao desconhecida e nome que nao e'
celula (um marcador): `avaliar` devolve None e o campo fica como veio.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal
from typing import Callable, Sequence

from editdoc.modelo.classificar import numero_do_texto

ERRO_SINTAXE = "!Erro de sintaxe"
ERRO_DIVISAO = "!Divisão por zero"
ERRO_REFERENCIA = "!Referência de célula inválida"
#: A instrucao mais longa que se calcula, e a profundidade de parenteses e chamadas.
INSTRUCAO_MAXIMA = 512
PROFUNDIDADE_MAXIMA = 100
#: Resultado de modulo maior que isso e' erro (o numero perderia casas no texto).
LIMITE = 1e15
QUADRO_MAXIMO = 64
#: Quantas casas guarda o resultado sem quadro.
CASAS_GERAIS = 10
DIRECOES = ("ABOVE", "BELOW", "LEFT", "RIGHT")
FUNCOES_DE_LISTA = ("SUM", "AVERAGE", "MIN", "MAX", "COUNT", "PRODUCT")
FUNCOES_ESCALARES = {"ABS": 1, "INT": 1, "SIGN": 1, "MOD": 2, "ROUND": 2, "IF": 3}
#: Quadros que o dialogo oferece (o primeiro e' "sem quadro").
QUADROS = ("", "0", "0,00", "#.##0", "#.##0,00", "0%", "0,00%", "R$ #.##0,00",
           "R$ #.##0,00;(R$ #.##0,00)")


class ErroFormula(Exception):
    """Erro de calculo com o texto que o campo mostra."""

    def __init__(self, mensagem: str) -> None:
        super().__init__(mensagem)
        self.mensagem = mensagem


class NaoCalcula(Exception):
    """A formula usa o que o EditDoc nao calcula (funcao ou nome que nao conhece): o campo fica como
    veio, com o resultado que o Word guardou."""


@dataclass
class Grade:
    """O texto de cada celula da tabela: `celulas[r][c]`; None onde nao ha' celula propria (a parte
    de baixo ou da direita de uma celula mesclada)."""
    celulas: Sequence[Sequence[str | None]]

    @property
    def linhas(self) -> int:
        return len(self.celulas)

    @property
    def colunas(self) -> int:
        return max((len(linha) for linha in self.celulas), default=0)

    def texto(self, r: int, c: int) -> str | None:
        if 0 <= r < len(self.celulas) and 0 <= c < len(self.celulas[r]):
            return self.celulas[r][c]
        return None


# -- numero da celula ------------------------------------------------------------------------------

_PREFIXO = re.compile(r"^\s*(?:R\$|US\$|\$|€|£)?\s*(?=[-+−(]?\s*\d)")


def numero_da_celula(texto: str) -> float | None:
    """O numero que a celula mostra ("1.234,50", "R$ 7,25", "(3)", "50%"); None se o texto nao
    comeca por numero (uma celula de titulo)."""
    texto = texto[:200]
    if _PREFIXO.match(texto) is None:
        return None
    return numero_do_texto(texto)


# -- a instrucao -----------------------------------------------------------------------------------

def eh_formula(instrucao: str) -> bool:
    return instrucao.lstrip().startswith("=")


def instrucao_da_formula(formula: str, quadro: str | None = None) -> str:
    """O codigo do campo: ` = SUM(ABOVE) \\# "0,00" ` (com a barra e o espaco que o Word grava)."""
    corpo = formula.strip()
    if corpo.startswith("="):
        corpo = corpo[1:].strip()
    saida = f" = {corpo}"
    quadro = (quadro or "").strip().replace('"', "'")
    if quadro:
        saida += f' \\# "{quadro}"'
    return saida + " "


def _argumento(texto: str, i: int) -> tuple[str, int] | None:
    """O argumento de uma chave (`"entre aspas"`, `'entre apostrofos'` ou a palavra solta)."""
    n = len(texto)
    while i < n and texto[i].isspace():
        i += 1
    if i >= n:
        return None
    if texto[i] in "\"'":
        fim = texto.find(texto[i], i + 1)
        if fim < 0:
            return None
        return texto[i + 1:fim], fim + 1
    j = i
    while j < n and not texto[j].isspace():
        j += 1
    return texto[i:j], j


def partir_instrucao(instrucao: str) -> tuple[str, str | None] | None:
    """(a formula sem o `=`, o quadro numerico ou None). None se a instrucao nao e' uma formula que
    o EditDoc calcula (chave desconhecida)."""
    s = instrucao.strip()
    if not s.startswith("="):
        return None
    s = s[1:]
    barra = s.find("\\")
    corpo = s if barra < 0 else s[:barra]
    quadro = None
    i = len(corpo) if barra < 0 else barra
    while i < len(s):
        if s[i].isspace():
            i += 1
            continue
        if s[i] != "\\" or i + 1 >= len(s):
            return None
        chave = s[i + 1]
        achado = _argumento(s, i + 2)
        if chave == "#" and achado is not None:
            quadro, i = achado[0], achado[1]
        elif chave == "*" and achado is not None and achado[0].casefold() in ("mergeformat",
                                                                               "charformat"):
            i = achado[1]
        else:
            return None
    return corpo.strip(), quadro


# -- numero para texto -----------------------------------------------------------------------------

def _decimal(valor: float) -> Decimal:
    return Decimal(repr(valor))


def formatar_geral(valor: float) -> str:
    """O numero sem quadro: virgula decimal, sem zero sobrando, ate' `CASAS_GERAIS` casas."""
    d = _decimal(valor).quantize(Decimal(1).scaleb(-CASAS_GERAIS), rounding=ROUND_HALF_UP)
    texto = format(d, "f")
    if "." in texto:
        texto = texto.rstrip("0").rstrip(".")
    if texto in ("-0", ""):
        texto = "0"
    return texto.replace(".", ",")


def _secoes_do_quadro(quadro: str) -> list[str]:
    """O quadro partido nos `;` que estao fora de aspas."""
    saida, atual, aspa = [], [], ""
    for ch in quadro:
        if aspa:
            atual.append(ch)
            if ch == aspa:
                aspa = ""
        elif ch in "'\"":
            aspa = ch
            atual.append(ch)
        elif ch == ";":
            saida.append("".join(atual))
            atual = []
        else:
            atual.append(ch)
    saida.append("".join(atual))
    return saida[:3]


def _literal(pedaco: str) -> str:
    """O texto de fora do numero, sem as aspas do quadro."""
    saida, aspa = [], ""
    for ch in pedaco:
        if aspa:
            if ch == aspa:
                aspa = ""
            else:
                saida.append(ch)
        elif ch in "'\"":
            aspa = ch
        else:
            saida.append(ch)
    return "".join(saida)


def _formatar_secao(valor: float, secao: str, sinal: bool) -> str:
    """`valor` (sem sinal) no quadro de uma secao; `sinal`: poe o "-" na frente."""
    # onde esta' o trecho do numero: o primeiro grupo de 0 # , . fora de aspas
    inicio = fim = -1
    encerrou = False
    aspa = ""
    for i, ch in enumerate(secao):
        if aspa:
            if ch == aspa:
                aspa = ""
        elif ch in "'\"":
            aspa = ch
            encerrou = encerrou or inicio >= 0
        elif ch in "0#,." and not encerrou:
            if inicio < 0:
                inicio = i
            fim = i + 1
        elif inicio >= 0:
            encerrou = True
    if inicio < 0:
        return ("-" if sinal else "") + _literal(secao)
    zona = secao[inicio:fim]
    # os separadores: o pt-BR usa a virgula para decimais e o ponto para milhares
    if "," in zona:
        decimal, milhar = ",", "." in zona
        inteira, _, fracao = zona.partition(",")
        inteira = inteira.replace(".", "")
        fracao = fracao.replace(".", "")
    elif "." in zona and zona.count(".") == 1 and len(zona.partition(".")[2]) != 3:
        decimal, milhar = ".", False
        inteira, _, fracao = zona.partition(".")
    else:
        decimal, milhar = None, "." in zona
        inteira, fracao = zona.replace(".", ""), ""
    casas_max = len(fracao)
    casas_min = fracao.count("0")
    d = _decimal(valor).quantize(Decimal(1).scaleb(-casas_max), rounding=ROUND_HALF_UP)
    texto = format(d, "f")
    parte_i, _, parte_f = texto.partition(".")
    parte_f = parte_f.rstrip("0")
    parte_f = parte_f + "0" * (casas_min - len(parte_f))
    parte_i = parte_i.lstrip("0").rjust(inteira.count("0"), "0")
    if not parte_i and not parte_f:
        parte_i = "0"
    if milhar and parte_i:
        grupos = []
        while len(parte_i) > 3:
            grupos.insert(0, parte_i[-3:])
            parte_i = parte_i[:-3]
        parte_i = ".".join([parte_i] + grupos)
    numero = parte_i + ("," + parte_f if parte_f else "")
    if decimal == "." and parte_f:
        numero = parte_i + "." + parte_f
    zero = d == 0
    return (("-" if sinal and not zero else "") + _literal(secao[:inicio]) + numero
            + _literal(secao[fim:]))


def formatar(valor: float, quadro: str | None) -> str:
    """O numero no quadro do `\\#` (ou sem quadro, o formato geral)."""
    if not quadro or not quadro.strip():
        return formatar_geral(valor)
    secoes = _secoes_do_quadro(quadro[:QUADRO_MAXIMO])
    if valor < 0 and len(secoes) >= 2:
        return _formatar_secao(-valor, secoes[1], False)
    if valor == 0 and len(secoes) >= 3:
        return _formatar_secao(0.0, secoes[2], False)
    return _formatar_secao(abs(valor), secoes[0], valor < 0)


# -- leitura da formula ----------------------------------------------------------------------------

_TOKEN = re.compile(r"\s*(?:(?P<num>\d+(?:[.,]\d+)?|[.,]\d+)|(?P<id>[A-Za-z_][A-Za-z_0-9]*)"
                    r"|(?P<op><=|>=|<>|[-+*/^%=<>():;,]))")
_CELULA = re.compile(r"^([A-Za-z]{1,3})(\d{1,5})$")


def _tokens(texto: str) -> list[tuple[str, str]]:
    saida: list[tuple[str, str]] = []
    i, n = 0, len(texto)
    while i < n:
        if texto[i:].strip() == "":
            break
        m = _TOKEN.match(texto, i)
        if m is None:
            raise ErroFormula(ERRO_SINTAXE)
        if m.group("num") is not None:
            numero = m.group("num")
            if numero[0] in ".," and saida and (saida[-1][0] in "ni" or saida[-1][1] in (")", "%")):
                # "A1,5": a virgula depois de um valor separa os argumentos
                saida.append(("o", numero[0]))
                i = m.start("num") + 1
                continue
            saida.append(("n", numero))
        elif m.group("id") is not None:
            saida.append(("i", m.group("id")))
        else:
            saida.append(("o", m.group("op")))
        i = m.end()
    return saida


def _coluna_da_letra(letras: str) -> int:
    n = 0
    for ch in letras.upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


@dataclass
class _Lista:
    """Os numeros de uma direcao ou faixa de celulas."""
    valores: list[float]


@dataclass
class _Celula:
    """Uma celula so': `valor` e' None quando ela esta' vazia ou nao tem numero."""
    valor: float | None


class _Parser:
    def __init__(self, texto: str, grade: Grade, linha: int, coluna: int) -> None:
        if len(texto) > INSTRUCAO_MAXIMA:
            raise ErroFormula(ERRO_SINTAXE)
        self.t = _tokens(texto)
        self.i = 0
        self.grade = grade
        self.linha = linha
        self.coluna = coluna
        self.nivel = 0

    # -- fluxo
    def _olha(self) -> tuple[str, str] | None:
        return self.t[self.i] if self.i < len(self.t) else None

    def _op(self, *quais: str) -> str | None:
        t = self._olha()
        if t is not None and t[0] == "o" and t[1] in quais:
            self.i += 1
            return t[1]
        return None

    def _entra(self) -> None:
        self.nivel += 1
        if self.nivel > PROFUNDIDADE_MAXIMA:
            raise ErroFormula(ERRO_SINTAXE)

    def _sai(self) -> None:
        self.nivel -= 1

    def calcular(self) -> float:
        if not self.t:
            raise ErroFormula(ERRO_SINTAXE)
        v = self._escalar(self._comparacao())
        if self.i != len(self.t):
            raise ErroFormula(ERRO_SINTAXE)
        return v

    # -- valores
    @staticmethod
    def _escalar(v) -> float:
        if isinstance(v, float):
            return v
        if isinstance(v, _Celula):
            return v.valor if v.valor is not None else 0.0
        raise ErroFormula(ERRO_SINTAXE)  # uma direcao ou faixa fora de funcao

    @staticmethod
    def _lista(v) -> list[float]:
        if isinstance(v, float):
            return [v]
        if isinstance(v, _Celula):
            return [] if v.valor is None else [v.valor]
        return list(v.valores)

    @staticmethod
    def _finito(v: float) -> float:
        if not math.isfinite(v) or abs(v) > LIMITE:
            raise ErroFormula(ERRO_SINTAXE)
        return v

    # -- gramatica
    def _comparacao(self):
        a = self._soma()
        op = self._op("=", "<>", "<=", ">=", "<", ">")
        if op is None:
            return a
        x, y = self._escalar(a), self._escalar(self._soma())
        r = {"=": x == y, "<>": x != y, "<=": x <= y, ">=": x >= y, "<": x < y, ">": x > y}[op]
        return 1.0 if r else 0.0

    def _soma(self):
        a = self._produto()
        while True:
            op = self._op("+", "-")
            if op is None:
                return a
            x, y = self._escalar(a), self._escalar(self._produto())
            a = self._finito(x + y if op == "+" else x - y)

    def _produto(self):
        a = self._unario()
        while True:
            op = self._op("*", "/")
            if op is None:
                return a
            x, y = self._escalar(a), self._escalar(self._unario())
            if op == "*":
                a = self._finito(x * y)
            else:
                if y == 0:
                    raise ErroFormula(ERRO_DIVISAO)
                a = self._finito(x / y)

    def _unario(self):
        self._entra()
        try:
            op = self._op("-", "+")
            if op is not None:
                v = self._escalar(self._unario())
                return -v if op == "-" else v
            return self._potencia()
        finally:
            self._sai()

    def _potencia(self):
        base = self._atomo()
        if self._op("^") is None:
            return base
        x = self._escalar(base)
        y = self._escalar(self._unario())
        if x == 0 and y < 0:
            raise ErroFormula(ERRO_DIVISAO)
        try:
            r = math.pow(x, y)
        except (OverflowError, ValueError):
            raise ErroFormula(ERRO_SINTAXE) from None
        return self._finito(r)

    def _atomo(self):
        t = self._olha()
        if t is None:
            raise ErroFormula(ERRO_SINTAXE)
        self.i += 1
        tipo, valor = t
        if tipo == "n":
            v = float(valor.replace(",", "."))
            return self._percentual(self._finito(v))
        if tipo == "o" and valor == "(":
            self._entra()
            try:
                v = self._comparacao()
            finally:
                self._sai()
            if self._op(")") is None:
                raise ErroFormula(ERRO_SINTAXE)
            return self._percentual(v) if isinstance(v, float) else v
        if tipo == "i":
            return self._identificador(valor)
        raise ErroFormula(ERRO_SINTAXE)

    def _percentual(self, v: float) -> float:
        while self._op("%") is not None:
            v = v / 100
        return v

    def _identificador(self, nome: str):
        maiusculo = nome.upper()
        proximo = self._olha()
        if proximo == ("o", "("):
            self.i += 1
            return self._chamada(maiusculo)
        if maiusculo in DIRECOES:
            return _Lista(self._direcao(maiusculo))
        m = _CELULA.match(nome)
        if m is None:
            raise NaoCalcula(nome)  # um nome de marcador, talvez: o Word sabe, o EditDoc nao
        r1, c1 = self._posicao(m)
        if self._op(":") is not None:
            t = self._olha()
            if t is None or t[0] != "i" or _CELULA.match(t[1]) is None:
                raise ErroFormula(ERRO_SINTAXE)
            self.i += 1
            r2, c2 = self._posicao(_CELULA.match(t[1]))
            return _Lista(self._faixa(r1, c1, r2, c2))
        return _Celula(self._valor_da_celula(r1, c1))

    def _posicao(self, m) -> tuple[int, int]:
        c = _coluna_da_letra(m.group(1))
        r = int(m.group(2)) - 1
        if r < 0 or r >= self.grade.linhas or c >= self.grade.colunas:
            raise ErroFormula(ERRO_REFERENCIA)
        return r, c

    def _valor_da_celula(self, r: int, c: int) -> float | None:
        if (r, c) == (self.linha, self.coluna):
            return None  # a propria formula nao entra na conta
        texto = self.grade.texto(r, c)
        return None if texto is None else numero_da_celula(texto)

    def _faixa(self, r1: int, c1: int, r2: int, c2: int) -> list[float]:
        saida = []
        for r in range(min(r1, r2), max(r1, r2) + 1):
            for c in range(min(c1, c2), max(c1, c2) + 1):
                v = self._valor_da_celula(r, c)
                if v is not None:
                    saida.append(v)
        return saida

    def _direcao(self, nome: str) -> list[float]:
        dr, dc = {"ABOVE": (-1, 0), "BELOW": (1, 0), "LEFT": (0, -1), "RIGHT": (0, 1)}[nome]
        r, c = self.linha + dr, self.coluna + dc
        saida = []
        while 0 <= r < self.grade.linhas and 0 <= c < self.grade.colunas:
            texto = self.grade.texto(r, c)
            if texto is not None:
                if not texto.strip():
                    break  # a primeira celula vazia encerra a soma, como no Word
                v = numero_da_celula(texto)
                if v is not None:
                    saida.append(v)
            r, c = r + dr, c + dc
        return saida

    def _chamada(self, nome: str):
        self._entra()
        try:
            argumentos = []
            if self._op(")") is None:
                while True:
                    argumentos.append(self._comparacao())
                    if self._op(";", ",") is not None:
                        continue
                    if self._op(")") is not None:
                        break
                    raise ErroFormula(ERRO_SINTAXE)
        finally:
            self._sai()
        if nome in FUNCOES_DE_LISTA:
            numeros = [v for a in argumentos for v in self._lista(a)]
            return self._funcao_de_lista(nome, numeros)
        if nome not in FUNCOES_ESCALARES:
            raise NaoCalcula(nome)
        if len(argumentos) != FUNCOES_ESCALARES[nome]:
            raise ErroFormula(ERRO_SINTAXE)
        x = [self._escalar(a) for a in argumentos]
        if nome == "ABS":
            return abs(x[0])
        if nome == "INT":
            return float(math.floor(x[0]))
        if nome == "SIGN":
            return float((x[0] > 0) - (x[0] < 0))
        if nome == "MOD":
            if x[1] == 0:
                raise ErroFormula(ERRO_DIVISAO)
            return self._finito(x[0] % x[1])
        if nome == "ROUND":
            casas = int(x[1])
            if abs(casas) > 15:
                raise ErroFormula(ERRO_SINTAXE)
            d = _decimal(x[0]).quantize(Decimal(1).scaleb(-casas), rounding=ROUND_HALF_UP) \
                if casas >= 0 else Decimal(round(x[0] / 10 ** -casas)) * Decimal(10) ** -casas
            return self._finito(float(d))
        return x[1] if x[0] != 0 else x[2]  # IF

    def _funcao_de_lista(self, nome: str, n: list[float]) -> float:
        if nome == "COUNT":
            return float(len(n))
        if nome == "SUM":
            return self._finito(math.fsum(n)) if n else 0.0
        if nome == "AVERAGE":
            if not n:
                raise ErroFormula(ERRO_DIVISAO)
            return self._finito(math.fsum(n) / len(n))
        if nome == "MIN":
            return min(n) if n else 0.0
        if nome == "MAX":
            return max(n) if n else 0.0
        produto = 1.0
        for v in n:
            produto = self._finito(produto * v)
        return produto if n else 0.0


def calcular(formula: str, grade: Grade, linha: int, coluna: int) -> float:
    """O valor da formula (sem o `=`) na celula (linha, coluna). Levanta `ErroFormula`."""
    try:
        return _Parser(formula, grade, linha, coluna).calcular()
    except (ArithmeticError, ValueError, RecursionError):
        raise ErroFormula(ERRO_SINTAXE) from None


def avaliar(instrucao: str, grade: Grade, linha: int, coluna: int) -> str | None:
    """O texto que o campo mostra: o numero no quadro, ou a mensagem de erro do Word. None se a
    instrucao nao e' uma formula que o EditDoc calcula (o campo fica como veio). Nunca levanta."""
    if len(instrucao) > INSTRUCAO_MAXIMA:
        return None
    partes = partir_instrucao(instrucao)
    if partes is None:
        return None
    formula, quadro = partes
    try:
        valor = calcular(formula, grade, linha, coluna)
        return formatar(valor, quadro)
    except ErroFormula as erro:
        return erro.mensagem
    except NaoCalcula:
        return None
    except (ArithmeticError, ValueError, RecursionError):
        return ERRO_SINTAXE


def sugerir(grade: Grade, linha: int, coluna: int) -> str:
    """A formula que o Word oferece: soma da coluna se ha' numero acima, senao da linha se ha'
    numero a' esquerda, senao a da coluna."""
    parser = _Parser("0", grade, linha, coluna)
    if parser._direcao("ABOVE"):
        return "=SUM(ABOVE)"
    if parser._direcao("LEFT"):
        return "=SUM(LEFT)"
    return "=SUM(ABOVE)"


def problema_da_formula(formula: str, quadro: str | None = None) -> str | None:
    """Por que a formula nao pode virar campo; None se pode (erro de calculo nao conta: o campo
    mostra o erro, como no Word)."""
    if not formula.strip().lstrip("=").strip():
        return "Digite a fórmula."
    instrucao = instrucao_da_formula(formula, quadro)
    if len(instrucao) > INSTRUCAO_MAXIMA:
        return f"A fórmula passa de {INSTRUCAO_MAXIMA} caracteres."
    if any(ord(ch) < 32 for ch in instrucao):
        return "A fórmula tem caractere de controle."
    if partir_instrucao(instrucao) is None:
        return "A fórmula tem uma opção que o EditDoc não calcula."
    return None
