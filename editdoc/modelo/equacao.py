"""Equacoes (0.1.49): a arvore matematica e o formato linear. Sem Qt, sem XML.

A equacao do Word (OMML, `m:oMath`) e' uma arvore de caixas: texto, fracao, raiz, indices,
somatorio, delimitadores, matriz, funcao, limite, acento e barra. Aqui fica essa arvore e a
conversao dela para um texto linear que o usuario escreve e le (estilo UnicodeMath/LaTeX simples) e
de volta. A conversao com o XML e' de `formato_docx/omml.py`; a pintura, de `ponte_qt/equacoes.py`.

Formato linear (a ajuda do dialogo repete isto):

- `a/b` fracao (o operando entre parenteses perde os parenteses), `\\frac{a}{b}`, `\\binom{n}{k}`;
- `\\sqrt{x}`, `\\sqrt[3]{x}`; `x^2`, `x_i`, `x_i^2`, `x^{n+1}`; `f'`;
- `\\sum_{i=1}^{n}{corpo}` e `\\int`, `\\prod`, `\\oint`... (sem chaves o corpo vai ate' o proximo
  `+`, `-`, relacao ou virgula; com chaves e' so' o que esta' nelas); `\\lim_{x\\to 0}`, `\\sin x`;
- `( )`, `[ ]`, `\\{ \\}`, `| |`, `\\langle \\rangle`, `\\left( ... \\right)` (se ajustam ao conteudo);
- `\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}` (`matrix`, `pmatrix`, `bmatrix`, `vmatrix`...);
- `\\hat{x}`, `\\bar{x}`, `\\vec{x}`, `\\overline{x}`, `\\underline{x}`; `\\text{texto}`, `\\mathrm{}`;
- letras gregas e simbolos: `\\alpha`, `\\leq`, `\\infty`, `\\to`, ... ou o proprio caractere.

`editavel` so' aceita a arvore cujo texto linear volta, lido de novo, na mesma arvore: o que o
formato linear nao diz nao e' editavel (a equacao fica preservada).
"""

from __future__ import annotations

import re
from dataclasses import dataclass

# -- a arvore -------------------------------------------------------------------------------


@dataclass(frozen=True)
class Txt:
    """Um trecho de texto matematico (um `m:r`). `sty`: None (automatico: letras latinas em italico,
    o resto em pe), "p" (em pe), "b" (negrito), "i" (italico), "bi", "nor" (texto normal)."""
    texto: str
    sty: str | None = None


@dataclass(frozen=True)
class Seq:
    itens: tuple = ()


@dataclass(frozen=True)
class Frac:
    num: object
    den: object
    tipo: str = "bar"  # bar, nobar, skw, lin


@dataclass(frozen=True)
class Rad:
    corpo: object
    grau: object | None = None


@dataclass(frozen=True)
class Sup:
    base: object
    sup: object


@dataclass(frozen=True)
class Sub:
    base: object
    sub: object


@dataclass(frozen=True)
class SubSup:
    base: object
    sub: object
    sup: object


@dataclass(frozen=True)
class SPre:
    """Indices antes da base (so' leitura e pintura)."""
    sub: object
    sup: object
    base: object


@dataclass(frozen=True)
class Nary:
    chr: str
    sub: object | None
    sup: object | None
    corpo: object
    embaixo: bool = False  # limites embaixo e em cima (undOvr); False: ao lado (subSup)


@dataclass(frozen=True)
class Delim:
    abre: str
    fecha: str
    itens: tuple  # um `No` por m:e
    sep: str = "|"


@dataclass(frozen=True)
class Mat:
    linhas: tuple  # tupla de tuplas de `No`


@dataclass(frozen=True)
class Func:
    nome: object
    arg: object


@dataclass(frozen=True)
class Limite:
    base: object
    lim: object
    acima: bool = False  # limUpp; False: limLow


@dataclass(frozen=True)
class Acc:
    chr: str
    base: object


@dataclass(frozen=True)
class Barra:
    base: object
    topo: bool = True


@dataclass(frozen=True)
class Moldura:
    """`m:borderBox`: so' pintura."""
    base: object


@dataclass(frozen=True)
class Equacao:
    """A equacao inteira: o conteudo, se e' em bloco (`m:oMathPara`) e o alinhamento do bloco."""
    corpo: object
    bloco: bool = False
    jc: str = "center"  # left, center, right


VAZIO = Seq(())

#: Limites de seguranca (arquivo hostil e texto digitado).
PROFUNDIDADE_MAXIMA = 40
NOS_MAXIMOS = 4000
TEXTO_MAXIMO = 8000
TOKENS_MAXIMOS = 4000


class ErroLinear(ValueError):
    """O texto linear nao pode virar equacao (a mensagem e' para o usuario)."""


def juntar(itens) -> object:
    """Seq normalizado: aninhados achatados, textos vizinhos de mesmo estilo juntos, um so' item
    vira o proprio item. A forma unica que faz duas arvores iguais serem iguais."""
    saida: list = []
    for it in itens:
        partes = it.itens if isinstance(it, Seq) else (it,)
        for p in partes:
            if isinstance(p, Txt):
                if not p.texto:
                    continue
                if saida and isinstance(saida[-1], Txt) and saida[-1].sty == p.sty:
                    saida[-1] = Txt(saida[-1].texto + p.texto, p.sty)
                    continue
            saida.append(p)
    if len(saida) == 1:
        return saida[0]
    return Seq(tuple(saida))


def filhos(no) -> list:
    """Os nos de dentro de `no`, na ordem da pintura."""
    if isinstance(no, Seq):
        return list(no.itens)
    if isinstance(no, Frac):
        return [no.num, no.den]
    if isinstance(no, Rad):
        return [no.corpo] + ([no.grau] if no.grau is not None else [])
    if isinstance(no, Sup):
        return [no.base, no.sup]
    if isinstance(no, Sub):
        return [no.base, no.sub]
    if isinstance(no, SubSup):
        return [no.base, no.sub, no.sup]
    if isinstance(no, SPre):
        return [no.sub, no.sup, no.base]
    if isinstance(no, Nary):
        return [x for x in (no.sub, no.sup) if x is not None] + [no.corpo]
    if isinstance(no, Delim):
        return list(no.itens)
    if isinstance(no, Mat):
        return [c for linha in no.linhas for c in linha]
    if isinstance(no, Func):
        return [no.nome, no.arg]
    if isinstance(no, Limite):
        return [no.base, no.lim]
    if isinstance(no, (Acc, Barra, Moldura)):
        return [no.base]
    if isinstance(no, Equacao):
        return [no.corpo]
    return []


def contar_nos(no) -> int:
    n = 0
    pilha = [no]
    while pilha:
        x = pilha.pop()
        n += 1
        pilha.extend(filhos(x))
    return n


def profundidade(no, limite: int = PROFUNDIDADE_MAXIMA + 8) -> int:
    """Profundidade da arvore, sem recursao (para quando passa de `limite`)."""
    maior = 0
    pilha = [(no, 1)]
    while pilha:
        x, d = pilha.pop()
        if d > maior:
            maior = d
            if maior >= limite:
                return maior
        for f in filhos(x):
            pilha.append((f, d + 1))
    return maior


# -- simbolos -------------------------------------------------------------------------------

_GREGAS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε",
    "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ", "omicron": "ο", "pi": "π", "varpi": "ϖ",
    "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ",
    "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π",
    "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}
_OPERADORES = {
    "pm": "±", "mp": "∓", "times": "×", "div": "÷", "cdot": "⋅", "ast": "∗", "star": "⋆",
    "circ": "∘", "bullet": "∙", "oplus": "⊕", "ominus": "⊖", "otimes": "⊗", "odot": "⊙",
    "cup": "∪", "cap": "∩", "setminus": "∖", "wedge": "∧", "land": "∧", "vee": "∨", "lor": "∨",
    "neg": "¬", "lnot": "¬",
}
_RELACOES = {
    "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠", "approx": "≈",
    "equiv": "≡", "sim": "∼", "simeq": "≃", "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "supset": "⊃", "subseteq": "⊆",
    "supseteq": "⊇", "perp": "⊥", "parallel": "∥", "mid": "∣", "vdash": "⊢", "models": "⊨",
    "prec": "≺", "succ": "≻",
}
_SETAS = {
    "to": "→", "rightarrow": "→", "leftarrow": "←", "gets": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "implies": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "iff": "⇔",
    "mapsto": "↦", "uparrow": "↑", "downarrow": "↓", "longrightarrow": "⟶",
    "longleftarrow": "⟵", "hookrightarrow": "↪",
}
_DIVERSOS = {
    "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃", "nexists": "∄",
    "emptyset": "∅", "varnothing": "∅", "aleph": "ℵ", "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ",
    "Im": "ℑ", "wp": "℘", "angle": "∠", "triangle": "△", "degree": "°", "prime": "′",
    "ldots": "…", "dots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱", "therefore": "∴",
    "because": "∵", "square": "□", "checkmark": "✓", "backslash": "\\",
}
#: Nome do comando -> caractere (letras, operadores, relacoes, setas, diversos).
SIMBOLOS: dict[str, str] = {**_GREGAS, **_OPERADORES, **_RELACOES, **_SETAS, **_DIVERSOS}
#: Caractere -> o nome do comando que o formato linear escreve.
NOME_DO_SIMBOLO: dict[str, str] = {}
for _n, _c in SIMBOLOS.items():
    NOME_DO_SIMBOLO.setdefault(_c, _n)
for _c, _n in (("≤", "leq"), ("≥", "geq"), ("≠", "neq"), ("→", "to"), ("←", "leftarrow"),
               ("⇒", "Rightarrow"), ("⇔", "Leftrightarrow"), ("∧", "wedge"), ("∨", "vee"),
               ("¬", "neg"), ("…", "ldots"), ("ϵ", "epsilon"), ("ϕ", "phi"), ("∅", "emptyset")):
    NOME_DO_SIMBOLO[_c] = _n
NOME_DO_SIMBOLO.pop("\\", None)  # a barra invertida tem escrita propria

#: Espacos do Word (`\,` fino, `\:` medio, `\;` grosso, `\quad`, `\ `).
ESPACOS = {",": " ", ":": " ", ";": " ", "quad": " ", " ": " ", "!": ""}
NOME_DO_ESPACO = {" ": ",", " ": ":", " ": ";", " ": "quad"}

#: Operadores grandes: nome -> (caractere, limites embaixo por padrao).
NARIOS = {
    "sum": ("∑", True), "prod": ("∏", True), "coprod": ("∐", True),
    "int": ("∫", False), "iint": ("∬", False), "iiint": ("∭", False), "oint": ("∮", False),
    "oiint": ("∯", False), "bigcup": ("⋃", True), "bigcap": ("⋂", True),
    "bigvee": ("⋁", True), "bigwedge": ("⋀", True), "bigoplus": ("⨁", True),
    "bigotimes": ("⨂", True),
}
NARIO_DO_CHAR: dict[str, str] = {c: n for n, (c, _e) in NARIOS.items()}
EMBAIXO_PADRAO = {c: e for _n, (c, e) in NARIOS.items()}

#: Funcoes que se escrevem em pe, e as que levam o limite embaixo (`lim_{x\to 0}`).
FUNCOES = ("sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh",
           "tanh", "coth", "log", "ln", "lg", "exp", "lim", "limsup", "liminf", "max", "min",
           "sup", "inf", "det", "dim", "ker", "gcd", "arg", "deg", "mod", "Pr", "hom", "sgn")
FUNCOES_COM_LIMITE = ("lim", "limsup", "liminf", "max", "min", "sup", "inf")

ACENTOS = {"hat": "̂", "check": "̌", "tilde": "̃", "acute": "́",
           "grave": "̀", "dot": "̇", "ddot": "̈", "breve": "̆",
           "bar": "̄", "vec": "⃗"}
NOME_DO_ACENTO = {v: k for k, v in ACENTOS.items()}

#: Ambientes de matriz -> (abre, fecha) dos delimitadores que os cercam.
AMBIENTES = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"),
             "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖")}
AMBIENTE_DO_PAR = {v: k for k, v in AMBIENTES.items() if k != "matrix"}

#: Delimitadores escritos por comando: abre -> (fecha, caractere de abrir, caractere de fechar).
_PARES_CMD = {"langle": ("rangle", "⟨", "⟩"), "lfloor": ("rfloor", "⌊", "⌋"),
              "lceil": ("rceil", "⌈", "⌉"), "lbrace": ("rbrace", "{", "}")}
_CMD_DO_DELIM = {"⟨": "langle", "⟩": "rangle", "⌊": "lfloor", "⌋": "rfloor", "⌈": "lceil",
                 "⌉": "rceil"}
_DELIM_CMD = {"langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈",
              "rceil": "⌉", "lbrace": "{", "rbrace": "}", "vert": "|", "Vert": "‖"}

_RELACAO_CHARS = set("=<>≤≥≠≈≡∼≃≅∝≪≫∈∉∋⊂⊃⊆⊇⊥∥∣⊢⊨≺≻→←↔⇒⇐⇔↦↑↓⟶⟵↪∴∵")
_BINARIO_CHARS = set("+-−±∓×÷⋅∗⋆∘∙⊕⊖⊗⊙∪∩∖∧∨*·")
_PONTUACAO_CHARS = set(",;")


def classe_do_char(c: str) -> str:
    """'rel', 'bin', 'punct' ou 'ord': o espaco que a caixa pede em volta do caractere."""
    if c in _RELACAO_CHARS:
        return "rel"
    if c in _BINARIO_CHARS:
        return "bin"
    if c in _PONTUACAO_CHARS:
        return "punct"
    return "ord"


# -- formato linear -> arvore ---------------------------------------------------------------

@dataclass
class _Tok:
    tipo: str   # num, letras, cmd, ch, esc, texto
    valor: str
    pos: int = 0


def _letra(c: str) -> bool:
    return c.isalpha() and not ("̀" <= c <= "ͯ")


def _tokens(texto: str) -> list[_Tok]:
    if len(texto) > TEXTO_MAXIMO:
        raise ErroLinear("A equação é longa demais.")
    saida: list[_Tok] = []
    i, n = 0, len(texto)
    while i < n:
        c = texto[i]
        if c.isspace():
            i += 1
        elif c == "\\":
            i += 1
            if i >= n:
                break
            d = texto[i]
            if d.isascii() and d.isalpha():
                j = i
                while j < n and texto[j].isascii() and texto[j].isalpha():
                    j += 1
                nome = texto[i:j]
                k = j
                if nome in ("text", "textrm", "mbox"):
                    while k < n and texto[k].isspace():
                        k += 1
                    if k < n and texto[k] == "{":
                        fim, fundo = k + 1, 1
                        while fim < n and fundo:
                            fundo += (texto[fim] == "{") - (texto[fim] == "}")
                            fim += 1
                        if fundo:
                            raise ErroLinear("Falta fechar a chave de \\text{.")
                        saida.append(_Tok("texto", texto[k + 1:fim - 1], i - 1))
                        i = fim
                        continue
                saida.append(_Tok("cmd", nome, i - 1))
                i = j
            elif d in ",;: !" or d == "\\":
                saida.append(_Tok("cmd", d, i - 1))
                i += 1
            else:
                saida.append(_Tok("esc", d, i - 1))
                i += 1
        elif c == '"':
            j = texto.find('"', i + 1)
            if j < 0:
                raise ErroLinear("Falta fechar as aspas.")
            saida.append(_Tok("texto", texto[i + 1:j], i))
            i = j + 1
        elif c.isdigit() and c.isascii():
            j = i
            while j < n and texto[j].isdigit() and texto[j].isascii():
                j += 1
            if j + 1 < n and texto[j] in ".," and texto[j + 1].isdigit() and texto[j + 1].isascii():
                j += 1
                while j < n and texto[j].isdigit() and texto[j].isascii():
                    j += 1
            saida.append(_Tok("num", texto[i:j], i))
            i = j
        elif _letra(c):
            j = i
            while j < n and _letra(texto[j]) and texto[j].isascii() == c.isascii():
                j += 1
            saida.append(_Tok("letras", texto[i:j], i))
            i = j
        else:
            tri, duo = texto[i:i + 3], texto[i:i + 2]
            if tri == "<=>":
                saida.append(_Tok("ch", "⇔", i))
                i += 3
            elif tri == "...":
                saida.append(_Tok("ch", "…", i))
                i += 3
            elif duo in _DIGRAFOS:
                saida.append(_Tok("ch", _DIGRAFOS[duo], i))
                i += 2
            else:
                saida.append(_Tok("ch", c, i))
                i += 1
        if len(saida) > TOKENS_MAXIMOS:
            raise ErroLinear("A equação é longa demais.")
    return saida


_DIGRAFOS = {"<=": "≤", ">=": "≥", "!=": "≠", "->": "→", "<-": "←", "=>": "⇒", "+-": "±",
             "-+": "∓"}


class _Analisador:
    def __init__(self, toks: list[_Tok], nivel: int = 0) -> None:
        if nivel > PROFUNDIDADE_MAXIMA:
            raise ErroLinear("A equação tem grupos aninhados demais.")
        self.t = toks
        self.i = 0
        self.nivel = nivel

    def fim(self) -> bool:
        return self.i >= len(self.t)

    def ver(self, k: int = 0) -> _Tok | None:
        j = self.i + k
        return self.t[j] if j < len(self.t) else None

    def eh(self, tipo: str, valor: str, k: int = 0) -> bool:
        t = self.ver(k)
        return t is not None and t.tipo == tipo and t.valor == valor

    def sub(self, ini: int, fim: int) -> "_Analisador":
        return _Analisador(self.t[ini:fim], self.nivel + 1)

    # -- pareamento (indices dos fechos; -1 se nao ha')
    def _chave(self, j: int) -> int:
        d = 0
        while j < len(self.t):
            t = self.t[j]
            if t.tipo == "ch" and t.valor == "{":
                d += 1
            elif t.tipo == "ch" and t.valor == "}":
                d -= 1
                if d == 0:
                    return j
            j += 1
        return -1

    def _varrer(self, j: int, abre, fecha) -> int:
        """Fecho do par (`abre` e `fecha` sao predicados de token), pulando grupos de chaves."""
        d = 0
        k = j
        while k < len(self.t):
            t = self.t[k]
            if t.tipo == "ch" and t.valor == "{":
                f = self._chave(k)
                if f < 0:
                    return -1
                k = f
            elif abre(t):
                d += 1
            elif fecha(t):
                d -= 1
                if d == 0:
                    return k
            k += 1
        return -1

    def _paren(self, j: int) -> int:
        return self._varrer(j, lambda t: t.tipo == "ch" and t.valor in "([",
                            lambda t: t.tipo == "ch" and t.valor in ")]")

    def _barra(self, j: int, valor: str) -> int:
        k = j + 1
        while k < len(self.t):
            t = self.t[k]
            if t.tipo == "ch" and t.valor == "{":
                k = self._chave(k)
                if k < 0:
                    return -1
            elif t.tipo == "ch" and t.valor in "([":
                k = self._paren(k)
                if k < 0:
                    return -1
            elif t.tipo == "ch" and t.valor == valor:
                return k
            k += 1
        return -1

    def _left(self, j: int) -> int:
        return self._varrer(j, lambda t: t.tipo == "cmd" and t.valor == "left",
                            lambda t: t.tipo == "cmd" and t.valor == "right")

    # -- gramatica
    def sequencia(self) -> object:
        itens = []
        while not self.fim():
            itens.append(self.fracao())
        return juntar(itens)

    def parar_no_corpo(self) -> bool:
        """O corpo de um operador sem chaves (ou o argumento de funcao) termina aqui."""
        t = self.ver()
        if t is None:
            return True
        if t.tipo == "ch":
            v = t.valor
            return v in "+-−±∓,;)]}&@/" or classe_do_char(v) == "rel"
        if t.tipo == "cmd":
            if t.valor in ("right", "\\", "end"):
                return True
            c = SIMBOLOS.get(t.valor)
            return c is not None and (classe_do_char(c) == "rel" or c in "±∓")
        return False

    def fracao(self) -> object:
        """Fator, e `/` fator... (a divisao leva o operando de cima e o de baixo)."""
        if self.eh("ch", "/"):
            no, interno = VAZIO, None
        else:
            no, interno = self.fator()
        while self.eh("ch", "/"):
            self.i += 1
            den, interno_den = (VAZIO, None) if self.fim() else self.fator()
            num = interno if interno is not None else no
            den = interno_den if interno_den is not None else den
            no, interno = Frac(num, den), None
        return no

    def indices(self) -> tuple:
        sub = sup = None
        while True:
            t = self.ver()
            if t is None or t.tipo != "ch":
                break
            if t.valor == "^" and sup is None:
                self.i += 1
                sup = self.arg_indice()
            elif t.valor == "_" and sub is None:
                self.i += 1
                sub = self.arg_indice()
            elif t.valor == "'" and sup is None:
                self.i += 1
                sup = Txt("′")
            else:
                break
        return sub, sup

    def fator(self) -> tuple[object, object | None]:
        """Atomo com indices. O segundo valor: o conteudo, se o atomo e' um par de parenteses
        simples sem indices (que `/` desembrulha)."""
        t = self.ver()
        if t.tipo in ("letras", "cmd") and t.valor in FUNCOES:
            self.i += 1
            return self.funcao(t.valor), None
        if t.tipo == "ch" and t.valor in "^_":
            no, interno = VAZIO, None
        else:
            no, interno = self.atomo()
        sub, sup = self.indices()
        if sub is not None or sup is not None:
            interno = None
            if sub is not None and sup is not None:
                no = SubSup(no, sub, sup)
            elif sub is not None:
                no = Sub(no, sub)
            else:
                no = Sup(no, sup)
        return no, interno

    def funcao(self, nome: str) -> object:
        sub, sup = self.indices()
        base = Txt(nome, "p")
        if sub is not None and nome in FUNCOES_COM_LIMITE and sup is None:
            rotulo = Limite(base, sub)
        elif sub is not None and sup is not None:
            rotulo = SubSup(base, sub, sup)
        elif sub is not None:
            rotulo = Sub(base, sub)
        elif sup is not None:
            rotulo = Sup(base, sup)
        else:
            rotulo = base
        return Func(rotulo, self.argumento_de_funcao())

    def arg_indice(self) -> object:
        t = self.ver()
        if t is None:
            return VAZIO
        if t.tipo == "ch" and t.valor == "{":
            f = self._chave(self.i)
            if f >= 0:
                a = self.sub(self.i + 1, f).sequencia()
                self.i = f + 1
                return a
        if t.tipo == "ch" and t.valor in "([":
            f = self._paren(self.i)
            if f >= 0:
                a = self.sub(self.i + 1, f).sequencia()
                self.i = f + 1
                return a
        if t.tipo == "letras":
            # So' a primeira letra (`x^ab` e' x^a b); o resto fica para depois.
            self.i += 1
            if len(t.valor) > 1:
                self.t.insert(self.i, _Tok("letras", t.valor[1:], t.pos + 1))
            return Txt(t.valor[0])
        no, _i = self.atomo(simples=True)
        return no

    def corpo_de_operador(self) -> object:
        """Corpo de um somatorio ou integral: um grupo `{...}` ou os fatores ate' parar."""
        t = self.ver()
        if t is not None and t.tipo == "ch" and t.valor == "{":
            f = self._chave(self.i)
            if f >= 0:
                a = self.sub(self.i + 1, f).sequencia()
                self.i = f + 1
                return a
        itens = []
        while not self.parar_no_corpo():
            itens.append(self.fracao())
        return juntar(itens)

    def argumento_de_funcao(self) -> object:
        t = self.ver()
        if t is not None and t.tipo == "ch" and t.valor == "{":
            f = self._chave(self.i)
            if f >= 0:
                a = self.sub(self.i + 1, f).sequencia()
                self.i = f + 1
                return a
        if self.parar_no_corpo():
            return VAZIO
        no, _i = self.fator()
        return no

    def grupo_obrigatorio(self, que: str) -> object:
        t = self.ver()
        if t is not None and t.tipo == "ch" and t.valor == "{":
            f = self._chave(self.i)
            if f < 0:
                raise ErroLinear(f"Falta fechar a chave de {que}.")
            a = self.sub(self.i + 1, f).sequencia()
            self.i = f + 1
            return a
        if self.fim():
            return VAZIO
        no, _i = self.atomo(simples=True)
        return no

    def atomo(self, simples: bool = False) -> tuple[object, object | None]:
        t = self.t[self.i]
        self.i += 1
        if t.tipo == "num":
            if simples and len(t.valor) > 1:
                # `\frac13`: sem chaves cada argumento e' um caractere so'.
                self.t.insert(self.i, _Tok("num", t.valor[1:], t.pos + 1))
                return Txt(t.valor[0]), None
            return Txt(t.valor), None
        if t.tipo == "texto":
            return Txt(t.valor, "nor"), None
        if t.tipo == "esc":
            return Txt(t.valor), None
        if t.tipo == "letras":
            if len(t.valor) > 1:
                # Cada letra e' um atomo: `xy^2` poe o indice so' no y.
                self.t.insert(self.i, _Tok("letras", t.valor[1:], t.pos + 1))
            return Txt(t.valor[0]), None
        if t.tipo == "cmd":
            return self.comando(t, simples)
        return self.caractere(t)

    def caractere(self, t: _Tok) -> tuple[object, object | None]:
        v = t.valor
        if v == "{":
            f = self._chave(self.i - 1)
            if f < 0:
                return Txt("{"), None
            a = self.sub(self.i, f).sequencia()
            self.i = f + 1
            return a, None
        if v in ("(", "["):
            f = self._paren(self.i - 1)
            if f < 0:
                return Txt(v), None
            fecha = self.t[f].valor
            a = self.sub(self.i, f).sequencia()
            self.i = f + 1
            return Delim(v, fecha, (a,)), a
        if v in ("|", "‖"):
            f = self._barra(self.i - 1, v)
            if f < 0:
                return Txt(v), None
            a = self.sub(self.i, f).sequencia()
            self.i = f + 1
            return Delim(v, v, (a,)), None
        if v in ("⟨", "⌊", "⌈"):
            fecha = {"⟨": "⟩", "⌊": "⌋", "⌈": "⌉"}[v]
            f = self._varrer(self.i - 1, lambda x: x.tipo == "ch" and x.valor == v,
                             lambda x: x.tipo == "ch" and x.valor == fecha)
            if f < 0:
                return Txt(v), None
            a = self.sub(self.i, f).sequencia()
            self.i = f + 1
            return Delim(v, fecha, (a,)), None
        if v == "√":
            return self.raiz(), None
        if v == "■":
            return self.matriz_de_grupo(), None
        if v in NARIO_DO_CHAR:
            return self.operador_grande(v), None
        return Txt(v), None

    def operador_grande(self, chr_: str) -> object:
        sub = sup = None
        while True:
            t = self.ver()
            if t is not None and t.tipo == "ch" and t.valor == "_" and sub is None:
                self.i += 1
                sub = self.arg_indice()
            elif t is not None and t.tipo == "ch" and t.valor == "^" and sup is None:
                self.i += 1
                sup = self.arg_indice()
            else:
                break
        corpo = self.corpo_de_operador()
        return Nary(chr_, sub, sup, corpo, EMBAIXO_PADRAO.get(chr_, False))

    def raiz(self) -> object:
        grau = None
        t = self.ver()
        if t is not None and t.tipo == "ch" and t.valor == "[":
            f = self._paren(self.i)
            if f >= 0 and self.t[f].valor == "]":
                grau = self.sub(self.i + 1, f).sequencia()
                self.i = f + 1
        return Rad(self.grupo_obrigatorio("\\sqrt"), grau)

    def matriz_de_grupo(self) -> object:
        if not self.eh("ch", "("):
            return Txt("■")
        f = self._paren(self.i)
        if f < 0:
            return Txt("■")
        miolo = self.t[self.i + 1:f]
        self.i = f + 1
        return Mat(self._celulas(miolo, ("ch", "@")))

    def _celulas(self, toks: list[_Tok], sep_linha: tuple) -> tuple:
        linhas: list[list[list[_Tok]]] = [[[]]]
        d = 0
        for t in toks:
            if t.tipo == "ch" and t.valor in "{([":
                d += 1
            elif t.tipo == "ch" and t.valor in "})]":
                d -= 1
            if d == 0 and (t.tipo, t.valor) == sep_linha:
                linhas.append([[]])
            elif d == 0 and t.tipo == "ch" and t.valor == "&":
                linhas[-1].append([])
            else:
                linhas[-1][-1].append(t)
        if len(linhas) > 1 and all(not c for c in linhas[-1]):
            linhas.pop()  # `\\` antes do \end
        colunas = max(len(r) for r in linhas)
        if len(linhas) * colunas > 400:
            raise ErroLinear("A matriz é grande demais.")
        saida = []
        for r in linhas:
            cels = [_Analisador(c, self.nivel + 1).sequencia() for c in r]
            cels += [VAZIO] * (colunas - len(cels))
            saida.append(tuple(cels))
        return tuple(saida)

    def comando(self, t: _Tok, simples: bool) -> tuple[object, object | None]:
        n = t.valor
        if n in SIMBOLOS:
            return Txt(SIMBOLOS[n]), None
        if n in ESPACOS:
            return (Txt(ESPACOS[n]) if ESPACOS[n] else VAZIO), None
        if n in NARIOS:
            return self.operador_grande(NARIOS[n][0]), None
        if n in FUNCOES:
            return Txt(n), None  # (so' como indice: `e^\sin`)
        if n in ("frac", "dfrac", "tfrac", "binom"):
            num = self.grupo_obrigatorio("\\" + n)
            den = self.grupo_obrigatorio("\\" + n)
            if n == "binom":
                return Delim("(", ")", (Frac(num, den, "nobar"),)), None
            return Frac(num, den), None
        if n == "sqrt":
            return self.raiz(), None
        if n in ACENTOS:
            return Acc(ACENTOS[n], self.grupo_obrigatorio("\\" + n)), None
        if n == "overline":
            return Barra(self.grupo_obrigatorio("\\overline"), True), None
        if n == "underline":
            return Barra(self.grupo_obrigatorio("\\underline"), False), None
        if n in ("mathrm", "mathbf", "mathit", "boldsymbol", "operatorname"):
            a = self.grupo_obrigatorio("\\" + n)
            sty = {"mathrm": "p", "operatorname": "p", "mathbf": "b", "mathit": "i",
                   "boldsymbol": "bi"}[n]
            return _com_estilo(a, sty), None
        if n == "left":
            return self.com_left(), None
        if n == "begin":
            return self.ambiente(), None
        if n in _PARES_CMD:
            fecha_cmd, abre, fecha = _PARES_CMD[n]
            f = self._varrer(self.i - 1, lambda x: x.tipo == "cmd" and x.valor == n,
                             lambda x: x.tipo == "cmd" and x.valor == fecha_cmd)
            if f >= 0:
                a = self.sub(self.i, f).sequencia()
                self.i = f + 1
                return Delim(abre, fecha, (a,)), None
            return Txt(abre), None
        if n in _DELIM_CMD:
            return Txt(_DELIM_CMD[n]), None
        if n == "\\":
            return Txt("\n"), None
        if n in ("right", "end"):
            raise ErroLinear(f"\\{n} sem o \\left ou o \\begin correspondente.")
        raise ErroLinear(f"Comando desconhecido: \\{n}")

    def _delim_do_left(self, t: _Tok | None) -> str:
        if t is None:
            raise ErroLinear("Falta o delimitador depois de \\left ou \\right.")
        if t.tipo == "ch":
            return "" if t.valor == "." else t.valor
        if t.tipo == "esc":
            return "‖" if t.valor == "|" else t.valor
        if t.tipo == "cmd" and t.valor in _DELIM_CMD:
            return _DELIM_CMD[t.valor]
        raise ErroLinear("Delimitador inválido depois de \\left ou \\right.")

    def com_left(self) -> object:
        f = self._left(self.i - 1)
        if f < 0:
            raise ErroLinear("\\left sem o \\right correspondente.")
        abre = self._delim_do_left(self.ver())
        fecha = self._delim_do_left(self.t[f + 1] if f + 1 < len(self.t) else None)
        a = self.sub(self.i + 1, f).sequencia()
        self.i = f + 2
        return Delim(abre, fecha, (a,))

    def ambiente(self) -> object:
        if not (self.eh("ch", "{") and self.eh("ch", "}", 2) and self.ver(1) is not None):
            raise ErroLinear("\\begin sem o nome do ambiente.")
        nome = self.ver(1).valor
        self.i += 3
        if nome not in AMBIENTES:
            raise ErroLinear(f"Ambiente não suportado: {nome}.")
        d = 0
        fim = -1
        for k in range(self.i, len(self.t)):
            x = self.t[k]
            if x.tipo == "cmd" and x.valor == "begin":
                d += 1
            elif x.tipo == "cmd" and x.valor == "end":
                if d == 0:
                    fim = k
                    break
                d -= 1
        if fim < 0 or fim + 3 >= len(self.t) or not (
                self.t[fim + 1].valor == "{" and self.t[fim + 2].valor == nome
                and self.t[fim + 3].valor == "}"):
            raise ErroLinear(f"Falta o \\end{{{nome}}}.")
        miolo = self.t[self.i:fim]
        self.i = fim + 4
        m = Mat(self._celulas(miolo, ("cmd", "\\")))
        abre, fecha = AMBIENTES[nome]
        return Delim(abre, fecha, (m,)) if abre else m


def _com_estilo(no, sty: str):
    if isinstance(no, Txt):
        return Txt(no.texto, sty if no.sty is None else no.sty)
    if isinstance(no, Seq):
        return juntar([_com_estilo(x, sty) for x in no.itens])
    return no


def analisar(texto: str) -> object:
    """O texto linear como arvore (ja' normalizada). `ErroLinear`, com a mensagem para o usuario,
    se nao der."""
    a = _Analisador(_tokens(texto))
    no = a.sequencia()
    if profundidade(no) > PROFUNDIDADE_MAXIMA:
        raise ErroLinear("A equação tem estruturas aninhadas demais.")
    if contar_nos(no) > NOS_MAXIMOS:
        raise ErroLinear("A equação é complexa demais.")
    return no


# -- arvore -> formato linear ---------------------------------------------------------------

class _Fora(Exception):
    """O no nao cabe no formato linear."""


_ESPECIAIS = set("{}^_/&()[]|\"'")


def _pecas(pecas: list[str]) -> str:
    """Junta pecas, com um espaco depois de comando seguido de letra ASCII."""
    saida = ""
    for p in pecas:
        if saida and p and p[0].isascii() and p[0].isalpha():
            fim = len(saida)
            k = fim
            while k > 0 and saida[k - 1].isascii() and saida[k - 1].isalpha():
                k -= 1
            if 0 < k < fim and saida[k - 1] == "\\" and (k < 2 or saida[k - 2] != "\\"):
                saida += " "
        saida += p
    return saida


def _txt(t: Txt) -> str:
    if t.sty == "nor":
        if '"' in t.texto:
            raise _Fora("aspas no texto")
        return '"' + t.texto + '"'
    saida = []
    for c in t.texto:
        if c in NOME_DO_ESPACO:
            saida.append("\\" + NOME_DO_ESPACO[c])
        elif c == " ":
            saida.append("\\ ")
        elif c == "\n":
            saida.append("\\\\")
        elif c == "\\":
            saida.append("\\backslash")
        elif c in _ESPECIAIS:
            saida.append("\\" + c)
        elif c in NOME_DO_SIMBOLO:
            saida.append("\\" + NOME_DO_SIMBOLO[c])
        elif c in NARIO_DO_CHAR:
            saida.append("\\" + NARIO_DO_CHAR[c])
        elif c in _CMD_DO_DELIM:
            saida.append("\\" + _CMD_DO_DELIM[c])
        else:
            saida.append(c)
    s = _pecas(saida)
    if t.sty:
        comando = {"p": "mathrm", "b": "mathbf", "i": "mathit", "bi": "boldsymbol"}.get(t.sty)
        if comando is None:
            raise _Fora("estilo de texto")
        return "\\" + comando + "{" + s + "}"
    return s


_NUMERO = re.compile(r"[0-9]+(?:[.,][0-9]+)?")


def _numero(texto: str) -> bool:
    return _NUMERO.fullmatch(texto) is not None


def _simples(no) -> bool:
    """Texto automatico de um atomo so': uma letra, um numero ou um simbolo."""
    if not isinstance(no, Txt) or no.sty is not None or not no.texto:
        return False
    if _numero(no.texto):
        return True
    return len(no.texto) == 1 and no.texto not in "\n "


def _arg(no, chaves: bool = False) -> str:
    """O no como argumento de indice: sem chaves se for atomo simples."""
    if not chaves and _simples(no):
        s = _txt(no)
        if s and s != "\\ ":
            return s
    return "{" + _l(no) + "}"


def _base(no) -> str:
    """A base de um indice: um atomo, ou o no entre chaves."""
    if _simples(no):
        return _txt(no)
    if isinstance(no, Txt) and no.sty not in (None, "nor") and len(no.texto) >= 1:
        return _txt(no)
    if isinstance(no, (Delim, Rad, Acc, Barra, Mat)):
        return _l_item(no)
    return "{" + _l(no) + "}"


def _operando(no) -> str:
    if isinstance(no, Delim):
        return _delimitador(no, ajustavel=True)
    if _simples(no) or isinstance(no, (Sup, Sub, SubSup, Rad, Acc, Barra, Mat)):
        return _l_item(no) if not isinstance(no, Txt) else _txt(no)
    if isinstance(no, Txt) and no.sty not in (None, "nor"):
        return _txt(no)
    return "(" + _l(no) + ")"  # os parenteses de um operando de `/` nao ficam na arvore


def _l(no) -> str:
    if isinstance(no, Seq):
        return _pecas([_l_item(x) for x in no.itens])
    return _l_item(no)


def _l_item(no) -> str:
    if isinstance(no, Txt):
        return _txt(no)
    if isinstance(no, Seq):
        return "{" + _l(no) + "}"
    if isinstance(no, Frac):
        if no.tipo == "nobar":
            return "\\binom{" + _l(no.num) + "}{" + _l(no.den) + "}"
        if no.tipo != "bar":
            raise _Fora("fração fora do formato")
        return _operando(no.num) + "/" + _operando(no.den)
    if isinstance(no, Rad):
        g = "" if no.grau is None else "[" + _l(no.grau) + "]"
        return "\\sqrt" + g + "{" + _l(no.corpo) + "}"
    if isinstance(no, Sup):
        if no.sup == Txt("′"):
            return _base(no.base) + "'"
        return _base(no.base) + "^" + _arg(no.sup)
    if isinstance(no, Sub):
        return _base(no.base) + "_" + _arg(no.sub)
    if isinstance(no, SubSup):
        return _base(no.base) + "_" + _arg(no.sub) + "^" + _arg(no.sup)
    if isinstance(no, Nary):
        nome = NARIO_DO_CHAR.get(no.chr)
        if nome is None or EMBAIXO_PADRAO.get(no.chr, False) != no.embaixo:
            raise _Fora("operador fora do formato")
        s = "\\" + nome
        if no.sub is not None:
            s += "_" + _arg(no.sub, True)
        if no.sup is not None:
            s += "^" + _arg(no.sup, True)
        return s + "{" + _l(no.corpo) + "}"
    if isinstance(no, Delim):
        return _delimitador(no)
    if isinstance(no, Mat):
        return _matriz(no, "matrix")
    if isinstance(no, Func):
        return _funcao(no)
    if isinstance(no, Acc):
        n = NOME_DO_ACENTO.get(no.chr)
        if n is None:
            raise _Fora("acento fora do formato")
        return "\\" + n + "{" + _l(no.base) + "}"
    if isinstance(no, Barra):
        return ("\\overline{" if no.topo else "\\underline{") + _l(no.base) + "}"
    raise _Fora("elemento fora do formato")


def _delim_ajustavel(c: str) -> str:
    if c == "":
        return "."
    if c in "([])|":
        return c
    if c in "{}":
        return "\\" + c
    if c in _CMD_DO_DELIM:
        return "\\" + _CMD_DO_DELIM[c] + " "
    if c == "‖":
        return "\\| "
    return c


def _delimitador(no: Delim, ajustavel: bool = False) -> str:
    if len(no.itens) != 1:
        raise _Fora("delimitador com varios itens")
    (item,) = no.itens
    par = (no.abre, no.fecha)
    if isinstance(item, Mat) and par in AMBIENTE_DO_PAR:
        return _matriz(item, AMBIENTE_DO_PAR[par])
    if isinstance(item, Frac) and item.tipo == "nobar" and par == ("(", ")") and not ajustavel:
        return "\\binom{" + _l(item.num) + "}{" + _l(item.den) + "}"
    dentro = _l(item)
    abrir_fechar = {("(", ")"), ("[", "]"), ("(", "]"), ("[", ")"), ("|", "|"), ("‖", "‖"),
                    ("⟨", "⟩"), ("⌊", "⌋"), ("⌈", "⌉"), ("{", "}")}
    if ajustavel or par not in abrir_fechar or isinstance(item, Mat) or \
            (item.__class__ is Frac and item.tipo == "nobar"):
        return "\\left" + _delim_ajustavel(no.abre) + dentro + "\\right" + _delim_ajustavel(no.fecha)
    a, f = par
    if a == "{":
        return "\\{" + dentro + "\\}"
    if a in _CMD_DO_DELIM:
        return "\\" + _CMD_DO_DELIM[a] + " " + dentro + "\\" + _CMD_DO_DELIM[f] + " "
    return a + dentro + f


def _matriz(m: Mat, ambiente: str) -> str:
    corpo = " \\\\ ".join(" & ".join(_l(c) for c in linha) for linha in m.linhas)
    return "\\begin{" + ambiente + "} " + corpo + " \\end{" + ambiente + "}"


def _funcao(no: Func) -> str:
    n = no.nome
    if isinstance(n, Txt) and n.sty == "p" and n.texto in FUNCOES:
        base = "\\" + n.texto
    elif isinstance(n, Limite) and not n.acima and isinstance(n.base, Txt) \
            and n.base.sty == "p" and n.base.texto in FUNCOES_COM_LIMITE:
        base = "\\" + n.base.texto + "_" + _arg(n.lim, True)
    elif isinstance(n, (Sup, Sub, SubSup)) and isinstance(n.base, Txt) and n.base.sty == "p" \
            and n.base.texto in FUNCOES:
        base = "\\" + n.base.texto
        if isinstance(n, (Sub, SubSup)):
            base += "_" + _arg(n.sub, True)
        if isinstance(n, (Sup, SubSup)):
            base += "^" + _arg(n.sup, True)
    else:
        raise _Fora("nome de função fora do formato")
    a = no.arg
    if isinstance(a, Seq) and not a.itens:
        return base + "{}"
    if isinstance(a, Delim) and len(a.itens) == 1 and (a.abre, a.fecha) == ("(", ")"):
        return base + _delimitador(a)
    if _simples(a):
        s = _txt(a)
        if not s.startswith("\\"):
            return base + " " + s
    return base + "{" + _l(a) + "}"


def linear(no) -> str | None:
    """O formato linear de `no`, ou None se algum pedaco nao cabe nele."""
    corpo = no.corpo if isinstance(no, Equacao) else no
    try:
        return _l(corpo)
    except (_Fora, RecursionError):
        return None


def editavel(no) -> str | None:
    """O texto linear de `no` se lido de novo da' a mesma arvore; senao None."""
    corpo = no.corpo if isinstance(no, Equacao) else no
    s = linear(corpo)
    if s is None:
        return None
    try:
        volta = analisar(s)
    except (ErroLinear, RecursionError):
        return None
    return s if volta == juntar([corpo]) else None


def texto_simples(no) -> str:
    """O que a equacao diz, para quem nao a ve (leitor de tela, .txt, busca): o formato linear se
    der, senao os textos de dentro."""
    corpo = no.corpo if isinstance(no, Equacao) else no
    s = linear(corpo)
    if s is not None:
        return s
    partes: list[str] = []
    pilha = [corpo]
    while pilha:
        x = pilha.pop()
        if isinstance(x, Txt):
            partes.append(x.texto)
        else:
            pilha.extend(reversed(filhos(x)))
    return "".join(partes)
