"""Contagem de palavras e de caracteres do texto. Sem Qt.

Palavra e' qualquer sequencia separada por espaco em branco. As quebras que o Qt
usa para paragrafo (U+2029) e para linha (U+2028) contam como espaco e nao
entram na contagem de caracteres, como no Word.
"""

from __future__ import annotations

from dataclasses import dataclass

_QUEBRAS = (" ", " ", "\n", "\r")


@dataclass(frozen=True)
class Contagem:
    palavras: int
    caracteres: int
    caracteres_sem_espacos: int


def contar(texto: str) -> Contagem:
    # A imagem ocupa um caractere de objeto (U+FFFC) no texto; o Word nao a conta.
    texto = texto.replace(chr(0xFFFC), "")
    quebras = sum(texto.count(q) for q in _QUEBRAS)
    return Contagem(
        palavras=len(texto.split()),
        caracteres=len(texto) - quebras,
        caracteres_sem_espacos=sum(1 for c in texto if not c.isspace()),
    )


@dataclass(frozen=True)
class Estatisticas:
    """Contar palavras (0.1.42), como o Word: paginas, palavras, caracteres com e sem espacos,
    paragrafos e linhas."""
    paginas: int = 0
    palavras: int = 0
    caracteres: int = 0
    caracteres_sem_espacos: int = 0
    paragrafos: int = 0
    linhas: int = 0

    def linhas_do_dialogo(self) -> list[tuple[str, int]]:
        """(rotulo, valor) de cada linha do dialogo, na ordem do Word."""
        return [("Páginas", self.paginas), ("Palavras", self.palavras),
                ("Caracteres (sem espaços)", self.caracteres_sem_espacos),
                ("Caracteres (com espaços)", self.caracteres),
                ("Parágrafos", self.paragrafos), ("Linhas", self.linhas)]


def somar(partes: list[Contagem]) -> Contagem:
    """A soma de varias contagens (corpo, notas, caixas de texto): palavras nao se juntam de uma
    parte para a outra."""
    return Contagem(sum(c.palavras for c in partes), sum(c.caracteres for c in partes),
                    sum(c.caracteres_sem_espacos for c in partes))


def montar(textos: list[str], paginas: int, paragrafos: int, linhas: int) -> Estatisticas:
    """As estatisticas de uma lista de textos (cada um contado a parte e somado)."""
    total = somar([contar(t) for t in textos])
    return Estatisticas(paginas, total.palavras, total.caracteres, total.caracteres_sem_espacos,
                        paragrafos, linhas)
