"""Classificar (0.1.48): a ordem das linhas de uma tabela ou dos paragrafos de uma selecao. Sem Qt.

O que e' puro fica aqui: ler o numero e a data de um texto, partir um paragrafo em campos e achar a
permutacao. Mover as linhas e os paragrafos de verdade e' de `edicao/classificar.py`.

- ate' `CHAVES_MAXIMAS` chaves, cada uma com campo (coluna da tabela ou campo do paragrafo), tipo
  (texto, numero ou data) e sentido; a primeira que desempata decide;
- a ordem e' estavel: o que empata fica na ordem de antes (tambem no sentido decrescente);
- numero: o primeiro numero do texto, lido como no Brasil (1.234,56) e tambem 1,234.56; data: dd/mm/aaaa
  (e d-m-aa, d.m.aaaa), aaaa-mm-dd, "12 de marco de 2024", "mar 2024", com hora opcional; o texto sem
  numero ou sem data vale menos que todos (vem primeiro no crescente), como a celula vazia no Word;
- texto: quem compara e' de fora (`edicao/classificar.py` passa o QCollator do pt-BR); sem ele vale
  uma comparacao propria sem acento e sem caixa, so' para o teste e para quem nao tem Qt.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date
from functools import cmp_to_key
from typing import Callable, Sequence

CHAVES_MAXIMAS = 3
TIPOS = ("texto", "numero", "data")
#: Separadores de campo do paragrafo: o nome que o dialogo mostra -> o caractere.
SEPARADORES = {"tabulacao": "\t", "ponto_e_virgula": ";", "virgula": ","}
#: Linhas a mais do que isso nao se classifica (o tempo cresce e o Word tambem limita).
LINHAS_MAXIMAS = 20000
#: Quanto do texto de cada celula entra na chave (o resto nao muda a ordem de ninguem).
TEXTO_MAXIMO = 2000

_MESES = ("janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro",
          "outubro", "novembro", "dezembro")


@dataclass(frozen=True)
class Chave:
    """Uma chave de classificacao. `campo` e' a coluna (tabela) ou o campo do paragrafo, a partir
    de 0; no paragrafo, 0 sem separador e' o paragrafo inteiro."""
    campo: int = 0
    tipo: str = "texto"
    crescente: bool = True


@dataclass(frozen=True)
class Opcoes:
    chaves: tuple[Chave, ...] = (Chave(),)
    ignora_caixa: bool = True


def problema_das_opcoes(opcoes: Opcoes, campos: int) -> str | None:
    """Por que as opcoes nao servem; None se servem. `campos`: quantas colunas ou campos ha'."""
    if not 1 <= len(opcoes.chaves) <= CHAVES_MAXIMAS:
        return f"Use de 1 a {CHAVES_MAXIMAS} chaves de classificação."
    for chave in opcoes.chaves:
        if chave.tipo not in TIPOS:
            return "Classifique como texto, número ou data."
        if not 0 <= chave.campo < max(1, campos):
            return "A coluna escolhida não existe."
    return None


# -- numero ----------------------------------------------------------------------------------------

_NUMERO = re.compile(r"[-+−(]?\s*\d[\d.,\s ]*\d|[-+−(]?\s*\d")


def numero_do_texto(texto: str) -> float | None:
    """O primeiro numero do texto, lendo como no Brasil (1.234,56) e tambem 1,234.56; o parentese
    e o sinal de menos negativam. None se nao ha' digito."""
    m = _NUMERO.search(texto[:TEXTO_MAXIMO].replace("\u00a0", " "))
    if m is None:
        return None
    bruto = m.group(0)
    negativo = bruto.lstrip().startswith(("-", "−", "("))
    digitos = re.sub(r"[^\d.,]", "", bruto)
    if not digitos:
        return None
    ponto, virgula = digitos.rfind("."), digitos.rfind(",")
    if ponto >= 0 and virgula >= 0:
        decimal = "." if ponto > virgula else ","
    elif virgula >= 0:
        decimal = ","
    elif ponto >= 0:
        # um ponto so' com tres digitos depois e' milhar (1.234); senao e' decimal (1.5)
        depois = len(digitos) - ponto - 1
        decimal = "." if digitos.count(".") == 1 and depois != 3 else None
    else:
        decimal = None
    if decimal is None:
        limpo = digitos.replace(".", "").replace(",", "")
    else:
        inteira, _, fracao = digitos.rpartition(decimal)
        limpo = re.sub(r"[.,]", "", inteira) + "." + re.sub(r"[.,]", "", fracao)
    try:
        valor = float(limpo)
    except ValueError:
        return None
    if valor != valor or valor in (float("inf"), float("-inf")):
        return None
    return -valor if negativo else valor


# -- data ------------------------------------------------------------------------------------------

_HORA = r"(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?"
_DATA_NUMERICA = re.compile(r"(?<![\d/.-])(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})(?![\d/.-])" + _HORA)
_DATA_ISO = re.compile(r"(?<![\d/.-])(\d{4})-(\d{1,2})-(\d{1,2})(?![\d/-])" + _HORA)
_DATA_EXTENSO = re.compile(r"(?<!\d)(\d{1,2})\s*(?:de\s+)?([a-zç]{3,9})\.?\s*(?:de\s+)?(\d{4})(?!\d)" + _HORA)
_MES_E_ANO = re.compile(r"(?<![a-zç])([a-zç]{3,9})\.?\s*(?:de\s+)?(\d{4})(?!\d)")
_MES_E_ANO_NUMERICO = re.compile(r"(?<![\d/.-])(\d{1,2})/(\d{4})(?![\d/.-])")


def _sem_acento(texto: str) -> str:
    base = unicodedata.normalize("NFKD", texto)
    return "".join(ch for ch in base if not unicodedata.combining(ch))


def _mes_do_nome(nome: str) -> int | None:
    nome = _sem_acento(nome).casefold()
    if len(nome) < 3:
        return None
    for i, mes in enumerate(_MESES):
        if mes == nome or (len(nome) <= 4 and mes.startswith(nome) and len(nome) >= 3):
            return i + 1
    return None


def _ano(texto: str) -> int:
    ano = int(texto)
    if len(texto) == 2:
        ano += 2000 if ano < 30 else 1900  # a regra do Word para dois digitos
    return ano


def _como_numero(dia: int, mes: int, ano: int, h=None, mi=None, s=None) -> float | None:
    try:
        d = date(ano, mes, dia)
        hora = int(h) if h else 0
        minuto = int(mi) if mi else 0
        segundo = int(s) if s else 0
    except ValueError:
        return None
    if hora > 23 or minuto > 59 or segundo > 59:
        return None
    return d.toordinal() * 86400.0 + hora * 3600 + minuto * 60 + segundo


def data_do_texto(texto: str) -> float | None:
    """A primeira data do texto como um numero que cresce com o tempo; None se nao ha' data valida."""
    t = texto[:TEXTO_MAXIMO].replace("\u00a0", " ").strip()
    m = _DATA_ISO.search(t)
    if m:
        valor = _como_numero(int(m.group(3)), int(m.group(2)), int(m.group(1)), *m.groups()[3:])
        if valor is not None:
            return valor
    m = _DATA_NUMERICA.search(t)
    if m:
        valor = _como_numero(int(m.group(1)), int(m.group(2)), _ano(m.group(3)), *m.groups()[3:])
        if valor is not None:
            return valor
    baixo = t.casefold()
    for m in _DATA_EXTENSO.finditer(baixo):
        mes = _mes_do_nome(m.group(2))
        if mes is not None:
            valor = _como_numero(int(m.group(1)), mes, int(m.group(3)), *m.groups()[3:])
            if valor is not None:
                return valor
    m = _MES_E_ANO_NUMERICO.search(t)
    if m:
        valor = _como_numero(1, int(m.group(1)), int(m.group(2)))
        if valor is not None:
            return valor
    for m in _MES_E_ANO.finditer(baixo):
        mes = _mes_do_nome(m.group(1))
        if mes is not None:
            valor = _como_numero(1, mes, int(m.group(2)))
            if valor is not None:
                return valor
    return None


# -- campos do paragrafo --------------------------------------------------------------------------

def campos_do_texto(texto: str, separador: str | None) -> list[str]:
    """O texto partido pelo separador (o caractere); sem separador, o texto inteiro e' o campo 0."""
    if not separador:
        return [texto]
    return texto.split(separador)


# -- comparar --------------------------------------------------------------------------------------

def comparar_texto_simples(a: str, b: str, ignora_caixa: bool = True) -> int:
    """Sem acento e (se pedido) sem caixa primeiro; o acento e a caixa so' desempatam. Para quem
    nao tem o QCollator."""
    fa, fb = _sem_acento(a).casefold(), _sem_acento(b).casefold()
    if fa != fb:
        return -1 if fa < fb else 1
    ca, cb = a.casefold(), b.casefold()
    if ca != cb:
        return -1 if ca < cb else 1
    if not ignora_caixa and a != b:
        return -1 if a > b else 1  # minuscula antes da maiuscula, como a ordem de dicionario
    return 0


def _valor(texto: str, tipo: str):
    texto = texto.strip()
    if tipo == "numero":
        n = numero_do_texto(texto)
        return (0, 0.0) if n is None else (1, n)
    if tipo == "data":
        d = data_do_texto(texto)
        return (0, 0.0) if d is None else (1, d)
    return texto[:TEXTO_MAXIMO]


def ordem(linhas: Sequence[Sequence[str]], opcoes: Opcoes,
          comparar: Callable[[str, str, bool], int] | None = None) -> list[int]:
    """A nova ordem: o indice (em `linhas`) de quem fica em cada posicao. `linhas[i][campo]` e' o
    texto; campo que nao existe na linha vale texto vazio. Estavel."""
    comparar = comparar or comparar_texto_simples
    chaves = opcoes.chaves
    valores = []
    for linha in linhas:
        valores.append([_valor(linha[k.campo] if 0 <= k.campo < len(linha) else "", k.tipo)
                        for k in chaves])

    def cmp(i: int, j: int) -> int:
        for n, k in enumerate(chaves):
            a, b = valores[i][n], valores[j][n]
            if k.tipo == "texto":
                r = comparar(a, b, opcoes.ignora_caixa)
            else:
                r = (a > b) - (a < b)
            if r:
                return r if k.crescente else -r
        return 0

    return sorted(range(len(linhas)), key=cmp_to_key(cmp))
