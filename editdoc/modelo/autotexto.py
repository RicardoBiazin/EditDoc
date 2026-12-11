"""Partes Rapidas (Autotexto), 0.1.48: o modelo e o JSON da galeria. Sem Qt e sem I/O.

Uma `Parte` e' um nome e um ou mais paragrafos de trechos com a formatacao BASICA do Word:
negrito, italico, sublinhado, tachado, tamanho, fonte e cor, mais o estilo do paragrafo (pelo NOME,
que vale em qualquer documento) e o alinhamento. Imagem, tabela, campo, nota e qualquer objeto
ficam de fora: a Parte e' so' texto.

O arquivo da galeria e' JSON, e e' dado, nao confianca (regra 1 do CLAUDE.md: nada de pickle, eval
ou codigo guardado): `lista_de_json` valida tudo, tipo e tamanho, e descarta o que nao vale em vez
de recusar o arquivo inteiro. Limites: `LIMITE_PARTES` partes, `LIMITE_PARAGRAFOS` paragrafos e
`LIMITE_CARACTERES` caracteres por parte, `LIMITE_ARQUIVO` bytes no arquivo.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass

VERSAO_DO_ARQUIVO = 1
LIMITE_PARTES = 200
LIMITE_PARAGRAFOS = 100
LIMITE_TRECHOS = 500
LIMITE_CARACTERES = 50000
LIMITE_ARQUIVO = 2 * 1024 * 1024
NOME_MAXIMO = 64
ALINHAMENTOS = ("esquerda", "centro", "direita", "justificado")
_COR = re.compile(r"[0-9A-F]{6}")


@dataclass(frozen=True)
class Trecho:
    texto: str
    negrito: bool | None = None
    italico: bool | None = None
    sublinhado: bool | None = None
    tachado: bool | None = None
    tamanho_meio_pt: int | None = None  # 24 = 12 pt, como o w:sz
    fonte: str | None = None
    cor_hex: str | None = None  # "RRGGBB"


@dataclass(frozen=True)
class ParagrafoDaParte:
    trechos: tuple[Trecho, ...] = ()
    estilo: str | None = None  # o NOME do estilo ("heading 1"), nunca o id do documento de origem
    alinhamento: str | None = None

    def texto(self) -> str:
        return "".join(t.texto for t in self.trechos)


@dataclass(frozen=True)
class Parte:
    nome: str
    paragrafos: tuple[ParagrafoDaParte, ...] = ()

    def texto(self) -> str:
        return "\n".join(p.texto() for p in self.paragrafos)

    def caracteres(self) -> int:
        return sum(len(p.texto()) for p in self.paragrafos)


def nome_valido(nome) -> str | None:
    """O nome limpo (espacos juntados) ou None. Sem caractere de controle, 1 a `NOME_MAXIMO`."""
    if not isinstance(nome, str):
        return None
    limpo = " ".join(nome.split())
    if not limpo or len(limpo) > NOME_MAXIMO or not limpo.isprintable():
        return None
    return limpo


def _texto_do_trecho(texto) -> str | None:
    if not isinstance(texto, str) or not texto:
        return None
    if any(ord(c) < 32 and c != "\n" for c in texto):
        return None
    return texto


def _opcional_bool(valor):
    return valor if isinstance(valor, bool) else None


def _trecho(dado) -> Trecho | None:
    if not isinstance(dado, dict):
        return None
    texto = _texto_do_trecho(dado.get("texto"))
    if texto is None:
        return None
    tamanho = dado.get("tamanho")
    if isinstance(tamanho, bool) or not isinstance(tamanho, int) or not 2 <= tamanho <= 1638:
        tamanho = None
    fonte = dado.get("fonte")
    if not isinstance(fonte, str) or not 0 < len(fonte) <= 100 or not fonte.isprintable():
        fonte = None
    cor = dado.get("cor")
    if not isinstance(cor, str) or not _COR.fullmatch(cor):
        cor = None
    return Trecho(texto, _opcional_bool(dado.get("negrito")), _opcional_bool(dado.get("italico")),
                  _opcional_bool(dado.get("sublinhado")), _opcional_bool(dado.get("tachado")),
                  tamanho, fonte, cor)


def _paragrafo(dado) -> ParagrafoDaParte | None:
    if not isinstance(dado, dict):
        return None
    brutos = dado.get("trechos")
    if not isinstance(brutos, list):
        return None
    trechos = tuple(t for t in (_trecho(b) for b in brutos[:LIMITE_TRECHOS]) if t is not None)
    estilo = dado.get("estilo")
    if not isinstance(estilo, str) or not 0 < len(estilo) <= 100 or not estilo.isprintable():
        estilo = None
    alinhamento = dado.get("alinhamento")
    if alinhamento not in ALINHAMENTOS:
        alinhamento = None
    return ParagrafoDaParte(trechos, estilo, alinhamento)


def parte_de_dict(dado) -> Parte | None:
    """A `Parte` de um dicionario do JSON, ou None se nao vale (nome ruim, sem texto, grande
    demais)."""
    if not isinstance(dado, dict):
        return None
    nome = nome_valido(dado.get("nome"))
    brutos = dado.get("paragrafos")
    if nome is None or not isinstance(brutos, list) or not 0 < len(brutos) <= LIMITE_PARAGRAFOS:
        return None
    paragrafos = [_paragrafo(b) for b in brutos]
    if any(p is None for p in paragrafos):
        return None
    parte = Parte(nome, tuple(paragrafos))
    if not 0 < parte.caracteres() <= LIMITE_CARACTERES:
        return None
    return parte


def dict_da_parte(parte: Parte) -> dict:
    def trecho(t: Trecho) -> dict:
        saida: dict = {"texto": t.texto}
        for chave, valor in (("negrito", t.negrito), ("italico", t.italico),
                             ("sublinhado", t.sublinhado), ("tachado", t.tachado),
                             ("tamanho", t.tamanho_meio_pt), ("fonte", t.fonte), ("cor", t.cor_hex)):
            if valor is not None:
                saida[chave] = valor
        return saida

    return {"nome": parte.nome,
            "paragrafos": [{"trechos": [trecho(t) for t in p.trechos],
                            **({"estilo": p.estilo} if p.estilo else {}),
                            **({"alinhamento": p.alinhamento} if p.alinhamento else {})}
                           for p in parte.paragrafos]}


def json_da_lista(partes: list[Parte]) -> str:
    return json.dumps({"versao": VERSAO_DO_ARQUIVO, "partes": [dict_da_parte(p) for p in partes]},
                      ensure_ascii=False, indent=2)


def lista_de_json(texto) -> list[Parte]:
    """As partes validas do JSON. Arquivo ilegivel, grande demais ou de outra forma: lista vazia.
    Parte invalida e' descartada, as outras ficam; nome repetido (sem diferenca de caixa) fica o
    primeiro."""
    if isinstance(texto, (bytes, bytearray)):
        if len(texto) > LIMITE_ARQUIVO:
            return []
        try:
            texto = bytes(texto).decode("utf-8")
        except UnicodeDecodeError:
            return []
    if not isinstance(texto, str) or len(texto) > LIMITE_ARQUIVO:
        return []
    try:
        bruto = json.loads(texto)
    except (ValueError, RecursionError):
        return []
    if not isinstance(bruto, dict) or not isinstance(bruto.get("partes"), list):
        return []
    saida: list[Parte] = []
    vistos: set[str] = set()
    for item in bruto["partes"][:LIMITE_PARTES * 2]:
        parte = parte_de_dict(item)
        if parte is None or parte.nome.casefold() in vistos:
            continue
        vistos.add(parte.nome.casefold())
        saida.append(parte)
        if len(saida) >= LIMITE_PARTES:
            break
    return saida


def achar(partes: list[Parte], nome: str) -> Parte | None:
    alvo = " ".join(nome.split()).casefold()
    return next((p for p in partes if p.nome.casefold() == alvo), None)


def com_parte(partes: list[Parte], parte: Parte) -> list[Parte] | None:
    """A lista com a parte guardada (troca a de mesmo nome); None se a galeria esta' cheia."""
    alvo = parte.nome.casefold()
    saida = [parte if p.nome.casefold() == alvo else p for p in partes]
    if not any(p.nome.casefold() == alvo for p in partes):
        if len(partes) >= LIMITE_PARTES:
            return None
        saida.append(parte)
    return saida


def sem_parte(partes: list[Parte], nome: str) -> list[Parte]:
    alvo = " ".join(nome.split()).casefold()
    return [p for p in partes if p.nome.casefold() != alvo]


def ordenadas(partes: list[Parte]) -> list[Parte]:
    return sorted(partes, key=lambda p: (p.nome.casefold(), p.nome))
