"""Mala direta: a fonte de dados e o campo MERGEFIELD. Sem Qt e sem lxml.

A fonte (um CSV ou a primeira planilha de um .xlsx) e' DADO, nunca codigo: cada valor e' texto, e o
texto nunca e' interpretado como campo, formula, macro ou instrucao. Os valores entram no
documento so' como texto de run, ja' sem os caracteres de controle que o XML 1.0 nao aceita.

Limites, todos com mensagem em portugues (`ErroDeDados`):

- `LIMITE_ARQUIVO_BYTES` o arquivo em disco; `LIMITE_REGISTROS` registros; `LIMITE_CAMPOS` colunas;
  `LIMITE_CELULA` caracteres por celula; `LIMITE_CELULAS` celulas no total (registros x campos).

O campo MERGEFIELD (`MERGEFIELD Nome \\* MERGEFORMAT`, como o Word grava) e' lido por `ler_mergefield`:
o nome do campo da fonte (com aspas se tem espaco), `\\b "texto"` e `\\f "texto"` (texto antes e depois,
so' com valor), `\\* Upper|Lower|FirstCap|Caps` (caixa). `\\m`, `\\v`, `\\# ` e `\\@ ` sao lidos e
ignorados. O nome casa com o da fonte sem diferenciar caixa nem espaco de sublinhado (o Word troca o
espaco do cabecalho por sublinhado no nome do campo).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Iterable

#: Maiores fontes aceitas. Acima disto o arquivo e' recusado antes de virar memoria.
LIMITE_ARQUIVO_BYTES = 64 * 1024 * 1024
LIMITE_REGISTROS = 100_000
LIMITE_CAMPOS = 256
#: Caracteres numa celula (1 MB de texto).
LIMITE_CELULA = 1_048_576
#: Celulas (registros x campos) na fonte inteira; guarda a memoria.
LIMITE_CELULAS = 5_000_000
#: Maior nome de campo guardado (o Word limita o cabecalho do campo a 40).
LIMITE_NOME_CAMPO = 64
#: Registros numa mesclagem so'. Acima disto a pessoa escolhe um intervalo (cada registro e' uma
#: copia do documento: o layout de milhares de paginas nao cabe numa janela).
LIMITE_MESCLAGEM = 2000
#: Instrucao de campo mais longa que o EditDoc le (a mesma do leitor).
INSTRUCAO_MAXIMA = 4096

#: Controles invalidos em XML 1.0, surrogates soltos, noncharacters e o caractere de objeto (a mesma
#: lista do escritor: o que sobra aqui nao pode derrubar a gravacao).
_CONTROLE = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￼￾￿\ud800-\udfff]")
_PALAVRA = re.compile(r"[^\W_]+", re.UNICODE)

CAIXAS = ("Upper", "Lower", "FirstCap", "Caps")


class ErroDeDados(Exception):
    """A fonte de dados nao pode ser usada. `mensagem` ja' esta' em portugues, para a tela."""

    def __init__(self, mensagem: str) -> None:
        super().__init__(mensagem)
        self.mensagem = mensagem


def sanear_valor(texto: object) -> str:
    """O valor como entra no documento: fim de linha uniforme (LF), sem os caracteres de controle
    que o XML nao aceita, sem espaco nas pontas. Nunca levanta."""
    if not isinstance(texto, str):
        texto = "" if texto is None else str(texto)
    limpo = _CONTROLE.sub("", texto.replace("\r\n", "\n").replace("\r", "\n"))
    return limpo.strip()


def sanear_nome(texto: object) -> str:
    """O nome de um campo: uma linha so', espacos juntos, sem controle, no maximo
    `LIMITE_NOME_CAMPO` caracteres."""
    limpo = _CONTROLE.sub("", texto if isinstance(texto, str) else "")
    return " ".join(limpo.split())[:LIMITE_NOME_CAMPO]


def chave_do_campo(nome: str) -> str:
    """Como o nome do campo do documento casa com o da fonte: sem caixa e sem diferenca entre
    espaco e sublinhado."""
    return "_".join(nome.casefold().split())


@dataclass
class Fonte:
    """Os dados da mala direta: os nomes dos campos e um registro por linha.

    `origem`: so' o nome do arquivo (sem a pasta). `avisos`: o que o leitor ajustou (linhas com mais
    valores que colunas, nomes repetidos...), em portugues, para a tela mostrar."""
    campos: tuple = ()
    registros: list = field(default_factory=list)
    origem: str = ""
    avisos: list = field(default_factory=list)

    def __len__(self) -> int:
        return len(self.registros)

    def indice_do_campo(self, nome: str) -> int | None:
        chave = chave_do_campo(nome)
        for i, c in enumerate(self.campos):
            if chave_do_campo(c) == chave:
                return i
        return None

    def tem_campo(self, nome: str) -> bool:
        return self.indice_do_campo(nome) is not None

    def valores(self, registro: int) -> dict:
        """chave do campo -> valor do registro `registro` (a partir de 0)."""
        linha = self.registros[registro]
        return {chave_do_campo(c): linha[i] for i, c in enumerate(self.campos)}


def montar_fonte(linhas: Iterable, origem: str = "") -> Fonte:
    """A fonte a partir das linhas (listas de texto): a primeira e' o cabecalho. Aplica todos os
    limites enquanto le', sem juntar tudo antes."""
    campos: list[str] = []
    registros: list[tuple] = []
    avisos: list[str] = []
    ncampos = 0
    mais_valores = 0
    celulas = 0
    iterador = iter(linhas)
    cabecalho = None
    for bruta in iterador:
        if any(str(c).strip() for c in bruta):
            cabecalho = list(bruta)
            break
    if cabecalho is None:
        raise ErroDeDados("O arquivo está vazio: a primeira linha precisa ter os nomes dos campos.")
    while cabecalho and not str(cabecalho[-1]).strip():
        cabecalho.pop()  # colunas vazias que o Excel deixa no fim
    if len(cabecalho) > LIMITE_CAMPOS:
        raise ErroDeDados(f"A fonte de dados tem {len(cabecalho)} colunas; o limite é "
                          f"{LIMITE_CAMPOS}.")
    vistos: dict[str, int] = {}
    renomeados = 0
    for i, bruto in enumerate(cabecalho, start=1):
        nome = sanear_nome(bruto)
        if not nome:
            nome = f"Campo{i}"
            renomeados += 1
        base, n = nome, 1
        while chave_do_campo(nome) in vistos:
            n += 1
            sufixo = f" ({n})"
            nome = base[:LIMITE_NOME_CAMPO - len(sufixo)] + sufixo
        if nome != base and base != f"Campo{i}":
            renomeados += 1
        vistos[chave_do_campo(nome)] = i
        campos.append(nome)
    if renomeados:
        avisos.append(f"{renomeados} nome(s) de campo vazio ou repetido foi(ram) renomeado(s).")
    ncampos = len(campos)
    if ncampos == 0:
        raise ErroDeDados("A primeira linha do arquivo está vazia: ela precisa ter os nomes dos "
                          "campos.")
    for numero, bruta in enumerate(iterador, start=2):
        if len(registros) >= LIMITE_REGISTROS:
            raise ErroDeDados(f"A fonte de dados tem mais de {LIMITE_REGISTROS:,} registros; "
                              "o limite é esse.".replace(",", "."))
        if not any(str(c).strip() for c in bruta):
            continue  # linha em branco
        valores = []
        for j in range(min(len(bruta), ncampos)):
            v = bruta[j]
            if isinstance(v, str) and len(v) > LIMITE_CELULA:
                raise ErroDeDados(f"Uma célula da linha {numero} passa do limite de "
                                  f"{LIMITE_CELULA // 1_048_576} MB de texto.")
            valores.append(sanear_valor(v))
        if len(bruta) > ncampos and any(str(c).strip() for c in bruta[ncampos:]):
            mais_valores += 1
        valores.extend([""] * (ncampos - len(valores)))
        celulas += ncampos
        if celulas > LIMITE_CELULAS:
            raise ErroDeDados(f"A fonte de dados passa de {LIMITE_CELULAS:,} células "
                              "(registros x campos); use um arquivo menor.".replace(",", "."))
        registros.append(tuple(valores))
    if mais_valores:
        avisos.append(f"{mais_valores} linha(s) tinham mais valores que colunas; os valores a "
                      "mais foram ignorados.")
    return Fonte(tuple(campos), registros, origem, avisos)


# -- o campo MERGEFIELD -----------------------------------------------------------------------------

@dataclass(frozen=True)
class Mesclagem:
    """O que a instrucao de um MERGEFIELD pede."""
    nome: str
    antes: str = ""  # \b: texto antes do valor (so' com valor)
    depois: str = ""  # \f: texto depois do valor (so' com valor)
    caixa: str = ""  # \* Upper, Lower, FirstCap ou Caps


def _tokens(instrucao: str) -> list[tuple[str, str]]:
    """("opcao", letra ou '*') e ("texto", valor sem as aspas) da instrucao."""
    s, n, i = instrucao, len(instrucao), 0
    saida: list[tuple[str, str]] = []
    while i < n:
        c = s[i]
        if c.isspace():
            i += 1
        elif c == "\\" and i + 1 < n and not s[i + 1].isspace():
            saida.append(("opcao", s[i + 1]))
            i += 2
        elif c == '"':
            j, buf = i + 1, []
            while j < n and s[j] != '"':
                if s[j] == "\\" and j + 1 < n:
                    buf.append(s[j + 1])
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


def eh_mergefield(instrucao: str) -> bool:
    palavras = instrucao.split(None, 1)
    return bool(palavras) and palavras[0].upper() == "MERGEFIELD"


def ler_mergefield(instrucao: str) -> Mesclagem | None:
    """A instrucao de um MERGEFIELD; None se nao e' um ou se nao tem nome."""
    if not instrucao or len(instrucao) > INSTRUCAO_MAXIMA or not eh_mergefield(instrucao):
        return None
    partes = _tokens(instrucao)
    # Pula a palavra MERGEFIELD e as opcoes que vem antes do nome (raras).
    k = 0
    while k < len(partes) and not (partes[k][0] == "texto" and partes[k][1].upper() == "MERGEFIELD"):
        k += 1
    k += 1
    nome = None
    while k < len(partes):
        especie, valor = partes[k]
        if especie == "texto":
            nome = sanear_nome(valor)
            k += 1
            break
        k += 1
    if not nome:
        return None
    antes = depois = caixa = ""
    while k < len(partes):
        especie, valor = partes[k]
        k += 1
        if especie != "opcao":
            continue
        argumento = partes[k][1] if k < len(partes) and partes[k][0] == "texto" else None
        letra = valor.lower()
        if letra in "bf" and argumento is not None:
            if letra == "b":
                antes = argumento
            else:
                depois = argumento
            k += 1
        elif valor == "*" and argumento is not None:
            for c in CAIXAS:
                if argumento.lower() == c.lower():
                    caixa = c
            k += 1
        elif valor in ("#", "@") and argumento is not None:
            k += 1
    return Mesclagem(nome, antes, depois, caixa)


def _citar(nome: str) -> str:
    """O nome na instrucao: entre aspas se tem espaco ou qualquer coisa fora de letra, numero e
    sublinhado (aspas e barra dentro do nome viram espaco: nao cabem num nome de campo)."""
    nome = sanear_nome(nome).replace('"', " ").replace("\\", " ")
    nome = " ".join(nome.split())
    if nome and re.fullmatch(r"[\w]+", nome):
        return nome
    return f'"{nome}"'


def instrucao_mergefield(nome: str) -> str:
    """A instrucao que o Inserir Campo de Mesclagem grava, como o Word."""
    return f" MERGEFIELD {_citar(nome)} \\* MERGEFORMAT "


def resultado_na_tela(nome: str) -> str:
    """O que o campo mostra no texto do modelo: o nome entre aspas angulares, como no Word."""
    return "«" + sanear_nome(nome) + "»"


def _caixa(valor: str, caixa: str) -> str:
    if caixa == "Upper":
        return valor.upper()
    if caixa == "Lower":
        return valor.lower()
    if caixa == "FirstCap":
        return valor[:1].upper() + valor[1:].lower()
    if caixa == "Caps":
        return _PALAVRA.sub(lambda m: m.group(0)[:1].upper() + m.group(0)[1:].lower(), valor)
    return valor


def _sem_controle(texto: str) -> str:
    """O texto de `\\b` e `\\f` sem controle, mas com os espacos como estao (" - ", ", ")."""
    return _CONTROLE.sub("", texto.replace("\r\n", "\n").replace("\r", "\n"))


def valor_do_campo(m: Mesclagem, valor: str) -> str:
    """O texto que o campo vira com o valor do registro: a caixa pedida e, so' com valor, o texto
    antes (`\\b`) e depois (`\\f`)."""
    if not valor:
        return ""
    return _sem_controle(m.antes) + _caixa(valor, m.caixa) + _sem_controle(m.depois)
