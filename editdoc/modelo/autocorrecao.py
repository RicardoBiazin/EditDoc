"""AutoCorrecao ao digitar (0.1.48): as regras, sem Qt e sem I/O.

A interface (`interface/autocorrecao.py`) chama `corrigir` quando o usuario digita um espaco, uma
pontuacao ou Enter. A funcao olha o texto do paragrafo ANTES do cursor e devolve, no maximo, uma
`Correcao`: o trecho a trocar e o texto novo. Quem muda o documento e' a interface, num passo de
desfazer proprio (o Ctrl+Z desfaz so' a correcao, como no Word).

Regras, em ordem de prioridade:

1. Lista "substituir por" (editavel): `(c)` -> ©, `...` -> …, `--` -> travessao. A chave e' a palavra
   inteira antes do gatilho (sem espaco); chave que termina em `)` vale na hora, ao digitar o `)`.
2. Aspas retas -> aspas tipograficas do portugues (“ ” e ‘ ’; o apostrofo vira ’).
3. Duas maiusculas iniciais (DUas -> Duas), salvo palavra da lista de excecoes.
4. Dia da semana com maiuscula (opcional: em portugues o dia da semana e' minusculo).
5. Maiuscula no inicio da frase, salvo depois de abreviatura da lista de excecoes, de numero, de
   inicial isolada ou de reticencias.

Nunca age em palavra com digito, endereco (`www.`, `http`, `@`), objeto ou campo (o caractere de
objeto U+FFFC); isso o teste confere. Os limites da lista valem para o que vem do arquivo de
configuracao: ele e' dado, nao confianca.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

#: Caracteres que disparam a correcao ao serem digitados (o Enter chega como gatilho vazio).
GATILHOS = " .,;:!?)]}\"'"
#: Os que corrigem a PALAVRA de antes (letra maiuscula, lista). As aspas so' trocam a si mesmas.
GATILHOS_DE_PALAVRA = " .,;:!?)]}"

LIMITE_SUBSTITUICOES = 1000
LIMITE_CHAVE = 31
LIMITE_VALOR = 255
LIMITE_EXCECOES = 500
LIMITE_EXCECAO = 31
#: Quanto do paragrafo, antes do cursor, a interface entrega: palavras maiores que isto nao sao
#: corrigidas (e' um endereco, um codigo ou lixo colado).
JANELA = 400

OBJETO = "￼"
ABRE = "([{“‘«¿¡\"'"
FECHA = ")]}”’»\"'"

#: Lista padrao (pt-BR): simbolos e os erros de acento mais comuns que nunca sao outra palavra.
SUBSTITUICOES_PADRAO: tuple[tuple[str, str], ...] = (
    ("(c)", "©"), ("(r)", "®"), ("(tm)", "™"), ("...", "…"),
    ("--", "—"), ("->", "→"), ("<-", "←"), ("=>", "⇒"),
    ("1/2", "½"), ("1/4", "¼"), ("3/4", "¾"),
    (":)", "☺"), (":(", "☹"),
    ("nao", "não"), ("voce", "você"), ("tambem", "também"),
    ("entao", "então"), ("ja", "já"), ("alguem", "alguém"),
    ("ninguem", "ninguém"),
)

#: Abreviaturas (sem o ponto, em minusculas) depois das quais a palavra seguinte NAO comeca frase.
EXCECOES_FRASE_PADRAO: tuple[str, ...] = (
    "dr", "dra", "drs", "dras", "sr", "sra", "srs", "sras", "srta", "prof", "profa", "profs",
    "exmo", "exma", "ilmo", "ilma", "av", "tel", "pag", "pág", "pags", "págs", "cap",
    "art", "arts", "obs", "ex", "fig", "vol", "ltda", "cia", "dept", "depto", "eng", "min",
    "gen", "cel", "sec", "srº", "ref", "apt", "apto", "esq", "dir",
)

DIAS_DA_SEMANA = ("segunda-feira", "terça-feira", "quarta-feira", "quinta-feira",
                  "sexta-feira", "sábado", "domingo")

#: Palavras que abrem um endereco: "www.", "http:". Nunca recebem maiuscula.
_PREFIXOS_DE_ENDERECO = ("www", "http", "https", "ftp", "ftps", "mailto", "file")

_PALAVRA = re.compile(r"[^\W\d_]+(?:[-’'][^\W\d_]+)*")


@dataclass(frozen=True)
class Correcao:
    """Trocar `[inicio, fim)` do texto `antes + gatilho` por `novo`. `motivo`: "substituicao",
    "aspas", "maiusculas", "dia" ou "frase" (o teste confere qual regra agiu)."""
    inicio: int
    fim: int
    novo: str
    motivo: str


# -- validacao do que vem do config ----------------------------------------------------------

def _sem_espaco_nem_controle(texto: str, maximo: int) -> bool:
    return (0 < len(texto) <= maximo and texto.isprintable() and not any(c.isspace() for c in texto)
            and OBJETO not in texto)


def lista_valida(valor) -> list[list[str]]:
    """A lista "substituir por" que vale: so' pares [chave, valor] de texto, chave sem espaco, no
    maximo `LIMITE_SUBSTITUICOES`, sem chave repetida (a primeira fica). Lixo e' descartado."""
    saida: list[list[str]] = []
    vistas: set[str] = set()
    if not isinstance(valor, (list, tuple)):
        return saida
    for item in valor:
        if not isinstance(item, (list, tuple)) or len(item) != 2:
            continue
        chave, novo = item
        if not isinstance(chave, str) or not isinstance(novo, str):
            continue
        if not _sem_espaco_nem_controle(chave, LIMITE_CHAVE) or chave.casefold() in vistas:
            continue
        if not (0 < len(novo) <= LIMITE_VALOR and novo.isprintable() and OBJETO not in novo):
            continue
        vistas.add(chave.casefold())
        saida.append([chave, novo])
        if len(saida) >= LIMITE_SUBSTITUICOES:
            break
    return saida


def excecoes_validas(valor) -> list[str]:
    """Lista de excecoes que vale: texto sem espaco, ate' `LIMITE_EXCECAO` caracteres, em minusculas
    sem repeticao, no maximo `LIMITE_EXCECOES`."""
    saida: list[str] = []
    if not isinstance(valor, (list, tuple)):
        return saida
    for item in valor:
        if not isinstance(item, str):
            continue
        item = item.strip().strip(".").casefold()
        if _sem_espaco_nem_controle(item, LIMITE_EXCECAO) and item not in saida:
            saida.append(item)
            if len(saida) >= LIMITE_EXCECOES:
                break
    return saida


def padrao_da_lista() -> list[list[str]]:
    return [list(par) for par in SUBSTITUICOES_PADRAO]


class Opcoes:
    """O que a AutoCorrecao faz agora. Monta as tabelas de busca uma vez."""

    __slots__ = ("ligada", "substituir", "aspas", "frase", "duas_maiusculas", "dias", "tabela",
                 "tabela_minuscula", "pontuacao", "excecoes_frase", "excecoes_maiusculas")

    def __init__(self, ligada: bool = True, substituir: bool = True, aspas: bool = True,
                 frase: bool = True, duas_maiusculas: bool = True, dias: bool = False,
                 substituicoes=SUBSTITUICOES_PADRAO, excecoes_frase=EXCECOES_FRASE_PADRAO,
                 excecoes_maiusculas=()) -> None:
        self.ligada = bool(ligada)
        self.substituir = bool(substituir)
        self.aspas = bool(aspas)
        self.frase = bool(frase)
        self.duas_maiusculas = bool(duas_maiusculas)
        self.dias = bool(dias)
        pares = lista_valida([list(p) for p in substituicoes])
        self.tabela = {chave: novo for chave, novo in pares}
        self.tabela_minuscula = {chave.casefold(): novo for chave, novo in pares}
        # Chave so' de pontuacao ('...', '--', ':)'): vale tambem no fim da palavra ('fim...').
        self.pontuacao = sorted((c for c in self.tabela if len(c) >= 2
                                 and not any(ch.isalnum() for ch in c)), key=len, reverse=True)
        self.excecoes_frase = frozenset(excecoes_validas(list(excecoes_frase)))
        self.excecoes_maiusculas = frozenset(excecoes_validas(list(excecoes_maiusculas)))

    @classmethod
    def de_config(cls, cfg: dict) -> "Opcoes":
        return cls(cfg.get("autocorrecao_ligada", True), cfg.get("autocorrecao_substituir", True),
                   cfg.get("autocorrecao_aspas", True), cfg.get("autocorrecao_frase", True),
                   cfg.get("autocorrecao_duas_maiusculas", True), cfg.get("autocorrecao_dias", False),
                   cfg.get("autocorrecao_lista", SUBSTITUICOES_PADRAO),
                   cfg.get("autocorrecao_excecoes_frase", EXCECOES_FRASE_PADRAO),
                   cfg.get("autocorrecao_excecoes_maiusculas", ()))

    def faz_algo(self) -> bool:
        return self.ligada and (self.substituir or self.aspas or self.frase
                                or self.duas_maiusculas or self.dias)


# -- as regras -------------------------------------------------------------------------------

def _caixa_da_substituicao(token: str, novo: str) -> str:
    """O Word mantem a caixa de quem digitou: "Nao" -> "Não", "NAO" -> "NÃO"."""
    letras = [c for c in token if c.isalpha()]
    if not letras or not novo[:1].isalpha():
        return novo
    if len(letras) > 1 and all(c.isupper() for c in letras):
        return novo.upper()
    if letras[0].isupper():
        return novo[0].upper() + novo[1:]
    return novo


def _aspas(antes: str, gatilho: str) -> Correcao:
    anterior = antes[-1:] if antes else ""
    abre_contexto = (not anterior or anterior.isspace() or anterior in ABRE
                     or anterior in "—–-/ ")
    if gatilho == '"':
        novo = "“" if abre_contexto else "”"
    else:
        # O apostrofo ("d'agua") e a aspa de fechar sao o mesmo sinal: ’.
        novo = "‘" if abre_contexto else "’"
    return Correcao(len(antes), len(antes) + 1, novo, "aspas")


def _eh_endereco(token: str) -> bool:
    minusculo = token.lower()
    return "@" in token or "://" in token or "\\" in token or minusculo.startswith(("www.", "http"))


def _substituicao(token: str, ini: int, gatilho: str, o: Opcoes) -> Correcao | None:
    """A lista "substituir por": a palavra inteira antes do gatilho, ou a palavra com o gatilho
    quando a chave termina em ")" (a troca sai ao digitar o ")")."""
    if gatilho == ")":
        completa = token + ")"
        novo = o.tabela.get(completa)
        if novo is None:
            novo = o.tabela_minuscula.get(completa.casefold())
            if novo is not None:
                novo = _caixa_da_substituicao(completa, novo)
        if novo is not None and completa.endswith(")") and len(completa) > 1:
            return Correcao(ini, ini + len(completa), novo, "substituicao")
        achada = _por_sufixo(completa, ini, o)
        if achada is not None:
            return achada
    candidatos = [(token, 0)]
    # "(pq" depois de abrir parenteses: a chave pode vir sem o sinal de abrir.
    solta = token.lstrip(ABRE)
    if solta and solta != token:
        candidatos.append((solta, len(token) - len(solta)))
    for texto, deslocamento in candidatos:
        novo = o.tabela.get(texto)
        if novo is None:
            achado = o.tabela_minuscula.get(texto.casefold())
            if achado is not None:
                novo = _caixa_da_substituicao(texto, achado)
        if novo is not None:
            inicio = ini + deslocamento
            return Correcao(inicio, inicio + len(texto), novo, "substituicao")
    return _por_sufixo(token, ini, o)


def _por_sufixo(texto: str, ini: int, o: Opcoes) -> Correcao | None:
    for chave in o.pontuacao:
        if texto.endswith(chave) and len(texto) > len(chave):
            fim = ini + len(texto)
            return Correcao(fim - len(chave), fim, o.tabela[chave], "substituicao")
    return None


def _comeco_de_frase(antes: str, ini: int, inicio_de_paragrafo: bool, o: Opcoes) -> bool:
    """A palavra que comeca em `ini` abre uma frase? So' diz sim com certeza."""
    anterior = antes[:ini].rstrip(" \t ")
    if not anterior:
        return inicio_de_paragrafo
    if anterior.endswith(" "):
        return True
    anterior = anterior.rstrip(FECHA + " \t")
    if not anterior or anterior[-1] not in ".!?":
        return False
    if anterior.endswith(("..", "…")):
        return False  # reticencias: a frase pode continuar em minuscula
    if anterior[-1] != ".":
        return True
    base = anterior[:-1].split()
    palavra = base[-1].lstrip(ABRE) if base else ""
    if not palavra or palavra.isdigit() or "." in palavra:
        return False  # "3." (item), "e.g.", "S.A."
    if len(palavra) == 1 and palavra.isalpha():
        return False  # inicial ("J. Silva") ou letra de item
    return palavra.casefold() not in o.excecoes_frase


def _palavra(token: str, ini: int, gatilho: str, antes: str, inicio_de_paragrafo: bool,
             o: Opcoes) -> Correcao | None:
    """Duas maiusculas, dia da semana e inicio de frase, numa palavra so' (uma troca)."""
    solta = token.lstrip(ABRE)
    pre = len(token) - len(solta)
    if not _PALAVRA.fullmatch(solta):
        return None
    if solta.casefold() in _PREFIXOS_DE_ENDERECO:
        return None
    nucleo = solta
    corrigido = nucleo
    motivo = ""
    sem_marca = nucleo.replace("-", "").replace("’", "").replace("'", "")
    if (o.duas_maiusculas and len(nucleo) >= 4 and nucleo.isalpha() and nucleo[0].isupper()
            and nucleo[1].isupper() and nucleo[2:].islower()
            and nucleo.casefold() not in o.excecoes_maiusculas):
        corrigido = nucleo[0] + nucleo[1].lower() + nucleo[2:]
        motivo = "maiusculas"
    if (o.dias and corrigido.casefold() in DIAS_DA_SEMANA and corrigido[0].islower()):
        corrigido = corrigido[0].upper() + corrigido[1:]
        motivo = "dia"
    if (o.frase and corrigido[0].islower() and not (len(sem_marca) == 1 and gatilho in ".)")
            and _comeco_de_frase(antes, ini, inicio_de_paragrafo, o)):
        corrigido = corrigido[0].upper() + corrigido[1:]
        motivo = "frase"
    if corrigido == nucleo:
        return None
    return Correcao(ini + pre, ini + pre + len(nucleo), corrigido, motivo)


def corrigir(antes: str, gatilho: str, opcoes: Opcoes,
             inicio_de_paragrafo: bool = True) -> Correcao | None:
    """A correcao que o `gatilho` recem digitado pede, ou None.

    `antes`: o texto do paragrafo antes do cursor, SEM o gatilho. `gatilho`: o caractere digitado
    ("" no Enter). `inicio_de_paragrafo`: `antes` comeca no inicio do paragrafo (a interface so'
    entrega os ultimos `JANELA` caracteres; sem isto a primeira palavra da janela nao sabe se abre
    frase). As posicoes da `Correcao` valem para `antes + gatilho`."""
    if not opcoes.faz_algo() or (gatilho and gatilho not in GATILHOS):
        return None
    if gatilho in ('"', "'"):
        if not opcoes.aspas or OBJETO in antes[-1:]:
            return None
        return _aspas(antes, gatilho)
    corte = max(antes.rfind(c) for c in (" ", "\t", " ", " ", "\n"))
    ini = corte + 1
    token = antes[ini:]
    if not token or OBJETO in token or len(token) > LIMITE_VALOR or _eh_endereco(token):
        return None
    if ini == 0 and not inicio_de_paragrafo:
        return None  # a janela cortou a palavra: nao sabemos o que vem antes
    if opcoes.substituir:
        achada = _substituicao(token, ini, gatilho, opcoes)
        if achada is not None:
            if (opcoes.frase and achada.inicio == ini and achada.novo[:1].islower()
                    and gatilho in GATILHOS_DE_PALAVRA
                    and _comeco_de_frase(antes, ini, inicio_de_paragrafo, opcoes)):
                # "ja" no comeco da frase: "Já", nao "já".
                achada = Correcao(achada.inicio, achada.fim,
                                  achada.novo[0].upper() + achada.novo[1:], "substituicao")
            return achada
    if gatilho in GATILHOS_DE_PALAVRA or gatilho == "":
        return _palavra(token, ini, gatilho, antes, inicio_de_paragrafo, opcoes)
    return None
