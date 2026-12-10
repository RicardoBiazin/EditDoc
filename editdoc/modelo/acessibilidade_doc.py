"""Verificar acessibilidade do documento (0.1.45): as regras que nao dependem de Qt.

O verificador (`edicao/acessibilidade_doc.py`) varre o documento e produz `Problema`s; aqui ficam
o catalogo dos problemas (codigo, gravidade, texto de tela, como corrigir), a conta do contraste
(relacao de luminancia da WCAG 2.x) e os testes de texto (hiperlink "clique aqui", URL crua).
Nao confundir com `interface/acessibilidade.py`, que e' a acessibilidade da INTERFACE do programa.

Gravidades, como o Word: Erro (o leitor de tela nao consegue ler), Aviso (atrapalha), Dica
(melhora). Cada problema leva `pos`, o lugar no documento para onde o clique na lista vai.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

ERRO, AVISO, DICA = "erro", "aviso", "dica"
GRAVIDADES = (ERRO, AVISO, DICA)
ROTULOS_GRAVIDADE = {ERRO: "Erro", AVISO: "Aviso", DICA: "Dica"}
ROTULOS_PLURAL = {ERRO: "Erros", AVISO: "Avisos", DICA: "Dicas"}

#: Relacao de contraste minima do texto normal (WCAG 2.x, nivel AA).
CONTRASTE_MINIMO = 4.5
#: Fonte menor que isto (em pontos) vira dica.
FONTE_MINIMA_PT = 9.0
#: Parágrafos vazios seguidos a partir do qual vira aviso (espacamento feito com Enter).
VAZIOS_SEGUIDOS = 3
#: Teto de problemas de um mesmo codigo e do total: um documento enorme nao enche a lista.
MAXIMO_POR_CODIGO = 300
MAXIMO_TOTAL = 1500

# Codigos
IMAGEM_SEM_TEXTO = "imagem_sem_texto"
OBJETO_SEM_TEXTO = "objeto_sem_texto"
TABELA_SEM_TEXTO = "tabela_sem_texto"
TABELA_SEM_CABECALHO = "tabela_sem_cabecalho"
TABELA_MESCLADA = "tabela_mesclada"
LINHAS_VAZIAS = "linhas_vazias"
TITULO_PULA_NIVEL = "titulo_pula_nivel"
SEM_TITULO = "sem_titulo"
BAIXO_CONTRASTE = "baixo_contraste"
LINK_RUIM = "link_ruim"
FONTE_PEQUENA = "fonte_pequena"
SEM_IDIOMA = "sem_idioma"
CABECALHO_RODAPE = "cabecalho_rodape"

#: codigo -> (gravidade, titulo curto, como corrigir). Texto de tela: pt-BR com acentos.
CATALOGO: dict[str, tuple[str, str, str]] = {
    IMAGEM_SEM_TEXTO: (
        ERRO, "Imagem sem texto alternativo",
        "Selecione a imagem e use Revisão > Texto alternativo para descrevê-la, ou marque-a "
        "como decorativa se for só enfeite."),
    OBJETO_SEM_TEXTO: (
        ERRO, "Forma ou caixa sem texto alternativo",
        "Selecione o objeto e use Revisão > Texto alternativo para descrevê-lo, ou marque-o "
        "como decorativo."),
    TABELA_SEM_CABECALHO: (
        ERRO, "Tabela sem linha de cabeçalho",
        "Marque a primeira linha como cabeçalho: Layout da Tabela > Repetir cabeçalho. O leitor "
        "de tela passa a anunciar o título de cada coluna."),
    TABELA_SEM_TEXTO: (
        AVISO, "Tabela sem texto alternativo",
        "Clique na tabela e use Revisão > Texto alternativo para dar um título e uma descrição."),
    TABELA_MESCLADA: (
        AVISO, "Tabela com células mescladas ou divididas",
        "Células mescladas ou divididas confundem a leitura por leitor de tela. Prefira uma "
        "grade simples, com o mesmo número de colunas em todas as linhas."),
    LINHAS_VAZIAS: (
        AVISO, "Parágrafos vazios seguidos",
        "Use o espaçamento antes e depois do parágrafo ou uma quebra de página, em vez de "
        "apertar Enter várias vezes: o leitor de tela anuncia cada parágrafo vazio."),
    TITULO_PULA_NIVEL: (
        AVISO, "Título pula um nível",
        "Os títulos devem descer um nível por vez (Título 1, Título 2, Título 3). Ajuste o "
        "nível deste título ou acrescente o que falta."),
    SEM_TITULO: (
        AVISO, "Documento sem título",
        "Preencha o título em Arquivo > Informações do documento: o leitor de tela o anuncia "
        "ao abrir o arquivo."),
    BAIXO_CONTRASTE: (
        AVISO, "Texto de baixo contraste",
        "A cor do texto é parecida demais com a do fundo declarado (relação de contraste "
        "abaixo de 4,5 para 1). Escolha uma cor de texto mais escura ou mais clara."),
    LINK_RUIM: (
        AVISO, "Texto de hiperlink pouco claro",
        "Troque o texto do link por algo que diga para onde ele leva (por exemplo, o título da "
        "página), em vez de “clique aqui” ou do endereço inteiro."),
    SEM_IDIOMA: (
        AVISO, "Idioma do documento não definido",
        "O arquivo não diz em que idioma está escrito, e o leitor de tela pode ler com a "
        "pronúncia errada. Defina o idioma no Word: Revisão > Idioma."),
    FONTE_PEQUENA: (
        DICA, "Fonte muito pequena",
        "Texto com menos de 9 pt é difícil de ler. Aumente o tamanho da fonte."),
    CABECALHO_RODAPE: (
        DICA, "Texto em cabeçalho ou rodapé",
        "Leitores de tela nem sempre leem o cabeçalho e o rodapé. Não deixe ali informação "
        "essencial: ponha no corpo do documento."),
}

#: Ordem de apresentacao dentro de uma gravidade.
ORDEM_DOS_CODIGOS = tuple(CATALOGO)


@dataclass(frozen=True)
class Problema:
    """Um achado. `pos`: posicao no documento em edicao (corpo) para onde o clique leva (None
    quando nao ha lugar). `alvo`: "imagem", "objeto", "tabela" ou "" (o que o botao "Adicionar
    texto alternativo" aceita). `detalhe`: o trecho ou o numero que explica este achado."""
    codigo: str
    pos: int | None = None
    alvo: str = ""
    detalhe: str = ""

    @property
    def gravidade(self) -> str:
        return CATALOGO[self.codigo][0]

    @property
    def titulo(self) -> str:
        return CATALOGO[self.codigo][1]

    @property
    def como_corrigir(self) -> str:
        return CATALOGO[self.codigo][2]

    @property
    def rotulo(self) -> str:
        """O texto da linha na lista: o titulo e o detalhe."""
        return f"{self.titulo}: {self.detalhe}" if self.detalhe else self.titulo

    @property
    def aceita_texto_alternativo(self) -> bool:
        return self.codigo in (IMAGEM_SEM_TEXTO, OBJETO_SEM_TEXTO, TABELA_SEM_TEXTO)


def por_gravidade(problemas) -> dict[str, list[Problema]]:
    """Os problemas agrupados por gravidade (Erro, Aviso, Dica), na ordem do catalogo e, dentro
    de cada codigo, na ordem do documento."""
    saida: dict[str, list[Problema]] = {g: [] for g in GRAVIDADES}
    for p in sorted(problemas, key=lambda p: (ORDEM_DOS_CODIGOS.index(p.codigo),
                                              p.pos if p.pos is not None else -1)):
        saida[p.gravidade].append(p)
    return saida


# -- contraste ------------------------------------------------------------------------------

_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")


def cor_valida(hexa) -> bool:
    return isinstance(hexa, str) and _HEX6.fullmatch(hexa.lstrip("#")) is not None


def _canal(v: int) -> float:
    c = v / 255.0
    return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4


def luminancia(rgb: tuple[int, int, int]) -> float:
    """Luminancia relativa (WCAG 2.x) de uma cor (r, g, b) de 0 a 255."""
    r, g, b = (_canal(v) for v in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def razao_de_contraste(a: tuple[int, int, int], b: tuple[int, int, int]) -> float:
    """Relacao de contraste entre duas cores, de 1 (iguais) a 21 (preto e branco)."""
    la, lb = luminancia(a), luminancia(b)
    claro, escuro = max(la, lb), min(la, lb)
    return (claro + 0.05) / (escuro + 0.05)


def rgb_de_hex(hexa: str) -> tuple[int, int, int]:
    h = hexa.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def contraste_baixo(texto_rgb, fundo_rgb, minimo: float = CONTRASTE_MINIMO) -> bool:
    """So' com as duas cores explicitas (nenhuma e' None): a relacao fica abaixo do minimo?"""
    if texto_rgb is None or fundo_rgb is None:
        return False
    return razao_de_contraste(texto_rgb, fundo_rgb) < minimo


# -- hiperlink ------------------------------------------------------------------------------

_FRASES_RUINS = frozenset({
    "clique aqui", "clique", "aqui", "clique neste link", "clique no link", "clique abaixo",
    "saiba mais", "leia mais", "veja mais", "mais", "mais informacoes", "mais informações",
    "link", "este link", "esse link", "acesse", "acesse aqui", "veja aqui", "ver mais",
    "click here", "here", "read more", "more", "link aqui"})
_URL_CRUA = re.compile(r"^(?:[a-z][a-z0-9+.-]*://|www\.)\S+$", re.IGNORECASE)


def texto_de_link_ruim(texto: str) -> bool:
    """O texto do link nao diz para onde ele vai: "clique aqui", "saiba mais" ou o endereco
    (http://..., www....) escrito por extenso."""
    t = " ".join((texto or "").split()).strip(" .:;,!>»→").lower()
    if not t:
        return False
    return t in _FRASES_RUINS or _URL_CRUA.match(t) is not None


# -- titulos --------------------------------------------------------------------------------

def titulos_que_pulam(niveis: list[int]) -> list[int]:
    """Indices (na lista) dos titulos que descem mais de um nivel de uma vez (H1 -> H3). O
    primeiro titulo nao conta: nao ha de onde pular."""
    saida = []
    for i in range(1, len(niveis)):
        if niveis[i] > niveis[i - 1] + 1:
            saida.append(i)
    return saida
