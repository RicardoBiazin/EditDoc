"""Layout de pagina visual: bordas de pagina, numeros de linha e marca d'agua. Sem Qt e sem lxml.

Os tres vivem no w:sectPr da secao (bordas e numeros de linha) ou no cabecalho dela (a marca
d'agua, um desenho VML que o Word grava com o nome `PowerPlusWaterMarkObject`). O XML esta' em
`formato_docx/pagina_visual.py`; a pintura, em `ponte_qt/pagina_visual.py`. Aqui so' ficam os
valores, os limites e a conta de onde cada coisa cai na folha.

- `Borda` e `BordasPagina` (`w:pgBorders`): estilo, espessura (w:sz, oitavos de ponto), cor, distancia
  (w:space, pontos), sombra, de qual referencia se mede (borda da folha ou texto) e em quais
  folhas aparece (todas, so' a primeira, todas menos a primeira).
- `NumeroLinhas` (`w:lnNumType`): intervalo, numero inicial, distancia do texto e quando recomecar.
  O `w:start` do arquivo e' o numero da primeira linha MENOS 1 (o Word grava start="0" para comecar
  em 1; o EditDoc faz o mesmo); sem `w:start` a contagem comeca em 1.
- `MarcaDagua`: texto ou imagem, na diagonal ou na horizontal, semitransparente.
"""

from __future__ import annotations

from dataclasses import dataclass, replace

#: Estilo de borda (w:val) -> rotulo na tela. So' os que o EditDoc pinta de verdade; os outros
#: (as bordas de arte do Word) voltam ao arquivo como estavam e saem como linha simples na tela.
ESTILOS_BORDA = {
    "single": "Linha simples",
    "thick": "Linha grossa",
    "double": "Linha dupla",
    "triple": "Linha tripla",
    "dotted": "Pontilhada",
    "dashed": "Tracejada",
    "dotDash": "Traço e ponto",
    "dotDotDash": "Traço e dois pontos",
    "thinThickSmallGap": "Fina e grossa",
    "thickThinSmallGap": "Grossa e fina",
    "thinThickThinSmallGap": "Fina, grossa e fina",
    "wave": "Ondulada",
    "doubleWave": "Dupla ondulada",
    "outset": "Relevo (3D)",
    "inset": "Baixo-relevo (3D)",
    "threeDEmboss": "Relevo em 3D",
    "threeDEngrave": "Gravado em 3D",
}
LADOS = ("superior", "esquerda", "inferior", "direita")
#: w:top, w:left, w:bottom, w:right na ordem do esquema (CT_PageBorders).
LADOS_XML = {"superior": "top", "esquerda": "left", "inferior": "bottom", "direita": "right"}
ROTULOS_LADOS = {"superior": "Superior", "esquerda": "Esquerda", "inferior": "Inferior",
                 "direita": "Direita"}
#: Espessuras do Word, em oitavos de ponto (w:sz): 1/4, 1/2, 3/4, 1, 1 1/2, 2 1/4, 3, 4 1/2, 6 pt.
ESPESSURAS_8 = (2, 4, 6, 8, 12, 18, 24, 36, 48)
ESPESSURA_MINIMA_8 = 2
ESPESSURA_MAXIMA_8 = 96
#: Distancia maxima (w:space), em pontos: o limite do Word.
ESPACO_MAXIMO_PT = 31
EXIBIR = ("allPages", "firstPage", "notFirstPage")
ROTULOS_EXIBIR = {"allPages": "Todas as páginas", "firstPage": "Somente a primeira página",
                  "notFirstPage": "Todas, exceto a primeira página"}
REFERENCIAS = ("page", "text")
ROTULOS_REFERENCIA = {"page": "Borda da página", "text": "Texto"}
CONFIGURACOES = ("nenhuma", "caixa", "sombra", "3d", "personalizada")
ROTULOS_CONFIGURACAO = {"nenhuma": "Nenhuma", "caixa": "Caixa", "sombra": "Sombra", "3d": "3D",
                        "personalizada": "Personalizada"}


@dataclass(frozen=True)
class Borda:
    """Um lado da borda de pagina."""
    estilo: str = "single"
    espessura_8: int = 4
    #: "auto" (preto) ou RRGGBB
    cor: str = "auto"
    espaco_pt: int = 24
    sombra: bool = False

    def espessura_pt(self) -> float:
        return self.espessura_8 / 8.0

    def limitada(self) -> "Borda":
        """Com a espessura e a distancia dentro do que o Word aceita."""
        return replace(self,
                       espessura_8=min(max(int(self.espessura_8), ESPESSURA_MINIMA_8),
                                       ESPESSURA_MAXIMA_8),
                       espaco_pt=min(max(int(self.espaco_pt), 0), ESPACO_MAXIMO_PT))


@dataclass(frozen=True)
class BordasPagina:
    """As bordas de pagina de uma secao (`w:pgBorders`). Lado None = sem borda."""
    superior: Borda | None = None
    esquerda: Borda | None = None
    inferior: Borda | None = None
    direita: Borda | None = None
    #: de onde a distancia e' medida: "page" (borda da folha) ou "text" (o texto)
    a_partir_de: str = "page"
    exibir: str = "allPages"
    #: w:zOrder: "front" (padrao) ou "back"
    z: str = "front"

    def lados(self) -> list[tuple[str, Borda]]:
        """(nome, borda) dos lados que tem borda, na ordem do esquema."""
        return [(n, getattr(self, n)) for n in LADOS if getattr(self, n) is not None]

    def vazia(self) -> bool:
        return not self.lados()

    def com_lado(self, nome: str, borda: Borda | None) -> "BordasPagina":
        return replace(self, **{nome: borda})

    def configuracao(self) -> str:
        """Qual das configuracoes prontas descreve estas bordas (a "personalizada" se nenhuma)."""
        lados = self.lados()
        if not lados:
            return "nenhuma"
        if len(lados) != 4:
            return "personalizada"
        bordas = [b for _n, b in lados]
        primeira = bordas[0]
        if all(replace(b, sombra=False) == replace(primeira, sombra=False) for b in bordas):
            if all(b.sombra for b in bordas) and primeira.estilo != "outset":
                return "sombra"
            if not any(b.sombra for b in bordas):
                return "3d" if primeira.estilo == "outset" else "caixa"
        return "personalizada"


def com_configuracao(configuracao: str, base: Borda | None = None,
                     atual: BordasPagina | None = None) -> BordasPagina:
    """As bordas de uma configuracao pronta, com o estilo, a espessura, a cor e a distancia de
    `base`. Caixa: quatro lados; Sombra: quatro lados com w:shadow; 3D: quatro lados em relevo;
    Nenhuma: sem borda. "personalizada" devolve `atual` como esta'."""
    atual = atual or BordasPagina()
    if configuracao == "personalizada":
        return atual
    if configuracao == "nenhuma":
        return replace(atual, superior=None, esquerda=None, inferior=None, direita=None)
    base = (base or Borda()).limitada()
    if configuracao == "sombra":
        base = replace(base, sombra=True)
    elif configuracao == "3d":
        base = replace(base, estilo="outset", sombra=False)
    else:  # caixa
        base = replace(base, sombra=False)
    return replace(atual, superior=base, esquerda=base, inferior=base, direita=base)


def aparece_na_folha(exibir: str, indice_na_secao: int) -> bool:
    """A borda aparece na folha `indice_na_secao` (a partir de 0, dentro da secao)?"""
    if exibir == "firstPage":
        return indice_na_secao == 0
    if exibir == "notFirstPage":
        return indice_na_secao > 0
    return True


def retangulos_das_bordas(bordas: BordasPagina, largura_tw: float, altura_tw: float,
                          margem_sup_tw: float, margem_inf_tw: float, margem_esq_tw: float,
                          margem_dir_tw: float) -> dict[str, tuple[float, float, float, float]]:
    """Onde cada lado cai na folha: nome -> (x1, y1, x2, y2) em twips, o centro da linha.

    A distancia (w:space) vai do texto ou da borda da folha ate' a BORDA da linha (a de fora, ou a
    de dentro no caso do texto); a linha e' desenhada do lado de dentro da folha, ou do lado de
    fora do texto. Cada lado usa a distancia dele."""
    saida = {}
    esq = bordas.esquerda.limitada() if bordas.esquerda else None
    dir_ = bordas.direita.limitada() if bordas.direita else None
    sup = bordas.superior.limitada() if bordas.superior else None
    inf = bordas.inferior.limitada() if bordas.inferior else None

    def passo(b: Borda) -> tuple[float, float]:
        return b.espaco_pt * 20.0, b.espessura_8 / 8.0 * 20.0 / 2.0  # (distancia, meia linha)

    def posicao(lado: str, b: Borda | None) -> float | None:
        if b is None:
            return None
        d, m = passo(b)
        if bordas.a_partir_de == "text":
            return {"esquerda": margem_esq_tw - d - m, "direita": largura_tw - margem_dir_tw + d + m,
                    "superior": margem_sup_tw - d - m,
                    "inferior": altura_tw - margem_inf_tw + d + m}[lado]
        return {"esquerda": d + m, "direita": largura_tw - d - m, "superior": d + m,
                "inferior": altura_tw - d - m}[lado]

    x_esq, x_dir = posicao("esquerda", esq), posicao("direita", dir_)
    y_sup, y_inf = posicao("superior", sup), posicao("inferior", inf)
    # Um lado que falta nao tem linha, mas as pontas dos outros ainda precisam de onde acabar: o
    # canto vem da borda da folha ou do texto, sem a distancia.
    base_x0 = margem_esq_tw if bordas.a_partir_de == "text" else 0.0
    base_x1 = largura_tw - margem_dir_tw if bordas.a_partir_de == "text" else largura_tw
    base_y0 = margem_sup_tw if bordas.a_partir_de == "text" else 0.0
    base_y1 = altura_tw - margem_inf_tw if bordas.a_partir_de == "text" else altura_tw
    x0 = x_esq if x_esq is not None else base_x0
    x1 = x_dir if x_dir is not None else base_x1
    y0 = y_sup if y_sup is not None else base_y0
    y1 = y_inf if y_inf is not None else base_y1
    if x_esq is not None:
        saida["esquerda"] = (x_esq, y0, x_esq, y1)
    if x_dir is not None:
        saida["direita"] = (x_dir, y0, x_dir, y1)
    if y_sup is not None:
        saida["superior"] = (x0, y_sup, x1, y_sup)
    if y_inf is not None:
        saida["inferior"] = (x0, y_inf, x1, y_inf)
    return saida


# -- numeros de linha ---------------------------------------------------------------------------

#: Quando a numeracao recomeca (w:restart): a cada pagina, a cada secao ou nunca.
REINICIOS = ("newPage", "newSection", "continuous")
ROTULOS_REINICIO = {"newPage": "Reiniciar a cada página", "newSection": "Reiniciar a cada seção",
                    "continuous": "Contínua"}
#: Distancia que o Word usa quando o arquivo nao diz (w:distance omitido): ~0,25 pol.
DISTANCIA_AUTOMATICA_TW = 360
DISTANCIA_MAXIMA_TW = 4000
INTERVALO_MAXIMO = 100
INICIO_MAXIMO = 32767


@dataclass(frozen=True)
class NumeroLinhas:
    """`w:lnNumType` de uma secao."""
    intervalo: int = 1
    #: o numero da primeira linha (o `w:start` do arquivo + 1)
    inicio: int = 1
    #: None = automatica (o arquivo nao diz)
    distancia_tw: int | None = None
    reinicio: str = "newPage"

    def limitado(self) -> "NumeroLinhas":
        return replace(self,
                       intervalo=min(max(int(self.intervalo), 1), INTERVALO_MAXIMO),
                       inicio=min(max(int(self.inicio), 1), INICIO_MAXIMO),
                       distancia_tw=None if self.distancia_tw is None
                       else min(max(int(self.distancia_tw), 0), DISTANCIA_MAXIMA_TW),
                       reinicio=self.reinicio if self.reinicio in REINICIOS else "newPage")

    def distancia_efetiva_tw(self) -> int:
        return DISTANCIA_AUTOMATICA_TW if self.distancia_tw is None else self.distancia_tw


def numerar_linhas(linhas: list[tuple[int, int]],
                   configs: list["NumeroLinhas | None"]) -> list[int | None]:
    """O numero que cada linha mostra (None = nenhum), na ordem do texto do documento.

    `linhas`: (folha, secao) de cada linha numeravel (a de um paragrafo fora de tabela e sem
    `w:suppressLineNumbers`). `configs`: a numeracao de cada secao (None = a secao nao numera: as
    linhas dela nao entram na conta). O numero conta de `inicio`; recomeca a cada folha (newPage)
    ou a cada secao (newSection), e em "continuous" so' no comeco do documento. Mostra so' os
    multiplos do intervalo, mas conta todas."""
    saida: list[int | None] = []
    numero: int | None = None
    folha_atual = secao_atual = None
    for folha, secao in linhas:
        cfg = configs[secao] if 0 <= secao < len(configs) else None
        if cfg is None:
            saida.append(None)
            secao_atual = secao
            continue
        if (numero is None or (cfg.reinicio == "newPage" and folha != folha_atual)
                or (cfg.reinicio == "newSection" and secao != secao_atual)):
            numero = cfg.inicio
        folha_atual, secao_atual = folha, secao
        saida.append(numero if numero % cfg.intervalo == 0 else None)
        numero += 1
    return saida


# -- marca d'agua --------------------------------------------------------------------------------

#: Fontes que o Word oferece na marca d'agua de texto.
FONTES_MARCA = ("Calibri", "Arial", "Times New Roman", "Cambria", "Courier New", "Verdana",
                "Georgia", "Tahoma", "Trebuchet MS")
TEXTOS_PRONTOS = ("CONFIDENCIAL", "NÃO COPIE", "RASCUNHO", "URGENTE", "AMOSTRA", "ORIGINAL", "CÓPIA")
#: Tamanhos de fonte do Word; 0 = automatico (o texto enche a largura da folha).
TAMANHOS_MARCA = (0, 36, 40, 44, 48, 54, 60, 66, 72, 80, 96, 120, 144)
COR_PADRAO_MARCA = "C0C0C0"
TEXTO_MARCA_MAXIMO = 255
#: Nome que o Word da' ao desenho da marca d'agua (o prefixo; o Word poe um numero depois).
NOME_MARCA = "PowerPlusWaterMarkObject"


@dataclass(frozen=True)
class MarcaDagua:
    """Uma marca d'agua. `tipo`: "texto" ou "imagem"."""
    tipo: str = "texto"
    texto: str = "RASCUNHO"
    fonte: str = "Calibri"
    #: 0 = automatico
    tamanho_pt: int = 0
    cor: str = COR_PADRAO_MARCA
    semitransparente: bool = True
    diagonal: bool = True
    #: imagem: so' o escalonamento (1.0 = o tamanho natural) e se e' "descolorida" (washout)
    escala: float = 1.0
    descolorida: bool = True

    def limitada(self) -> "MarcaDagua":
        texto = " ".join(self.texto.split())[:TEXTO_MARCA_MAXIMO]
        return replace(self, texto=texto, tamanho_pt=min(max(int(self.tamanho_pt), 0), 1000),
                       escala=min(max(float(self.escala), 0.05), 10.0))


def tamanho_automatico_pt(texto: str, largura_util_pt: float, diagonal: bool) -> float:
    """O corpo da fonte que enche a largura da marca: ~ largura / (0,55 x letras), como o Word
    (que ajusta o texto a' forma). Na diagonal a forma e' mais curta (70%)."""
    n = max(1, len(texto))
    base = largura_util_pt * (0.7 if diagonal else 0.9)
    return max(8.0, min(base / (0.55 * n), 400.0))
