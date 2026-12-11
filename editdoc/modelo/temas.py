"""Tema do documento (0.1.48): esquemas de cores, pares de fontes e a conta de cor do Word. Sem Qt.

O tema (`word/theme/theme1.xml`) tem 12 cores (`a:clrScheme`) e duas fontes (`a:fontScheme`: a de
titulo, "major", e a de corpo, "minor"). Os estilos e o texto citam o tema (`w:color` com
`w:themeColor`, `w:rFonts` com `w:asciiTheme`); trocar o esquema de cores ou o par de fontes muda
o que usa o tema e nao toca no que tem cor ou fonte literal.

Aqui ficam so' os dados e a aritmetica; o XML do tema esta' em `formato_docx/tema.py` e o que muda
o documento, em `edicao/temas.py`.

A conta de `w:themeTint` e `w:themeShade` e' a do Word, em HLS: `shade` multiplica a luminosidade
(L' = L x s) e `tint` a clareia (L' = L x t + (1 - t)), com s e t = valor hexadecimal / 255. Conferido
contra o que o Word grava: accent1 4472C4 com shade BF da' 2F5496, e com tint 99, 8FAADC.
"""

from __future__ import annotations

import colorsys
import re
from dataclasses import dataclass

#: As 12 cores do esquema, na ordem do `a:clrScheme`.
SLOTS = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
         "accent6", "hlink", "folHlink")

#: Nome do slot na tela (o do Word em portugues).
NOMES_DOS_SLOTS = {
    "dk1": "Texto 1", "lt1": "Plano de fundo 1", "dk2": "Texto 2", "lt2": "Plano de fundo 2",
    "accent1": "Ênfase 1", "accent2": "Ênfase 2", "accent3": "Ênfase 3", "accent4": "Ênfase 4",
    "accent5": "Ênfase 5", "accent6": "Ênfase 6", "hlink": "Hiperlink",
    "folHlink": "Hiperlink seguido",
}

#: `w:themeColor` (e `w:themeFill`) -> slot do esquema. O mapeamento de cores do documento
#: (`w:clrSchemeMapping`) e' o do Word: text1 = dk1, background1 = lt1, text2 = dk2,
#: background2 = lt2.
SLOT_DO_THEMECOLOR = {
    "dark1": "dk1", "light1": "lt1", "dark2": "dk2", "light2": "lt2",
    "text1": "dk1", "background1": "lt1", "text2": "dk2", "background2": "lt2",
    "accent1": "accent1", "accent2": "accent2", "accent3": "accent3", "accent4": "accent4",
    "accent5": "accent5", "accent6": "accent6", "hyperlink": "hlink",
    "followedHyperlink": "folHlink",
}
#: O contrario, para gravar `w:themeColor` ao escolher um slot.
THEMECOLOR_DO_SLOT = {"dk1": "text1", "lt1": "background1", "dk2": "text2", "lt2": "background2",
                      "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
                      "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
                      "hlink": "hyperlink", "folHlink": "followedHyperlink"}

_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")
_HEX2 = re.compile(r"[0-9A-Fa-f]{1,2}")


@dataclass(frozen=True)
class EsquemaDeCores:
    chave: str
    nome: str
    cores: dict  # slot -> "RRGGBB"

    def amostra(self) -> list[str]:
        """As quatro cores da miniatura (texto, fundo e duas de enfase), como o Word mostra."""
        return [self.cores[s] for s in ("dk2", "lt2", "accent1", "accent2")]


@dataclass(frozen=True)
class ParDeFontes:
    chave: str
    nome: str
    titulo: str  # major
    corpo: str  # minor


@dataclass(frozen=True)
class Tema:
    chave: str
    nome: str
    cores: str  # chave do esquema de cores
    fontes: str  # chave do par de fontes


def _esquema(chave: str, nome: str, *cores: str) -> EsquemaDeCores:
    assert len(cores) == len(SLOTS), chave
    return EsquemaDeCores(chave, nome, dict(zip(SLOTS, cores)))


#: Esquemas de cores prontos (aproximam os do Word; sao valores literais, sem sysClr).
ESQUEMAS_DE_CORES = (
    _esquema("office", "Office", "000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31",
             "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"),
    _esquema("cinza", "Escala de cinza", "000000", "FFFFFF", "4D4D4D", "E0E0E0", "7F7F7F",
             "595959", "A6A6A6", "404040", "BFBFBF", "262626", "595959", "7F7F7F"),
    _esquema("azul", "Azul", "000000", "FFFFFF", "17406D", "DBEFF9", "0F6FC6", "009DD9",
             "0BD0D9", "10CF9B", "7CCA62", "A5C249", "F49100", "85DFD0"),
    _esquema("azul2", "Azul II", "000000", "FFFFFF", "335B74", "DFE3E5", "1CADE4", "2683C6",
             "27CED7", "42BA97", "3E8853", "62A39F", "6B9F25", "B26B02"),
    _esquema("verde", "Verde", "000000", "FFFFFF", "455F51", "E3DED1", "549E39", "8AB833",
             "C0CF3A", "029676", "4AB5C4", "0989B1", "6B9F25", "BA6906"),
    _esquema("laranja", "Laranja", "000000", "FFFFFF", "637052", "CCDDEA", "E48312", "BD582C",
             "865640", "9B8357", "C2BC80", "94A088", "2998E3", "8C8C8C"),
    _esquema("vermelho", "Vermelho", "000000", "FFFFFF", "505046", "EBDDC3", "A5300F", "D55816",
             "E19825", "B19C7D", "7F5F52", "B27D49", "6B9F25", "BA6906"),
    _esquema("magenta", "Vermelho violeta", "000000", "FFFFFF", "454551", "D9D9E3", "E32D91",
             "C830CC", "4EA6DC", "4775E7", "8971E1", "D54773", "3EBBF0", "9C85C0"),
    _esquema("roxo", "Roxo", "000000", "FFFFFF", "632E62", "E5DFEC", "AD84C6", "8784C7",
             "5D739A", "6997AF", "84ACB6", "6F6F74", "69A020", "8C8C8C"),
    _esquema("papel", "Papel", "000000", "FFFFFF", "444D26", "FEFAC9", "A5B592", "F3A447",
             "E7BC29", "D092A7", "9C85C0", "809EC2", "D2611C", "8C8C8C"),
)

#: Pares de fontes prontos (titulo e corpo).
PARES_DE_FONTES = (
    ParDeFontes("office", "Office", "Calibri Light", "Calibri"),
    ParDeFontes("aptos", "Aptos", "Aptos Display", "Aptos"),
    ParDeFontes("office2007", "Office 2007-2010", "Cambria", "Calibri"),
    ParDeFontes("arial", "Arial", "Arial", "Arial"),
    ParDeFontes("times", "Times New Roman", "Times New Roman", "Times New Roman"),
    ParDeFontes("georgia_verdana", "Georgia e Verdana", "Georgia", "Verdana"),
    ParDeFontes("georgia", "Georgia", "Georgia", "Georgia"),
    ParDeFontes("trebuchet", "Trebuchet MS", "Trebuchet MS", "Trebuchet MS"),
    ParDeFontes("segoe", "Segoe UI", "Segoe UI Semibold", "Segoe UI"),
    ParDeFontes("tahoma", "Tahoma", "Tahoma", "Tahoma"),
)

#: Temas: um esquema de cores e um par de fontes juntos.
TEMAS = (
    Tema("office", "Office", "office", "office"),
    Tema("office2007", "Office 2007-2010", "office", "office2007"),
    Tema("classico", "Clássico", "papel", "times"),
    Tema("moderno", "Moderno", "azul", "segoe"),
    Tema("natureza", "Natureza", "verde", "georgia"),
    Tema("poente", "Pôr do sol", "laranja", "trebuchet"),
    Tema("discreto", "Discreto", "cinza", "arial"),
    Tema("vibrante", "Vibrante", "magenta", "georgia_verdana"),
)

CORES_DO_OFFICE = ESQUEMAS_DE_CORES[0].cores
FONTES_DO_OFFICE = PARES_DE_FONTES[0]


def esquema_de_cores(chave: str) -> EsquemaDeCores | None:
    return next((e for e in ESQUEMAS_DE_CORES if e.chave == chave), None)


def par_de_fontes(chave: str) -> ParDeFontes | None:
    return next((p for p in PARES_DE_FONTES if p.chave == chave), None)


def tema_pela_chave(chave: str) -> Tema | None:
    return next((t for t in TEMAS if t.chave == chave), None)


def esquema_igual_a(cores: dict) -> str | None:
    """A chave do esquema pronto que tem exatamente estas 12 cores (ou None)."""
    for e in ESQUEMAS_DE_CORES:
        if all(str(cores.get(s, "")).upper() == v for s, v in e.cores.items()):
            return e.chave
    return None


def par_igual_a(titulo: str | None, corpo: str | None) -> str | None:
    for p in PARES_DE_FONTES:
        if (titulo or "").lower() == p.titulo.lower() and (corpo or "").lower() == p.corpo.lower():
            return p.chave
    return None


# -- a conta de cor ----------------------------------------------------------------------------

def hex_valido(valor) -> bool:
    return isinstance(valor, str) and bool(_HEX6.fullmatch(valor))


def _hex_para_rgb(valor: str) -> tuple[int, int, int]:
    return int(valor[0:2], 16), int(valor[2:4], 16), int(valor[4:6], 16)


def _rgb_para_hex(r: float, g: float, b: float) -> str:
    return "%02X%02X%02X" % tuple(min(255, max(0, round(c * 255))) for c in (r, g, b))


def valor_de_fator(texto) -> float | None:
    """`w:themeTint` e `w:themeShade` (hexadecimal de 0 a FF) como fracao de 0 a 1. None = sem."""
    if texto is None or not isinstance(texto, str) or not _HEX2.fullmatch(texto):
        return None
    return int(texto, 16) / 255.0


def cor_do_tema(cores: dict, tema_cor: str, tint: str | None = None,
                shade: str | None = None) -> str | None:
    """"RRGGBB" de um `w:themeColor` no esquema `cores`, com `themeTint` e `themeShade`.

    None se o nome do tema nao existe ou a cor do esquema nao e' um hexadecimal valido."""
    slot = SLOT_DO_THEMECOLOR.get(tema_cor)
    base = cores.get(slot) if slot else None
    if not hex_valido(base):
        return None
    r, g, b = (c / 255.0 for c in _hex_para_rgb(base))
    t, s = valor_de_fator(tint), valor_de_fator(shade)
    if t is None and s is None:
        return base.upper()
    h, luz, sat = colorsys.rgb_to_hls(r, g, b)
    if s is not None:
        luz = luz * s
    if t is not None:
        luz = luz * t + (1.0 - t)
    return _rgb_para_hex(*colorsys.hls_to_rgb(h, min(1.0, max(0.0, luz)), sat))


def quase_igual(a: str | None, b: str | None, tolerancia: int = 2) -> bool:
    """Duas cores "RRGGBB" que diferem em ate' `tolerancia` por canal (arredondamento do Word)."""
    if not (hex_valido(a) and hex_valido(b)):
        return False
    return all(abs(x - y) <= tolerancia for x, y in zip(_hex_para_rgb(a), _hex_para_rgb(b)))


def e_escura(valor: str) -> bool:
    """A cor e' escura (o texto sobre ela deve ser claro)?"""
    if not hex_valido(valor):
        return False
    r, g, b = _hex_para_rgb(valor)
    return (0.299 * r + 0.587 * g + 0.114 * b) < 140
