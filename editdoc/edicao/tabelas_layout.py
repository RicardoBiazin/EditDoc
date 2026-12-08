"""Layout da tabela: propriedades, autoajuste, distribuir, bordas, sombreamento e ordenar.

Complementa `edicao/tabelas.py` (inserir, excluir, mesclar, dividir). Cada comando e' UM passo de
desfazer (a mudanca e o redesenho das bordas e margens ficam no mesmo bloco de edicao) e devolve
`None` quando fez o que foi pedido, ou o motivo da recusa em portugues (nada muda na recusa).

Onde cada propriedade mora (o que o escritor e o leitor ja' conhecem; nada de formato novo):
  - tabela: `PROP_TABELA` (JSON) com largura preferida (tblW), alinhamento (jc), recuo (tblInd),
    layout fixo (tblLayout), margens padrao das celulas (tblCellMar) e, nos extras do w:tblPr, o
    texto alternativo (w:tblCaption e w:tblDescription); o alinhamento e o recuo tambem vao para o
    formato do Qt, que e' quem desenha;
  - linha: o JSON de cada celula que comeca nela (altura, regra da altura, extras do w:trPr com o
    w:cantSplit) e `headerRowCount` da tabela (w:tblHeader, so' as primeiras linhas);
  - celula: o JSON (bordas e sombreamento) e o fundo do formato.
A tabela do Qt nao tem a regra de largura (automatica, em cm ou em %): ela vive so' no JSON, e a
grade (`columnWidthConstraints`) e' sempre refeita junto, para a tela e o arquivo concordarem.
"""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import asdict, dataclass

from lxml import etree
from PySide6.QtGui import (QBrush, QColor, QFontMetricsF, QImage, QTextCursor, QTextDocumentFragment,
                           QTextTable)

from editdoc.edicao import tabelas as ed_tabelas
from editdoc.edicao.tabelas import COLUNA_MINIMA_TW
from editdoc.formato_docx import propriedades as fx_props
from editdoc.formato_docx.nomes import q
from editdoc.formato_docx.ordem import ORDEM_TBLPR
from editdoc.modelo.documento import Borda
from editdoc.modelo.unidades import px_de_twips
from editdoc.ponte_qt import para_qt

#: Maior largura de tabela que o Word aceita (22 polegadas), em twips.
LARGURA_MAXIMA_TW = 31680
#: Altura de linha: de 1 pt ate' o limite do Word (1584 pt), em twips.
ALTURA_MINIMA_TW = 20
ALTURA_MAXIMA_TW = 31680
RECUO_MAXIMO_TW = 31680
MARGEM_MAXIMA_TW = 5000
TEXTO_ALTERNATIVO_MAXIMO = 2000
#: Quantos caracteres de cada paragrafo o autoajuste mede (o resto nao muda a conta).
_MEDIDA_MAXIMA = 20000
LINHA_SEPARADORA = chr(0x2028)

#: Quantas colunas a faixa de bordas conhece: o nome de cada comando.
LADOS = ("sup", "inf", "esq", "dir")
ONDE_DAS_BORDAS = ("todas", "externas", "internas", "superior", "inferior", "esquerda", "direita",
                   "nenhuma")
ESTILOS_DE_BORDA = ("simples", "dupla", "pontilhada", "tracejada")
#: Espessuras oferecidas, em oitavos de ponto (w:sz): 1/4, 1/2, 3/4, 1, 1,5, 2,25, 3 e 4,5 pt.
ESPESSURAS_DE_BORDA = (2, 4, 6, 8, 12, 18, 24, 36)

_JC = ("esquerda", "centro", "direita")
_TIPOS_DE_LARGURA = ("auto", "dxa", "pct")
_REGRAS_DE_ALTURA = ("auto", "minima", "exata")
_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")
_CONTROLE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
#: Marcas de revisao de linha e de celula (w:ins, w:del no w:trPr; w:cellIns... no w:tcPr).
_MARCAS_DE_REVISAO = ("<w:ins", "<w:del", "<w:cellIns", "<w:cellDel", "<w:cellMerge")


# -- leitura -----------------------------------------------------------------------------------

@dataclass
class Propriedades:
    """O que o dialogo "Propriedades da tabela" mostra, lido da tabela e da selecao."""
    largura_tipo: str  # "auto", "dxa" ou "pct"
    largura: int  # dxa: twips; pct: 50 avos de %; auto: a soma da grade
    total_tw: int  # a soma da grade, em twips
    disponivel_tw: int  # a largura em que a tabela cabe (o corpo, ou a celula de fora)
    alinhamento: str  # "esquerda", "centro" ou "direita"
    recuo_tw: int
    layout_fixo: bool
    margens_tw: tuple[int, int, int, int]  # cima, esquerda, baixo, direita
    titulo: str
    descricao: str
    linhas_selecionadas: int
    altura_regra: str  # "auto", "minima" ou "exata"
    altura_tw: int
    nao_partir: bool
    cabecalho: bool
    coluna: int  # a coluna do cursor, a partir de 0
    colunas: int
    coluna_tw: int


def _contexto(editor):
    """(tabela, cursor, (linha, n de linhas, coluna, n de colunas)) ou None fora de tabela."""
    tabela, celula, cursor = ed_tabelas._celula_atual(editor)
    if tabela is None:
        return None
    return tabela, cursor, ed_tabelas._faixa_selecionada(cursor, tabela, celula)


def _dado_da_tabela(tabela: QTextTable) -> dict:
    return para_qt.ler_json(tabela.format(), para_qt.PROP_TABELA)


def _inicios_da_linha(tabela: QTextTable, linha: int) -> list:
    """As celulas que comecam na linha (as de mescla vertical que vem de cima nao contam)."""
    achadas = []
    for c in range(tabela.columns()):
        cel = tabela.cellAt(linha, c)
        if cel.row() == linha and cel.column() == c:
            achadas.append(cel)
    return achadas


def _dado_da_celula(celula) -> dict:
    return para_qt.ler_json(celula.format(), para_qt.PROP_CELULA)


def _gravar_dado_da_celula(celula, dado: dict) -> None:
    fmt = celula.format().toTableCellFormat()
    fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado, sort_keys=True))
    celula.setFormat(fmt)


def _disponivel_tw(editor, tabela: QTextTable) -> int:
    """A largura em que a tabela cabe: o corpo da pagina, ou a celula onde ela esta' aninhada."""
    pai = tabela.parentFrame()
    if isinstance(pai, QTextTable):
        cel = pai.cellAt(tabela.firstPosition())
        larguras = ed_tabelas._larguras_tw(pai)
        largura = sum(larguras[cel.column():cel.column() + cel.columnSpan()])
        margens = para_qt.margens_da_tabela_em(pai.format())
        return max(COLUNA_MINIMA_TW, largura - margens[1] - margens[3])
    corpo = getattr(editor, "configuracao_pagina", None)
    return int(corpo().corpo_largura_tw()) if corpo is not None else 9026


def _texto_alternativo(extras) -> tuple[str, str]:
    titulo = descricao = ""
    for f in fx_props.filhos_de(extras if isinstance(extras, str) else None):
        if f.tag == q("tblCaption"):
            titulo = f.get(q("val")) or ""
        elif f.tag == q("tblDescription"):
            descricao = f.get(q("val")) or ""
    return titulo, descricao


def _altura_da_linha(tabela: QTextTable, linha: int) -> tuple[str, int, bool]:
    """(regra, altura em twips, w:cantSplit) da linha, lidos da primeira celula que comeca nela."""
    inicios = _inicios_da_linha(tabela, linha)
    if not inicios:
        return "auto", 0, False
    dado = _dado_da_celula(inicios[0])
    altura = dado.get("altura_tw")
    altura = altura if isinstance(altura, int) and altura > 0 else 0
    if not altura or dado.get("altura_auto"):
        regra = "auto"
    else:
        regra = "exata" if dado.get("altura_exata") else "minima"
    from editdoc.ponte_qt import paginacao as pq_pag
    return regra, altura, pq_pag.nao_partir(dado.get("extras_linha"))


def propriedades_atuais(editor) -> Propriedades | None:
    """As propriedades da tabela do cursor e da(s) linha(s) e coluna da selecao."""
    ctx = _contexto(editor)
    if ctx is None:
        return None
    tabela, _cursor, (r, n_r, c, n_c) = ctx
    dado = _dado_da_tabela(tabela)
    larguras = ed_tabelas._larguras_tw(tabela)
    total = sum(larguras)
    largura = dado.get("largura")
    tipo, valor = "auto", total
    if isinstance(largura, list) and len(largura) == 2 and largura[0] in ("dxa", "pct") \
            and isinstance(largura[1], int):
        tipo, valor = largura[0], largura[1]
    alinhamento = dado.get("alinhamento")
    recuo = dado.get("recuo_tw")
    titulo, descricao = _texto_alternativo(dado.get("extras"))
    regra, altura, nao_partir = _altura_da_linha(tabela, r)
    cabecalhos = tabela.format().headerRowCount()
    return Propriedades(
        largura_tipo=tipo, largura=int(valor), total_tw=total,
        disponivel_tw=_disponivel_tw(editor, tabela),
        alinhamento=alinhamento if alinhamento in _JC else "esquerda",
        recuo_tw=recuo if isinstance(recuo, int) else 0,
        layout_fixo=bool(dado.get("layout_fixo")),
        margens_tw=para_qt.margens_da_tabela_em(tabela.format()),
        titulo=titulo, descricao=descricao, linhas_selecionadas=n_r,
        altura_regra=regra, altura_tw=altura, nao_partir=nao_partir,
        cabecalho=r < cabecalhos, coluna=c, colunas=tabela.columns(),
        coluna_tw=larguras[c] if c < len(larguras) else 0)


# -- escrita comum -----------------------------------------------------------------------------

def _gravar_tabela(tabela: QTextTable, dado: dict, larguras: list[int] | None = None) -> None:
    """Grava o JSON da tabela e, se vierem, a grade nova; o Qt leva o alinhamento e o recuo."""
    from PySide6.QtGui import QTextLength
    fmt = tabela.format()
    fmt.setProperty(para_qt.PROP_TABELA, json.dumps(dado, sort_keys=True))
    alinhamento = dado.get("alinhamento")
    if alinhamento in _JC:
        fmt.setAlignment(para_qt._ALINHAMENTO[alinhamento])
    recuo = dado.get("recuo_tw")
    fmt.setLeftMargin(px_de_twips(max(0, recuo)) if isinstance(recuo, int) else 0.0)
    if larguras is not None:
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, px_de_twips(w))
                                       for w in larguras])
    tabela.setFormat(fmt)


def _escalar(larguras: list[int], total: int) -> list[int] | None:
    """As larguras na mesma proporcao, somando exatamente `total`; None se alguma ficaria menor
    que o minimo (0,2 cm)."""
    n = len(larguras)
    if n == 0 or total < n * COLUNA_MINIMA_TW:
        return None
    soma = sum(larguras) or n
    novas = [max(COLUNA_MINIMA_TW, round(w * total / soma)) for w in larguras]
    sobra = total - sum(novas)
    while sobra != 0:
        passo = 1 if sobra > 0 else -1
        for i in sorted(range(n), key=lambda k: -novas[k]):
            if sobra == 0:
                break
            if passo < 0 and novas[i] <= COLUNA_MINIMA_TW:
                continue
            novas[i] += passo
            sobra -= passo
    return novas


def _iguais(total: int, n: int) -> list[int]:
    base, resto = divmod(total, n)
    return [base + (1 if i < resto else 0) for i in range(n)]


def _largura_acertada(largura, total: int, disponivel: int):
    """A regra de largura (tblW) depois de a grade mudar de soma: em cm segue a soma; em % segue
    a proporcao do espaco; automatica continua automatica."""
    if isinstance(largura, list) and len(largura) == 2:
        if largura[0] == "dxa":
            return ["dxa", int(total)]
        if largura[0] == "pct":
            return ["pct", max(1, min(5000, round(total * 5000 / max(1, disponivel))))]
    return largura


def _limpo(texto: str) -> str:
    return _CONTROLE.sub("", str(texto))[:TEXTO_ALTERNATIVO_MAXIMO]


def _extras_com_texto_alternativo(extras, titulo: str, descricao: str) -> str | None:
    """Os extras do w:tblPr com w:tblCaption e w:tblDescription trocados, na ordem do esquema
    (a mesma em que o escritor grava e o leitor volta, para o c14n nao mudar ao reabrir)."""
    filhos = [f for f in fx_props.filhos_de(extras if isinstance(extras, str) else None)
              if f.tag not in (q("tblCaption"), q("tblDescription"))]
    for nome, valor in (("tblCaption", titulo), ("tblDescription", descricao)):
        valor = _limpo(valor).strip()
        if valor:
            el = etree.Element(q(nome))
            el.set(q("val"), valor)
            filhos.append(el)
    filhos.sort(key=lambda f: ORDEM_TBLPR.index(etree.QName(f).localname)
                if etree.QName(f).localname in ORDEM_TBLPR else len(ORDEM_TBLPR))
    return fx_props.canonico("tblPr", filhos)


def _extras_da_linha_com_nao_partir(extras, ligar: bool) -> str | None:
    """Os extras do w:trPr com w:cantSplit ligado ou desligado. O w:ins, o w:del e o w:trPrChange
    ficam por ultimo, como o escritor grava."""
    filhos = [f for f in fx_props.filhos_de(extras if isinstance(extras, str) else None)
              if f.tag != q("cantSplit")]
    if ligar:
        filhos.insert(0, etree.Element(q("cantSplit")))
    fim = {"ins": 0, "del": 1, "trPrChange": 2}
    filhos.sort(key=lambda f: fim.get(etree.QName(f).localname, -1))
    return fx_props.canonico("trPr", filhos)


def _definir_na_linha(tabela: QTextTable, linha: int, **mudancas) -> None:
    """Grava as chaves no JSON de toda celula que comeca na linha (e' dali que o arquivo le')."""
    for cel in _inicios_da_linha(tabela, linha):
        dado = _dado_da_celula(cel)
        for chave, valor in mudancas.items():
            if valor is None and chave in ("altura_tw", "extras_linha"):
                dado[chave] = None
            elif valor is False and chave == "altura_auto":
                dado.pop(chave, None)
            else:
                dado[chave] = valor
        _gravar_dado_da_celula(cel, dado)


def _cabecalho_inteiro(tabela: QTextTable, n: int) -> int:
    """`n` linhas de cabecalho, sem cortar uma celula mesclada na vertical: sobe ate' fechar."""
    n = max(0, min(n, tabela.rows()))
    while 0 < n < tabela.rows():
        cortada = False
        for c in range(tabela.columns()):
            cel = tabela.cellAt(n, c)
            if cel.row() < n:
                cortada = True
                break
        if not cortada:
            break
        n += 1
    return n


def _por_cm(tw: float) -> float:
    from editdoc.modelo.pagina import TWIPS_POR_CM
    return tw / TWIPS_POR_CM


# -- propriedades da tabela ----------------------------------------------------------------------

def problema_das_propriedades(editor, m: dict) -> str | None:
    """Por que `m` (as mudancas pedidas) nao pode ser aplicado; None se pode."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, _cursor, (_r, _n_r, c, _n_c) = ctx
    disponivel = _disponivel_tw(editor, tabela)
    larguras = ed_tabelas._larguras_tw(tabela)
    if "largura" in m:
        tipo, valor = m["largura"]
        if tipo not in _TIPOS_DE_LARGURA:
            return "Escolha a largura automática, em centímetros ou em percentual."
        if tipo == "pct":
            if not 1 <= valor <= 5000:
                return "O percentual da largura vai de 1% a 100%."
            alvo = round(disponivel * valor / 5000)
        elif tipo == "dxa":
            if not COLUNA_MINIMA_TW <= valor <= LARGURA_MAXIMA_TW:
                return (f"A largura vai de {_por_cm(COLUNA_MINIMA_TW):.1f} cm a "
                        f"{_por_cm(LARGURA_MAXIMA_TW):.0f} cm.")
            alvo = valor
        else:
            alvo = None
        if alvo is not None:
            if _escalar(larguras, alvo) is None:
                return ("A tabela ficaria estreita demais: cada coluna precisa ter pelo menos "
                        "0,2 cm. Escolha uma largura maior.")
            larguras = _escalar(larguras, alvo)
    if "coluna_tw" in m:
        if not COLUNA_MINIMA_TW <= m["coluna_tw"] <= LARGURA_MAXIMA_TW:
            return (f"A largura da coluna vai de {_por_cm(COLUNA_MINIMA_TW):.1f} cm a "
                    f"{_por_cm(LARGURA_MAXIMA_TW):.0f} cm.")
        if c >= len(larguras):
            return "A coluna escolhida não existe."
    if "recuo_tw" in m and not -RECUO_MAXIMO_TW <= m["recuo_tw"] <= RECUO_MAXIMO_TW:
        return "O recuo vai de -55 cm a 55 cm."
    if "margens_tw" in m:
        margens = m["margens_tw"]
        if len(margens) != 4 or not all(0 <= v <= MARGEM_MAXIMA_TW for v in margens):
            return f"Cada margem das células vai de 0 a {_por_cm(MARGEM_MAXIMA_TW):.1f} cm."
    if "altura" in m:
        regra, valor = m["altura"]
        if regra not in _REGRAS_DE_ALTURA:
            return "Escolha a altura automática, pelo menos ou exatamente."
        if regra != "auto" and not ALTURA_MINIMA_TW <= valor <= ALTURA_MAXIMA_TW:
            return (f"A altura da linha vai de {_por_cm(ALTURA_MINIMA_TW) * 10:.1f} mm a "
                    f"{_por_cm(ALTURA_MAXIMA_TW):.0f} cm.")
    if "alinhamento" in m and m["alinhamento"] not in _JC:
        return "Escolha o alinhamento esquerda, centro ou direita."
    return None


def aplicar_propriedades(editor, m: dict) -> str | None:
    """Aplica as mudancas de `m` (so' as chaves presentes) num passo de desfazer.

    Chaves: largura=(tipo, valor); coluna_tw; alinhamento; recuo_tw; layout_fixo; margens_tw
    (cima, esquerda, baixo, direita); titulo e descricao (texto alternativo); altura=(regra, tw)
    e nao_partir (as linhas da selecao); cabecalho (repetir como linha de cabecalho)."""
    problema = problema_das_propriedades(editor, m)
    if problema is not None:
        return problema
    tabela, cursor, (r, n_r, c, _n_c) = _contexto(editor)
    dado = _dado_da_tabela(tabela)
    disponivel = _disponivel_tw(editor, tabela)
    larguras = ed_tabelas._larguras_tw(tabela)
    novas = None
    if "largura" in m:
        tipo, valor = m["largura"]
        dado["largura"] = [tipo, int(valor) if tipo != "auto" else 0]
        if tipo != "auto":
            novas = _escalar(larguras, round(disponivel * valor / 5000) if tipo == "pct" else valor)
    if "coluna_tw" in m:
        novas = list(novas or larguras)
        novas[c] = int(m["coluna_tw"])
        dado["largura"] = _largura_acertada(dado.get("largura"), sum(novas), disponivel)
    if "alinhamento" in m:
        dado["alinhamento"] = m["alinhamento"]
    if "recuo_tw" in m:
        dado["recuo_tw"] = int(m["recuo_tw"]) or None
    if "layout_fixo" in m:
        dado["layout_fixo"] = bool(m["layout_fixo"])
    if "margens_tw" in m:
        dado["margens_celula_tw"] = [int(v) for v in m["margens_tw"]]
    if "titulo" in m or "descricao" in m:
        atual = _texto_alternativo(dado.get("extras"))
        dado["extras"] = _extras_com_texto_alternativo(
            dado.get("extras"), m.get("titulo", atual[0]), m.get("descricao", atual[1]))
    cursor.beginEditBlock()
    try:
        _gravar_tabela(tabela, dado, novas)
        if "altura" in m or "nao_partir" in m:
            for linha in range(r, r + n_r):
                if "altura" in m:
                    regra, valor = m["altura"]
                    _definir_na_linha(
                        tabela, linha,
                        altura_tw=None if regra == "auto" else int(valor),
                        altura_exata=regra == "exata", altura_auto=False)
                if "nao_partir" in m:
                    inicios = _inicios_da_linha(tabela, linha)
                    if inicios:
                        extras = _dado_da_celula(inicios[0]).get("extras_linha")
                        _definir_na_linha(tabela, linha, extras_linha=_extras_da_linha_com_nao_partir(
                            extras, bool(m["nao_partir"])))
        if "cabecalho" in m:
            _definir_cabecalho_dentro(tabela, r, n_r, bool(m["cabecalho"]))
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    return None


# -- linha de cabecalho ----------------------------------------------------------------------------

def _definir_cabecalho_dentro(tabela: QTextTable, r: int, n_r: int, ligar: bool) -> None:
    """O cabecalho que repete e' sempre o das primeiras linhas (o Word ignora a que nao vem
    seguida do alto). Ligar na faixa [r, r + n_r) traz tambem as de cima; desligar tira dela
    para baixo."""
    atual = tabela.format().headerRowCount()
    novo = max(atual, r + n_r) if ligar else min(atual, r)
    novo = _cabecalho_inteiro(tabela, novo) if ligar else novo
    fmt = tabela.format()
    fmt.setHeaderRowCount(novo)
    tabela.setFormat(fmt)


def cabecalho_na_selecao(editor) -> bool:
    """A linha do cursor repete como cabecalho (a ancora da selecao, se houver)."""
    ctx = _contexto(editor)
    if ctx is None:
        return False
    tabela, _cursor, (r, _n_r, _c, _n_c) = ctx
    return r < tabela.format().headerRowCount()


def definir_cabecalho(editor, ligar: bool | None = None) -> str | None:
    """Repete a(s) linha(s) da selecao no alto de cada pagina (w:tblHeader), ou deixa de repetir.
    Sem `ligar`, inverte o estado da primeira linha da selecao."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, cursor, (r, n_r, _c, _n_c) = ctx
    if ligar is None:
        ligar = not cabecalho_na_selecao(editor)
    if ligar and n_r >= tabela.rows():
        return "Pelo menos uma linha da tabela precisa ficar fora do cabeçalho."
    cursor.beginEditBlock()
    try:
        _definir_cabecalho_dentro(tabela, r, n_r, ligar)
    finally:
        cursor.endEditBlock()
    return None


# -- autoajuste e distribuir --------------------------------------------------------------------

_DISPOSITIVO_96: list = []
_METRICAS: dict = {}


def _metrica(fonte) -> QFontMetricsF:
    """Metrica da fonte a 96 dpi, que e' a unidade do layout (px96), qualquer que seja a tela."""
    if not _DISPOSITIVO_96:
        imagem = QImage(1, 1, QImage.Format.Format_ARGB32)
        imagem.setDotsPerMeterX(round(96 / 0.0254))
        imagem.setDotsPerMeterY(round(96 / 0.0254))
        _DISPOSITIVO_96.append(imagem)
    chave = fonte.key()
    if chave not in _METRICAS:
        if len(_METRICAS) > 512:
            _METRICAS.clear()
        _METRICAS[chave] = QFontMetricsF(fonte, _DISPOSITIVO_96[0])
    return _METRICAS[chave]


def _medir_bloco(bloco) -> tuple[float, float]:
    """(a maior linha, a maior palavra) do paragrafo em px96, sem quebrar nada."""
    maior_linha = maior_palavra = linha = 0.0
    gasto = 0
    it = bloco.begin()
    while not it.atEnd() and gasto < _MEDIDA_MAXIMA:
        frag = it.fragment()
        it += 1
        if not frag.isValid():
            continue
        fmt = frag.charFormat()
        if fmt.isImageFormat():
            largura = float(fmt.toImageFormat().width())
            linha += largura
            maior_palavra = max(maior_palavra, largura)
            continue
        texto = frag.text()[:_MEDIDA_MAXIMA - gasto]
        gasto += len(texto)
        m = _metrica(fmt.font())
        for i, parte in enumerate(texto.split(LINHA_SEPARADORA)):
            if i:
                maior_linha, linha = max(maior_linha, linha), 0.0
            linha += m.horizontalAdvance(parte)
            for palavra in parte.split():
                maior_palavra = max(maior_palavra, m.horizontalAdvance(palavra))
    bf = bloco.blockFormat()
    recuo = bf.leftMargin() + bf.rightMargin() + max(0.0, bf.textIndent())
    return max(maior_linha, linha) + recuo, maior_palavra + recuo


def _medir_celula(tabela: QTextTable, celula) -> tuple[float, float] | None:
    """(minimo, maximo) em px96 da largura que a celula pede, com o acolchoamento e a borda;
    None se a celula tem tabela dentro (nao da' para medir: a coluna fica como esta')."""
    doc = tabela.document()
    bloco = doc.findBlock(celula.firstPosition())
    fim = celula.lastPosition()
    minimo = maximo = 0.0
    while bloco.isValid() and bloco.position() <= fim:
        dentro = QTextCursor(bloco).currentTable()
        if dentro is None or dentro.firstPosition() != tabela.firstPosition():
            return None
        if bloco.isVisible():
            linha, palavra = _medir_bloco(bloco)
            maximo, minimo = max(maximo, linha), max(minimo, palavra)
        bloco = bloco.next()
    fmt = celula.format().toTableCellFormat()
    extra = (fmt.leftPadding() + fmt.rightPadding()
             + (fmt.leftBorder() + fmt.rightBorder()) / 2.0)
    return minimo + extra, maximo + extra


def _larguras_do_conteudo(minimos: list[int], maximos: list[int], disponivel: int) -> list[int]:
    """Largura de cada coluna pelo conteudo: o maximo de cada uma se tudo cabe; senao parte dos
    minimos (a maior palavra) e reparte o espaco que sobra na proporcao do que cada uma ainda
    quer."""
    n = len(minimos)
    if sum(maximos) <= disponivel:
        return list(maximos)
    if sum(minimos) >= disponivel:
        return _escalar(minimos, disponivel) or _iguais(disponivel, n)
    sobra = disponivel - sum(minimos)
    folgas = [mx - mn for mn, mx in zip(minimos, maximos)]
    total = sum(folgas) or 1
    novas = [mn + int(sobra * f / total) for mn, f in zip(minimos, folgas)]
    resto = disponivel - sum(novas)
    for i in sorted(range(n), key=lambda k: -folgas[k]):
        if resto <= 0:
            break
        if novas[i] < maximos[i]:
            novas[i] += 1
            resto -= 1
    return novas


def larguras_pelo_conteudo(editor, tabela: QTextTable) -> list[int]:
    """As larguras (twips) que o autoajuste ao conteudo da' a cada coluna."""
    n = tabela.columns()
    atuais = ed_tabelas._larguras_tw(tabela)
    minimos, maximos = [COLUNA_MINIMA_TW] * n, [COLUNA_MINIMA_TW] * n
    fixas = [False] * n
    largas = []
    for r in range(tabela.rows()):
        for cel in _inicios_da_linha(tabela, r):
            c, cs = cel.column(), cel.columnSpan()
            medida = _medir_celula(tabela, cel)
            if medida is None:
                for k in range(c, c + cs):
                    fixas[k] = True
                continue
            mn, mx = round(medida[0] * 15), round(medida[1] * 15)
            if cs == 1:
                minimos[c], maximos[c] = max(minimos[c], mn), max(maximos[c], mx)
            else:
                largas.append((c, cs, mn, mx))
    for c, cs, mn, mx in largas:
        for lista, alvo in ((minimos, mn), (maximos, mx)):
            falta = alvo - sum(lista[c:c + cs])
            if falta > 0:
                lista[c + cs - 1] += falta
    for k in range(n):
        if fixas[k]:
            minimos[k] = maximos[k] = atuais[k]
        maximos[k] = max(maximos[k], minimos[k])
    return _larguras_do_conteudo(minimos, maximos, _disponivel_tw(editor, tabela))


def autoajustar(editor, modo: str) -> str | None:
    """Autoajuste da tabela, como no Word.

    "conteudo": as colunas pedem o que o texto precisa e a largura volta a automatica;
    "janela": a tabela ocupa 100% do espaco; "fixa": as colunas ficam com a largura que tem
    (w:tblLayout fixed)."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    if modo not in ("conteudo", "janela", "fixa"):
        return "Escolha autoajustar ao conteúdo, à janela ou largura fixa."
    tabela, cursor, _faixa = ctx
    dado = _dado_da_tabela(tabela)
    disponivel = _disponivel_tw(editor, tabela)
    larguras = ed_tabelas._larguras_tw(tabela)
    if modo == "fixa":
        dado["layout_fixo"] = True
        novas = None
    elif modo == "janela":
        novas = _escalar(larguras, disponivel)
        if novas is None:
            return "A tabela ficaria estreita demais para caber na janela."
        dado["layout_fixo"] = False
        dado["largura"] = ["pct", 5000]
    else:
        novas = larguras_pelo_conteudo(editor, tabela)
        dado["layout_fixo"] = False
        dado["largura"] = ["auto", 0]
    cursor.beginEditBlock()
    try:
        _gravar_tabela(tabela, dado, novas)
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    return None


def distribuir_colunas(editor) -> str | None:
    """Colunas da selecao (duas ou mais) com a mesma largura, na soma que ja' tinham; com o cursor
    numa celula so', todas as colunas da tabela."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, cursor, (_r, _n_r, c, n_c) = ctx
    larguras = ed_tabelas._larguras_tw(tabela)
    if n_c < 2:
        c, n_c = 0, len(larguras)
    if n_c < 2:
        return "A tabela tem uma coluna só."
    larguras[c:c + n_c] = _iguais(sum(larguras[c:c + n_c]), n_c)
    cursor.beginEditBlock()
    try:
        _gravar_tabela(tabela, _dado_da_tabela(tabela), larguras)
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    return None


def _escala_do_layout(doc) -> float:
    """Quantas unidades do layout valem um px96 (a pagina mede em twips: 15; fora dela, 1)."""
    dispositivo = doc.documentLayout().paintDevice()
    return dispositivo.logicalDpiY() / 96.0 if dispositivo is not None else 1.0


def alturas_medidas_tw(tabela: QTextTable) -> list[float] | None:
    """A altura de cada linha como esta' na tela, em twips; None se o layout nao responde.

    O topo de uma linha e' o menor entre o topo do primeiro paragrafo de cada celula que comeca
    nela, menos o acolchoamento de cima; o fim da ultima e' o fim do quadro da tabela."""
    doc = tabela.document()
    layout = doc.documentLayout()
    esc = _escala_do_layout(doc)
    topos = []
    for r in range(tabela.rows()):
        menor = None
        for cel in _inicios_da_linha(tabela, r):
            fmt = cel.format().toTableCellFormat()
            ret = layout.blockBoundingRect(doc.findBlock(cel.firstPosition()))
            y = ret.top() - (fmt.topPadding() + fmt.topBorder() / 2.0) * esc
            menor = y if menor is None else min(menor, y)
        if menor is None:
            return None
        topos.append(menor)
    quadro = layout.frameBoundingRect(tabela)
    topos.append(quadro.bottom())
    alturas = [(b - a) * 15.0 / esc for a, b in zip(topos, topos[1:])]
    return alturas if all(a > 0 for a in alturas) else None


def distribuir_linhas(editor) -> str | None:
    """Linhas da selecao (duas ou mais) com a mesma altura, a media da que tem na tela, e a
    regra "pelo menos" (o texto maior ainda cresce a linha); com o cursor numa celula so', todas
    as linhas da tabela."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, cursor, (r, n_r, _c, _n_c) = ctx
    if n_r < 2:
        r, n_r = 0, tabela.rows()
    if n_r < 2:
        return "A tabela tem uma linha só."
    alturas = alturas_medidas_tw(tabela)
    if alturas is None:
        return "Não foi possível medir as linhas na tela agora. Tente de novo em seguida."
    media = sum(alturas[r:r + n_r]) / n_r
    alvo = int(max(ALTURA_MINIMA_TW, min(ALTURA_MAXIMA_TW, round(media))))
    cursor.beginEditBlock()
    try:
        for linha in range(r, r + n_r):
            _definir_na_linha(tabela, linha, altura_tw=alvo, altura_exata=False, altura_auto=False)
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    return None


# -- bordas e sombreamento ----------------------------------------------------------------------

def _mestres_na_faixa(tabela: QTextTable, r: int, n_r: int, c: int, n_c: int) -> list[tuple]:
    """(linha, coluna, linhas, colunas) de cada celula que toca a faixa, mesmo a que comeca fora
    dela (mesclada), uma vez cada."""
    vistas, achadas = set(), []
    for rr in range(r, r + n_r):
        for cc in range(c, c + n_c):
            cel = tabela.cellAt(rr, cc)
            chave = (cel.row(), cel.column())
            if chave not in vistas:
                vistas.add(chave)
                achadas.append((cel.row(), cel.column(), cel.rowSpan(), cel.columnSpan()))
    return achadas


def _lados_do_pedido(onde: str, cel: tuple, faixa: tuple) -> list[str]:
    """Os lados da celula `cel` que o pedido `onde` muda, dada a faixa selecionada."""
    mr, mc, rs, cs = cel
    r, n_r, c, n_c = faixa
    # a beirada da selecao: o lado da celula que cai nela (a mesclada que entra de fora nao conta)
    topo, base = mr == r, mr + rs == r + n_r
    esq, dir_ = mc == c, mc + cs == c + n_c
    # o meio da selecao: o lado da celula que tem outra celula da selecao do outro lado
    i_topo, i_base = mr > r, mr + rs < r + n_r
    i_esq, i_dir = mc > c, mc + cs < c + n_c
    lados = {
        "todas": list(LADOS),
        "nenhuma": list(LADOS),
        "externas": [x for x, vale in (("sup", topo), ("inf", base), ("esq", esq), ("dir", dir_))
                     if vale],
        "internas": [x for x, vale in (("sup", i_topo), ("inf", i_base), ("esq", i_esq),
                                       ("dir", i_dir)) if vale],
        "superior": ["sup"] if topo else [],
        "inferior": ["inf"] if base else [],
        "esquerda": ["esq"] if esq else [],
        "direita": ["dir"] if dir_ else [],
    }
    return lados[onde]


_OPOSTO = {"sup": "inf", "inf": "sup", "esq": "dir", "dir": "esq"}


def _vizinhas(tabela: QTextTable, cel: tuple, lado: str) -> set[tuple[int, int]]:
    """As celulas do outro lado de `lado` da celula `cel` (a borda e' compartilhada)."""
    mr, mc, rs, cs = cel
    if lado in ("sup", "inf"):
        linha = mr - 1 if lado == "sup" else mr + rs
        posicoes = [(linha, cc) for cc in range(mc, mc + cs)] if 0 <= linha < tabela.rows() else []
    else:
        coluna = mc - 1 if lado == "esq" else mc + cs
        posicoes = [(rr, coluna) for rr in range(mr, mr + rs)] \
            if 0 <= coluna < tabela.columns() else []
    achadas = set()
    for rr, cc in posicoes:
        v = tabela.cellAt(rr, cc)
        achadas.add((v.row(), v.column()))
    return achadas


def aplicar_bordas(editor, onde: str, estilo: str = "simples", oitavos_pt: int = 4,
                   cor_hex: str | None = None) -> str | None:
    """Bordas das celulas da selecao (a celula do cursor, sem selecao): `onde` e' um de
    ONDE_DAS_BORDAS. A borda propria da celula vence a da tabela; a celula do outro lado da
    mesma linha recebe o mesmo, para a linha nao ficar de um tracado so' de um lado."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    if onde not in ONDE_DAS_BORDAS:
        return "Escolha onde pôr a borda."
    if onde != "nenhuma":
        if estilo not in ESTILOS_DE_BORDA:
            return "Escolha o estilo da borda: simples, dupla, pontilhada ou tracejada."
        if not 2 <= oitavos_pt <= 96:
            return "A espessura da borda vai de 1/4 pt a 12 pt."
        if cor_hex is not None and not _HEX6.fullmatch(cor_hex):
            return "A cor da borda é inválida."
    tabela, cursor, faixa = ctx
    borda = Borda(estilo="nenhuma") if onde == "nenhuma" else \
        Borda(estilo=estilo, oitavos_pt=int(oitavos_pt),
              cor_hex=cor_hex.upper() if cor_hex else None)
    alvos: dict[tuple[int, int], dict[str, Borda]] = {}
    for cel in _mestres_na_faixa(tabela, *faixa):
        for lado in _lados_do_pedido(onde, cel, faixa):
            alvos.setdefault(cel[:2], {})[lado] = borda
            for viz in _vizinhas(tabela, cel, lado):
                alvos.setdefault(viz, {})[_OPOSTO[lado]] = borda
    if not alvos:
        return "Não há borda desse tipo na seleção. Selecione mais de uma célula para as internas."
    cursor.beginEditBlock()
    try:
        for (rr, cc), lados in alvos.items():
            cel = tabela.cellAt(rr, cc)
            dado = _dado_da_celula(cel)
            atuais = dado.get("bordas") if isinstance(dado.get("bordas"), dict) else {}
            dado["bordas"] = {lado: atuais.get(lado) for lado in LADOS}
            for lado, b in lados.items():
                dado["bordas"][lado] = asdict(b)
            _gravar_dado_da_celula(cel, dado)
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    return None


def sombrear(editor, cor_hex: str | None) -> str | None:
    """Cor de fundo ("RRGGBB") das celulas da selecao, ou `None` para tirar o sombreamento."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    if cor_hex is not None and not _HEX6.fullmatch(cor_hex):
        return "A cor do sombreamento é inválida."
    tabela, cursor, faixa = ctx
    cursor.beginEditBlock()
    try:
        for rr, cc, _rs, _cs in _mestres_na_faixa(tabela, *faixa):
            cel = tabela.cellAt(rr, cc)
            dado = _dado_da_celula(cel)
            dado["sombreamento_hex"] = cor_hex.upper() if cor_hex else None
            fmt = cel.format().toTableCellFormat()
            fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado, sort_keys=True))
            if cor_hex:
                fmt.setBackground(QBrush(QColor("#" + cor_hex.upper())))
            else:
                fmt.clearBackground()
            cel.setFormat(fmt)
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    return None


# -- ordenar ---------------------------------------------------------------------------------------

_NUMERO = re.compile(r"[-+−(]?\s*\d[\d.,\s ]*\d|[-+−(]?\s*\d")


def numero_do_texto(texto: str) -> float | None:
    """O primeiro numero do texto, lendo como no Brasil (1.234,56) e tambem 1,234.56; o parentese
    e o sinal de menos negativam. None se nao ha' digito."""
    m = _NUMERO.search(texto.replace(" ", " "))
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
    return -valor if negativo else valor


def _chave_de_texto(texto: str) -> str:
    """Sem acento e sem diferenca de caixa: "Água" fica junto do "A"."""
    base = unicodedata.normalize("NFKD", texto.strip())
    return "".join(ch for ch in base if not unicodedata.combining(ch)).casefold()


def _texto_da_celula(celula) -> str:
    cur = celula.firstCursorPosition()
    cur.setPosition(celula.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    return cur.selectedText().replace(LINHA_SEPARADORA, " ").replace(" ", " ")


def _linhas_a_ordenar(tabela: QTextTable, faixa: tuple, cabecalho: bool,
                      so_selecao: bool) -> tuple[int, int]:
    """[inicio, fim) das linhas que entram na ordenacao: a selecao (se pedida e com mais de uma
    linha) ou a tabela toda, sem o cabecalho."""
    r, n_r, _c, _n_c = faixa
    inicio, fim = (r, r + n_r) if so_selecao and n_r > 1 else (0, tabela.rows())
    pula = tabela.format().headerRowCount() if inicio == 0 else 0
    if cabecalho:
        pula = max(pula, 1)
    return min(fim, inicio + pula), fim


def padrao_de_ordenar(editor) -> tuple[int, bool, bool]:
    """(coluna do cursor, tem cabecalho, ha' selecao de varias linhas) que o dialogo oferece."""
    ctx = _contexto(editor)
    if ctx is None:
        return 0, False, False
    tabela, _cursor, (r, n_r, c, _n_c) = ctx
    return c, tabela.format().headerRowCount() > 0, n_r > 1


def problema_de_ordenar(editor, coluna: int, tipo: str = "texto", cabecalho: bool = False,
                        so_selecao: bool = False) -> str | None:
    """Por que nao da' para ordenar; None se da'. So' tabela sem mescla nas linhas ordenadas: a
    celula mesclada nao tem um lugar certo ao mudar de linha."""
    ctx = _contexto(editor)
    if ctx is None:
        return "O cursor não está em uma tabela."
    tabela, _cursor, faixa = ctx
    if tipo not in ("texto", "numero"):
        return "Ordene como texto ou como número."
    if not 0 <= coluna < tabela.columns():
        return "A coluna escolhida não existe."
    if ed_tabelas._controle(editor):
        return ("Não é possível ordenar com o controle de alterações ligado: as linhas mudariam de "
                "lugar sem marca de revisão. Desligue o controle e tente de novo.")
    inicio, fim = _linhas_a_ordenar(tabela, faixa, cabecalho, so_selecao)
    if fim - inicio < 2:
        return "Há menos de duas linhas para ordenar."
    for r in range(inicio, fim):
        for c in range(tabela.columns()):
            cel = tabela.cellAt(r, c)
            if cel.row() != r or cel.rowSpan() > 1:
                return ("Não é possível ordenar uma tabela com células mescladas na vertical. "
                        "Divida as células mescladas e tente de novo.")
            if cel.columnSpan() > 1:
                return ("Não é possível ordenar linhas com células mescladas na horizontal. "
                        "Divida as células mescladas e tente de novo.")
            dado = _dado_da_celula(cel)
            marcas = (str(dado.get("extras") or "") + str(dado.get("extras_linha") or ""))
            if any(m in marcas for m in _MARCAS_DE_REVISAO):
                return ("Há linhas com alterações controladas pendentes. Aceite ou rejeite as "
                        "alterações antes de ordenar.")
    return None


def ordenar(editor, coluna: int, tipo: str = "texto", crescente: bool = True,
            cabecalho: bool = False, so_selecao: bool = False) -> str | None:
    """Ordena as linhas pelo texto da `coluna` (estavel: iguais ficam na ordem de antes).

    "texto" ignora acento e caixa; "numero" le o primeiro numero da celula (1.234,56), e a celula
    sem numero conta como a menor. `cabecalho`: a primeira linha nao entra. Com `so_selecao` e mais
    de uma linha selecionada, so' elas. Um passo de desfazer. Anda o conteudo, o fundo e as bordas
    das celulas; a altura e o resto da linha ficam no lugar."""
    problema = problema_de_ordenar(editor, coluna, tipo, cabecalho, so_selecao)
    if problema is not None:
        return problema
    tabela, cursor, faixa = _contexto(editor)
    inicio, fim = _linhas_a_ordenar(tabela, faixa, cabecalho, so_selecao)
    linhas = list(range(inicio, fim))
    chaves = {}
    for r in linhas:
        texto = _texto_da_celula(tabela.cellAt(r, coluna))
        if tipo == "numero":
            n = numero_do_texto(texto)
            chaves[r] = (0, 0.0) if n is None else (1, n)
        else:
            chaves[r] = _chave_de_texto(texto)
    nova = sorted(linhas, key=lambda r: chaves[r], reverse=not crescente)
    if nova == linhas:
        return None
    colunas = tabela.columns()
    # tudo o que vai mudar de lugar, lido antes de mexer: a celula guardada ficaria invalida
    guardado = {}
    for r in linhas:
        for c in range(colunas):
            cel = tabela.cellAt(r, c)
            cur = cel.firstCursorPosition()
            bloco = cur.block()
            cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
            guardado[(r, c)] = (QTextDocumentFragment(cur), bloco.blockFormat(), bloco.charFormat(),
                                cel.format().toTableCellFormat())
    cursor.beginEditBlock()
    try:
        for destino, origem in zip(linhas, nova):
            if destino == origem:
                continue
            for c in range(colunas):
                _trocar_celula(tabela, destino, c, guardado[(origem, c)])
        para_qt.aplicar_formatos_das_celulas(tabela)
    finally:
        cursor.endEditBlock()
    editor.setTextCursor(tabela.cellAt(faixa[0], faixa[2]).firstCursorPosition())
    return None


#: Chaves do JSON da celula que descrevem a LINHA e ficam onde estao ao ordenar.
_CHAVES_DA_LINHA = ("altura_tw", "altura_exata", "altura_auto", "extras_linha")


def _trocar_celula(tabela: QTextTable, r: int, c: int, origem: tuple) -> None:
    """Poe na celula (r, c) o conteudo e o formato guardados de outra celula, mantendo as
    propriedades da linha de (r, c)."""
    fragmento, formato_bloco, formato_char, formato_celula = origem
    cel = tabela.cellAt(r, c)
    linha = {k: v for k, v in _dado_da_celula(cel).items() if k in _CHAVES_DA_LINHA}
    cur = cel.firstCursorPosition()
    inicio = cur.position()
    cur.setPosition(cel.lastCursorPosition().position(), QTextCursor.MoveMode.KeepAnchor)
    cur.removeSelectedText()
    cur.insertFragment(fragmento)
    # o primeiro paragrafo da celula nao leva o formato do fragmento: poe o de origem
    primeiro = QTextCursor(tabela.document())
    primeiro.setPosition(inicio)
    primeiro.setBlockFormat(formato_bloco)
    primeiro.setBlockCharFormat(formato_char)
    cel = tabela.cellAt(r, c)
    dado = para_qt.ler_json(formato_celula, para_qt.PROP_CELULA)
    for chave in _CHAVES_DA_LINHA:
        dado.pop(chave, None)
    dado.update(linha)
    fmt = formato_celula
    fmt.setProperty(para_qt.PROP_CELULA, json.dumps(dado, sort_keys=True))
    cel.setFormat(fmt)
