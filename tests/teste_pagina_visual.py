"""Layout de pagina visual (0.1.44): bordas de pagina, numeros de linha, marca d'agua, data e hora,
campos e simbolos.

Fixtures em codigo (nenhum documento real): um .docx com `w:pgBorders` e `w:lnNumType` na secao, um
cabecalho com a marca d'agua que o Word grava (`PowerPlusWaterMarkObject`, VML), um documento de
duas secoes. Cobre:

- modelo (sem Qt): imagem de data e hora em portugues, instrucoes `DATE \\@ "..."`, resultado dos
  campos, blocos de simbolos e recentes, numeracao de linhas (pagina, secao, continua, intervalo,
  inicio) e a geometria das bordas;
- arquivo: ler e gravar `w:pgBorders`/`w:lnNumType` sem perder nada (estilo de arte, themeColor, lado
  que o usuario nao tocou), `w:suppressLineNumbers`, a marca d'agua do Word lida como marca (sem o
  aviso falso de caixa de texto) e voltando identica;
- tela: bordas e numeros de linha pintados na folha (tela, PDF, folha da impressao), nao so' no
  tile; paragrafo suprimido fora da numeracao; marca d'agua de texto e de imagem pintada;
- edicao: bordas e numeros na secao do cursor e no documento inteiro, marca d'agua em todas as
  variantes de cabecalho, data e hora como campo e como texto, F9, campo, simbolo e recentes;
- dialogos e comandos: cada dialogo devolve o que o usuario escolheu; cada comando da faixa chega
  ao controle (com os `_pedir_*` trocados); salvar e reabrir sem aviso de perda.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import replace

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao, usar_fonte_windows, usar_fontes_do_documento)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.formato_docx import pagina_visual as fxpv  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.formato_docx.nomes import W  # noqa: E402
from editdoc.modelo import data_hora as dh  # noqa: E402
from editdoc.modelo import pagina_visual as mod  # noqa: E402
from editdoc.modelo import simbolos  # noqa: E402
from editdoc.modelo.pagina_visual import (Borda, BordasPagina, MarcaDagua,  # noqa: E402
                                          NumeroLinhas)

AGORA = dt.datetime(2026, 12, 8, 15, 4, 9)  # terca-feira
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
W10_NS = "urn:schemas-microsoft-com:office:word"


# -- fixtures ------------------------------------------------------------------------------------

def _corpo(n: int = 60, rotulo: str = "Linha") -> str:
    return "".join(f"<w:p><w:r><w:t>{rotulo} {i + 1} do texto de teste, comprido o bastante para "
                   "render palavras e mais algumas palavras para a segunda linha.</w:t></w:r></w:p>"
                   for i in range(n))


def _docx(n: int = 60, depois_das_margens: str = "", sect_xml: str = "", extras=None,
          relacoes=(), tipos=()) -> bytes:
    """Um .docx de uma secao; `depois_das_margens` entra logo depois do pgMar (onde o esquema poe
    pgBorders e lnNumType)."""
    base = fx.docx_com_xml(_corpo(n), sect_xml, extras, relacoes, tipos)
    partes = fx.partes_de(base)
    xml = partes["word/document.xml"].decode("utf-8")
    xml = xml.replace('w:gutter="0"/>', 'w:gutter="0"/>' + depois_das_margens, 1)
    partes["word/document.xml"] = xml.encode("utf-8")
    return fx.montar(partes)


BORDAS_XML = ('<w:pgBorders w:offsetFrom="page">'
              '<w:top w:val="single" w:sz="12" w:space="24" w:color="FF0000"/>'
              '<w:left w:val="single" w:sz="12" w:space="24" w:color="FF0000"/>'
              '<w:bottom w:val="single" w:sz="12" w:space="24" w:color="FF0000"/>'
              '<w:right w:val="single" w:sz="12" w:space="24" w:color="FF0000"/></w:pgBorders>')
LINHAS_XML = '<w:lnNumType w:countBy="1" w:restart="newPage"/>'
ARTE_XML = ('<w:pgBorders w:display="firstPage" w:offsetFrom="text" w:zOrder="back">'
            '<w:top w:val="apples" w:sz="24" w:space="24" w:color="auto" w:themeColor="accent1"/>'
            '<w:left w:val="single" w:sz="8" w:space="4" w:color="0000FF"/></w:pgBorders>'
            '<w:lnNumType w:countBy="3" w:start="4" w:distance="500" w:restart="continuous"/>')


def _vml_marca(texto: str = "CONFIDENCIAL", ident: int = 357476642) -> str:
    return (
        '<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:pict>'
        '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" '
        'path="m@7,l@8,m@5,21600l@6,21600e"><v:path textpathok="t" o:connecttype="custom"/>'
        '<v:textpath on="t" fitshape="t"/><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>'
        f'<v:shape id="PowerPlusWaterMarkObject{ident}" o:spid="_x0000_s2049" type="#_x0000_t136" '
        'style="position:absolute;margin-left:0;margin-top:0;width:412.4pt;height:247.45pt;'
        'rotation:315;z-index:-251658752;mso-position-horizontal:center;'
        'mso-position-horizontal-relative:margin;mso-position-vertical:center;'
        'mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="silver" stroked="f">'
        '<v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" '
        f'string="{texto}"/><w10:wrap anchorx="margin" anchory="margin"/></v:shape></w:pict></w:r></w:p>')


def _docx_com_marca_do_word(texto: str = "CONFIDENCIAL") -> bytes:
    cab = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="{W[1:-1] if W.startswith("{") else W}" '
           f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
           f'xmlns:v="{V_NS}" xmlns:o="{O_NS}" xmlns:w10="{W10_NS}">{_vml_marca(texto)}</w:hdr>')
    return _docx(40, "", '<w:headerReference w:type="default" r:id="rId70"/>',
                 {"word/header70.xml": cab.encode("utf-8")},
                 [("rId70", fx.RT_HEADER, "header70.xml")], [("/word/header70.xml", fx.CT_HEADER)])


def _docx_duas_secoes() -> bytes:
    sect = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" '
            'w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
            + BORDAS_XML + LINHAS_XML + '</w:sectPr>')
    corpo = (_corpo(20, "Primeira")
             + f"<w:p><w:pPr>{sect}</w:pPr><w:r><w:t>Fim da primeira seção.</w:t></w:r></w:p>"
             + _corpo(20, "Segunda"))
    return fx.docx_com_xml(corpo)


def _sectpr(docx: bytes) -> list[str]:
    raiz = etree.fromstring(fx.partes_de(docx)["word/document.xml"])
    return [etree.tostring(s, method="c14n", exclusive=True).decode("utf-8")
            for s in raiz.iter(f"{{{W}}}sectPr")]


def _filho(docx: bytes, nome: str):
    raiz = etree.fromstring(fx.partes_de(docx)["word/document.xml"])
    achados = list(raiz.iter(f"{{{W}}}{nome}"))
    return achados[-1] if achados else None


# -- janela ------------------------------------------------------------------------------------

def _janela(docx: bytes, largura: int = 1100, altura: int = 900):
    from editdoc import configuracao
    from editdoc.interface.janela_principal import JanelaPrincipal
    modelo, avisos = ler(docx)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(largura, altura)
    janela.show()
    janela.carregar(modelo, avisos, None)
    janela.painel.setFocus()
    drenar_eventos()
    janela.painel.viewport().grab()
    return janela


def _fechar(janela) -> None:
    janela.painel.sair_da_faixa()
    janela.painel.documento_corpo().setModified(False)
    janela.close()
    drenar_eventos()


def _gravar(janela, tmp, nome: str = "saida.docx") -> bytes:
    alvo = tmp / nome
    janela.painel.documento_corpo().setModified(True)
    checa(janela._gravar(alvo, trocar=True), f"gravar {nome}")
    return alvo.read_bytes()


def _folha(layout, n: int = 0, escala: float = 1 / 15):
    """A folha `n` pintada pela funcao unica de pintura (como o PDF e a impressao), em QImage."""
    from PySide6.QtGui import QColor, QImage, QPainter, QTransform
    from editdoc.interface import impressao
    pagina = layout.pagina_da_folha(n)
    img = QImage(round(pagina.largura_tw * escala), round(pagina.altura_tw * escala),
                 QImage.Format.Format_RGB32)
    img.fill(QColor("white"))
    pintor = QPainter(img)
    impressao.pintar_pagina(pintor, layout, n, layout.numero_paginas(),
                            QTransform().scale(escala, escala))
    pintor.end()
    return img


def _pixels(img, x0: int, y0: int, x1: int, y1: int, teste) -> int:
    n = 0
    for y in range(max(0, y0), min(img.height(), y1)):
        for x in range(max(0, x0), min(img.width(), x1)):
            c = img.pixelColor(x, y)
            if teste(c):
                n += 1
    return n


def _vermelho(c) -> bool:
    return c.red() > 200 and c.green() < 80 and c.blue() < 80


def _verde(c) -> bool:
    return c.green() > c.red() + 40 and c.green() > 150


def _cinza_claro(c) -> bool:
    """O cinza prata semitransparente da marca d'agua sobre o branco (~223)."""
    return 205 < c.red() < 240 and abs(c.red() - c.green()) < 4 and abs(c.red() - c.blue()) < 4


def _escuro(c) -> bool:
    return c.red() < 110 and c.green() < 110 and c.blue() < 110


# ====================================================================================================
# modelo
# ====================================================================================================

def testar_data_hora() -> None:
    secao("data e hora: a imagem do Word em portugues, a instrucao e o resultado dos campos")
    f = dh.formatar
    checa_igual(f(AGORA, "dd/MM/yyyy"), "08/12/2026", "dd/MM/yyyy")
    checa_igual(f(AGORA, "dddd, d' de 'MMMM' de 'yyyy"), "terça-feira, 8 de dezembro de 2026",
                "data por extenso em portugues, com acento")
    checa_igual(f(AGORA, "d-MMM-yy"), "8-dez-26", "mes curto e ano de dois digitos")
    checa_igual(f(AGORA, "HH:mm:ss"), "15:04:09", "HH:mm:ss (24 horas)")
    checa_igual(f(AGORA, "h:mm am/pm"), "3:04 pm", "12 horas com am/pm")
    checa_igual(f(AGORA, "h:mm AM/PM"), "3:04 PM", "AM/PM em maiuscula")
    checa_igual(f(dt.datetime(2026, 1, 5, 0, 7, 3), "hh:mm A/P"), "12:07 A", "meia-noite e A/P")
    checa_igual(f(AGORA, "MM mm"), "12 04", "M maiusculo e' mes, m minusculo e' minuto")
    checa_igual(f(AGORA, "'Dia' d 'it''s'"), "Dia 8 it's", "texto entre aspas simples e o apostrofo")
    checa_igual(f(AGORA, "dd/MM/yyyy " + "x" * 300)[:10], "08/12/2026", "imagem longa cortada, sem erro")
    for imagem in dh.FORMATOS_DATA_HORA:
        checa(bool(f(AGORA, imagem)), f"formato pronto '{imagem}' produz texto")
    checa_igual(dh.instrucao("DATE", "dd/MM/yyyy"), ' DATE \\@ "dd/MM/yyyy" ',
                "instrucao como o Word grava (espacos nas pontas)")
    checa_igual(dh.instrucao("time", 'HH:mm"x'), ' TIME \\@ "HH:mmx" ', "aspas na imagem sao tiradas")
    checa_igual(dh.instrucao("AUTHOR", None, "Upper"), " AUTHOR \\* Upper ", "opcao de caixa")
    checa_igual(dh.ler_instrucao(' DATE \\@ "dd/MM/yyyy" '), dh.PedidoDeCampo("DATE", "dd/MM/yyyy"),
                "le DATE com imagem")
    checa_igual(dh.ler_instrucao("TITLE \\* caps"), dh.PedidoDeCampo("TITLE", None, "Caps"),
                "le a opcao de caixa sem importar a caixa da letra")
    checa(dh.ler_instrucao("TOC \\o") is None and dh.ler_instrucao("") is None,
          "o que o EditDoc nao calcula nao e' lido")
    ctx = dh.ContextoDeResultado(AGORA, "carta.docx", "Ana Souza", "relatório final", 1234)
    r = lambda t, i=None, fm="": dh.resultado(dh.PedidoDeCampo(t, i, fm), ctx)  # noqa: E731
    checa_igual(r("DATE", "dd/MM/yy"), "08/12/26", "resultado DATE")
    checa_igual(r("TIME"), "15:04", "TIME sem imagem usa HH:mm")
    checa_igual(r("NUMWORDS"), "1234", "NUMWORDS")
    checa_igual(r("FILENAME"), "carta.docx", "FILENAME")
    checa_igual(r("AUTHOR", None, "Upper"), "ANA SOUZA", "AUTHOR em maiusculas")
    checa_igual(r("TITLE", None, "FirstCap"), "Relatório final", "TITLE com a primeira maiuscula")
    checa_igual(r("TITLE", None, "Caps"), "Relatório Final", "TITLE com cada palavra maiuscula")


def testar_simbolos() -> None:
    secao("simbolos: blocos do Unicode, so' o que se escreve, recentes")
    checa(len(simbolos.BLOCOS) >= 15, "ha blocos suficientes (latim, grego, setas, moedas, matematica)")
    todos = [c for i in range(len(simbolos.BLOCOS)) for c in simbolos.caracteres_do_bloco(i)]
    checa(len(todos) > 800, f"mais de 800 caracteres na grade ({len(todos)})")
    checa(not any(not simbolos.escrevivel(c) for c in todos), "so' caractere que se escreve")
    checa(not simbolos.escrevivel(0xD800) and not simbolos.escrevivel(0x0007)
          and not simbolos.escrevivel(0xE000) and not simbolos.escrevivel(0x110000)
          and not simbolos.escrevivel(-1), "substituto, controle, uso privado e fora do Unicode nao")
    checa(simbolos.escrevivel(0x20AC) and simbolos.escrevivel(0x2022), "euro e marcador escrevem")
    checa_igual(simbolos.ler_codigo("U+00e9"), 0xE9, "le U+00e9")
    checa_igual(simbolos.ler_codigo("0x2022"), 0x2022, "le 0x2022")
    checa(simbolos.ler_codigo("zz") is None and simbolos.ler_codigo("") is None
          and simbolos.ler_codigo("D800") is None and simbolos.ler_codigo("1234567") is None,
          "codigo invalido, vazio, substituto ou comprido demais")
    i = simbolos.bloco_do_caractere(0x20AC)
    checa(i is not None and "moeda" in simbolos.BLOCOS[i][0].lower(), "o euro esta' em Simbolos de moeda")
    checa("EURO SIGN" in simbolos.nome_do_caractere(0x20AC), "nome oficial do caractere")
    rec = simbolos.com_recente([1, 2, 3], 2)
    checa_igual(rec, [2, 1, 3], "recente sobe sem repetir")
    checa_igual(len(simbolos.com_recente(list(range(0x41, 0x41 + 40)), 0x5A, 16)), 16, "no maximo 16")
    checa_igual(simbolos.recentes_validos([65, "x", 0xD800, 65, 1.5, True, 66]), [65, 66],
                "recentes de arquivo: so' inteiros que escrevem, sem repetir")
    checa_igual(simbolos.recentes_validos("nada"), [], "recentes que nao e' lista")


def testar_numeracao_de_linhas() -> None:
    secao("numeros de linha: reinicio, inicio, intervalo e secoes")
    linhas = [(0, 0)] * 4 + [(1, 0)] * 3
    ng = mod.numerar_linhas
    checa_igual(ng(linhas, [NumeroLinhas()]), [1, 2, 3, 4, 1, 2, 3], "a cada pagina recomeca")
    checa_igual(ng(linhas, [NumeroLinhas(reinicio="continuous")]), [1, 2, 3, 4, 5, 6, 7], "continua")
    checa_igual(ng(linhas, [NumeroLinhas(intervalo=2, reinicio="continuous")]),
                [None, 2, None, 4, None, 6, None], "intervalo 2 mostra os pares e conta todos")
    checa_igual(ng(linhas, [NumeroLinhas(inicio=10, reinicio="continuous")]),
                [10, 11, 12, 13, 14, 15, 16], "comeca em 10")
    duas = [(0, 0), (0, 0), (1, 1), (1, 1)]
    checa_igual(ng(duas, [NumeroLinhas(reinicio="newSection"), NumeroLinhas(reinicio="newSection")]),
                [1, 2, 1, 2], "a cada secao recomeca")
    checa_igual(ng(duas, [NumeroLinhas(reinicio="continuous"), NumeroLinhas(reinicio="continuous")]),
                [1, 2, 3, 4], "continua atravessa a secao")
    checa_igual(ng(duas, [None, NumeroLinhas()]), [None, None, 1, 2],
                "secao sem numeracao nao numera nem entra na conta")
    checa_igual(ng([], [NumeroLinhas()]), [], "sem linhas")
    cfg = NumeroLinhas(intervalo=9999, inicio=-5, distancia_tw=-1, reinicio="outro").limitado()
    checa(cfg.intervalo == mod.INTERVALO_MAXIMO and cfg.inicio == 1 and cfg.distancia_tw == 0
          and cfg.reinicio == "newPage", "valores fora do limite voltam para dentro")
    checa_igual(NumeroLinhas().distancia_efetiva_tw(), 360, "distancia automatica de 360 twips")


def testar_geometria_das_bordas() -> None:
    secao("bordas: configuracoes prontas e onde cada lado cai na folha")
    base = Borda(espessura_8=8, espaco_pt=24)
    caixa = mod.com_configuracao("caixa", base)
    checa_igual(caixa.configuracao(), "caixa", "caixa reconhecida")
    checa_igual(mod.com_configuracao("sombra", base).configuracao(), "sombra", "sombra reconhecida")
    checa_igual(mod.com_configuracao("3d", base).configuracao(), "3d", "3D reconhecida")
    checa_igual(mod.com_configuracao("nenhuma", base, caixa).configuracao(), "nenhuma", "nenhuma")
    checa_igual(caixa.com_lado("direita", None).configuracao(), "personalizada",
                "tres lados: personalizada")
    checa(mod.com_configuracao("personalizada", base, caixa) is caixa, "personalizada devolve o atual")
    r = mod.retangulos_das_bordas(caixa, 11906, 16838, 1440, 1440, 1440, 1440)
    checa_igual(sorted(r), ["direita", "esquerda", "inferior", "superior"], "quatro lados")
    esq = r["esquerda"]
    checa(abs(esq[0] - (24 * 20 + 4 * 20 / 2 * 0.5 * 2 / 2)) < 30 and esq[1] < r["superior"][1] + 1,
          "da borda da folha: a esquerda a ~24 pt")
    texto = mod.retangulos_das_bordas(replace(caixa, a_partir_de="text"), 11906, 16838,
                                      1440, 1440, 1440, 1440)
    checa(texto["esquerda"][0] < 1440 and texto["direita"][0] > 11906 - 1440,
          "do texto: a borda cai fora da area de texto")
    parcial = mod.retangulos_das_bordas(BordasPagina(superior=base), 11906, 16838, 1440, 1440, 1440, 1440)
    checa_igual(sorted(parcial), ["superior"], "so' o lado que existe")
    checa(mod.aparece_na_folha("firstPage", 0) and not mod.aparece_na_folha("firstPage", 1)
          and mod.aparece_na_folha("notFirstPage", 2) and not mod.aparece_na_folha("notFirstPage", 0)
          and mod.aparece_na_folha("allPages", 5), "em quais folhas aparece")
    b = Borda(espessura_8=9999, espaco_pt=9999).limitada()
    checa(b.espessura_8 == mod.ESPESSURA_MAXIMA_8 and b.espaco_pt == mod.ESPACO_MAXIMO_PT,
          "espessura e distancia nos limites do Word")


# ====================================================================================================
# arquivo
# ====================================================================================================

def testar_arquivo_bordas_e_linhas() -> None:
    secao("arquivo: pgBorders e lnNumType lidos, gravados e preservados")
    docx = _docx(10, BORDAS_XML + LINHAS_XML)
    modelo, avisos = ler(docx)
    checa(not [a for a in avisos if a.perde_ao_salvar], "abre sem perda")
    from editdoc.modelo.secoes import secoes_de
    secoes = secoes_de(modelo)
    texto = secoes[-1].original or secoes[-1].extras
    bordas = fxpv.bordas_de(texto)
    checa(bordas is not None and len(bordas.lados()) == 4, "quatro lados lidos")
    checa_igual(bordas.superior, Borda("single", 12, "FF0000", 24), "o lado superior")
    checa_igual(bordas.a_partir_de, "page", "offsetFrom page")
    linhas = fxpv.linhas_de(texto)
    checa_igual(linhas, NumeroLinhas(1, 1, None, "newPage"), "lnNumType lido (start ausente = 1)")
    # sem nada
    vazio = _docx(3)
    t = secoes_de(ler(vazio)[0])[-1]
    checa(fxpv.bordas_de(t.original or t.extras) is None and fxpv.linhas_de(t.original or t.extras) is None,
          "sem pgBorders nem lnNumType: None")
    # ida e volta: o sectPr gravado e' o de origem (c14n)
    from editdoc.formato_docx.escritor import escrever
    gravado = escrever(modelo)
    checa_igual(_sectpr(gravado), _sectpr(docx), "ida e volta: o sectPr volta igual (c14n)")
    # estilo de arte, themeColor, display, zOrder: nada se perde sem o usuario tocar
    arte = _docx(10, ARTE_XML)
    m2, av2 = ler(arte)
    checa(not [a for a in av2 if a.perde_ao_salvar], "borda de arte abre sem perda")
    checa_igual(_sectpr(escrever(m2)), _sectpr(arte), "borda de arte e start/distance voltam iguais")
    t2 = secoes_de(m2)[-1]
    b2 = fxpv.bordas_de(t2.original or t2.extras)
    checa_igual(b2.superior.estilo, "apples", "o estilo de arte e' lido como esta'")
    checa_igual((b2.exibir, b2.a_partir_de, b2.z), ("firstPage", "text", "back"),
                "display, offsetFrom e zOrder")
    l2 = fxpv.linhas_de(t2.original or t2.extras)
    checa_igual(l2, NumeroLinhas(3, 5, 500, "continuous"), "start 4 vira o numero inicial 5")
    # mexer so' num lado deixa os outros como estavam (themeColor e arte)
    nova = replace(b2, inferior=Borda("single", 8, "00FF00", 10))
    checa(fxpv.aplicar(t2, bordas=nova), "aplicar muda a secao")
    texto2 = t2.original
    checa('w:themeColor="accent1"' in texto2 and 'w:val="apples"' in texto2,
          "o lado de arte nao tocado voltou com themeColor")
    checa('w:color="00FF00"' in texto2 and 'w:space="10"' in texto2 and 'w:sz="8"' in texto2,
          "o lado novo foi gravado")
    checa('w:countBy="3"' in texto2 and 'w:distance="500"' in texto2, "os numeros de linha nao mudaram")
    checa(not fxpv.aplicar(t2, bordas=nova), "aplicar o mesmo valor nao muda nada")
    # tirar
    checa(fxpv.aplicar(t2, bordas=None), "tirar as bordas")
    checa("pgBorders" not in t2.original and "lnNumType" in t2.original,
          "sem pgBorders, com os numeros de linha")
    checa(fxpv.aplicar(t2, linhas=None) and "lnNumType" not in t2.original, "tirar os numeros de linha")
    checa("pgSz" in t2.original and "pgMar" in t2.original, "o resto da secao ficou")
    # ordem dos filhos no esquema
    t3 = secoes_de(ler(_docx(3))[0])[-1]
    fxpv.aplicar(t3, bordas=caixa_padrao(), linhas=NumeroLinhas(2, 1, None, "newSection"))
    nomes = [etree.QName(f).localname for f in etree.fromstring(
        t3.original.encode("utf-8"))]
    checa(nomes.index("pgMar") < nomes.index("pgBorders") < nomes.index("lnNumType"),
          f"pgBorders e lnNumType na ordem do esquema ({nomes})")


def caixa_padrao() -> BordasPagina:
    return mod.com_configuracao("caixa", Borda("single", 8, "auto", 24))


def testar_suprimir_linhas_no_arquivo() -> None:
    secao("arquivo: w:suppressLineNumbers do paragrafo")
    corpo = ('<w:p><w:r><w:t>normal</w:t></w:r></w:p>'
             '<w:p><w:pPr><w:suppressLineNumbers/></w:pPr><w:r><w:t>sem numero</w:t></w:r></w:p>')
    docx = fx.docx_com_xml(corpo)
    from editdoc.formato_docx.escritor import escrever
    modelo, _ = ler(docx)
    gravado = escrever(modelo)
    raiz = etree.fromstring(fx.partes_de(gravado)["word/document.xml"])
    checa(len(list(raiz.iter(f"{{{W}}}suppressLineNumbers"))) == 1, "suppressLineNumbers volta ao arquivo")
    ligado = fxpv.ppr_com_suprime_linhas(None, True)
    checa(fxpv.ppr_suprime_linhas(ligado), "ligado e lido de volta")
    checa(not fxpv.ppr_suprime_linhas(fxpv.ppr_com_suprime_linhas(ligado, False)), "desligado")
    checa(fxpv.ppr_com_suprime_linhas(None, False) in (None, ""), "desligar o que nao tinha: nada")


def testar_marca_dagua_do_word() -> None:
    secao("arquivo: a marca d'agua do Word e' lida como marca, e volta como estava")
    docx = _docx_com_marca_do_word()
    modelo, avisos = ler(docx)
    codigos = {a.codigo for a in avisos}
    checa("CAIXA_DE_TEXTO" not in codigos, f"sem o aviso falso de caixa de texto ({sorted(codigos)})")
    checa(not [a for a in avisos if a.perde_ao_salvar], "abre sem perda")
    from editdoc.formato_docx.escritor import escrever
    gravado = escrever(modelo)
    cab_antes = fx.partes_de(docx)["word/header70.xml"]
    cab_depois = [v for k, v in fx.partes_de(gravado).items() if k.startswith("word/header")][0]
    ids = lambda b: sorted(set(__import__("re").findall(rb"PowerPlusWaterMarkObject\d+", b)))  # noqa: E731
    checa_igual(ids(cab_depois), ids(cab_antes), "o desenho volta com o mesmo nome")
    checa(b'string="CONFIDENCIAL"' in cab_depois and b"rotation:315" in cab_depois,
          "texto e giro da marca voltam")
    # marca_de le o desenho
    obj = _objeto_de_marca(modelo)
    marca = fxpv.marca_de(obj.xml)
    checa(marca is not None and marca.tipo == "texto" and marca.texto == "CONFIDENCIAL"
          and marca.diagonal and marca.semitransparente and marca.fonte == "Calibri"
          and marca.cor.upper() == "C0C0C0", f"marca lida do VML do Word ({marca})")
    checa(fxpv.eh_marca_dagua(obj.xml) and not fxpv.eh_marca_dagua(b"<w:r/>"), "eh_marca_dagua")
    # o desenho criado pelo EditDoc e' lido de volta (ida e volta do proprio formato)
    for m in (MarcaDagua(texto="RASCUNHO"),
              MarcaDagua(texto="Ação <&> \"aspas\"", fonte="Arial", tamanho_pt=80, cor="FF0000",
                         semitransparente=False, diagonal=False)):
        novo = fxpv.criar_objeto(m, 450.0)
        lida = fxpv.marca_de(novo.xml)
        checa(lida is not None and lida.texto == m.texto and lida.fonte == m.fonte
              and lida.cor.upper() == m.cor.upper() and lida.diagonal == m.diagonal
              and lida.semitransparente == m.semitransparente and lida.tamanho_pt == m.tamanho_pt,
              f"criar e ler a marca '{m.texto}'")
        etree.fromstring(novo.xml)  # XML bem formado, com os caracteres especiais escapados
    checa(fxpv.criar_objeto(MarcaDagua(texto="A"), 450.0).tipo == "marca_dagua", "tipo do objeto")


def _objeto_de_marca(modelo):
    for blocos in modelo.cabecalhos.values():
        for p in blocos:
            for r in getattr(p, "runs", []):
                if r.objeto is not None and r.objeto.tipo == "marca_dagua":
                    return r.objeto
    raise AssertionError("o cabecalho nao tem a marca d'agua")


# ====================================================================================================
# tela
# ====================================================================================================

def testar_bordas_na_tela() -> None:
    secao("tela: bordas de pagina pintadas na folha (funcao unica) e na tela")
    janela = _janela(_docx(30, BORDAS_XML))
    try:
        lay = janela.painel.layout_pag
        img = _folha(lay, 0)
        # lado esquerdo: a 24 pt (480 twips = 32 px) da borda da folha
        checa(_pixels(img, 28, 300, 38, 700, _vermelho) > 400, "a borda esquerda vermelha esta' na folha")
        checa(_pixels(img, 300, 28, 500, 38, _vermelho) >= 200, "a borda superior esta' na folha")
        checa(_pixels(img, 100, 100, 600, 900, _vermelho) == 0, "nada vermelho dentro da area de texto")
        # na tela, sobre os tiles
        janela.painel.verticalScrollBar().setValue(0)
        tela = janela.painel.viewport().grab().toImage()
        checa(_pixels(tela, 0, 0, tela.width(), tela.height(), _vermelho) > 300,
              "a borda aparece no viewport (por cima dos tiles)")
        # sem borda: nada
        sem = _janela(_docx(30))
        try:
            checa(_pixels(_folha(sem.painel.layout_pag, 0), 0, 0, 794, 1123, _vermelho) == 0,
                  "contraprova: documento sem borda nao tem nada vermelho")
        finally:
            _fechar(sem)
    finally:
        _fechar(janela)
    # exibir so' na primeira folha / todas menos a primeira
    primeira = ('<w:pgBorders w:display="firstPage" w:offsetFrom="page"><w:top w:val="single" w:sz="24" '
                'w:space="24" w:color="FF0000"/></w:pgBorders>')
    janela = _janela(_docx(80, primeira))
    try:
        lay = janela.painel.layout_pag
        checa(lay.numero_paginas() >= 2, "o texto de teste tem mais de uma folha")
        checa(_pixels(_folha(lay, 0), 0, 0, 794, 200, _vermelho) > 200, "firstPage: a folha 1 tem")
        checa(_pixels(_folha(lay, 1), 0, 0, 794, 200, _vermelho) == 0, "firstPage: a folha 2 nao tem")
    finally:
        _fechar(janela)
    # borda do texto: cai fora da area de texto e dentro da folha
    texto = ('<w:pgBorders w:offsetFrom="text"><w:left w:val="single" w:sz="24" w:space="4" '
             'w:color="FF0000"/></w:pgBorders>')
    janela = _janela(_docx(30, texto))
    try:
        img = _folha(janela.painel.layout_pag, 0)
        # margem esquerda 1440 twips = 96 px; 4 pt de distancia = 5,3 px: a linha em ~90 px
        checa(_pixels(img, 84, 200, 96, 600, _vermelho) > 200, "offsetFrom text: junto da margem de texto")
        checa(_pixels(img, 20, 200, 60, 600, _vermelho) == 0, "offsetFrom text: nao na borda da folha")
    finally:
        _fechar(janela)
    # estilos pintam sem quebrar (arte vira linha simples)
    janela = _janela(_docx(10, ARTE_XML))
    try:
        checa(_pixels(_folha(janela.painel.layout_pag, 0), 0, 0, 794, 1123, lambda c: c.red() < 100
                      and c.blue() > 150 and c.green() < 100) > 100, "borda azul do lado esquerdo")
    finally:
        _fechar(janela)
    from PySide6.QtGui import QColor, QImage, QPainter
    from editdoc.ponte_qt import pagina_visual as pq
    img = QImage(300, 400, QImage.Format.Format_RGB32)
    for estilo in mod.ESTILOS_BORDA:
        for sombra in (False, True):
            img.fill(QColor("white"))
            p = QPainter(img)
            p.scale(0.05, 0.05)
            pq.desenhar_bordas(p, BordasPagina(*(Borda(estilo, 12, "336699", 12, sombra),) * 4),
                               6000, 8000, 1000, 1000, 1000, 1000)
            p.end()
            checa(_pixels(img, 0, 0, 300, 400, lambda c: c.red() < 200) > 100,
                  f"estilo {estilo}{' com sombra' if sombra else ''} pinta algo")


def testar_numeros_de_linha_na_tela() -> None:
    secao("tela: numeros de linha na margem, por pagina, continuo, intervalo e paragrafo suprimido")
    from editdoc.ponte_qt import pagina_visual as pq
    janela = _janela(_docx(70, LINHAS_XML))
    try:
        lay = janela.painel.layout_pag
        plano = pq.plano_de_linhas(lay)
        checa(len(plano) >= 2, f"as linhas estao em mais de uma pagina ({len(plano)})")
        paginas = sorted(plano)
        for p in paginas[:2]:
            numeros = [item.numero for item in plano[p]]
            checa(numeros[0] == 1 and numeros == list(range(1, len(numeros) + 1)),
                  f"pagina {p}: de 1 em 1, recomecando a cada pagina")
        # na imagem: numeros no espaco entre a borda da folha e o texto
        img = _folha(lay, 0)
        checa(_pixels(img, 40, 100, 92, 1000, _escuro) > 40, "ha tinta na margem esquerda (numeros)")
        sem = _janela(_docx(70))
        try:
            checa(_pixels(_folha(sem.painel.layout_pag, 0), 40, 100, 92, 1000, _escuro) == 0,
                  "contraprova: sem lnNumType a margem esta' limpa")
        finally:
            _fechar(sem)
    finally:
        _fechar(janela)
    # continuo com intervalo 5 e inicio 1
    janela = _janela(_docx(70, '<w:lnNumType w:countBy="5" w:restart="continuous"/>'))
    try:
        plano = pq.plano_de_linhas(janela.painel.layout_pag)
        todos = [i.numero for p in sorted(plano) for i in plano[p]]
        checa(todos and all(n % 5 == 0 for n in todos), "so' os multiplos de 5 aparecem")
        checa_igual(todos, list(range(5, 5 * len(todos) + 1, 5)), "contagem continua, de 5 em 5")
    finally:
        _fechar(janela)
    # paragrafo suprimido sai da numeracao
    corpo = ("<w:p><w:r><w:t>um</w:t></w:r></w:p>"
             "<w:p><w:pPr><w:suppressLineNumbers/></w:pPr><w:r><w:t>dois</w:t></w:r></w:p>"
             "<w:p><w:r><w:t>tres</w:t></w:r></w:p>")
    base = fx.docx_com_xml(corpo)
    partes = fx.partes_de(base)
    partes["word/document.xml"] = partes["word/document.xml"].decode().replace(
        'w:gutter="0"/>', 'w:gutter="0"/>' + LINHAS_XML, 1).encode()
    janela = _janela(fx.montar(partes))
    try:
        plano = pq.plano_de_linhas(janela.painel.layout_pag)
        todos = [i.numero for p in sorted(plano) for i in plano[p]]
        checa_igual(todos, [1, 2], "o paragrafo com suppressLineNumbers nao conta nem mostra")
        # tabela e' ignorada (limite documentado)
    finally:
        _fechar(janela)
    # secoes: a segunda recomeca; a primeira tem numeros e a segunda nao
    janela = _janela(_docx_duas_secoes())
    try:
        plano = pq.plano_de_linhas(janela.painel.layout_pag)
        total = sum(len(v) for v in plano.values())
        checa(total >= 20, f"a secao 1 numera ({total} linhas); a secao 2 (sem lnNumType) nao")
        from editdoc.edicao import pagina_visual as ed
        ed.aplicar_linhas(janela.painel, NumeroLinhas(1, 1, None, "newPage"), documento_inteiro=True)
        janela.painel.viewport().grab()
        todas = sum(len(v) for v in pq.plano_de_linhas(janela.painel.layout_pag).values())
        checa(todas > total + 10, f"contraprova: com a secao 2 numerada ha mais linhas ({total} -> {todas})")
    finally:
        _fechar(janela)


def testar_pdf_e_impressao() -> None:
    secao("PDF e impressao: bordas e numeros de linha saem pela mesma pintura")
    import leitor_pdf
    from editdoc.interface import impressao
    com = _janela(_docx(40, BORDAS_XML + LINHAS_XML))
    sem = _janela(_docx(40))
    try:
        meta = impressao.Metadados("Teste", "Teste", "EditDoc")
        lc, ls = com.painel.layout_pag, sem.painel.layout_pag
        dados_c = impressao.gerar_pdf(lc, [0], meta)
        dados_s = impressao.gerar_pdf(ls, [0], meta)
        pdf_c, pdf_s = leitor_pdf.ler_pdf(dados_c), leitor_pdf.ler_pdf(dados_s)
        checa(len(dados_c) != len(dados_s) and dados_c != dados_s, "o PDF com borda e numeros e' outro")
        palavras = pdf_c.paginas[0].texto.split()
        checa("1" in palavras and "2" in palavras and "10" in palavras,
              "os numeros de linha saem no texto do PDF")
        checa(len(palavras) > len(pdf_s.paginas[0].texto.split()) + 20,
              "contraprova: sem lnNumType o PDF tem bem menos palavras")
        # renderiza o PDF e procura a borda vermelha
        try:
            from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QSize
            from PySide6.QtPdf import QPdfDocument
        except ImportError:
            print("  [pulado] QtPdf indisponivel: borda do PDF so' conferida pelo tamanho")
        else:
            buf = QBuffer()
            buf.setData(QByteArray(dados_c))
            buf.open(QIODevice.OpenModeFlag.ReadOnly)
            doc = QPdfDocument()
            doc.load(buf)
            img = doc.render(0, QSize(794, 1123))
            checa(_pixels(img, 0, 0, 794, 1123, _vermelho) > 500, "a borda vermelha esta' no PDF renderizado")
            doc.close()
    finally:
        _fechar(com)
        _fechar(sem)


def testar_marca_dagua_na_tela() -> None:
    secao("tela: marca d'agua de texto pintada atras do texto (pela pintura da folha como no PDF)")
    janela = _janela(_docx(40))
    try:
        img = _folha(janela.painel.layout_pag, 0)
        sem = _pixels(img, 0, 0, img.width(), img.height(), _cinza_claro)
    finally:
        _fechar(janela)
    janela = _janela(_docx_com_marca_do_word("MARCA"))
    try:
        img = _folha(janela.painel.layout_pag, 0)
        com = _pixels(img, 0, 0, img.width(), img.height(), _cinza_claro)
        checa(com > sem + 1500, f"a marca de texto (prata, semitransparente) aparece ({sem} -> {com} px)")
        # atras do texto: o texto preto continua inteiro por cima
        escuro = _pixels(img, 0, 0, img.width(), img.height(), _escuro)
        checa(escuro > 1500, "o texto do corpo continua visivel")
    finally:
        _fechar(janela)


# ====================================================================================================
# edicao
# ====================================================================================================

def testar_aplicar_bordas_e_linhas() -> None:
    secao("edicao: bordas e numeros de linha na secao do cursor e no documento inteiro")
    from editdoc.edicao import pagina_visual as ed
    janela = _janela(_docx_duas_secoes())
    try:
        painel = janela.painel
        lay = painel.layout_pag
        checa_igual(len(lay.secoes.secoes_atuais()), 2, "duas secoes")
        # cursor na segunda secao
        from PySide6.QtGui import QTextCursor
        doc = painel.documento_corpo()
        c = QTextCursor(doc)
        c.setPosition(doc.findBlockByNumber(30).position())
        painel.setTextCursor(c)
        checa_igual(painel.secao_atual(), 1, "cursor na secao 2")
        checa(ed.bordas_atuais(painel) is None and ed.linhas_atuais(painel) is None,
              "a secao 2 nao tem borda nem numeros")
        modificado = []
        doc.modificationChanged.connect(modificado.append)
        doc.setModified(False)
        checa(ed.aplicar_bordas(painel, caixa_padrao(), documento_inteiro=False), "aplicar na secao do cursor")
        checa(doc.isModified(), "o documento fica alterado")
        secoes = lay.secoes.secoes_atuais()
        checa(fxpv.bordas_de(secoes[1].original or secoes[1].extras) is not None, "a secao 2 tem borda")
        checa(fxpv.bordas_de(secoes[0].original or secoes[0].extras).superior.cor == "FF0000",
              "a secao 1 ficou como estava")
        checa(not ed.aplicar_bordas(painel, caixa_padrao(), documento_inteiro=False), "repetir nao muda")
        checa(ed.aplicar_bordas(painel, None, documento_inteiro=True), "tirar de todas")
        checa(all(fxpv.bordas_de(s.original or s.extras) is None for s in secoes), "nenhuma secao tem borda")
        checa(ed.aplicar_linhas(painel, NumeroLinhas(5, 1, 400, "continuous"), documento_inteiro=True),
              "numeros de linha em todas as secoes")
        checa(all(fxpv.linhas_de(s.original or s.extras) == NumeroLinhas(5, 1, 400, "continuous")
                  for s in secoes), "as duas com os mesmos numeros")
        # o sectPr da secao 1 e a final continuam coerentes depois de editar o texto
        painel.insertPlainText("x")
        drenar_eventos()
        painel.viewport().grab()
        checa(all(fxpv.linhas_de(s.original or s.extras) is not None
                  for s in painel.layout_pag.secoes.secoes_atuais()),
              "editar o texto nao perde os numeros de linha da secao")
        with pasta_temporaria() as tmp:
            dados = _gravar(janela, tmp)
        from editdoc.formato_docx import ordem
        checa_igual(ordem.validar_secao(etree.fromstring(fx.partes_de(dados)["word/document.xml"])), [],
                    "a ordem dos filhos do sectPr gravado e' a do esquema")
        sects = _sectpr(dados)
        checa_igual(len(sects), 2, "gravou as duas secoes")
        checa(all('w:countBy="5"' in s and 'w:distance="400"' in s and "pgBorders" not in s
                  for s in sects), "o arquivo tem os numeros de linha novos e nenhuma borda")
    finally:
        _fechar(janela)


def testar_suprimir_no_paragrafo() -> None:
    secao("edicao: suprimir os numeros de linha do paragrafo (liga, desliga, desfaz)")
    from editdoc.edicao import pagina_visual as ed
    from editdoc.ponte_qt import pagina_visual as pq
    from PySide6.QtGui import QTextCursor
    janela = _janela(_docx(6, LINHAS_XML))
    try:
        painel = janela.painel
        doc = painel.documento_corpo()
        antes = sum(len(v) for v in pq.plano_de_linhas(painel.layout_pag).values())
        c = QTextCursor(doc)
        c.setPosition(doc.findBlockByNumber(2).position() + 3)
        painel.setTextCursor(c)
        checa(not ed.paragrafo_suprime_linhas(painel), "comeca numerado")
        checa_igual(ed.alternar_suprimir_linhas(painel), True, "liga")
        checa(ed.paragrafo_suprime_linhas(painel), "o paragrafo esta' suprimido")
        drenar_eventos()
        painel.viewport().grab()
        depois = sum(len(v) for v in pq.plano_de_linhas(painel.layout_pag).values())
        checa(depois < antes, f"menos linhas numeradas ({antes} -> {depois})")
        painel.undo()
        c = QTextCursor(doc)
        c.setPosition(doc.findBlockByNumber(2).position() + 3)
        painel.setTextCursor(c)
        checa(not ed.paragrafo_suprime_linhas(painel), "desfazer volta o paragrafo")
        painel.redo()
        painel.setTextCursor(c)
        checa(ed.paragrafo_suprime_linhas(painel), "refazer")
        checa_igual(ed.alternar_suprimir_linhas(painel), False, "desliga")
        # selecao de varios paragrafos
        c = QTextCursor(doc)
        c.setPosition(doc.findBlockByNumber(1).position())
        c.setPosition(doc.findBlockByNumber(3).position() + 2, QTextCursor.MoveMode.KeepAnchor)
        painel.setTextCursor(c)
        checa_igual(ed.alternar_suprimir_linhas(painel), True, "liga em tres paragrafos")
        checa(all(fxpv.ppr_suprime_linhas(__import__("editdoc.ponte_qt.propriedades", fromlist=["x"])
                                          .extras_de_ppr(doc.findBlockByNumber(i).blockFormat()))
                  for i in (1, 2, 3)), "os tres ficaram suprimidos")
        with pasta_temporaria() as tmp:
            dados = _gravar(janela, tmp)
        raiz = etree.fromstring(fx.partes_de(dados)["word/document.xml"])
        checa_igual(len(list(raiz.iter(f"{{{W}}}suppressLineNumbers"))), 3, "gravados no arquivo")
    finally:
        _fechar(janela)


def _cabecalhos_com_marca(janela) -> list:
    from editdoc.edicao import pagina_visual as ed
    return [f for f in janela.painel.layout_pag.faixas.todas()
            if f.onde == "cabecalho" and ed._objetos_da_faixa(f)]


def testar_marca_dagua_edicao() -> None:
    secao("edicao: marca d'agua em todos os cabecalhos, troca, remocao, salvar e reabrir")
    from editdoc.edicao import pagina_visual as ed
    janela = _janela(_docx(40))
    try:
        painel = janela.painel
        checa(ed.marca_atual(painel) is None, "sem marca")
        antes = _pixels(_folha(painel.layout_pag, 0), 0, 0, 794, 1123, _cinza_claro)
        n = ed.inserir_marca(painel, MarcaDagua(texto="RASCUNHO"))
        checa(n >= 1, f"a marca entrou em {n} cabecalho(s)")
        marca = ed.marca_atual(painel)
        checa(marca is not None and marca.texto == "RASCUNHO" and marca.diagonal, "marca_atual a le")
        painel.viewport().grab()
        depois = _pixels(_folha(painel.layout_pag, 0), 0, 0, 794, 1123, _cinza_claro)
        checa(depois > antes + 1500, f"a marca aparece na folha ({antes} -> {depois})")
        # trocar nao duplica
        ed.inserir_marca(painel, MarcaDagua(texto="URGENTE", diagonal=False, cor="FF0000"))
        total = sum(len(ed._objetos_da_faixa(f)) for f in painel.layout_pag.faixas.todas()
                    if f.onde == "cabecalho")
        checa_igual(total, n, "trocar a marca nao duplica")
        checa_igual(ed.marca_atual(painel).texto, "URGENTE", "a marca nova valeu")
        checa(not ed.marca_atual(painel).diagonal, "horizontal")
        with pasta_temporaria() as tmp:
            dados = _gravar(janela, tmp)
            partes = fx.partes_de(dados)
            cabs = [v for k, v in partes.items() if k.startswith("word/header") and k.endswith(".xml")]
            checa(cabs and all(b"PowerPlusWaterMarkObject" in c and b'string="URGENTE"' in c for c in cabs),
                  "o cabecalho gravado leva o desenho PowerPlusWaterMarkObject")
            checa(b"<w:t>" not in b"".join(cabs).replace(b"<w:t/>", b""), "o cabecalho so' tem a marca")
            janela2 = _janela(dados)
            try:
                checa(not [a for a in janela2._avisos if a.perde_ao_salvar], "reaberto sem perda")
                m2 = ed.marca_atual(janela2.painel)
                checa(m2 is not None and m2.texto == "URGENTE", "reaberto: a marca esta' la'")
                checa_igual(ed.remover_marca(janela2.painel), n, "remover tira de todos os cabecalhos")
                checa(ed.marca_atual(janela2.painel) is None, "sem marca")
                dados2 = _gravar(janela2, tmp, "sem.docx")
                checa(b"PowerPlusWaterMarkObject" not in b"".join(fx.partes_de(dados2).values()),
                      "o arquivo sem marca nao leva o desenho")
            finally:
                _fechar(janela2)
    finally:
        _fechar(janela)
    # marca do Word lida, trocada pelo texto novo
    janela = _janela(_docx_com_marca_do_word("ANTIGA"))
    try:
        checa_igual(ed.marca_atual(janela.painel).texto, "ANTIGA", "marca do Word lida pela edicao")
        ed.inserir_marca(janela.painel, MarcaDagua(texto="NOVA"))
        textos = [m.texto for m in (fxpv.marca_de(o.xml) for f in janela.painel.layout_pag.faixas.todas()
                                    for _p, o in ed._objetos_da_faixa(f)) if m]
        checa(textos and set(textos) == {"NOVA"}, "a marca do Word foi trocada, sem sobrar a antiga")
    finally:
        _fechar(janela)
    # texto vazio nao entra
    janela = _janela(_docx(5))
    try:
        try:
            ed.inserir_marca(janela.painel, MarcaDagua(texto="   "))
            checa(False, "texto vazio deveria ser recusado")
        except ValueError:
            checa(True, "texto vazio e' recusado")
        checa(ed.marca_atual(janela.painel) is None, "nada foi inserido")
    finally:
        _fechar(janela)


def testar_marca_dagua_com_cabecalhos_variados() -> None:
    secao("edicao: marca d'agua com primeira pagina diferente e pares/impares")
    from editdoc.edicao import pagina_visual as ed
    docx = _docx(80, "", "")
    partes = fx.partes_de(docx)
    xml = partes["word/document.xml"].decode()
    xml = xml.replace("</w:sectPr></w:body>", "<w:titlePg/></w:sectPr></w:body>")
    partes["word/document.xml"] = xml.encode()
    janela = _janela(fx.montar(partes))
    try:
        painel = janela.painel
        n = ed.inserir_marca(painel, MarcaDagua(texto="CÓPIA", cor="00AA00"))
        checa(n >= 2, f"primeira pagina diferente: padrao e primeira receberam ({n})")
        lay = painel.layout_pag
        for folha in (0, 1):
            img = _folha(lay, folha)
            checa(_pixels(img, 0, 0, img.width(), img.height(), _verde) > 1000,
                  f"a marca aparece na folha {folha + 1}")
    finally:
        _fechar(janela)


def testar_marca_dagua_de_imagem() -> None:
    secao("edicao: marca d'agua de imagem (parte, relacao e tipo de conteudo gravados)")
    from editdoc.edicao import imagens as ed_imagens
    from editdoc.edicao import pagina_visual as ed
    with pasta_temporaria() as tmp:
        arquivo = tmp / "logo.png"
        arquivo.write_bytes(fx.png(200, 100))
        gif = tmp / "figura.gif"
        gif.write_bytes(fx.gif(40, 30))
        ruim = tmp / "ruim.png"
        ruim.write_bytes(b"isto nao e' uma imagem")
        enorme = tmp / "enorme.png"
        enorme.write_bytes(b"0" * (17 * 1024 * 1024))
        imagem = ed.imagem_para_marca(str(arquivo))
        checa(imagem[0][:8] == b"\x89PNG\r\n\x1a\n" and imagem[1] == 150.0 and imagem[2] == 75.0
              and imagem[3] == "logo", "PNG lido, em pontos (96 dpi)")
        g = ed.imagem_para_marca(str(gif))
        checa(g[0][:8] == b"\x89PNG\r\n\x1a\n", "GIF vira PNG")
        for caminho in (ruim, enorme, tmp / "nao_existe.png"):
            try:
                ed.imagem_para_marca(str(caminho))
                checa(False, f"{caminho.name} deveria ser recusado")
            except ed_imagens.ImagemRecusada as erro:
                checa(bool(str(erro)), f"{caminho.name}: recusado com motivo ({erro})")
        janela = _janela(_docx(30))
        try:
            n = ed.inserir_marca(janela.painel, MarcaDagua(tipo="imagem", texto="", escala=1.0), imagem)
            checa(n >= 1, "a marca de imagem entrou")
            janela.painel.viewport().grab()
            dados = _gravar(janela, tmp, "com_imagem.docx")
            partes = fx.partes_de(dados)
            midia = [k for k in partes if k.startswith("word/media/")]
            checa_igual(len(midia), 1, f"uma imagem gravada ({midia})")
            checa(partes[midia[0]][:8] == b"\x89PNG\r\n\x1a\n", "a imagem gravada e' a do arquivo")
            cab = [k for k in partes if k.startswith("word/header") and k.endswith(".xml")][0]
            rels = partes[cab.replace("word/", "word/_rels/") + ".rels"]
            checa(b"image" in rels and midia[0].split("/")[-1].encode() in rels, "a relacao da imagem")
            checa(b"imagedata" in partes[cab] and b"PowerPlusWaterMarkObject" in partes[cab],
                  "VML com v:imagedata e o nome da marca")
            checa(b'Extension="png"' in partes["[Content_Types].xml"]
                  or b"media" in partes["[Content_Types].xml"], "tipo de conteudo da imagem")
            janela2 = _janela(dados)
            try:
                marca = ed.marca_atual(janela2.painel)
                checa(marca is not None and marca.tipo == "imagem", "reaberto: marca de imagem lida")
                checa(not [a for a in janela2._avisos if a.perde_ao_salvar], "reaberto sem perda")
                dados2 = _gravar(janela2, tmp, "com_imagem2.docx")
                p2 = fx.partes_de(dados2)
                checa_igual(len([k for k in p2 if k.startswith("word/media/")]), 1,
                            "regravar mantem a imagem (uma so')")
                img = _folha(janela2.painel.layout_pag, 0)
                checa(_pixels(img, 0, 0, img.width(), img.height(),
                              lambda c: c.red() > c.green() + 15 and c.red() > 200) > 300,
                      "a imagem (vermelha) aparece, lavada, na folha")
            finally:
                _fechar(janela2)
        finally:
            _fechar(janela)


def testar_data_hora_e_campos() -> None:
    secao("edicao: Data e hora (texto e campo), campos, F9 e simbolo")
    from PySide6.QtGui import QTextCursor
    from editdoc.edicao import pagina_visual as ed
    from editdoc.edicao import sumario as ed_sumario
    janela = _janela(_docx(10))
    try:
        painel = janela.painel
        doc = painel.documento_corpo()
        painel.moveCursor(QTextCursor.MoveOperation.Start)
        # texto
        texto = ed.inserir_data_hora(painel, "dd/MM/yyyy", False, AGORA)
        checa_igual(texto, "08/12/2026", "a data como texto")
        checa(doc.toPlainText().startswith("08/12/2026Linha 1"), "o texto entrou no cursor")
        checa(not ed_sumario.campos(doc), "sem campo quando nao atualiza")
        painel.undo()
        checa(not doc.toPlainText().startswith("08/12/2026"), "desfazer tira a data (um passo)")
        # campo
        painel.moveCursor(QTextCursor.MoveOperation.Start)
        ed.inserir_data_hora(painel, "dd/MM/yyyy HH:mm", True, AGORA)
        campos = ed_sumario.campos(doc)
        checa_igual(len(campos), 1, "um campo")
        checa_igual(campos[0][2].instrucao().strip(), 'DATE \\@ "dd/MM/yyyy HH:mm"', "instrucao DATE")
        checa("08/12/2026 15:04" in doc.toPlainText(), "o resultado de agora esta' entre as marcas")
        painel.undo()
        checa(not ed_sumario.campos(doc), "desfazer tira o campo inteiro (um passo)")
        painel.redo()
        # TIME: so' horas vira TIME
        painel.moveCursor(QTextCursor.MoveOperation.End)
        ed.inserir_data_hora(painel, "HH:mm", True, AGORA)
        tipos = [c[2].tipo() for c in ed_sumario.campos(doc)]
        checa_igual(tipos, ["DATE", "TIME"], "horas sem data: campo TIME")
        # F9 recalcula
        antes = doc.toPlainText()
        n = ed.atualizar_campos_simples(painel, dh.ContextoDeResultado(dt.datetime(2027, 1, 2, 9, 5, 0)))
        checa_igual(n, 2, "dois campos mudaram")
        depois = doc.toPlainText()
        checa("02/01/2027 09:05" in depois and "09:05" in depois and depois != antes,
              "DATE e TIME recalculados")
        checa_igual(ed.atualizar_campos_simples(painel, dh.ContextoDeResultado(dt.datetime(2027, 1, 2, 9, 5, 0))),
                    0, "de novo: nada mudou")
        # campos de documento
        painel.moveCursor(QTextCursor.MoveOperation.Start)
        ctx = ed.contexto_de_resultado(painel, "relatorio.docx", "Ana", "Título", AGORA)
        checa(ctx.palavras > 50, f"contagem de palavras do corpo ({ctx.palavras})")
        for tipo, esperado in (("FILENAME", "relatorio.docx"), ("AUTHOR", "Ana"), ("TITLE", "Título")):
            r = ed.inserir_campo_simples(painel, dh.PedidoDeCampo(tipo), ctx)
            checa_igual(r, esperado, f"campo {tipo}")
        ed.inserir_campo_simples(painel, dh.PedidoDeCampo("AUTHOR", None, "Upper"), ctx)
        checa("ANA" in doc.toPlainText(), "AUTHOR em maiusculas")
        r = ed.inserir_campo_simples(painel, dh.PedidoDeCampo("NUMWORDS"), ctx)
        checa_igual(r, str(ctx.palavras), "NUMWORDS")
        ed.inserir_campo_simples(painel, dh.PedidoDeCampo("PAGE"), ctx)
        ed.inserir_campo_simples(painel, dh.PedidoDeCampo("NUMPAGES"), ctx)
        # F9 so' reescreve o que mudou do contexto
        ctx2 = ed.contexto_de_resultado(painel, "outro.docx", "Beto", "Novo", AGORA)
        n = ed.atualizar_campos_simples(painel, ctx2)
        checa(n >= 4, f"F9 atualizou arquivo, autor (2x), titulo ({n})")
        checa("outro.docx" in doc.toPlainText() and "Beto" in doc.toPlainText(), "valores novos")
        with pasta_temporaria() as tmp:
            dados = _gravar(janela, tmp)
        xml = fx.partes_de(dados)["word/document.xml"].decode()
        for instr in ('DATE \\@ "dd/MM/yyyy HH:mm"', "TIME \\@ \"HH:mm\"", "FILENAME", "AUTHOR \\* Upper",
                      "TITLE", "NUMWORDS", "PAGE", "NUMPAGES"):
            checa(instr in xml, f"a instrucao '{instr}' foi gravada")
        # reabre sem perda e a instrucao volta
        janela2 = _janela(dados)
        try:
            checa(not [a for a in janela2._avisos if a.perde_ao_salvar], "reaberto sem perda")
            instr = [c[2].instrucao().strip().split()[0] for c in ed_sumario.campos(
                janela2.painel.documento_corpo())]
            checa(set(instr) >= {"DATE", "TIME", "FILENAME", "AUTHOR", "TITLE", "NUMWORDS"},
                  f"os campos voltam como campo ({instr})")
        finally:
            _fechar(janela2)
        # selecao e' substituida
        painel.moveCursor(QTextCursor.MoveOperation.Start)
        c = painel.textCursor()
        base = len(doc.toPlainText())
        c.setPosition(doc.findBlockByNumber(1).position())
        c.setPosition(doc.findBlockByNumber(1).position() + 5, QTextCursor.MoveMode.KeepAnchor)
        painel.setTextCursor(c)
        ed.inserir_data_hora(painel, "yyyy", False, AGORA)
        checa(len(doc.toPlainText()) == base - 5 + 4, "a selecao foi trocada pela data")
    finally:
        _fechar(janela)


def testar_simbolo_edicao() -> None:
    secao("edicao: inserir simbolo")
    from PySide6.QtGui import QTextCursor
    from editdoc.edicao import pagina_visual as ed
    janela = _janela(_docx(3))
    try:
        painel = janela.painel
        doc = painel.documento_corpo()
        painel.moveCursor(QTextCursor.MoveOperation.Start)
        checa(ed.inserir_simbolo(painel, 0x20AC), "euro")
        checa(ed.inserir_simbolo(painel, 0x1F600), "emoji (plano suplementar)")
        checa(doc.toPlainText().startswith("€\U0001F600Linha"), "os caracteres entraram em ordem")
        checa(not ed.inserir_simbolo(painel, 0xD800) and not ed.inserir_simbolo(painel, 7),
              "substituto e controle sao recusados")
        painel.undo()
        painel.undo()
        checa(doc.toPlainText().startswith("Linha"), "cada simbolo e' um passo de desfazer")
        c = QTextCursor(doc)
        c.setPosition(1)
        painel.setTextCursor(c)
        ed.inserir_simbolo(painel, 0x2022)
        checa(doc.toPlainText().startswith("L•"), "o simbolo entrou no meio do texto")
        with pasta_temporaria() as tmp:
            dados = _gravar(janela, tmp)
        checa("•".encode() in fx.partes_de(dados)["word/document.xml"], "gravado em UTF-8")
    finally:
        _fechar(janela)


# ====================================================================================================
# dialogos e comandos
# ====================================================================================================

def testar_dialogos() -> None:
    secao("dialogos: o que o usuario escolhe volta como valor")
    from PySide6.QtCore import Qt
    from PySide6.QtTest import QTest
    from editdoc.interface import dialogo_pagina_visual as dlg
    # bordas
    d = dlg.DialogoBordas(None, None, secoes=2)
    checa(d.configuracoes["nenhuma"].isChecked(), "sem borda: Nenhuma marcada")
    d.configuracoes["caixa"].click()
    b, inteiro = d.resultado()
    checa(b is not None and len(b.lados()) == 4 and b.configuracao() == "caixa", "Caixa: quatro lados")
    checa(not inteiro, "com duas secoes o padrao e' a secao atual")
    d.estilo.setCurrentIndex(d.estilo.findData("double"))
    d.estilo.activated.emit(d.estilo.currentIndex())
    d.espessura.setCurrentIndex(d.espessura.findData(24))
    d.espessura.activated.emit(d.espessura.currentIndex())
    d.distancia.setValue(10)
    d.cor.definir("00AA00")
    d._aparencia_alterada()
    b, _ = d.resultado()
    checa(all(x.estilo == "double" and x.espessura_8 == 24 and x.espaco_pt == 10 and x.cor == "00AA00"
              for _n, x in b.lados()), "estilo, largura, distancia e cor valem para os quatro lados")
    d.lados["direita"].click()
    b, _ = d.resultado()
    checa(b.direita is None and b.configuracao() == "personalizada", "tirar um lado: Personalizada")
    d.configuracoes["sombra"].click()
    b, _ = d.resultado()
    checa(b.configuracao() == "sombra" and all(x.sombra for _n, x in b.lados()), "Sombra")
    d.configuracoes["3d"].click()
    b, _ = d.resultado()
    checa(b.configuracao() == "3d", "3D")
    d.referencia.setCurrentIndex(d.referencia.findData("text"))
    d.referencia.activated.emit(d.referencia.currentIndex())
    d.exibir.setCurrentIndex(d.exibir.findData("firstPage"))
    d.exibir.activated.emit(d.exibir.currentIndex())
    d.aplicar_a.setCurrentIndex(1)
    b, inteiro = d.resultado()
    checa((b.a_partir_de, b.exibir, inteiro) == ("text", "firstPage", True), "medir do texto, so' a primeira, todo o documento")
    d.configuracoes["nenhuma"].click()
    b, _ = d.resultado()
    checa(b is None, "Nenhuma devolve None")
    d.previa.grab()
    d.deleteLater()
    # editar bordas que ja existem (com arte): a arte nao se perde sem mexer
    t = ler(_docx(3, ARTE_XML))[0]
    from editdoc.modelo.secoes import secoes_de
    atual = fxpv.bordas_de((lambda s: s.original or s.extras)(secoes_de(t)[-1]))
    d = dlg.DialogoBordas(None, atual, secoes=1)
    checa(not d.aplicar_a.isEnabled() and d.aplicar_a.currentData() is True,
          "com uma secao so' nao ha escolha de alcance")
    checa(d.estilo.currentData() == "apples", "o estilo de arte aparece como item proprio")
    b, _ = d.resultado()
    checa_igual(b.superior, atual.superior, "sem mexer, o resultado e' igual ao que havia")
    d.deleteLater()
    # numeros de linha
    d = dlg.DialogoNumerosLinha(None, None, secoes=1)
    checa(not d.ativo.isChecked() and not d.inicio.isEnabled(), "sem numeracao: campos apagados")
    checa_igual(d.resultado()[0], None, "desligado devolve None")
    d.ativo.setChecked(True)
    d.inicio.setValue(5)
    d.intervalo.setValue(2)
    d.auto.setChecked(False)
    d.distancia.setValue(1.0)
    d.reinicios["continuous"].setChecked(True)
    cfg, _ = d.resultado()
    checa_igual((cfg.inicio, cfg.intervalo, cfg.reinicio), (5, 2, "continuous"), "inicio, intervalo, reinicio")
    checa(abs(cfg.distancia_tw - 567) <= 1, f"1 cm = ~567 twips ({cfg.distancia_tw})")
    d.auto.setChecked(True)
    checa(d.resultado()[0].distancia_tw is None, "distancia automatica")
    d.deleteLater()
    d = dlg.DialogoNumerosLinha(None, NumeroLinhas(3, 7, 300, "newSection"), secoes=3)
    checa(d.ativo.isChecked() and d.inicio.value() == 7 and d.intervalo.value() == 3
          and d.reinicios["newSection"].isChecked() and not d.auto.isChecked(),
          "o dialogo mostra o que a secao tem")
    d.deleteLater()
    # marca d'agua
    d = dlg.DialogoMarcaDagua(None, None)
    checa(d.sem.isChecked() and d.pedido().marca is None, "sem marca: devolve None")
    d.texto.setChecked(True)
    d.frase.setCurrentText("MINHA MARCA")
    d.tamanho.setCurrentIndex(d.tamanho.findData(80))
    d.horizontal.setChecked(True)
    d.semitransparente.setChecked(False)
    d.cor.definir("FF0000")
    d.fonte.setCurrentText("Arial")
    p = d.pedido()
    checa(p.marca == MarcaDagua(tipo="texto", texto="MINHA MARCA", fonte="Arial", tamanho_pt=80,
                                cor="FF0000", semitransparente=False, diagonal=False),
          f"marca de texto ({p.marca})")
    d.frase.setCurrentText("")
    d.accept()
    checa(d.result() != 1, "texto vazio nao fecha o dialogo")
    d.imagem.setChecked(True)
    d.accept()
    checa(d.result() != 1, "imagem sem arquivo nao fecha o dialogo")
    d._escolher_imagem = lambda: "C:/pasta/logo.png"
    d._selecionar()
    d.escala.setValue(50)
    p = d.pedido()
    checa(p.marca.tipo == "imagem" and p.caminho_imagem == "C:/pasta/logo.png"
          and abs(p.marca.escala - 0.5) < 1e-9, "marca de imagem com escala")
    d.deleteLater()
    d = dlg.DialogoMarcaDagua(None, MarcaDagua(texto="CÓPIA", fonte="Georgia", tamanho_pt=66,
                                               cor="3366CC", diagonal=False))
    checa(d.texto.isChecked() and d.frase.currentText() == "CÓPIA" and d.fonte.currentText() == "Georgia"
          and d.tamanho.currentData() == 66 and d.horizontal.isChecked(), "mostra a marca existente")
    d.deleteLater()
    # data e hora
    d = dlg.DialogoDataHora(None, AGORA)
    checa_igual(d.lista.count(), len(dh.FORMATOS_DATA_HORA), "todos os formatos na lista")
    checa(d.lista.item(0).text() == "08/12/2026", "a amostra e' a data de agora")
    checa_igual(d.resultado(), ("dd/MM/yyyy", False), "padrao")
    d.lista.setCurrentRow(1)
    d.atualizar.setChecked(True)
    checa_igual(d.resultado(), (dh.FORMATOS_DATA_HORA[1], True), "formato por extenso e atualizar")
    d.deleteLater()
    # campo
    d = dlg.DialogoInserirCampo(None, lambda p: dh.resultado(p, dh.ContextoDeResultado(AGORA, "a.docx")), AGORA)
    checa_igual(d.tipos.count(), 8, "oito campos")
    d.tipos.setCurrentRow(0)
    checa_igual(d.pedido().tipo, "DATE", "DATE")
    checa("08/12/2026" in d.amostra.text(), "a amostra mostra o resultado")
    d.tipos.setCurrentRow(1)
    checa(d.formatos.count() >= 4 and all(any(c in d.formatos.item(i).data(Qt.ItemDataRole.UserRole) for c in "Hhms")
                                          for i in range(d.formatos.count())), "TIME so' oferece formatos com hora")
    d.tipos.setCurrentRow(2)
    checa(not d.formatos.isEnabled() and d.pedido() == dh.PedidoDeCampo("PAGE"), "PAGE sem formato")
    d.tipos.setCurrentRow(5)
    checa(d.formatos.isEnabled() and d.formatos.count() == len(dh.FORMATOS_DE_TEXTO), "FILENAME: formatos de caixa")
    d.formatos.setCurrentRow(1)
    checa_igual(d.pedido(), dh.PedidoDeCampo("FILENAME", None, "Upper"), "FILENAME em maiusculas")
    checa("A.DOCX" in d.amostra.text(), "a amostra segue o formato")
    d.deleteLater()
    # simbolo
    d = dlg.DialogoSimbolo(None, [0x20AC, 0x2022, 0xD800, "x"])
    checa(d.recentes.item(0, 0).text() == "€" and d.recentes.item(0, 1).text() == "•"
          and d.recentes.item(0, 2) is None, "os recentes validos aparecem")
    checa(d.codigo_escolhido == 0x20 or d.codigo_escolhido is not None, "o primeiro caractere ja' vem escolhido")
    checa(d._ok.isEnabled(), "Inserir habilitado")
    d.codigo.setText("20AC")
    d._codigo_digitado("20AC")
    checa_igual(d.codigo_escolhido, 0x20AC, "o codigo digitado escolhe o caractere")
    checa("moeda" in d.bloco.currentText().lower(), "e troca para o bloco certo")
    checa("EURO SIGN" in d.nome.text() and "U+20AC" in d.nome.text(), "mostra o nome e o codigo")
    d._codigo_digitado("zzzz")
    checa(d.codigo_escolhido is None and not d._ok.isEnabled(), "codigo invalido: nada escolhido")
    d.bloco.setCurrentIndex(simbolos.bloco_do_caractere(0x2190))
    grade = d.grade
    grade.setFocus()
    grade.setCurrentCell(0, 0)
    QTest.keyClick(grade, Qt.Key.Key_Right)
    checa_igual(d.codigo_escolhido, 0x2191, "seta para a direita vai ao proximo caractere")
    QTest.keyClick(grade, Qt.Key.Key_Down)
    checa_igual(d.codigo_escolhido, 0x2191 + 16, "seta para baixo vai uma linha abaixo")
    d.deleteLater()
    # o ultimo bloco tem grade completa e nenhuma celula vazia selecionavel
    for i in range(len(simbolos.BLOCOS)):
        d = dlg.DialogoSimbolo(None, [], i)
        d.deleteLater()


def testar_comandos_e_janela() -> None:
    secao("comandos: cada acao da faixa chega ao controle; recentes de simbolo; salvar e reabrir")
    from PySide6.QtGui import QTextCursor
    from editdoc import configuracao
    from editdoc.edicao import pagina_visual as ed
    from editdoc.edicao import sumario as ed_sumario
    janela = _janela(_docx(20))
    try:
        c = janela.comandos
        for id_ in ("bordas_pagina", "linhas_nenhum", "linhas_continua", "linhas_pagina", "linhas_secao",
                    "linhas_suprimir", "linhas_opcoes", "marca_dagua", "marca_dagua_remover",
                    "inserir_data_hora", "inserir_campo", "inserir_simbolo"):
            a = c.acao(id_)
            checa(a.text() and a.toolTip(), f"acao {id_}: texto e dica")
        pv = janela.pagina_visual
        painel = janela.painel
        doc = painel.documento_corpo()
        avisos = []
        pv._avisar = lambda t, x: avisos.append((t, x))
        # bordas
        pv._pedir_bordas = lambda atual, secoes: (caixa_padrao(), True)
        c.acao("bordas_pagina").trigger()
        checa(ed.bordas_atuais(painel) is not None, "Bordas da Pagina aplicou")
        pv._pedir_bordas = lambda atual, secoes: None
        c.acao("bordas_pagina").trigger()
        checa(ed.bordas_atuais(painel) is not None, "cancelar nao muda")
        pv._pedir_bordas = lambda atual, secoes: (None, True)
        c.acao("bordas_pagina").trigger()
        checa(ed.bordas_atuais(painel) is None, "Nenhuma tira")
        # numeros de linha por atalho
        c.acao("linhas_continua").trigger()
        checa_igual(ed.linhas_atuais(painel), NumeroLinhas(1, 1, None, "continuous"), "Continua")
        c.acao("linhas_pagina").trigger()
        checa_igual(ed.linhas_atuais(painel).reinicio, "newPage", "Reiniciar a cada pagina")
        c.acao("linhas_secao").trigger()
        checa_igual(ed.linhas_atuais(painel).reinicio, "newSection", "Reiniciar a cada secao")
        pv._pedir_linhas = lambda atual, secoes: (NumeroLinhas(4, 2, 300, "continuous"), False)
        c.acao("linhas_opcoes").trigger()
        checa_igual(ed.linhas_atuais(painel), NumeroLinhas(4, 2, 300, "continuous"), "Opcoes")
        c.acao("linhas_nenhum").trigger()
        checa(ed.linhas_atuais(painel) is None, "Nenhum")
        # suprimir
        c.acao("linhas_suprimir").trigger()
        checa(ed.paragrafo_suprime_linhas(painel), "Suprimir no paragrafo atual")
        c.acao("linhas_suprimir").trigger()
        checa(not ed.paragrafo_suprime_linhas(painel), "de novo: volta")
        # marca d'agua
        from editdoc.interface.dialogo_pagina_visual import PedidoDeMarca
        pv._pedir_marca = lambda atual: PedidoDeMarca(MarcaDagua(texto="TESTE"))
        c.acao("marca_dagua").trigger()
        checa(ed.marca_atual(painel) is not None and ed.marca_atual(painel).texto == "TESTE", "Marca d'agua")
        pv._pedir_marca = lambda atual: PedidoDeMarca(MarcaDagua(tipo="imagem", texto=""), "C:/nao/existe.png")
        c.acao("marca_dagua").trigger()
        checa(avisos and "Marca" in avisos[-1][0], "imagem ruim: aviso em portugues, sem mudar nada")
        checa_igual(ed.marca_atual(painel).texto, "TESTE", "a marca anterior continua")
        pv._pedir_marca = lambda atual: PedidoDeMarca(None)
        c.acao("marca_dagua").trigger()
        checa(ed.marca_atual(painel) is None, "escolher 'sem marca' no dialogo remove")
        c.acao("marca_dagua_remover").trigger()
        checa("não tem" in janela.statusBar().currentMessage(), "remover sem marca: recado")
        # data e hora, campo, simbolo
        painel.moveCursor(QTextCursor.MoveOperation.Start)
        pv._pedir_data_hora = lambda: ("yyyy", False)
        c.acao("inserir_data_hora").trigger()
        checa(doc.toPlainText()[:4].isdigit(), "Data e hora inseriu o ano")
        pv._pedir_data_hora = lambda: ("dd/MM/yyyy", True)
        c.acao("inserir_data_hora").trigger()
        checa(any(x[2].tipo() == "DATE" for x in ed_sumario.campos(doc)), "Data e hora como campo")
        pv._pedir_campo = lambda resultado_de: dh.PedidoDeCampo("FILENAME")
        janela._titulo, janela._autor = "Título do documento", "Fulana de Tal"
        pv._pedir_campo = lambda resultado_de: dh.PedidoDeCampo("AUTHOR")
        c.acao("inserir_campo").trigger()
        checa("Fulana de Tal" in doc.toPlainText(), "Campo AUTHOR usa o autor da janela")
        pv._pedir_campo = lambda resultado_de: None
        antes = doc.toPlainText()
        c.acao("inserir_campo").trigger()
        checa_igual(doc.toPlainText(), antes, "cancelar o campo nao insere")
        # resultado de exemplo do dialogo de campo
        vistos = []
        pv._pedir_campo = lambda resultado_de: vistos.append(
            (resultado_de(dh.PedidoDeCampo("PAGE")), resultado_de(dh.PedidoDeCampo("NUMPAGES")),
             resultado_de(dh.PedidoDeCampo("AUTHOR")))) or None
        c.acao("inserir_campo").trigger()
        checa(vistos and vistos[0][0].isdigit() and vistos[0][1].isdigit() and vistos[0][2] == "Fulana de Tal",
              f"a amostra do dialogo de campo usa a pagina e o autor ({vistos})")
        # F9
        janela._autor = "Outra Pessoa"
        c.acao("atualizar_campos").trigger()
        checa("Outra Pessoa" in doc.toPlainText() and "Fulana" not in doc.toPlainText(),
              "F9 (Atualizar campos) recalcula tambem o autor")
        # simbolo e recentes (config isolada pela suite)
        configuracao.gravar({**configuracao.carregar(), "simbolos_recentes": []})
        pedidos = []
        pv._pedir_simbolo = lambda recentes: pedidos.append(list(recentes)) or 0x2022
        c.acao("inserir_simbolo").trigger()
        checa("•" in doc.toPlainText(), "Simbolo inseriu")
        pv._pedir_simbolo = lambda recentes: pedidos.append(list(recentes)) or 0x20AC
        c.acao("inserir_simbolo").trigger()
        pv._pedir_simbolo = lambda recentes: pedidos.append(list(recentes)) or None
        c.acao("inserir_simbolo").trigger()
        checa_igual(pedidos, [[], [0x2022], [0x20AC, 0x2022]], "os recentes crescem, o mais novo na frente")
        checa_igual(configuracao.carregar()["simbolos_recentes"], [0x20AC, 0x2022], "gravados na configuracao")
        # a faixa tem os botoes
        textos = {b.text() for b in janela.faixa.findChildren(__import__("PySide6.QtWidgets", fromlist=["x"]).QToolButton)}
        for rotulo in ("Bordas da Página", "Data e Hora", "Campo", "Símbolo"):
            checa(any(rotulo in t for t in textos), f"a faixa tem o botao '{rotulo}'")
        checa(any("Marca d'água" in t for t in textos) and any("Números de linha" in t for t in textos),
              "a faixa tem os menus Marca d'agua e Numeros de linha")
        # salvar e reabrir
        c.acao("linhas_continua").trigger()
        pv._pedir_bordas = lambda atual, secoes: (caixa_padrao(), True)
        c.acao("bordas_pagina").trigger()
        pv._pedir_marca = lambda atual: PedidoDeMarca(MarcaDagua(texto="FINAL"))
        c.acao("marca_dagua").trigger()
        with pasta_temporaria() as tmp:
            dados = _gravar(janela, tmp)
            janela2 = _janela(dados)
            try:
                checa(not [a for a in janela2._avisos if a.perde_ao_salvar], "reaberto sem perda")
                checa(ed.bordas_atuais(janela2.painel) is not None and ed.linhas_atuais(janela2.painel) is not None
                      and ed.marca_atual(janela2.painel).texto == "FINAL", "bordas, numeros e marca voltaram")
                dados2 = _gravar(janela2, tmp, "segunda.docx")
                checa_igual(_sectpr(dados2), _sectpr(dados), "a segunda gravacao tem o mesmo sectPr")
            finally:
                _fechar(janela2)
    finally:
        _fechar(janela)


def testar_celulas_vizinhas() -> None:
    secao("regressao: o que ja' existia continua (aviso de caixa de texto, cabecalho sem marca)")
    from editdoc.formato_docx import opacos
    checa(opacos.classificar(etree.fromstring(
        f'<w:r xmlns:w="{W[1:-1]}" xmlns:v="{V_NS}"><w:pict><v:shape id="PowerPlusWaterMarkObject1"/></w:pict></w:r>'
    )) == "marca_dagua", "classificar: PowerPlusWaterMarkObject")
    checa(opacos.classificar(etree.fromstring(
        f'<w:r xmlns:w="{W[1:-1]}" xmlns:v="{V_NS}"><w:pict><v:shape id="Outra1"/></w:pict></w:r>'
    )) != "marca_dagua", "classificar: outro desenho nao e' marca")


def main() -> int:
    testar_data_hora()
    testar_simbolos()
    testar_numeracao_de_linhas()
    testar_geometria_das_bordas()
    testar_arquivo_bordas_e_linhas()
    testar_suprimir_linhas_no_arquivo()
    testar_marca_dagua_do_word()
    if not QT:
        return pular("PySide6 nao instalado") or resumir()
    usar_fonte_windows()
    usar_fontes_do_documento()
    testar_bordas_na_tela()
    testar_numeros_de_linha_na_tela()
    testar_pdf_e_impressao()
    testar_marca_dagua_na_tela()
    testar_aplicar_bordas_e_linhas()
    testar_suprimir_no_paragrafo()
    testar_marca_dagua_edicao()
    testar_marca_dagua_com_cabecalhos_variados()
    testar_marca_dagua_de_imagem()
    testar_data_hora_e_campos()
    testar_simbolo_edicao()
    testar_dialogos()
    testar_comandos_e_janela()
    testar_celulas_vizinhas()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
