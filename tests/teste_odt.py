"""Exportar e abrir OpenDocument (.odt), 0.1.42.

- pacote do escritor: mimetype primeiro e sem compressao, manifesto, XML bem formado, estrutura minima
  do ODF 1.3, imagens dentro do pacote, saida deterministica;
- ida e volta: documento -> .odt -> documento (texto, formatacao, listas, tabelas, imagens, links,
  notas, cabecalho e rodape);
- leitor: .odt montado a mao (estilos nomeados e automaticos, listas, notas, espacos, campos) e o
  que nao se converte vira aviso, nunca perda em silencio;
- seguranca: .odt de terceiros e' dado (zip hostil, DOCTYPE, entidade, macros, imagem ou link
  apontando para arquivo local, mini-fuzz);
- interface: abrir sem caminho (Salvar pergunta pelo .docx), Exportar > OpenDocument, filtros.

Oraculo externo: se o LibreOffice (soffice) estiver instalado, converte o .odt exportado e confere
o texto; sem ele a verificacao e' pulada, e nada aqui depende dele.

Nenhum documento real: tudo e' montado em memoria.
"""

from __future__ import annotations

import contextlib
import io
import os
import pathlib
import random
import shutil
import subprocess
import time
import zipfile

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, resumir,
                       secao)
import fixtures_docx as fx

preparar_qt()

from lxml import etree  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.armazenamento import gravacao  # noqa: E402
from editdoc.formato_docx.erros import ErroDocx  # noqa: E402
from editdoc.formato_docx.leitor import ler as ler_docx  # noqa: E402
from editdoc.formato_odt import escritor as escritor_odt  # noqa: E402
from editdoc.formato_odt.erros import ErroOdt  # noqa: E402
from editdoc.formato_odt.leitor import ler  # noqa: E402
from editdoc.formato_odt.nomes import MIMETYPE, VERSAO_ODF  # noqa: E402
from editdoc.interface import comandos, dialogos_modais  # noqa: E402
from editdoc.interface.gerente import GerenteDeJanelas  # noqa: E402
from editdoc.modelo import numeracao as mod_numeracao  # noqa: E402
from editdoc.ponte_qt import links as links_qt  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run, Tabela, paragrafos_de  # noqa: E402

NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
      'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
      'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
      'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
      'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
      'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
      'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
      'xmlns:xlink="http://www.w3.org/1999/xlink" '
      'xmlns:dc="http://purl.org/dc/elements/1.1/" '
      'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" '
      'xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"')
OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
MANIFEST = "{urn:oasis:names:tc:opendocument:xmlns:manifest:1.0}"
PNG = fx.png(30, 30, (30, 120, 220))


# -- montagem de .odt a mao ------------------------------------------------------------------

def odt(corpo: str = "", auto: str = "", nomeados: str = "", estilos_auto: str = "",
        extras: dict[str, bytes] | None = None, mimetype: str | None = MIMETYPE,
        manifesto: str | None = None, pre_corpo: str = "", doctype: str = "") -> bytes:
    conteudo = (f'{doctype}<office:document-content {NS} office:version="1.3">{pre_corpo}'
                f'<office:automatic-styles>{auto}</office:automatic-styles>'
                f'<office:body><office:text>{corpo}</office:text></office:body>'
                '</office:document-content>')
    estilos = (f'<office:document-styles {NS} office:version="1.3">'
               f'<office:styles>{nomeados}</office:styles>'
               f'<office:automatic-styles>{estilos_auto}</office:automatic-styles>'
               '</office:document-styles>')
    partes = [("content.xml", conteudo.encode("utf-8")), ("styles.xml", estilos.encode("utf-8"))]
    if manifesto is not None:
        partes.append(("META-INF/manifest.xml", manifesto.encode("utf-8")))
    for nome, dados in (extras or {}).items():
        partes.append((nome, dados))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        if mimetype is not None:
            z.writestr(zipfile.ZipInfo("mimetype"), mimetype.encode("ascii"),
                       compress_type=zipfile.ZIP_STORED)
        for nome, dados in partes:
            z.writestr(nome, dados, compress_type=zipfile.ZIP_DEFLATED)
    return buf.getvalue()


def codigo(dados, **kw) -> tuple[str | None, float]:
    inicio = time.perf_counter()
    try:
        ler(dados, **kw)
        cod = None
    except ErroDocx as erro:
        cod = erro.codigo
    except BaseException as erro:  # noqa: BLE001 - um traceback vazado e' o defeito
        cod = "EXCECAO:" + type(erro).__name__
    return cod, time.perf_counter() - inicio


def textos(doc: Documento) -> list[str]:
    return ["".join(r.texto for r in p.runs) for p in paragrafos_de(doc.paragrafos)]


def partes_odt(dados: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        return {n: z.read(n) for n in z.namelist()}


def xml_seguro(dados: bytes):
    """Analisa com o mesmo cuidado do leitor: sem entidades, sem rede, sem DTD."""
    analisador = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False,
                                 huge_tree=False)
    return etree.fromstring(dados, analisador)


# -- resumo comparavel (ida e volta) -----------------------------------------------------------

def _runs(p: Paragrafo) -> list:
    return [(r.texto, r.negrito, r.italico, r.sublinhado, r.tachado, r.subscrito, r.sobrescrito,
             r.tamanho_meio_pt, r.fonte, r.cor_hex,
             (r.link.url, r.link.ancora) if r.link is not None else None,
             (len(r.imagem.dados), r.imagem.largura_emu, r.imagem.altura_emu)
             if r.imagem is not None else None) for r in p.runs]


def _rotulo(rot) -> str | None:
    """O texto do marcador ou numero. O Symbol F0B7 do Word vira o "•" do Unicode (mesma figura)."""
    if rot is None:
        return None
    return "•" if rot.texto == "" else rot.texto


def resumo(doc: Documento) -> list:
    """Lista comparavel do corpo: so' o que o .odt leva de volta. Dentro de tabela o espacamento
    nao entra (o padrao do documento nao vale la)."""
    rotulos = mod_numeracao.rotulos_do_documento(doc)

    def bloco(b, em_tabela: bool):
        if isinstance(b, Tabela):
            linhas = []
            for linha in b.linhas:
                linhas.append((linha.cabecalho, linha.altura_tw,
                               [(c.colunas, c.mescla_vertical, c.sombreamento_hex,
                                 c.alinhamento_vertical or "topo",
                                 [bloco(x, True) for x in c.blocos]) for c in linha.celulas]))
            return ("t", list(b.colunas_tw), linhas)
        rot = rotulos.get(id(b))
        espacos = () if em_tabela else (b.espaco_antes_tw, b.espaco_depois_tw,
                                        b.espacamento_linha_pct)
        return ("p", _runs(b), b.alinhamento, b.recuo_esquerdo_tw, b.recuo_primeira_linha_tw,
                b.quebra_antes, b.estilo, _rotulo(rot), *espacos)

    return [bloco(b, False) for b in doc.paragrafos]


def ida_e_volta(doc: Documento):
    """(original lido do .docx, volta lida do .odt, avisos de exportar, avisos de abrir)."""
    original, _ = ler_docx(fx.bytes_de(doc))
    dados, av_exp = escritor_odt.escrever(original)
    volta, av_abrir = ler(dados)
    return original, volta, av_exp, av_abrir


def comparar(doc: Documento, rotulo: str) -> None:
    original, volta, av_exp, _av = ida_e_volta(doc)
    a, b = resumo(original), resumo(volta)
    checa_igual(len(b), len(a), f"{rotulo}: mesmo numero de blocos")
    for i, (x, y) in enumerate(zip(a, b)):
        if x != y:
            checa_igual(y, x, f"{rotulo}: bloco {i} igual na volta")
            return
    checa(True, f"{rotulo}: todos os blocos voltam iguais")
    checa_igual([x.codigo for x in av_exp], [], f"{rotulo}: nada foi perdido na exportacao")


# -- pacote do escritor ------------------------------------------------------------------------

def testar_pacote() -> None:
    secao("pacote do escritor: mimetype, manifesto, XML e estrutura minima do ODF 1.3")
    doc = fx.documento_com_tabela_e_imagem()
    dados, avisos = escritor_odt.escrever(doc)
    checa_igual(avisos, [], "documento de amostra exporta sem aviso")
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        infos = z.infolist()
        checa_igual(infos[0].filename, "mimetype", "mimetype e' a primeira entrada")
        checa_igual(infos[0].compress_type, zipfile.ZIP_STORED, "mimetype sem compressao")
        checa_igual(z.read("mimetype"), MIMETYPE.encode("ascii"), "mimetype exato, sem quebra de linha")
        checa(infos[0].extra == b"", "mimetype sem campo extra")
        checa(all(i.compress_type == zipfile.ZIP_DEFLATED for i in infos[1:]),
              "as demais entradas sao comprimidas")
    partes = partes_odt(dados)
    for nome in ("content.xml", "styles.xml", "meta.xml", "META-INF/manifest.xml"):
        checa(nome in partes, f"parte {nome} existe")
    raizes = {}
    for nome, bytes_ in partes.items():
        if nome.endswith(".xml"):
            try:
                raizes[nome] = xml_seguro(bytes_)
                checa(b"<!DOCTYPE" not in bytes_, f"{nome}: sem DOCTYPE")
            except etree.XMLSyntaxError as erro:
                checa(False, f"{nome} nao e' XML bem formado: {erro}")
    checa_igual(raizes["content.xml"].tag, OFFICE + "document-content", "raiz do content.xml")
    checa_igual(raizes["styles.xml"].tag, OFFICE + "document-styles", "raiz do styles.xml")
    checa_igual(raizes["meta.xml"].tag, OFFICE + "document-meta", "raiz do meta.xml")
    for nome in ("content.xml", "styles.xml", "meta.xml"):
        checa_igual(raizes[nome].get(OFFICE + "version"), VERSAO_ODF, f"{nome}: office:version 1.3")
    corpo = raizes["content.xml"].find(OFFICE + "body")
    texto = corpo.find(OFFICE + "text") if corpo is not None else None
    checa(texto is not None, "office:body/office:text existe")
    checa(len(list(texto.iter(TEXT + "p"))) > 5, "ha paragrafos text:p")
    checa(len(list(texto.iter(TABLE + "table"))) >= 2, "tabela e tabela aninhada: table:table")
    checa(len(list(texto.iter(TABLE + "covered-table-cell"))) >= 2,
          "mescla vira table:covered-table-cell")
    estilos = raizes["styles.xml"]
    checa(estilos.find(OFFICE + "styles") is not None and
          estilos.find(OFFICE + "automatic-styles") is not None and
          estilos.find(OFFICE + "master-styles") is not None,
          "styles.xml: styles, automatic-styles e master-styles")
    # Manifesto: cada entrada existe no pacote e cada parte (menos mimetype e o proprio) esta' nele.
    entradas = {e.get(MANIFEST + "full-path"): e.get(MANIFEST + "media-type")
                for e in raizes["META-INF/manifest.xml"]}
    checa_igual(entradas.get("/"), MIMETYPE, "manifesto: a raiz tem o tipo do documento")
    checa(all(n == "/" or n.endswith("/") or n in partes for n in entradas),
          "manifesto: toda entrada existe no pacote")
    checa(all(n in entradas for n in partes if n not in ("mimetype", "META-INF/manifest.xml")),
          "manifesto: toda parte do pacote esta' declarada")
    imagens = [n for n in partes if n.startswith("Pictures/")]
    checa(len(imagens) >= 2, "as imagens vao para Pictures/ dentro do pacote")
    hrefs = [q.get(XLINK + "href") for q in texto.iter(DRAW + "image")]
    checa(hrefs and all(h in partes for h in hrefs), "draw:image aponta so' para dentro do pacote")
    checa(not any(h.startswith(("http", "file", "/", "..")) or ":" in h for h in hrefs),
          "nenhum caminho externo ou absoluto nas imagens")
    checa(all(q.get(TEXT + "anchor-type") in (None, "as-char") for q in texto.iter(DRAW + "frame")),
          "imagens ancoradas como caractere")
    checa_igual(escritor_odt.escrever(doc, agora="2026-01-01T00:00:00")[0],
                escritor_odt.escrever(doc, agora="2026-01-01T00:00:00")[0],
                "a mesma entrada com a mesma data da' os mesmos bytes")
    meta = raizes["meta.xml"].find(".//" + "{http://purl.org/dc/elements/1.1/}title")
    checa(meta is not None and meta.text == "Amostra M4", "meta.xml leva o titulo")


# -- ida e volta -------------------------------------------------------------------------------

def testar_ida_e_volta() -> None:
    secao("ida e volta: documento -> .odt -> documento")
    comparar(fx.documento_completo(), "documento completo")
    comparar(fx.documento_com_formatos_mistos(), "formatos mistos (None, False, True)")
    comparar(fx.documento_com_numeracao_separada(), "numeracao separada recomeca em 1")
    original, volta, _e, av = ida_e_volta(fx.documento_com_tabela_e_imagem())
    checa_igual([a.codigo for a in av], ["ODT_IMPORTADO"], "so' o aviso informativo ao abrir")
    checa(not av[0].perde_ao_salvar, "o aviso de importacao nao e' perda")
    t1 = [b for b in original.paragrafos if isinstance(b, Tabela)][0]
    t2 = [b for b in volta.paragrafos if isinstance(b, Tabela)][0]
    checa_igual([[(c.colunas, c.mescla_vertical, c.sombreamento_hex) for c in ln.celulas]
                 for ln in t2.linhas],
                [[(c.colunas, c.mescla_vertical, c.sombreamento_hex) for c in ln.celulas]
                 for ln in t1.linhas], "tabela: mesclas e sombreamento")
    checa_igual(t2.colunas_tw, t1.colunas_tw, "tabela: largura das colunas")
    checa_igual([ln.cabecalho for ln in t2.linhas], [ln.cabecalho for ln in t1.linhas],
                "tabela: linha de cabecalho")
    checa_igual([ln.altura_tw for ln in t2.linhas], [ln.altura_tw for ln in t1.linhas],
                "tabela: altura de linha")
    checa_igual(textos(volta), textos(original), "texto de tudo, inclusive da tabela aninhada")
    checa(any(isinstance(b, Tabela) for c in t2.linhas[1].celulas for b in c.blocos),
          "tabela aninhada volta aninhada")
    imagens = [r.imagem for p in paragrafos_de(volta.paragrafos) for r in p.runs if r.imagem]
    originais = [r.imagem for p in paragrafos_de(original.paragrafos) for r in p.runs if r.imagem]
    checa_igual([(i.dados, i.largura_emu, i.altura_emu, i.descricao) for i in imagens],
                [(i.dados, i.largura_emu, i.altura_emu, i.descricao) for i in originais],
                "imagens: bytes, tamanho e descricao")

    secao("ida e volta: links, notas, cabecalho e rodape, estilos e campos (de .docx do Word)")
    casos = {"links": fx.docx_com_links(), "notas": fx.docx_com_notas(),
             "cabecalhos": fx.bytes_de(fx.documento_com_cabecalhos(3)),
             "estilos": fx.docx_com_estilos_do_word(), "campos": fx.docx_com_campos()}
    for nome, docx in casos.items():
        original, _ = ler_docx(docx)
        dados, _av = escritor_odt.escrever(original)
        volta, _ = ler(dados)
        checa_igual(textos(volta), textos(original), f"{nome}: o texto volta igual")
        if nome == "links":
            def links(d):
                return [(r.link.url, r.link.ancora) for p in paragrafos_de(d.paragrafos)
                        for r in p.runs if r.link]
            checa_igual(links(volta), links(original), "links externos, e-mail e marcador voltam")
            checa(len(links(volta)) >= 3, "o documento tinha links")
        if nome == "notas":
            checa_igual({t: [textos_nota(i) for i in v] for t, v in volta.notas.itens.items()},
                        {t: [textos_nota(i) for i in v] for t, v in original.notas.itens.items()},
                        "notas de rodape e de fim voltam com o mesmo texto")
        if nome == "cabecalhos":
            checa_igual(sorted(volta.cabecalhos), sorted(original.cabecalhos),
                        "cabecalhos padrao, par e primeira pagina")
            def cheios(faixas):
                return sorted(k for k, v in faixas.items()
                              if any(p.runs for p in paragrafos_de(v)))
            checa_igual(cheios(volta.rodapes), cheios(original.rodapes),
                        "rodapes idem (o rodape vazio da primeira pagina nao conta)")
            checa_igual(volta.pagina.margem_sup_tw, original.pagina.margem_sup_tw,
                        "margem superior")
            checa_igual((volta.pagina.largura_tw, volta.pagina.altura_tw),
                        (original.pagina.largura_tw, original.pagina.altura_tw), "papel")


def textos_nota(nota) -> list[str]:
    return ["".join(r.texto for r in p.runs) for p in paragrafos_de(nota.paragrafos)]


# -- leitor: .odt montado a mao ----------------------------------------------------------------

def testar_leitor() -> None:
    secao("leitor: estilos, espacos, tabulacao, quebra de linha e titulos")
    auto = ('<style:style style:name="P1" style:family="paragraph" '
            'style:parent-style-name="Heading_20_1"><style:paragraph-properties '
            'fo:text-align="center"/></style:style>'
            '<style:style style:name="T1" style:family="text"><style:text-properties '
            'fo:font-weight="bold" fo:font-style="italic" fo:color="#C00000" '
            'fo:font-size="14pt" style:text-underline-style="solid"/></style:style>'
            '<style:style style:name="P2" style:family="paragraph"><style:paragraph-properties '
            'fo:margin-left="1cm" fo:text-indent="0.5cm" fo:margin-top="0.2cm" '
            'fo:line-height="150%" fo:break-before="page"/></style:style>')
    nomeados = ('<style:style style:name="Heading_20_1" style:display-name="Heading 1" '
                'style:family="paragraph" style:default-outline-level="1"><style:text-properties '
                'fo:font-size="20pt" fo:font-weight="bold"/></style:style>')
    corpo = ('<text:h text:style-name="P1" text:outline-level="1">T&#237;tulo da &#231;&#227;o</text:h>'
             '<text:p text:style-name="P2">a<text:s text:c="3"/>b<text:tab/>c<text:line-break/>d'
             '<text:span text:style-name="T1">negrito</text:span> fim</text:p>')
    doc, av = ler(odt(corpo, auto=auto, nomeados=nomeados))
    t = textos(doc)
    checa_igual(t[0], "Título da ção", "titulo com acentos")
    checa_igual(t[1], "a   b\tc\ndnegrito fim", "espacos (text:s), tab e quebra de linha")
    h, p = doc.paragrafos
    checa_igual(h.alinhamento, "centro", "alinhamento do titulo")
    checa(h.estilo is not None and doc.estilos.por_id(h.estilo) is not None
          if hasattr(doc.estilos, "por_id") else h.estilo is not None, "titulo aponta para um estilo")
    checa_igual((p.recuo_esquerdo_tw, p.recuo_primeira_linha_tw, p.quebra_antes,
                 p.espacamento_linha_pct), (567, 283, True, 150),
                "recuos, quebra de pagina e entrelinha do estilo automatico")
    negrito = [r for r in p.runs if r.texto == "negrito"][0]
    checa(negrito.negrito and negrito.italico and negrito.sublinhado and
          negrito.cor_hex == "C00000" and negrito.tamanho_meio_pt == 28,
          "span com negrito, italico, sublinhado, cor e tamanho")
    checa([a.codigo for a in av] == ["ODT_IMPORTADO"], "nenhum aviso alem do informativo")

    secao("leitor: lista com continuar, reiniciar e marcadores")
    lista = ('<text:list-style style:name="L1"><text:list-level-style-number text:level="1" '
             'style:num-suffix="." style:num-format="1"><style:list-level-properties '
             'text:list-level-position-and-space-mode="label-alignment">'
             '<style:list-level-label-alignment text:label-followed-by="listtab" '
             'text:list-tab-stop-position="1cm" fo:text-indent="-0.5cm" fo:margin-left="1cm"/>'
             '</style:list-level-properties></text:list-level-style-number></text:list-style>'
             '<text:list-style style:name="L2"><text:list-level-style-bullet text:level="1" '
             'text:bullet-char="&#8226;"/></text:list-style>')
    corpo = ('<text:list text:style-name="L1"><text:list-item><text:p>um</text:p></text:list-item>'
             '<text:list-item><text:p>dois</text:p></text:list-item></text:list>'
             '<text:p>meio</text:p>'
             '<text:list text:style-name="L1" text:continue-numbering="true">'
             '<text:list-item><text:p>tres</text:p></text:list-item></text:list>'
             '<text:list text:style-name="L1"><text:list-item><text:p>recomeca</text:p>'
             '</text:list-item></text:list>'
             '<text:list text:style-name="L2"><text:list-item><text:p>ponto</text:p>'
             '<text:list><text:list-item><text:p>fundo</text:p></text:list-item></text:list>'
             '</text:list-item></text:list>')
    doc, _ = ler(odt(corpo, nomeados=lista))
    rot = mod_numeracao.rotulos_do_documento(doc)
    paras = list(paragrafos_de(doc.paragrafos))
    rotulos = [rot[id(p)].texto if id(p) in rot else None for p in paras]
    checa_igual(textos(doc), ["um", "dois", "meio", "tres", "recomeca", "ponto", "fundo"],
                "texto dos itens")
    checa_igual(rotulos[:5], ["1.", "2.", None, "3.", "1."],
                "numeracao: segue, e' interrompida, continua e recomeca")
    checa(rotulos[5] is not None and not rotulos[5][0].isdigit(), "marcador de primeiro nivel")
    checa_igual(paras[6].lista_nivel, 1, "sublista no nivel 2")

    secao("leitor: hiperlink, marcador e nota de rodape")
    corpo = ('<text:p>ver <text:a xlink:href="https://exemplo.invalid/x?a=1&amp;b=2" '
             'office:target-frame-name="_blank">site</text:a> e <text:a xlink:href="#alvo">'
             'aqui</text:a><text:bookmark text:name="alvo"/>.'
             '<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation>1'
             '</text:note-citation><text:note-body><text:p>texto da nota</text:p>'
             '</text:note-body></text:note></text:p>')
    doc, av = ler(odt(corpo))
    p = doc.paragrafos[0]
    ligacoes = [(r.link.url, r.link.ancora) for r in p.runs if r.link]
    checa_igual(ligacoes, [("https://exemplo.invalid/x?a=1&b=2", None), (None, "alvo")],
                "links externo e interno")
    checa(doc.notas is not None and len(doc.notas.itens["rodape"]) == 1, "uma nota de rodape")

    secao("leitor: o que nao e' convertido vira aviso (nunca em silencio)")
    corpo = ('<text:p>antes</text:p>'
             '<text:p><draw:frame draw:name="c" text:anchor-type="paragraph" svg:width="3cm" '
             'svg:height="2cm"><draw:text-box><text:p>dentro da caixa</text:p></draw:text-box>'
             '</draw:frame></text:p>'
             '<text:p><draw:rect svg:width="1cm" svg:height="1cm"/></text:p>'
             '<text:p>x<office:annotation><dc:creator>A</dc:creator><text:p>coment</text:p>'
             '</office:annotation>y<text:date text:date-value="2026-01-01">01/01/2026</text:date>'
             '</text:p>'
             '<text:tracked-changes text:track-changes="true">'
             '<text:changed-region text:id="c1"><text:deletion><office:change-info>'
             '<dc:creator>A</dc:creator></office:change-info><text:p>apagado</text:p>'
             '</text:deletion></text:changed-region></text:tracked-changes>'
             '<text:table-of-content text:name="i"><text:index-body><text:p>Indice 1</text:p>'
             '</text:index-body></text:table-of-content>')
    doc, av = ler(odt(corpo))
    codigos = {a.codigo for a in av}
    for esperado in ("ODT_CAIXAS", "ODT_FORMAS", "ODT_COMENTARIOS", "ODT_CAMPOS", "ODT_INDICE"):
        checa(esperado in codigos, f"aviso {esperado}")
    checa(all(a.texto and a.texto[0].isupper() or a.texto[0].isdigit() for a in av),
          "todo aviso tem texto em portugues")
    perdas = [a for a in av if a.perde_ao_salvar]
    checa(len(perdas) >= 5, "os avisos de perda pedem confirmacao ao salvar")
    checa("dentro da caixa" not in " ".join(textos(doc)),
          "o texto da caixa nao aparece (e o aviso diz isso)")
    checa("y" in " ".join(textos(doc)) and "x" in " ".join(textos(doc)),
          "o texto em volta do comentario fica")

    secao("leitor: imagem em base64 (binary-data) e imagem do pacote")
    import base64
    corpo = ('<text:p><draw:frame text:anchor-type="as-char" svg:width="2cm" svg:height="1cm">'
             f'<draw:image xlink:href="Pictures/a.png" xlink:type="simple"/></draw:frame>'
             '<draw:frame text:anchor-type="as-char" svg:width="1cm" svg:height="1cm">'
             f'<draw:image><office:binary-data>{base64.b64encode(PNG).decode()}'
             '</office:binary-data></draw:image></draw:frame></text:p>')
    doc, av = ler(odt(corpo, extras={"Pictures/a.png": PNG}))
    imgs = [r.imagem for r in doc.paragrafos[0].runs if r.imagem]
    checa_igual(len(imgs), 2, "duas imagens lidas")
    checa_igual((imgs[0].dados, imgs[0].largura_emu, imgs[0].altura_emu), (PNG, 720000, 360000),
                "imagem do pacote: bytes e tamanho")
    checa_igual(imgs[1].dados, PNG, "imagem em base64")
    checa("ODT_IMAGEM" not in {a.codigo for a in av}, "sem aviso de imagem")

    secao("leitor: macros e scripts nunca executados, so' avisados")
    corpo = '<text:p>ola</text:p>'
    macro = odt(corpo, extras={"Basic/Standard/Modulo1.xml": b"<script/>"})
    doc, av = ler(macro)
    checa("ODT_MACROS" in {a.codigo for a in av}, "pacote com Basic/ avisa as macros")
    checa_igual(textos(doc), ["ola"], "e o texto abre normalmente")
    doc, av = ler(odt(corpo, pre_corpo='<office:scripts><office:script script:language="x" '
                      'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0"/>'
                      '</office:scripts>'))
    checa("ODT_MACROS" in {a.codigo for a in av}, "office:scripts avisa as macros")

    secao("leitor: modelo (.ott) e sem manifesto abrem; outro tipo e' recusado com mensagem")
    checa_igual(codigo(odt(corpo, mimetype="application/vnd.oasis.opendocument.text-template"))[0],
                None, ".ott (modelo) abre como documento")
    checa_igual(codigo(odt(corpo, mimetype=None))[0], None, "sem mimetype abre")
    cod, _ = codigo(odt(corpo, mimetype="application/vnd.oasis.opendocument.spreadsheet"))
    checa_igual(cod, "ODT_OUTRO_TIPO", "planilha .ods e' recusada")
    checa(len(ErroOdt("ODT_OUTRO_TIPO").mensagem) > 30, "ODT_OUTRO_TIPO tem mensagem em portugues")
    cod, _ = codigo(odt(corpo, mimetype="text/plain"))
    checa_igual(cod, "ODT_ESTRUTURA", "tipo desconhecido e' recusado")


# -- seguranca ----------------------------------------------------------------------------------

def testar_seguranca() -> None:
    secao("seguranca: .odt hostil vira ErroDocx com codigo, rapido, sem traceback")
    corpo = "<text:p>x</text:p>"
    base = odt(corpo)
    checa_igual(codigo(base)[0], None, "contraprova: o .odt simples abre")
    casos = {
        "nao e' zip": (b"isto nao e' um zip", "ZIP_INVALIDO"),
        "vazio": (b"", "ZIP_INVALIDO"),
        "sem content.xml": (fx.zip_com([("mimetype", MIMETYPE.encode())]), "ODT_SEM_CONTEUDO"),
        "nome com ../": (fx.zip_com([("../fora.xml", b"<a/>"), ("content.xml", b"<a/>")]),
                         None),
        "DOCTYPE": (odt(corpo, doctype='<!DOCTYPE x [<!ENTITY e "boom">]>'), "XML_DOCTYPE_PROIBIDO"),
        "criptografado": (odt(corpo, manifesto=(
            f'<manifest:manifest {NS}><manifest:file-entry manifest:full-path="content.xml">'
            '<manifest:encryption-data/></manifest:file-entry></manifest:manifest>')),
            "ODT_CRIPTOGRAFADO"),
        "xml quebrado": (fx.zip_com([("content.xml", b"<office:document-content")]),
                         None),
    }
    for rotulo, (dados, esperado) in casos.items():
        cod, t = codigo(dados)
        if esperado is None:
            checa(cod is not None and not cod.startswith("EXCECAO") and t < 2,
                  f"{rotulo}: recusado com codigo ({cod})")
        else:
            checa(cod == esperado and t < 2, f"{rotulo}: {cod} em {t:.2f} s")
    nome_hostil = fx.zip_com([("mimetype", MIMETYPE.encode()), ("content.xml", base_content()),
                              ("Pictures\\..\\..\\x.png", PNG)])
    checa(codigo(nome_hostil)[0] is not None, "nome de parte com ..\\ e' recusado")
    checa(len(ErroOdt("ODT_CRIPTOGRAFADO").mensagem) > 30 and
          len(ErroOdt("ODT_SEM_CONTEUDO").mensagem) > 30, "mensagens em portugues")

    secao("seguranca: bomba de compressao e tamanhos")
    grande = b"<text:p>" + b"a" * (60 * 1024 * 1024) + b"</text:p>"
    bomba = odt(grande.decode())
    cod, t = codigo(bomba)
    checa(cod in ("ZIP_RAZAO_ABSURDA", "ZIP_TAMANHO_EXCEDIDO", "ZIP_TOTAL_EXCEDIDO") and t < 3,
          f"60 MB que comprimem para quase nada: {cod} em {t:.2f} s")
    cod, _ = codigo(base, limites={"arquivo_bytes": 100})
    checa_igual(cod, "ARQUIVO_GRANDE", "bytes acima do limite do arquivo")
    muitos = fx.zip_com([("mimetype", MIMETYPE.encode())] +
                        [(f"Pictures/{i}.png", b"x") for i in range(5000)])
    checa_igual(codigo(muitos, limites={"entradas": 100})[0], "ZIP_MUITAS_ENTRADAS",
                "entradas demais")

    secao("seguranca: atributos, elementos e profundidade")
    atributos = "<text:p " + " ".join(f'a{i}="1"' for i in range(20000)) + ">x</text:p>"
    cod, t = codigo(odt(atributos))
    checa(cod == "XML_ATRIBUTOS_EXCEDIDOS" and t < 1.5, f"20 mil atributos: {cod} em {t:.2f} s")
    fundo = "<text:span>" * 5000 + "x" + "</text:span>" * 5000
    cod, t = codigo(odt(f"<text:p>{fundo}</text:p>"))
    checa(cod is not None and not cod.startswith("EXCECAO") and t < 3,
          f"5000 niveis de span: {cod} em {t:.2f} s")
    listas = "<text:list><text:list-item>" * 400 + "<text:p>x</text:p>" + \
        "</text:list-item></text:list>" * 400
    cod, t = codigo(odt(listas))
    checa(cod is None or not cod.startswith("EXCECAO"), f"listas aninhadas 400 vezes: {cod}")
    cel = "<table:table><table:table-row><table:table-cell>"
    fim = "</table:table-cell></table:table-row></table:table>"
    cod, t = codigo(odt(cel * 60 + "<text:p>x</text:p>" + fim * 60))
    checa(cod is None or not cod.startswith("EXCECAO"), f"tabelas aninhadas 60 vezes: {cod}")

    secao("seguranca: link e imagem nunca leem arquivo local nem rede")
    with pasta_temporaria() as pasta:
        segredo = pasta / "segredo.png"
        segredo.write_bytes(PNG)
        alvos = [segredo.as_uri(), str(segredo), "file:///" + str(segredo).replace("\\", "/"),
                 "http://127.0.0.1:9/x.png", "../segredo.png", "/segredo.png",
                 "\\\\servidor\\x\\y.png"]
        for alvo in alvos:
            corpo = ('<text:p><draw:frame text:anchor-type="as-char" svg:width="1cm" '
                     f'svg:height="1cm"><draw:image xlink:href="{alvo}" xlink:type="simple"/>'
                     '</draw:frame></text:p>')
            doc, av = ler(odt(corpo))
            imgs = [r for p in doc.paragrafos for r in p.runs if r.imagem]
            checa(not imgs and "ODT_IMAGEM" in {a.codigo for a in av},
                  f"imagem vinculada '{alvo[:28]}' nao e' lida e vira aviso")
        corpo = (f'<text:p><text:a xlink:href="{segredo.as_uri()}">arquivo</text:a> e '
                 '<text:a xlink:href="javascript:alert(1)">js</text:a></text:p>')
        doc, av = ler(odt(corpo))
        checa_igual("".join(textos(doc)), "arquivo e js", "o texto dos links fica")
        links = [r.link.url for r in doc.paragrafos[0].runs if r.link]
        checa(all(u is None or not links_qt.abre_sem_perguntar(u) for u in links),
              "o destino file: ou javascript: fica so' como dado: abrir pergunta antes")
    checa(not (pathlib.Path("segredo.png")).exists(), "nada foi criado no diretorio atual")

    secao("seguranca: mini-fuzz com semente fixa (cortes e bytes trocados)")
    dados = escritor_odt.escrever(fx.documento_completo())[0]
    aleatorio = random.Random(42)
    estranhos = 0
    for _ in range(120):
        t = bytearray(dados)
        if aleatorio.random() < 0.5:
            t = t[:aleatorio.randrange(1, len(t))]
        else:
            for _k in range(aleatorio.randrange(1, 8)):
                t[aleatorio.randrange(len(t))] = aleatorio.randrange(256)
        cod, _ = codigo(bytes(t))
        if cod is not None and cod.startswith("EXCECAO"):
            estranhos += 1
    checa_igual(estranhos, 0, "120 variacoes corrompidas: nenhuma levanta fora de ErroDocx")
    partes = partes_odt(dados)
    estranhos = 0
    for _ in range(120):
        xml = bytearray(partes["content.xml"])
        for _k in range(aleatorio.randrange(1, 6)):
            xml[aleatorio.randrange(len(xml))] = aleatorio.choice(b"<>&\"'/ =x0")
        novo = dict(partes)
        novo["content.xml"] = bytes(xml)
        zip_novo = fx.zip_com([(n, v) for n, v in novo.items()])
        cod, _ = codigo(zip_novo)
        if cod is not None and cod.startswith("EXCECAO"):
            estranhos += 1
    checa_igual(estranhos, 0, "120 content.xml com bytes trocados: nenhuma excecao solta")


def base_content() -> bytes:
    return partes_odt(odt("<text:p>x</text:p>"))["content.xml"]


# -- exportar com perda: avisos do escritor -----------------------------------------------------

def testar_avisos_de_exportacao() -> None:
    secao("exportar: o que o .odt nao leva vira aviso")
    docx = fx.docx_com_objetos()
    original, _ = ler_docx(docx)
    dados, avisos = escritor_odt.escrever(original)
    codigos = {a.codigo for a in avisos}
    checa(bool(codigos) and all(c.startswith("ODT_EXP_") for c in codigos),
          f"documento com objetos exporta avisando: {sorted(codigos)}")
    checa(all(a.texto for a in avisos), "todo aviso tem texto")
    volta, _ = ler(dados)
    checa(len(textos(volta)) > 0, "e o .odt gerado abre")
    # Caractere de controle invalido no XML: removido, com aviso, e o .odt segue valido.
    doc = Documento(paragrafos=[Paragrafo(runs=[Run("a\x01b\x0bc")])])
    dados, avisos = escritor_odt.escrever(doc)
    volta, _ = ler(dados)
    checa_igual(textos(volta), ["abc"], "caractere de controle removido do texto")
    checa("ODT_EXP_CONTROLE" in {a.codigo for a in avisos}, "e avisado")
    # Documento vazio e documento grande.
    volta, _ = ler(escritor_odt.escrever(Documento())[0])
    checa(textos(volta) in ([], [""]), "documento vazio exporta e abre")
    longo = Documento(paragrafos=[Paragrafo(runs=[Run(f"linha {i} " * 20)]) for i in range(3000)])
    inicio = time.perf_counter()
    volta, _ = ler(escritor_odt.escrever(longo)[0])
    checa_igual(len(textos(volta)), 3000, "3000 paragrafos voltam")
    checa(time.perf_counter() - inicio < 20, "ida e volta de 3000 paragrafos em tempo razoavel")


# -- oraculo externo (opcional) ---------------------------------------------------------------

def testar_oraculo() -> None:
    secao("oraculo: LibreOffice, se instalado")
    soffice = shutil.which("soffice") or shutil.which("soffice.exe")
    for candidato in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        soffice = soffice or (candidato if os.path.exists(candidato) else None)
    if not soffice:
        print("  PULADO LibreOffice nao esta instalado (a suite nao depende dele)")
        return
    with pasta_temporaria() as pasta:
        alvo = pasta / "amostra.odt"
        alvo.write_bytes(escritor_odt.escrever(fx.documento_completo())[0])
        saida = pasta / "txt"
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "txt:Text", "--outdir",
                            str(saida), str(alvo)], check=True, timeout=120,
                           capture_output=True)
        except (OSError, subprocess.SubprocessError) as erro:
            checa(False, f"LibreOffice nao converteu o .odt exportado: {erro}")
            return
        texto = (saida / "amostra.txt").read_text(encoding="utf-8-sig")
        checa("ação, coração" in texto and "marcador um" in texto, "o LibreOffice leu o texto")


# -- interface ----------------------------------------------------------------------------------

@contextlib.contextmanager
def dialogos(**substitutos):
    originais = {nome: getattr(dialogos_modais, nome) for nome in substitutos}
    for nome, funcao in substitutos.items():
        setattr(dialogos_modais, nome, funcao)
    try:
        yield
    finally:
        for nome, funcao in originais.items():
            setattr(dialogos_modais, nome, funcao)


def fechar_tudo(gerente: GerenteDeJanelas) -> None:
    with dialogos(pedir_descartar=lambda *_a: "descartar"):
        for janela in gerente.janelas():
            janela.close()
    drenar_eventos()


def testar_interface() -> None:
    secao("interface: filtros, comando e menu Exportar")
    checa("*.odt" in dialogos_modais.FILTRO_ABRIR and "*.docx" in dialogos_modais.FILTRO_ABRIR,
          "o dialogo Abrir aceita .docx e .odt")
    checa("*.odt" in dialogos_modais.FILTRO_ODT, "filtro de exportar .odt")
    checa("exportar_odt" in comandos.ARQUIVO, "exportar_odt e' comando de arquivo")

    configuracao.caminho().unlink(missing_ok=True)
    gerente = GerenteDeJanelas(configuracao.padrao())
    janela = gerente.novo()
    nomes = [a.text() for a in janela.botao_arquivo.menu_exportar().actions()]
    checa("OpenDocument (.odt)..." in nomes, "o menu Exportar tem OpenDocument (.odt)")
    fechar_tudo(gerente)

    secao("interface: abrir .odt cria janela sem caminho; Salvar pergunta por .docx")
    with pasta_temporaria() as pasta:
        corpo = ('<text:p>primeiro <text:span text:style-name="T1">negrito</text:span></text:p>'
                 '<text:p><draw:frame text:anchor-type="paragraph" svg:width="1cm" '
                 'svg:height="1cm"><draw:text-box><text:p>caixa</text:p></draw:text-box>'
                 '</draw:frame></text:p>')
        auto = ('<style:style style:name="T1" style:family="text"><style:text-properties '
                'fo:font-weight="bold"/></style:style>')
        origem = pasta / "entrada.odt"
        origem.write_bytes(odt(corpo, auto=auto))
        gerente = GerenteDeJanelas(configuracao.padrao())
        mensagens: list[str] = []
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            janela = gerente.abrir(str(origem))
        checa(janela is not None and not mensagens, f"abriu sem mensagem de recusa: {mensagens}")
        checa(janela.caminho is None, "o documento aberto de .odt nao tem caminho")
        checa("entrada" in janela.windowTitle() and ".odt" in janela.windowTitle(),
              f"o titulo mostra a origem: {janela.windowTitle()}")
        codigos = [a.codigo for a in janela.barra_aviso.avisos()]
        checa("ODT_IMPORTADO" in codigos and "ODT_CAIXAS" in codigos,
              f"a faixa amarela lista o que foi e o que nao foi convertido: {codigos}")
        checa(not janela.sujo(), "recem aberto, sem alteracao")
        checa("primeiro negrito" in janela.painel.toPlainText(), "o texto esta' na tela")

        sugestoes: list[str] = []
        destino = pasta / "saida.docx"
        perguntas: list[list[str]] = []

        def pedir(_p, sugestao):
            sugestoes.append(sugestao)
            return str(destino)

        with dialogos(pedir_salvar_arquivo=pedir,
                      pedir_perda=lambda _p, _n, linhas: perguntas.append(linhas) or "salvar"):
            checa(janela.salvar(), "Salvar num documento vindo de .odt funciona")
        checa(len(sugestoes) == 1 and sugestoes[0].endswith(".docx") and "entrada" in sugestoes[0],
              f"Salvar pergunta por um .docx: {sugestoes}")
        checa(len(perguntas) == 1 and any("caixa" in x for x in perguntas[0]),
              "a perda (caixa de texto) foi confirmada antes de gravar")
        checa(origem.read_bytes()[:2] == b"PK" and destino.exists(), ".docx novo gravado")
        modelo, _ = ler_docx(destino.read_bytes())
        checa("primeiro negrito" in " ".join(textos(modelo)), "o .docx gravado tem o texto")
        checa_igual(janela.caminho, destino, "depois de salvar o documento passa a ter o caminho")
        checa(any(r.negrito for p in modelo.paragrafos for r in p.runs), "e o negrito")
        fechar_tudo(gerente)

        secao("interface: Exportar > OpenDocument grava o .odt, que abre de volta")
        docx = pasta / "relatorio.docx"
        docx.write_bytes(fx.bytes_de(fx.documento_com_tabela_e_imagem()))
        janela = gerente.abrir(str(docx))
        alvo = pasta / "relatorio.odt"
        sugeridos: list[str] = []
        avisos_tela: list[str] = []
        with dialogos(pedir_salvar_odt=lambda _p, s: sugeridos.append(s) or str(alvo),
                      mostrar_detalhes=lambda _p, _t, texto: avisos_tela.append(texto)):
            janela.comandos.acao("exportar_odt").trigger()
        checa(alvo.exists(), "o .odt foi gravado")
        checa(sugeridos and sugeridos[0].endswith("relatorio.odt"),
              f"nome sugerido a partir do documento: {sugeridos}")
        checa(not janela.sujo() and janela.caminho == docx.resolve(),
              "exportar nao suja nem troca o caminho do documento")
        volta, _ = ler(alvo.read_bytes())
        checa("Tabelas e imagens" in textos(volta)[0], "o .odt exportado abre de volta")
        checa("relatorio.odt" in janela.statusBar().currentMessage(), "mensagem na barra de status")
        # Destino impossivel: aviso, sem excecao e sem arquivo.
        avisados: list[str] = []
        with dialogos(pedir_salvar_odt=lambda _p, _s: str(pasta / "nao" / "existe" / "x.odt"),
                      avisar=lambda _p, _t, texto: avisados.append(texto)):
            checa(not janela.exportar_odt() and len(avisados) == 1,
                  "pasta inexistente: aviso ao usuario, sem excecao")
        with dialogos(pedir_salvar_odt=lambda _p, _s: None):
            checa(not janela.exportar_odt(), "cancelar o dialogo nao grava nada")
        # Exportar um .odt que ja' existe: a troca e' atomica e o antigo some so' no fim.
        alvo.write_bytes(b"antigo")
        with dialogos(pedir_salvar_odt=lambda _p, _s: str(alvo),
                      mostrar_detalhes=lambda *_a: None):
            checa(janela.exportar_odt(), "exportar por cima de um .odt existente")
        checa(alvo.read_bytes()[:2] == b"PK", "o arquivo antigo foi substituido por inteiro")
        fechar_tudo(gerente)

        secao("interface: extensoes recusadas continuam recusadas, com mensagem")
        recusados = {"modelo.ott": "OpenDocument", "plano.fodt": ".fodt", "texto.txt": ".docx e .odt"}
        mensagens.clear()
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            for nome, trecho in recusados.items():
                arquivo = pasta / nome
                arquivo.write_bytes(b"x")
                mensagens.clear()
                checa(gerente.abrir(str(arquivo)) is None and len(mensagens) == 1
                      and trecho in mensagens[0], f"{nome}: recusado citando '{trecho}'")
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            ruim = pasta / "ruim.odt"
            ruim.write_bytes(b"nao e' zip")
            mensagens.clear()
            checa(gerente.abrir(str(ruim)) is None and len(mensagens) == 1,
                  ".odt invalido vira mensagem e nao abre janela")
        checa_igual(gerente.janelas(), [], "nenhuma janela sobrou")

    secao("gravacao: a releitura confere o .odt antes da troca")
    with pasta_temporaria() as pasta:
        alvo = pasta / "a.odt"
        alvo.write_bytes(b"original")
        dados = escritor_odt.escrever(fx.documento_completo())[0]
        gravacao.gravar_bytes(alvo, dados, conferir=ler)
        checa_igual(alvo.read_bytes(), dados, "gravou o .odt conferido")
        try:
            gravacao.gravar_bytes(alvo, b"lixo", conferir=ler)
            checa(False, "conferencia deveria recusar bytes que nao sao .odt")
        except ErroDocx:
            checa_igual(alvo.read_bytes(), dados, "falha na conferencia: o arquivo ficou intacto")


def main() -> int:
    testar_pacote()
    testar_ida_e_volta()
    testar_leitor()
    testar_seguranca()
    testar_avisos_de_exportacao()
    testar_oraculo()
    testar_interface()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
