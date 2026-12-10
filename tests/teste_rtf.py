"""Exportar e abrir Rich Text Format (.rtf).

- escritor: ASCII puro, `\\uN?`, grupos balanceados, fontes, cores, tabelas com mesclas, `\\pict` com
  hexadecimal, campo HYPERLINK, cabecalho e rodape, papel e margens, saida deterministica;
- ida e volta: documento -> .rtf -> documento (texto, formatacao efetiva, listas, tabelas, imagens,
  links, cabecalho e rodape, papel);
- leitor: .rtf montado a mao (paginas de codigos, `\\uN` com `\\ucN`, destinos ignoraveis, estilos,
  listas, imagens, campos) e o que nao se converte vira aviso, nunca perda em silencio;
- seguranca: .rtf de terceiros e' dado (objetos OLE, modelo e fonte de dados, aninhamento
  profundo, palavras e numeros gigantes, imagem enorme, tempo linear, fuzz com semente fixa);
- interface: abrir sem caminho (Salvar pergunta pelo .docx), Exportar > Rich Text Format, filtros.

Nenhum documento real: tudo e' montado em memoria.
"""

from __future__ import annotations

import contextlib
import pathlib
import random
import time

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, resumir,
                       secao)
import fixtures_docx as fx

preparar_qt()

from editdoc import configuracao  # noqa: E402
from editdoc.armazenamento import gravacao  # noqa: E402
from editdoc.formato_docx.erros import ErroDocx  # noqa: E402
from editdoc.formato_docx.leitor import ler as ler_docx  # noqa: E402
from editdoc.formato_rtf import escritor as escritor_rtf  # noqa: E402
from editdoc.formato_rtf.erros import ErroRtf  # noqa: E402
from editdoc.formato_rtf.leitor import ler  # noqa: E402
from editdoc.interface import comandos, dialogos_modais  # noqa: E402
from editdoc.interface.gerente import GerenteDeJanelas  # noqa: E402
from editdoc.modelo import numeracao as mod_numeracao  # noqa: E402
from editdoc.modelo import protecao  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run, Tabela, paragrafos_de  # noqa: E402
from editdoc.ponte_qt import links as links_qt  # noqa: E402

PNG = fx.png(30, 30, (30, 120, 220))
JPEG_MINIMO = (b"\xff\xd8\xff\xe0\x00\x10JFIF\x00\x01\x01\x00\x00\x01\x00\x01\x00\x00"
               b"\xff\xc0\x00\x0b\x08\x00\x10\x00\x20\x01\x01\x11\x00\xff\xd9")


# -- montagem de .rtf a mao --------------------------------------------------------------------

def rtf(corpo: str = "", cab: str = "", cp: int = 1252) -> bytes:
    """Um .rtf pequeno: cabecalho padrao (Arial, uma cor vermelha), `cab` extra e o corpo."""
    return (f"{{\\rtf1\\ansi\\ansicpg{cp}\\deff0{{\\fonttbl{{\\f0\\fswiss Arial;}}"
            "{\\f1\\fmodern Courier New;}{\\f2\\fnil\\fcharset2 Symbol;}}"
            f"{{\\colortbl;\\red255\\green0\\blue0;\\red0\\green0\\blue255;}}{cab}{corpo}}}"
            ).encode("latin-1")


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


def codigos(avisos) -> list[str]:
    return [a.codigo for a in avisos]


def corpo_de(dados: bytes):
    doc, av = ler(dados)
    return doc, codigos(av)


# -- resumo comparavel (ida e volta) -----------------------------------------------------------

def _runs(p: Paragrafo) -> list:
    """Os trechos com a formatacao EFETIVA: False e None valem o mesmo (o leitor tira do trecho o
    que o estilo ja' dava), e trechos vizinhos iguais se juntam."""
    saida: list[list] = []
    for r in p.runs:
        chave = [bool(r.negrito), bool(r.italico), bool(r.sublinhado), bool(r.tachado),
                 bool(r.subscrito), bool(r.sobrescrito), r.tamanho_meio_pt, r.fonte, r.cor_hex,
                 (r.link.url, r.link.ancora) if r.link is not None else None,
                 (len(r.imagem.dados), r.imagem.largura_emu, r.imagem.altura_emu)
                 if r.imagem is not None else None]
        if saida and saida[-1][1:] == chave and r.imagem is None:
            saida[-1][0] += r.texto
        else:
            saida.append([r.texto] + chave)
    return [tuple(x) for x in saida]


def _rotulo(rot) -> str | None:
    if rot is None:
        return None
    return "•" if rot.texto == "" else rot.texto


def resumo(doc: Documento) -> list:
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
        alin = None if b.alinhamento in (None, "esquerda") else b.alinhamento
        return ("p", _runs(b), alin, b.recuo_esquerdo_tw, b.recuo_primeira_linha_tw,
                b.quebra_antes, b.estilo, _rotulo(rot), *espacos)

    return [bloco(b, False) for b in doc.paragrafos]


def ida_e_volta(doc: Documento):
    """(original lido do .docx, volta lida do .rtf, avisos de exportar, avisos de abrir)."""
    original, _ = ler_docx(fx.bytes_de(doc))
    dados, av_exp = escritor_rtf.escrever(original)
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
    checa_igual(codigos(av_exp), [], f"{rotulo}: nada foi perdido na exportacao")


def nivel_de_chaves(dados: bytes) -> tuple[int, int]:
    """(profundidade final, menor profundidade) dos `{` e `}` que nao estao escapados."""
    texto = dados.decode("ascii")
    nivel = menor = i = 0
    while i < len(texto):
        c = texto[i]
        if c == "\\":
            i += 2
            continue
        if c == "{":
            nivel += 1
        elif c == "}":
            nivel -= 1
            menor = min(menor, nivel)
        i += 1
    return nivel, menor


# -- escritor ----------------------------------------------------------------------------------

def testar_escritor() -> None:
    secao("escritor: ASCII puro, chaves balanceadas, estrutura do RTF 1.9")
    doc = fx.documento_com_tabela_e_imagem()
    dados, avisos = escritor_rtf.escrever(doc)
    checa(dados.isascii(), "a saida e' ASCII puro")
    checa(dados.startswith(b"{\\rtf1\\ansi\\ansicpg1252"), "cabecalho {\\rtf1\\ansi\\ansicpg1252")
    checa_igual(nivel_de_chaves(dados), (0, 0), "grupos balanceados (nenhum fecho a mais)")
    texto = dados.decode("ascii")
    for palavra in ("{\\fonttbl", "{\\colortbl", "{\\stylesheet", "\\trowd", "\\cellx", "\\clmgf",
                    "\\clmrg", "\\clvmgf", "\\clvmrg", "\\pngblip", "\\row", "\\cell"):
        checa(palavra in texto, f"o .rtf tem {palavra}")
    checa(codigos(avisos) == ["RTF_EXP_TABELA_ANINHADA"],
          f"a tabela dentro de tabela vira aviso: {codigos(avisos)}")
    checa_igual(escritor_rtf.escrever(doc, agora="2026-01-01T00:00:00")[0],
                escritor_rtf.escrever(doc, agora="2026-01-01T00:00:00")[0],
                "a mesma entrada com a mesma data da' os mesmos bytes")

    secao("escritor: Unicode, escapes e controles")
    d = Documento(paragrafos=[Paragrafo(runs=[Run(
        "ação \u20ac \U0001F600 {chaves} \\barra\\ 100%\ttab\nlinha \u00a0\u00ad\u2011")])])
    dados, _ = escritor_rtf.escrever(d)
    texto = dados.decode("ascii")
    checa("\\u231?" in texto and "\\u8364?" in texto, "ç e € como \\uN?")
    checa("\\u-10179?\\u-8704?" in texto, "fora do plano basico: par substituto com sinal")
    checa("\\{chaves\\}" in texto and "\\\\barra\\\\" in texto, "chaves e barra escapadas")
    checa("\\tab " in texto and "\\line " in texto, "tabulacao e quebra de linha")
    volta, _ = ler(dados)
    checa_igual(textos(volta)[0], "ação \u20ac \U0001F600 {chaves} \\barra\\ 100%\ttab\nlinha "
                "\u00a0\u00ad\u2011", "o texto volta igual, inclusive espaco rigido e hifens")

    secao("escritor: fonte, cor e tamanho na tabela e na folha de estilos")
    d = Documento(paragrafos=[Paragrafo(runs=[Run("a", fonte="Courier New", cor_hex="C00000",
                                                  tamanho_meio_pt=36)])])
    texto = escritor_rtf.escrever(d)[0].decode("ascii")
    checa("Courier New;" in texto, "a fonte esta' na tabela de fontes")
    checa("\\red192\\green0\\blue0;" in texto, "a cor esta' na tabela de cores")
    checa("\\fs36" in texto, "o tamanho vai em meios pontos")

    secao("escritor: papel, margens, cabecalho e rodape, titulo e autor")
    d = fx.documento_com_cabecalhos(3)
    original, _ = ler_docx(fx.bytes_de(d))
    original.criado_em = original.modificado_em = None
    texto = escritor_rtf.escrever(original, agora="2026-01-02T03:04:05")[0].decode("ascii")
    for palavra in ("\\paperw", "\\paperh", "\\margl", "\\margt", "\\headerr", "\\headerl",
                    "\\headerf", "\\footerr", "\\facingp", "\\titlepg", "\\fldinst PAGE",
                    "\\fldinst NUMPAGES"):
        checa(palavra in texto, f"o .rtf tem {palavra}")
    checa("\\yr2026\\mo1\\dy2" in texto, "a data de modificacao vai no \\info")
    texto = escritor_rtf.escrever(fx.documento_completo())[0].decode("ascii")
    checa("{\\title Amostra do EditDoc}" in texto and "{\\author Teste}" in texto,
          "titulo e autor no \\info")

    secao("escritor: hiperlink e imagem")
    original, _ = ler_docx(fx.docx_com_links())
    texto = escritor_rtf.escrever(original)[0].decode("ascii")
    checa("{\\field{\\*\\fldinst HYPERLINK \"" in texto and "{\\fldrslt" in texto,
          "link externo como campo HYPERLINK")
    checa("HYPERLINK \\\\l \"" in texto or "\\\\l \"" in texto, "link interno com \\l")
    texto = escritor_rtf.escrever(fx.documento_com_tabela_e_imagem())[0].decode("ascii")
    checa("\\picwgoal" in texto and "\\pichgoal" in texto, "tamanho da imagem em twips")
    hexa = texto[texto.index("\\pngblip"):]
    hexa = hexa[hexa.index("\n") + 1:hexa.index("}")].replace("\n", "")
    checa(bytes.fromhex(hexa)[:8] == b"\x89PNG\r\n\x1a\n", "o PNG vai em hexadecimal")


# -- ida e volta -------------------------------------------------------------------------------

def testar_ida_e_volta() -> None:
    secao("ida e volta: documento -> .rtf -> documento")
    comparar(fx.documento_completo(), "documento completo")
    comparar(fx.documento_com_formatos_mistos(), "formatos mistos (None, False, True)")
    comparar(fx.documento_com_numeracao_separada(), "numeracao separada recomeca em 1")
    original, volta, _e, av = ida_e_volta(fx.documento_com_tabela_e_imagem())
    checa_igual(codigos(av), ["RTF_IMPORTADO"], "so' o aviso informativo ao abrir")
    checa(not av[0].perde_ao_salvar, "o aviso de importacao nao e' perda")
    t1 = [b for b in original.paragrafos if isinstance(b, Tabela)][0]
    t2 = [b for b in volta.paragrafos if isinstance(b, Tabela)][0]
    checa_igual([[(c.colunas, c.mescla_vertical, c.sombreamento_hex, c.alinhamento_vertical)
                  for c in ln.celulas] for ln in t2.linhas],
                [[(c.colunas, c.mescla_vertical, c.sombreamento_hex, c.alinhamento_vertical)
                  for c in ln.celulas] for ln in t1.linhas], "tabela: mesclas, fundo e alinhamento")
    checa_igual(t2.colunas_tw, t1.colunas_tw, "tabela: largura das colunas")
    checa_igual([ln.cabecalho for ln in t2.linhas], [ln.cabecalho for ln in t1.linhas],
                "tabela: linha de cabecalho")
    checa_igual([ln.altura_tw for ln in t2.linhas], [ln.altura_tw for ln in t1.linhas],
                "tabela: altura de linha")
    checa_igual(textos(volta), textos(original), "texto de tudo, inclusive da tabela aninhada")
    checa(not any(isinstance(b, Tabela) for c in t2.linhas[1].celulas for b in c.blocos),
          "a tabela aninhada vira paragrafos na celula (e o aviso diz isso)")
    imagens = [r.imagem for p in paragrafos_de(volta.paragrafos) for r in p.runs if r.imagem]
    originais = [r.imagem for p in paragrafos_de(original.paragrafos) for r in p.runs if r.imagem]
    checa_igual([(i.dados, i.largura_emu, i.altura_emu, i.descricao) for i in imagens],
                [(i.dados, i.largura_emu, i.altura_emu, i.descricao) for i in originais],
                "imagens: bytes, tamanho e descricao")
    checa_igual((volta.titulo, volta.autor), (original.titulo, original.autor), "titulo e autor")

    secao("ida e volta: links, notas, cabecalho e rodape, estilos, campos (de .docx do Word)")
    casos = {"links": fx.docx_com_links(), "notas": fx.docx_com_notas(),
             "cabecalhos": fx.bytes_de(fx.documento_com_cabecalhos(3)),
             "estilos": fx.docx_com_estilos_do_word(), "campos": fx.docx_com_campos(),
             "secoes": fx.docx_com_secoes()}
    for nome, docx in casos.items():
        original, _ = ler_docx(docx)
        dados, av_exp = escritor_rtf.escrever(original)
        volta, _ = ler(dados)
        checa_igual(textos(volta), textos(original), f"{nome}: o texto volta igual")
        if nome == "links":
            def links(d):
                return [(r.link.url, r.link.ancora) for p in paragrafos_de(d.paragrafos)
                        for r in p.runs if r.link]
            checa_igual(links(volta), links(original), "links externos, e-mail e marcador voltam")
            checa(len(links(volta)) >= 3, "o documento tinha links")
        if nome == "notas":
            checa("RTF_EXP_NOTAS" in codigos(av_exp), "notas: o aviso de exportacao diz que ficam de fora")
        if nome == "secoes":
            checa("RTF_EXP_SECOES" in codigos(av_exp), "secoes: o aviso diz que viram quebras")
        if nome == "cabecalhos":
            def cheios(faixas):
                return sorted(k for k, v in faixas.items()
                              if any(p.runs for p in paragrafos_de(v)))
            checa_igual(cheios(volta.cabecalhos), cheios(original.cabecalhos), "cabecalhos")
            checa_igual(cheios(volta.rodapes), cheios(original.rodapes), "rodapes")
            checa_igual({k: textos_faixa(v) for k, v in volta.cabecalhos.items()},
                        {k: textos_faixa(v) for k, v in original.cabecalhos.items()},
                        "texto dos cabecalhos")
            campos = [r.campo for p in paragrafos_de(volta.rodapes["padrao"]) for r in p.runs
                      if r.campo is not None]
            checa(len(campos) >= 2, "PAGE e NUMPAGES voltam como campos do rodape")
            for a in ("margem_sup_tw", "margem_inf_tw", "margem_esq_tw", "margem_dir_tw",
                      "largura_tw", "altura_tw", "paisagem", "primeira_diferente",
                      "pares_impares"):
                checa_igual(getattr(volta.pagina, a), getattr(original.pagina, a), f"papel: {a}")
        if nome == "estilos":
            ids = {p.estilo for p in paragrafos_de(original.paragrafos) if p.estilo}
            checa(len(ids) >= 1, "o documento usa estilo")

    secao("ida e volta: papel paisagem e margens")
    d = Documento(paragrafos=[Paragrafo(runs=[Run("x")])])
    d.pagina = type(d.pagina)(largura_tw=16838, altura_tw=11906, paisagem=True,
                              margem_sup_tw=900, margem_inf_tw=800, margem_esq_tw=700,
                              margem_dir_tw=600)
    dados, _ = escritor_rtf.escrever(d)
    checa(b"\\landscape" in dados, "paisagem: \\landscape")
    volta, _ = ler(dados)
    checa_igual((volta.pagina.largura_tw, volta.pagina.altura_tw, volta.pagina.paisagem),
                (16838, 11906, True), "paisagem volta")
    checa_igual((volta.pagina.margem_sup_tw, volta.pagina.margem_inf_tw,
                 volta.pagina.margem_esq_tw, volta.pagina.margem_dir_tw), (900, 800, 700, 600),
                "margens voltam")

    secao("ida e volta: objetos do Word ficam de fora, com aviso")
    original, _ = ler_docx(fx.docx_com_objetos())
    dados, av_exp = escritor_rtf.escrever(original)
    checa("RTF_EXP_OBJETOS" in codigos(av_exp), "caixa, forma e grafico: aviso de objetos")
    checa(ler(dados)[0] is not None, "e o .rtf resultante abre")


def textos_faixa(blocos) -> list[str]:
    return ["".join(r.texto for r in p.runs) for p in paragrafos_de(blocos)]


# -- leitor: RTF feito a mao -------------------------------------------------------------------

def testar_leitor() -> None:
    secao("leitor: texto, acentos (\\'hh), formatacao de caractere e de paragrafo")
    doc, cod = corpo_de(rtf(
        r"\pard\qc\b Ol\'e1 \i mundo\i0\b0\par \pard\cf1\f1\fs30 vermelho\cf0\plain\par "
        r"\pard\li720\fi-360\sb120\sa60\sl360\slmult1\ul sub\ulnone\strike t\strike0\super s"
        r"\nosupersub\sub b\par"))
    p1, p2, p3 = doc.paragrafos
    checa_igual("".join(r.texto for r in p1.runs), "Olá mundo", "\\'e1 vira á (cp1252)")
    checa_igual(p1.alinhamento, "centro", "\\qc")
    checa(p1.runs[0].negrito and not p1.runs[-1].italico is None and p1.runs[-1].italico,
          "negrito e italico ligados e desligados")
    checa(p2.runs[0].fonte == "Courier New" and p2.runs[0].tamanho_meio_pt == 30
          and p2.runs[0].cor_hex == "FF0000", "fonte, tamanho e cor")
    checa(p2.alinhamento is None or p2.alinhamento == "esquerda", "\\pard zera o alinhamento")
    checa_igual((p3.recuo_esquerdo_tw, p3.recuo_primeira_linha_tw, p3.espaco_antes_tw,
                 p3.espaco_depois_tw, p3.espacamento_linha_pct), (720, -360, 120, 60, 150),
                "recuos, espacamentos e entrelinha (\\sl360\\slmult1 = 1,5)")
    r = p3.runs
    checa(r[0].sublinhado and r[1].tachado and r[2].sobrescrito and r[3].subscrito,
          "sublinhado, tachado, sobrescrito e subscrito")
    checa_igual(cod, ["RTF_IMPORTADO"], "nenhum aviso alem do informativo")

    secao("leitor: \\uN com \\ucN, simbolos, tabulacao e quebra de linha")
    doc, cod = corpo_de(rtf(r"a\u960 ?b\u-3913 ?c\uc2\u8364 xxd\uc0\u233 e\tab f\line g\~h\_i"
                            r"\emdash \bullet \lquote \rdblquote \endash x"))
    t = textos(doc)[0]
    checa(t.startswith("aπb\uf0b7c€d" "é" "e\tf\ng\u00a0h\u2011i"), f"unicode e simbolos: {t!r}")
    checa("—" in t and "•" in t and "‘" in t and "”" in t and "–" in t, "\\emdash, \\bullet, aspas")
    doc, _ = corpo_de(rtf(r"\u8364\'80 e \'e9"))
    checa_igual(textos(doc)[0], "€ e é", "\\uN pula o \\'hh de reserva (\\uc1)")

    secao("leitor: paginas de codigos (\\ansicpg) e fonte de simbolos")
    doc, _ = corpo_de(rtf(r"\'cf\'f0\'e8\'e2\'e5\'f2", cp=1251))
    checa_igual(textos(doc)[0], "Привет", "cp1251 (cirilico)")
    doc, _ = corpo_de(rtf(r"\'e9\'f1", cp=1250))
    checa_igual(textos(doc)[0], "éń", "cp1250")
    doc, cod = corpo_de(rtf(r"\'e9", cp=999999))
    checa_igual(textos(doc)[0], "é", "pagina de codigos desconhecida cai no cp1252")

    secao("leitor: estilos (\\s, \\sbasedon, \\cs) e heranca")
    cab = (r"{\stylesheet{\s0\snext0 Normal;}{\s1\sbasedon0\snext0\qc\b\fs40 heading 1;}"
           r"{\s2\sbasedon1\snext0\i Meu estilo;}{\*\cs3\additive\ul Destaque;}}")
    doc, _ = corpo_de(rtf(r"\pard\s1 Titulo\par \pard\s2 Filho\par \pard\s0 Normal {\cs3 enf}\par",
                          cab=cab))
    p1, p2, p3 = doc.paragrafos
    checa(p1.estilo is not None and doc.estilos.itens[p1.estilo].nome in ("heading 1", "Heading 1"),
          f"\\s1 e' o estilo Titulo 1: {p1.estilo}")
    checa(p2.estilo is not None and p2.estilo != p1.estilo, "\\s2 e' outro estilo")
    ef, _ = doc.estilos.resolver_paragrafo(p2.estilo)
    checa_igual(ef.get("alinhamento"), "centro", "o estilo filho herda o alinhamento do pai")
    car = doc.estilos.resolver_caractere(p2.estilo)
    checa(car.get("negrito") and car.get("italico"), "e herda o negrito e soma o italico")
    checa(p3.estilo in (None, doc.estilos.id_padrao()), "\\s0 e' o estilo padrao")
    checa(any(r.estilo for r in p3.runs), "\\cs3 vira estilo de caractere do trecho")

    secao("leitor: tabela (\\trowd, \\cellx, \\clmgf, \\clvmgf, fundo)")
    celulas = (r"\trowd\trgaph108\clcbpat1\cellx2000\clmgf\cellx4000\clmrg\cellx6000"
               r"\clvmgf\cellx8000\intbl A\cell B\cell \cell V\cell\row"
               r"\trowd\trgaph108\cellx2000\cellx4000\cellx6000\clvmrg\cellx8000"
               r"\intbl C\cell D\cell E\cell \cell\row\pard depois\par")
    doc, cod = corpo_de(rtf(celulas, cab=""))
    tab = doc.paragrafos[0]
    checa(isinstance(tab, Tabela), "virou tabela")
    checa_igual(len(tab.linhas), 2, "duas linhas")
    l1, l2 = tab.linhas
    checa_igual([c.colunas for c in l1.celulas], [1, 2, 1], "\\clmgf/\\clmrg mescla na horizontal")
    checa(l1.celulas[0].sombreamento_hex == "FF0000", "\\clcbpat da' o fundo da celula")
    checa(l1.celulas[2].mescla_vertical == "inicio" and l2.celulas[3].mescla_vertical == "continua",
          "\\clvmgf/\\clvmrg mescla na vertical")
    checa_igual(list(tab.colunas_tw), [2000, 2000, 2000, 2000], "largura das colunas")
    checa_igual(textos(doc)[-1], "depois", "o paragrafo depois da tabela")
    doc, _ = corpo_de(rtf(r"\trowd\cellx1000\intbl a\par\intbl\par\intbl b\cell\row"))
    tab = doc.paragrafos[0]
    checa_igual(textos_faixa(tab.linhas[0].celulas[0].blocos), ["a", "", "b"],
                "paragrafos dentro da celula")

    secao("leitor: tabela aninhada (\\itap) vira paragrafos, com aviso")
    doc, cod = corpo_de(rtf(
        r"\trowd\cellx3000\intbl fora\par\itap2 \trowd\cellx1000\intbl\itap2 dentro\nestcell"
        r"\nestrow\pard\intbl\itap1 fim\cell\row"))
    checa("RTF_TABELA_ANINHADA" in cod, f"avisa da tabela aninhada: {cod}")
    checa("dentro" in " ".join(textos(doc)), "o texto de dentro nao se perde")

    secao("leitor: listas (\\listtable, \\listoverridetable, \\ls, \\ilvl) e \\listtext")
    lista = (r"{\*\listtable{\list\listtemplateid1"
             r"{\listlevel\levelnfc23\levelnfcn23\leveljc0\levelstartat1{\leveltext\'01\'b7;}"
             r"{\levelnumbers;}\f2\fi-360\li720}\listid1}"
             r"{\list\listtemplateid2{\listlevel\levelnfc0\levelnfcn0\leveljc0\levelstartat3"
             r"{\leveltext\'02\'00.;}{\levelnumbers\'01;}\fi-360\li720}"
             r"{\listlevel\levelnfc4\levelnfcn4\leveljc0\levelstartat1{\leveltext\'02\'01.;}"
             r"{\levelnumbers\'01;}\fi-360\li1440}\listid2}}"
             r"{\*\listoverridetable{\listoverride\listid1\listoverridecount0\ls1}"
             r"{\listoverride\listid2\listoverridecount0\ls2}"
             r"{\listoverride\listid2\listoverridecount0\ls3}"
             r"{\listoverride\listid2\listoverridecount1{\lfolevel\listoverridestartat"
             r"\levelstartat7}\ls4}}")
    corpo = (r"\pard\ls1\ilvl0 ponto\par \pard\ls2\ilvl0 tres\par \pard\ls2\ilvl1 sub\par "
             r"\pard\ls2\ilvl0 quatro\par \pard sem\par \pard\ls3\ilvl0 outra\par "
             r"\pard\ls4\ilvl0 sete\par "
             r"\pard\ls1\ilvl0{\listtext\pard\plain\f2 \u61623 ?\tab}com listtext\par")
    doc, cod = corpo_de(rtf(corpo, cab=lista))
    rot = mod_numeracao.rotulos_do_documento(doc)
    paras = list(paragrafos_de(doc.paragrafos))
    rotulos = [rot[id(p)].texto if id(p) in rot else None for p in paras]
    checa_igual([_rotulo_texto(x) for x in rotulos],
                ["•", "3.", "a.", "4.", None, "5.", "7.", "•"],
                "marcador, numeracao a partir de 3, sub-nivel em letras, mesma lista continua "
                "e \\listoverridestartat recomeca em 7")
    checa_igual(textos(doc)[-1], "com listtext", "o \\listtext nao entra no texto")
    checa("RTF_LISTA" not in cod, "nenhum aviso de lista")

    secao("leitor: imagem PNG e JPEG (\\pict), EMF ignorado com aviso")
    hexa = PNG.hex()
    doc, cod = corpo_de(rtf(r"{\pict\pngblip\picw530\pich530\picwgoal1500\pichgoal750 " + hexa
                            + "}depois"))
    im = [r.imagem for p in doc.paragrafos for r in p.runs if r.imagem]
    checa(len(im) == 1 and im[0].dados == PNG and im[0].formato == "png", "PNG lido, bytes iguais")
    checa_igual((im[0].largura_emu, im[0].altura_emu), (1500 * 635, 750 * 635),
                "tamanho pelo \\picwgoal e \\pichgoal")
    doc, cod = corpo_de(rtf(r"{\pict\jpegblip\picscalex50\picscaley50\picwgoal2000\pichgoal1000 "
                            + JPEG_MINIMO.hex() + "}"))
    im = [r.imagem for p in doc.paragrafos for r in p.runs if r.imagem]
    checa(len(im) == 1 and im[0].formato == "jpeg", "JPEG lido")
    checa_igual(im[0].largura_emu, 1000 * 635, "escala de 50% aplicada")
    doc, cod = corpo_de(rtf(r"{\pict\emfblip\picwgoal1000\pichgoal1000 0102030405}x"))
    checa("RTF_IMAGEM" in cod and not any(r.imagem for p in doc.paragrafos for r in p.runs),
          "EMF nao e' convertido e vira aviso")
    doc, cod = corpo_de(rtf(r"{\pict\pngblip\picwgoal1000\pichgoal1000 ZZZZ0102}x"))
    checa("RTF_IMAGEM" in cod, "hexadecimal que nao e' PNG: aviso, sem excecao")
    doc, cod = corpo_de(rtf(r"{\*\shppict{\pict\pngblip " + hexa + r"}}{\nonshppict{\pict\wmetafile8 "
                            r"0102}}t"))
    im = [r.imagem for p in doc.paragrafos for r in p.runs if r.imagem]
    checa_igual(len(im), 1, "\\shppict dá a imagem e \\nonshppict (alternativa) nao a repete")

    secao("leitor: hiperlinks (campo HYPERLINK), marcadores e campos de pagina")
    doc, cod = corpo_de(rtf(
        r'{\field{\*\fldinst HYPERLINK "https://exemplo.com/a?b=1"}{\fldrslt {\ul\cf2 texto}}} e '
        r'{\field{\*\fldinst HYPERLINK \\l "alvo"}{\fldrslt interno}}'
        r'{\*\bkmkstart alvo}ancora{\*\bkmkend alvo} '
        r'{\field{\*\fldinst PAGE}{\fldrslt 1}}'))
    runs = doc.paragrafos[0].runs
    links = [(r.link.url, r.link.ancora) for r in runs if r.link]
    checa(("https://exemplo.com/a?b=1", None) in links, f"link externo: {links}")
    checa((None, "alvo") in links, "link interno com \\l")
    checa(any(r.marca is not None for r in runs), "marcador (bookmark) volta")
    checa(any(r.campo is not None for r in runs), "campo PAGE volta como campo")
    checa("texto interno" in textos(doc)[0].replace("  ", " ") or "texto" in textos(doc)[0],
          "o texto dos links fica")

    secao("leitor: informacoes, cabecalho, rodape e papel")
    doc, _ = corpo_de(rtf(
        r"\paperw12240\paperh15840\margl1800\margr1700\margt1000\margb900\headery500\footery400"
        r"\facingp\titlepg{\header \pard cab\par}{\footerr \pard rod\par}{\footerf \pard ro1\par}"
        r"corpo\par",
        cab=r"{\info{\title Meu t\'edtulo}{\author Fulano}{\creatim\yr2026\mo3\dy4\hr5\min6\sec7}}"))
    checa_igual((doc.pagina.largura_tw, doc.pagina.altura_tw), (12240, 15840), "papel Carta")
    checa_igual((doc.pagina.margem_esq_tw, doc.pagina.margem_dir_tw, doc.pagina.margem_sup_tw,
                 doc.pagina.margem_inf_tw), (1800, 1700, 1000, 900), "margens")
    checa(doc.pagina.pares_impares and doc.pagina.primeira_diferente, "\\facingp e \\titlepg")
    checa_igual(textos_faixa(doc.cabecalhos["padrao"]), ["cab"], "cabecalho")
    checa_igual(textos_faixa(doc.rodapes["padrao"]), ["rod"], "rodape")
    checa_igual(textos_faixa(doc.rodapes["primeira"]), ["ro1"], "rodape da primeira pagina")
    checa_igual(textos(doc), ["corpo"], "o cabecalho nao entra no corpo")
    checa(doc.autor == "Fulano" and doc.titulo.startswith("Meu t"), "titulo e autor")
    checa_igual(doc.criado_em, "2026-03-04T05:06:07Z", "data de criacao")

    secao("leitor: quebra de pagina, secoes e colunas")
    doc, cod = corpo_de(rtf(r"um\par\page dois\par\pard\pagebb tres\par\sect\sectd quatro\par"))
    p = list(paragrafos_de(doc.paragrafos))
    checa(any(x.quebra_antes for x in p), "quebra de pagina (\\page, \\pagebb)")
    doc, cod = corpo_de(rtf(r"\sectd\cols2\colsx360 a\par\sect b\par"))
    checa("RTF_COLUNAS" in cod or "RTF_SECOES" in cod, f"colunas e secoes avisam: {cod}")

    secao("leitor: o que nao se converte vira aviso")
    doc, cod = corpo_de(rtf(
        r"{\*\foo bar}antes{\object{\*\objdata 0102}{\result x}}"
        r"{\shp{\*\shpinst texto}}{\*\template C:\\x.dot}{\*\datastore 00}fim"))
    checa_igual(textos(doc)[0].replace(" ", ""), "antesfim", "destinos ignoraveis nao vazam texto")
    checa("RTF_OBJETOS" in cod, f"objeto incorporado: aviso: {cod}")
    checa("RTF_EXTERNO" in cod, f"modelo e fonte de dados externos: aviso: {cod}")
    doc, cod = corpo_de(rtf(r"{\*\footnote\pard\plain nota}a{\footnote b}c"))
    checa("RTF_NOTAS" in cod, f"notas de rodape: aviso: {cod}")
    doc, cod = corpo_de(rtf(r"a{\*\atrfstart 1}b{\*\annotation c}d"))
    checa("RTF_COMENTARIOS" in cod, f"comentario: aviso: {cod}")
    doc, cod = corpo_de(rtf(r'{\field{\*\fldinst INCLUDETEXT "x"}{\fldrslt resultado}}'))
    checa_igual(textos(doc)[0], "resultado", "campo que nao e' HYPERLINK vira o texto do resultado")
    checa("RTF_CAMPOS" in cod, f"campo convertido em texto: aviso: {cod}")

    secao("leitor: o jeito do Word (Normal sem \\s0, campo com grupo aninhado e chave de formato)")
    cab = (r"{\stylesheet{\ql\sa160\sl259\slmult1\f0\fs22 \snext0 Normal;}"
           r"{\s15\ql\sb240\keepn\b\fs32\sbasedon0\snext0 heading 1;}}")
    corpo = (r"\pard\plain\s15\ql\sb240\keepn\b\fs32 T\'edtulo \u8211\'96 \'93aspas\'94\par "
             r"\pard\plain\ql\sa160\sl259\slmult1\f0\fs22 normal "
             r'{\field{\*\fldinst {\insrsid1 HYPERLINK "https://exemplo.com/p?q=1" }'
             r"{\insrsid1 \\* MERGEFORMAT }}{\fldrslt {\cs15\ul\cf2 link}}}\par")
    doc, cod = corpo_de(rtf(corpo, cab=cab))
    p1, p2 = doc.paragrafos
    checa_igual(p1.runs[0].texto, "Título – “aspas”", "\\'hh do cp1252 e \\u juntos, aspas curvas")
    checa(p1.runs[0].negrito is None and p1.runs[0].tamanho_meio_pt is None,
          "o que o estilo ja' da' (negrito e tamanho do titulo) nao vira formatacao direta")
    checa(p2.runs[0].tamanho_meio_pt is None and p2.runs[0].fonte is None
          and p2.espaco_depois_tw is None and p2.espacamento_linha_pct is None,
          "o que o Normal ja' da' (tamanho, fonte, espacamento) tambem nao")
    checa_igual([(r.link.url, r.texto) for r in p2.runs if r.link],
                [("https://exemplo.com/p?q=1", "link")], "link com grupo aninhado e \\* MERGEFORMAT")
    checa_igual(cod, ["RTF_IMPORTADO"], "sem aviso")

    secao("leitor: \\*\\* desconhecido ignorado sem aviso e grupos aninhados")
    doc, cod = corpo_de(rtf(r"a{\*\desconhecida {{{x}}}}b{\b c{\i d}e}f"))
    checa_igual(textos(doc)[0], "abcdef", "destino ignoravel some inteiro, aninhado ou nao")
    checa(doc.paragrafos[0].runs[-1].negrito is not True, "o grupo fecha e a formatacao volta")


def _rotulo_texto(t: str | None) -> str | None:
    if t is None:
        return None
    return "•" if t in ("", "\uf0b7", "\u00b7") else t


# -- seguranca ---------------------------------------------------------------------------------

def testar_seguranca() -> None:
    secao("seguranca: .rtf hostil vira ErroDocx com codigo, rapido, sem traceback")
    base = rtf("texto\\par")
    checa_igual(codigo(base)[0], None, "contraprova: o .rtf simples abre")
    casos = {
        "vazio": (b"", "RTF_INVALIDO"),
        "texto puro": (b"isto nao e' rtf", "RTF_INVALIDO"),
        "zip": (b"PK\x03\x04" + b"\x00" * 40, "RTF_INVALIDO"),
        "docx": (fx.bytes_de(fx.documento_completo()), "RTF_INVALIDO"),
        "so' o cabecalho": (b"{\\rtf1", None),
        "fecha a mais": (b"{\\rtf1 a}}}}}b", None),
        "profundo": (b"{\\rtf1" + b"{" * 100 + b"a" + b"}" * 100 + b"}", "RTF_PROFUNDIDADE"),
        "milhoes de {": (b"{\\rtf1" + b"{" * 3_000_000, "RTF_PROFUNDIDADE"),
    }
    for rotulo, (dados, esperado) in casos.items():
        cod, t = codigo(dados)
        if esperado is None:
            checa(cod is None and t < 2, f"{rotulo}: abre o que da' ({cod}) em {t:.2f} s")
        else:
            checa(cod == esperado and t < 2, f"{rotulo}: {cod} em {t:.2f} s")
    checa(len(ErroRtf("RTF_INVALIDO").mensagem) > 30 and len(ErroRtf("RTF_PROFUNDIDADE").mensagem) > 30,
          "mensagens em portugues")
    cod, _ = codigo(base, limites={"arquivo_bytes": 5})
    checa_igual(cod, "ARQUIVO_GRANDE", "bytes acima do limite do arquivo")
    cod, _ = codigo(b"{\\rtf1" + b"{" * 20 + b"}" * 20 + b"}", limites={"rtf_profundidade": 10})
    checa_igual(cod, "RTF_PROFUNDIDADE", "limite de profundidade configuravel")
    cod, _ = codigo(b"{\\rtf1" + b"{}" * 50 + b"}", limites={"rtf_grupos": 20})
    checa_igual(cod, "RTF_GRUPOS", "limite do numero de grupos")

    secao("seguranca: palavras, numeros e tamanhos absurdos (tempo linear)")
    absurdos = {
        "palavra de 100 mil letras": b"{\\rtf1\\" + b"a" * 100_000 + b" x}",
        "numero de 100 mil digitos": b"{\\rtf1\\fs" + b"9" * 100_000 + b" x}",
        "numero negativo gigante": b"{\\rtf1\\li-99999999999999999999 x}",
        "\\uc enorme": b"{\\rtf1\\uc999999 \\u65 abc}",
        "\\bin gigante": b"{\\rtf1\\bin999999999 xx}",
        "20 MB de texto": b"{\\rtf1 " + b"abc " * 5_000_000 + b"}",
        "hex de imagem de 20 MB": b"{\\rtf1{\\pict\\pngblip " + b"ab" * 10_000_000 + b"}}",
        "500 mil grupos vazios": b"{\\rtf1" + b"{}" * 500_000 + b"}",
        "1 milhao de \\par": b"{\\rtf1" + b"\\par " * 1_000_000 + b"}",
        "100 mil celulas": b"{\\rtf1\\trowd\\cellx1000" + b"\\intbl x\\cell\\row" * 100_000 + b"}",
        "100 mil \\cellx": b"{\\rtf1\\trowd" + b"".join(b"\\cellx%d" % i for i in range(1, 100_000))
                           + b"\\intbl x\\cell\\row}",
        "nulos e controles": b"{\\rtf1 a\x00b\x01\x1f\\'00c\\u0 d\\u-1 e}",
        "\\'hh truncado": b"{\\rtf1 a\\'",
        "\\u sem numero": b"{\\rtf1 a\\u b\\u- c}",
        "barra no fim": b"{\\rtf1 a\\",
    }
    for rotulo, dados in absurdos.items():
        cod, t = codigo(dados)
        checa(cod is None or (not cod.startswith("EXCECAO") and cod.startswith(("RTF_", "XML_",
                                                                              "ARQUIVO_"))),
              f"{rotulo}: {cod}")
        checa(t < 3, f"{rotulo}: {t:.2f} s")

    secao("seguranca: lista e tabela com referencias que apontam para o vazio")
    estranhos = [
        rb"{\rtf1{\*\listtable{\list\listid1}}{\*\listoverridetable{\listoverride\listid9\ls1}}"
        rb"\pard\ls1\ilvl99 a\par\pard\ls999\ilvl-5 b\par}",
        rb"{\rtf1{\*\listoverridetable{\listoverride\listid1\ls1}}\pard\ls1 x\par}",
        rb"{\rtf1{\stylesheet{\s1\sbasedon1 loop;}{\s2\sbasedon3 a;}{\s3\sbasedon2 b;}}"
        rb"\pard\s1 a\par\pard\s2 b\par\pard\s99 c\par}",
        rb"{\rtf1\trowd\cellx500\cellx100\cellx-5\clmrg\cellx9\intbl a\cell b\cell\row}",
        rb"{\rtf1\row\cell\nestrow\nestcell\par\row}",
        rb"{\rtf1\cf99 a\f99 b\fs99999 c\highlight8 d}",
        rb"{\rtf1{\colortbl;\red999\green-4\blue}\cf1 x}",
        rb"{\rtf1{\fonttbl{\f0 ;}{\f1}{\f99999999 X;}}\f1 x\f0 y}",
    ]
    for i, dados in enumerate(estranhos):
        cod, _ = codigo(dados)
        checa(cod is None or not cod.startswith("EXCECAO"), f"referencia vazia {i}: {cod}")

    secao("seguranca: objeto OLE, modelo e links nunca sao lidos nem executados")
    with pasta_temporaria() as pasta:
        segredo = pasta / "segredo.png"
        segredo.write_bytes(PNG)
        alvos = [segredo.as_uri(), str(segredo).replace("\\", "\\\\"), "http://127.0.0.1:9/x.png",
                 "\\\\\\\\servidor\\\\x\\\\y.png"]
        for alvo in alvos:
            corpo = (r"{\field{\*\fldinst INCLUDEPICTURE \"" + alvo + r"\"}{\fldrslt imagem}}"
                     r"{\*\template " + alvo + r"}{\*\datastore " + alvo + r"}"
                     r"{\*\mailmerge{\*\datasource " + alvo + r"}}{\*\fchars x}"
                     r"{\object\objlink{\*\objclass Word.Document.12}{\*\objdata 0A0B}"
                     r"{\result {\pict\pngblip\picwgoal10\pichgoal10 " + PNG.hex() + r"}}}fim")
            doc, av = ler(rtf(corpo))
            imgs = [r for p in paragrafos_de(doc.paragrafos) for r in p.runs if r.imagem]
            checa(not imgs and "RTF_OBJETOS" in codigos(av) or "RTF_CAMPOS" in codigos(av),
                  f"'{alvo[:24]}': objeto e campo viram aviso, nada e' aberto")
            checa("segredo" not in textos(doc)[0], "o caminho nao vira texto do documento")
        corpo = (rf'{{\field{{\*\fldinst HYPERLINK "{segredo.as_uri()}"}}{{\fldrslt arquivo}}}} e '
                 r'{\field{\*\fldinst HYPERLINK "javascript:alert(1)"}{\fldrslt js}}')
        doc, av = ler(rtf(corpo))
        checa_igual("".join(textos(doc)), "arquivo e js", "o texto dos links fica")
        urls = [r.link.url for r in doc.paragrafos[0].runs if r.link]
        checa(all(u is None or not links_qt.abre_sem_perguntar(u) for u in urls),
              "o destino file: ou javascript: fica so' como dado: abrir pergunta antes")
    checa(not pathlib.Path("segredo.png").exists(), "nada foi criado no diretorio atual")

    secao("seguranca: fuzz com semente fixa (cortes, bytes trocados, palavras plantadas)")
    dados = escritor_rtf.escrever(fx.documento_completo())[0]
    outro = escritor_rtf.escrever(fx.documento_com_tabela_e_imagem())[0]
    aleatorio = random.Random(20260101)
    pedacos = [b"{", b"}", b"\\", b"\\'", b"\\u-99999999999", b"\\bin5 ", b"\\*", b"\\pict ",
               b"\\trowd", b"\\cell", b"\\row", b"\\cellx-1", b"\\ls99", b"\\listlevel", b"\\par",
               b"{\\*\\objdata ", b"\\uc9", b"\\fs0", b"\\sbasedon1", b"\\itap9", b"\\nestrow"]
    estranhos = 0
    total = 0
    for base_ in (dados, outro):
        for _ in range(250):
            t = bytearray(base_)
            modo = aleatorio.random()
            if modo < 0.25:
                t = t[:aleatorio.randrange(1, len(t))]
            elif modo < 0.6:
                for _k in range(aleatorio.randrange(1, 10)):
                    t[aleatorio.randrange(20, len(t))] = aleatorio.randrange(256)
            else:
                for _k in range(aleatorio.randrange(1, 6)):
                    pos = aleatorio.randrange(20, len(t))
                    t[pos:pos] = aleatorio.choice(pedacos)
            total += 1
            cod, _ = codigo(bytes(t))
            if cod is not None and cod.startswith("EXCECAO"):
                estranhos += 1
    checa_igual(estranhos, 0, f"{total} variacoes: nenhuma levanta fora de ErroDocx")


# -- exportar com perda: avisos do escritor ------------------------------------------------------

def testar_avisos_de_exportacao() -> None:
    secao("avisos de exportacao: o que o .rtf nao leva e' dito")
    for rotulo, docx, esperado in (
            ("notas", fx.docx_com_notas(), "RTF_EXP_NOTAS"),
            ("campos", fx.docx_com_campos(), "RTF_EXP_CAMPOS"),
            ("objetos", fx.docx_com_objetos(), "RTF_EXP_OBJETOS"),
            ("secoes", fx.docx_com_secoes(), "RTF_EXP_SECOES")):
        original, _ = ler_docx(docx)
        _dados, av = escritor_rtf.escrever(original)
        checa(esperado in codigos(av), f"{rotulo}: {esperado} em {codigos(av)}")
        checa(all(a.texto and a.perde_ao_salvar is not None for a in av), f"{rotulo}: com texto")
    d = Documento(paragrafos=[Paragrafo(runs=[Run("simples")])])
    checa_igual(codigos(escritor_rtf.escrever(d)[1]), [], "documento simples: nenhum aviso")


# -- interface ---------------------------------------------------------------------------------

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
    secao("interface: filtros, comando, protecao e menu Exportar")
    checa("*.rtf" in dialogos_modais.FILTRO_ABRIR and "*.docx" in dialogos_modais.FILTRO_ABRIR
          and "*.odt" in dialogos_modais.FILTRO_ABRIR, "o dialogo Abrir aceita .docx, .odt e .rtf")
    checa("*.rtf" in dialogos_modais.FILTRO_RTF, "filtro de exportar .rtf")
    checa("exportar_rtf" in comandos.ARQUIVO, "exportar_rtf e' comando de arquivo")
    checa("exportar_rtf" in protecao.LEITURA, "exportar_rtf vale num documento protegido (so' le)")

    configuracao.caminho().unlink(missing_ok=True)
    gerente = GerenteDeJanelas(configuracao.padrao())
    janela = gerente.novo()
    nomes = [a.text() for a in janela.botao_arquivo.menu_exportar().actions()]
    checa("Rich Text Format (.rtf)..." in nomes, "o menu Exportar tem Rich Text Format (.rtf)")
    fechar_tudo(gerente)

    secao("interface: abrir .rtf cria janela sem caminho; Salvar pergunta por .docx")
    with pasta_temporaria() as pasta:
        corpo = (r"\pard primeiro {\b negrito}\par "
                 r"{\*\shp{\*\shpinst caixa}}\pard segundo \'e7\'e3o\par")
        origem = pasta / "entrada.rtf"
        origem.write_bytes(rtf(corpo))
        gerente = GerenteDeJanelas(configuracao.padrao())
        mensagens: list[str] = []
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            janela = gerente.abrir(str(origem))
        checa(janela is not None and not mensagens, f"abriu sem mensagem de recusa: {mensagens}")
        checa(janela.caminho is None, "o documento aberto de .rtf nao tem caminho")
        checa("entrada" in janela.windowTitle() and ".rtf" in janela.windowTitle(),
              f"o titulo mostra a origem: {janela.windowTitle()}")
        cods = [a.codigo for a in janela.barra_aviso.avisos()]
        checa("RTF_IMPORTADO" in cods, f"a faixa amarela diz que o .rtf foi convertido: {cods}")
        checa(not janela.sujo(), "recem aberto, sem alteracao")
        texto = janela.painel.toPlainText()
        checa("primeiro negrito" in texto and "ção" in texto, "o texto esta' na tela")

        sugestoes: list[str] = []
        destino = pasta / "saida.docx"

        def pedir(_p, sugestao):
            sugestoes.append(sugestao)
            return str(destino)

        with dialogos(pedir_salvar_arquivo=pedir, pedir_perda=lambda *_a: "salvar"):
            checa(janela.salvar(), "Salvar num documento vindo de .rtf funciona")
        checa(len(sugestoes) == 1 and sugestoes[0].endswith(".docx") and "entrada" in sugestoes[0],
              f"Salvar pergunta por um .docx: {sugestoes}")
        checa(origem.read_bytes()[:5] == b"{\\rtf" and destino.exists(),
              ".docx novo gravado e o .rtf de origem intacto")
        modelo, _ = ler_docx(destino.read_bytes())
        checa("primeiro negrito" in " ".join(textos(modelo)), "o .docx gravado tem o texto")
        checa(any(r.negrito for p in modelo.paragrafos for r in p.runs), "e o negrito")
        fechar_tudo(gerente)

        secao("interface: Exportar > Rich Text Format grava o .rtf, que abre de volta")
        docx = pasta / "relatorio.docx"
        docx.write_bytes(fx.bytes_de(fx.documento_com_tabela_e_imagem()))
        janela = gerente.abrir(str(docx))
        alvo = pasta / "relatorio.rtf"
        sugeridos: list[str] = []
        avisos_tela: list[str] = []
        with dialogos(pedir_salvar_rtf=lambda _p, s: sugeridos.append(s) or str(alvo),
                      mostrar_detalhes=lambda _p, _t, texto: avisos_tela.append(texto)):
            janela.comandos.acao("exportar_rtf").trigger()
        checa(alvo.exists(), "o .rtf foi gravado")
        checa(sugeridos and sugeridos[0].endswith("relatorio.rtf"),
              f"nome sugerido a partir do documento: {sugeridos}")
        checa(len(avisos_tela) == 1 and "tabela" in avisos_tela[0].lower(),
              f"a perda (tabela dentro de tabela) foi mostrada: {avisos_tela}")
        checa(not janela.sujo() and janela.caminho == docx.resolve(),
              "exportar nao suja nem troca o caminho do documento")
        volta, _ = ler(alvo.read_bytes())
        checa("Tabelas e imagens" in textos(volta)[0], "o .rtf exportado abre de volta")
        checa(alvo.read_bytes().isascii(), "o arquivo gravado e' ASCII")
        checa("relatorio.rtf" in janela.statusBar().currentMessage(), "mensagem na barra de status")
        avisados: list[str] = []
        with dialogos(pedir_salvar_rtf=lambda _p, _s: str(pasta / "nao" / "existe" / "x.rtf"),
                      avisar=lambda _p, _t, texto: avisados.append(texto)):
            checa(not janela.exportar_rtf() and len(avisados) == 1,
                  "pasta inexistente: aviso ao usuario, sem excecao")
        with dialogos(pedir_salvar_rtf=lambda _p, _s: None):
            checa(not janela.exportar_rtf(), "cancelar o dialogo nao grava nada")
        alvo.write_bytes(b"antigo")
        with dialogos(pedir_salvar_rtf=lambda _p, _s: str(alvo), mostrar_detalhes=lambda *_a: None):
            checa(janela.exportar_rtf(), "exportar por cima de um .rtf existente")
        checa(alvo.read_bytes()[:5] == b"{\\rtf", "o arquivo antigo foi substituido por inteiro")
        fechar_tudo(gerente)

        secao("interface: extensoes recusadas continuam recusadas, .rtf invalido vira mensagem")
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            arquivo = pasta / "texto.txt"
            arquivo.write_bytes(b"x")
            mensagens.clear()
            checa(gerente.abrir(str(arquivo)) is None and len(mensagens) == 1
                  and ".rtf" in mensagens[0], "texto.txt: recusado, e a mensagem cita o .rtf")
            ruim = pasta / "ruim.rtf"
            ruim.write_bytes(b"nao e' rtf")
            mensagens.clear()
            checa(gerente.abrir(str(ruim)) is None and len(mensagens) == 1,
                  ".rtf invalido vira mensagem e nao abre janela")
            fundo = pasta / "fundo.rtf"
            fundo.write_bytes(b"{\\rtf1" + b"{" * 500)
            mensagens.clear()
            checa(gerente.abrir(str(fundo)) is None and len(mensagens) == 1,
                  ".rtf com aninhamento absurdo vira mensagem")
        checa_igual(gerente.janelas(), [], "nenhuma janela sobrou")

    secao("gravacao: a releitura confere o .rtf antes da troca")
    with pasta_temporaria() as pasta:
        alvo = pasta / "a.rtf"
        alvo.write_bytes(b"original")
        dados = escritor_rtf.escrever(fx.documento_completo())[0]
        gravacao.gravar_bytes(alvo, dados, conferir=ler)
        checa_igual(alvo.read_bytes(), dados, "gravou o .rtf conferido")
        try:
            gravacao.gravar_bytes(alvo, b"lixo", conferir=ler)
            checa(False, "conferencia deveria recusar bytes que nao sao .rtf")
        except ErroDocx:
            checa_igual(alvo.read_bytes(), dados, "falha na conferencia: o arquivo ficou intacto")


def main() -> int:
    testar_escritor()
    testar_ida_e_volta()
    testar_leitor()
    testar_seguranca()
    testar_avisos_de_exportacao()
    testar_interface()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
