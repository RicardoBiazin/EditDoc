"""Mala direta: fonte de dados (CSV e .xlsx), campo MERGEFIELD, visualizar e mesclar.

- modelo: ler e escrever o MERGEFIELD (nome com espaco, \\b, \\f, \\* Upper|Lower|FirstCap|Caps), o
  valor do campo, a limpeza do valor (controles de XML, fim de linha);
- fonte CSV: separador (;  ,  tab  |  sep=;), UTF-8 com e sem BOM, cp1252, UTF-16, aspas e quebra de
  linha dentro da celula, cabecalho vazio e repetido, linha curta e longa, limites com mensagem;
- fonte .xlsx: so' a primeira planilha, texto compartilhado, numero, data, logico, formula (so' o
  resultado guardado), celula vazia no meio, arquivo hostil (entidade, caminho, bomba, senha, .xls);
- mesclagem (modelo): uma copia por registro, formatacao do campo, tabela, quebra de pagina, secoes,
  marcador repetido, comentario e nota fora, campos de logica avisados, valor nunca vira campo,
  o modelo nao muda, o resultado passa no escritor e volta pelo leitor;
- janela: selecionar fonte, inserir campo (um Ctrl+Z desfaz), salvar e reabrir, campo do Word
  preservado, visualizar (nao altera o documento nem o desfazer, navegacao), mesclar para um documento
  novo, mesclar e exportar PDF, limites e erros em aviso;
- faixa e dialogos: aba Correspondencias, nomes de todo controle.
"""

from __future__ import annotations

import copy
import io
import zipfile

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.armazenamento import fonte_dados  # noqa: E402
from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.formato_docx.mala_direta import sem_fonte_de_dados  # noqa: E402
from editdoc.modelo import mala_direta as mod  # noqa: E402
from editdoc.modelo import mesclagem  # noqa: E402
from editdoc.modelo.documento import (Campo, Celula, Documento, Linha, MarcaCampo,  # noqa: E402
                                      MarcaComentario, Marcador, Paragrafo, Run, Tabela,
                                      paragrafos_de)
from editdoc.modelo.estilos import catalogo_padrao  # noqa: E402
from editdoc.modelo.mala_direta import ErroDeDados  # noqa: E402
from editdoc.modelo.secoes import Secao  # noqa: E402
from editdoc.modelo.texto_plano import texto_do_documento  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _erro(funcao, *args, **kw) -> str:
    """A mensagem do ErroDeDados que a funcao levanta; "" se nao levantou."""
    try:
        funcao(*args, **kw)
    except ErroDeDados as e:
        return e.mensagem
    return ""


# -- modelo ---------------------------------------------------------------------------------------

def testar_modelo() -> None:
    secao("modelo: MERGEFIELD, valor do campo e limpeza do valor")
    m = mod.ler_mergefield(" MERGEFIELD Nome \\* MERGEFORMAT ")
    checa_igual(m, mod.Mesclagem("Nome"), "MERGEFIELD Nome \\* MERGEFORMAT: so' o nome")
    m = mod.ler_mergefield(' MERGEFIELD "Nome Completo" \\b "Sr. " \\f "!" \\* Upper \\* MERGEFORMAT ')
    checa_igual((m.nome, m.antes, m.depois, m.caixa), ("Nome Completo", "Sr. ", "!", "Upper"),
                "nome com espaco entre aspas, \\b, \\f e \\* Upper")
    m = mod.ler_mergefield(" MERGEFIELD Cidade \\# \"0,00\" \\@ \"dd/MM\" \\m \\v ")
    checa_igual(m.nome, "Cidade", "\\#, \\@, \\m e \\v sao lidos e ignorados")
    checa(mod.ler_mergefield(" PAGE ") is None and mod.ler_mergefield(" MERGEFIELD ") is None,
          "outro campo e MERGEFIELD sem nome nao sao mesclagem")
    checa(mod.ler_mergefield(" MERGEFIELD " + "x" * 5000) is None, "instrucao enorme e' recusada")
    checa(mod.eh_mergefield(" mergefield Nome") and not mod.eh_mergefield(" IF { MERGEFIELD A }"),
          "reconhece a palavra, sem diferenciar a caixa")

    for nome in ("Nome", "Nome Completo", 'Com "aspas"', "Com \\ barra", "Endereço_1", "  Dois   espaços "):
        lida = mod.ler_mergefield(mod.instrucao_mergefield(nome))
        esperado = " ".join(nome.replace('"', " ").replace("\\", " ").split())
        checa_igual(lida.nome if lida else None, esperado, f"escreve e le' de volta: {nome!r}")
    checa_igual(mod.instrucao_mergefield("Nome"), " MERGEFIELD Nome \\* MERGEFORMAT ",
                "a instrucao simples, como o Word grava")
    checa_igual(mod.instrucao_mergefield("Nome Completo"), ' MERGEFIELD "Nome Completo" \\* MERGEFORMAT ',
                "nome com espaco vai entre aspas")
    checa_igual(mod.resultado_na_tela("Nome"), "\u00abNome\u00bb", "o resultado na tela e' «Nome»")

    checa_igual(mod.valor_do_campo(mod.Mesclagem("a", caixa="Upper"), "ana silva"), "ANA SILVA", "Upper")
    checa_igual(mod.valor_do_campo(mod.Mesclagem("a", caixa="Lower"), "ANA Silva"), "ana silva", "Lower")
    checa_igual(mod.valor_do_campo(mod.Mesclagem("a", caixa="FirstCap"), "ana SILVA"), "Ana silva",
                "FirstCap")
    checa_igual(mod.valor_do_campo(mod.Mesclagem("a", caixa="Caps"), "ana d'água SILVA"),
                "Ana D'Água Silva", "Caps: cada palavra, com apostrofo")
    checa_igual(mod.valor_do_campo(mod.Mesclagem("a", " - ", ", "), "x"), " - x, ",
                "\\b e \\f com os espacos como estao")
    checa_igual(mod.valor_do_campo(mod.Mesclagem("a", "Sr. ", "!"), ""), "",
                "valor vazio: nem o texto antes nem o depois")
    checa_igual(mod.chave_do_campo("Nome Completo"), mod.chave_do_campo("nome_completo"),
                "o nome casa sem caixa e com sublinhado no lugar do espaco")

    checa_igual(mod.sanear_valor("a\x00b\x0bc\x1fd\ufffce\ud800f"), "abcdef",
                "controles de XML, U+FFFC e surrogate solto saem")
    checa_igual(mod.sanear_valor("a\r\nb\rc\nd"), "a\nb\nc\nd", "fim de linha uniforme")
    checa_igual(mod.sanear_valor("  x \t"), "x", "sem espaco nas pontas")
    checa_igual(mod.sanear_valor(None), "", "None vira texto vazio")
    checa_igual(mod.sanear_nome("a\x00 b\n c" + "x" * 100)[:7], "a b c" + "xx", "nome em uma linha so'")
    checa_igual(len(mod.sanear_nome("x" * 500)), mod.LIMITE_NOME_CAMPO, "nome limitado")

    f = mod.montar_fonte([["Nome", "Cidade"], ["Ana", "Rio"], [], ["", ""], ["Bia", "Lima"]], "a.csv")
    checa_igual((f.campos, len(f), f.origem), (("Nome", "Cidade"), 2, "a.csv"),
                "fonte: campos, registros sem as linhas em branco, so' o nome do arquivo")
    checa_igual(f.valores(1), {"nome": "Bia", "cidade": "Lima"}, "valores do registro, pela chave")
    checa(f.tem_campo("NOME") and f.tem_campo("nome") and not f.tem_campo("Outro"),
          "tem_campo sem diferenciar caixa")


# -- CSV ------------------------------------------------------------------------------------------

def _csv(texto: str, codificacao: str = "utf-8", **kw):
    return fonte_dados.ler_csv_bytes(texto.encode(codificacao), "d.csv", **kw)


def testar_csv() -> None:
    secao("fonte CSV: separador, codificacao, aspas, linhas e limites")
    f = _csv("Nome;Cidade\nAna;Rio\nBia;Lima\n")
    checa_igual((f.campos, f.registros), (("Nome", "Cidade"), [("Ana", "Rio"), ("Bia", "Lima")]),
                "ponto e virgula")
    f = _csv("Nome,Cidade\nAna,Rio\n")
    checa_igual(f.campos, ("Nome", "Cidade"), "virgula")
    f = _csv("Nome\tCidade\nAna\tRio\n")
    checa_igual(f.registros, [("Ana", "Rio")], "tabulacao")
    f = _csv("Nome|Cidade\nAna|Rio\n")
    checa_igual(f.registros, [("Ana", "Rio")], "barra vertical")
    f = _csv("sep=;\nNome;Cidade\nAna;Rio\n")
    checa_igual((f.campos, f.registros), (("Nome", "Cidade"), [("Ana", "Rio")]),
                "a linha sep=; do Excel e' lida e pulada")
    f = _csv('"Nome, completo";Cidade\n"Silva, Ana";Rio\n')
    checa_igual((f.campos, f.registros), (("Nome, completo", "Cidade"), [("Silva, Ana", "Rio")]),
                "a virgula dentro das aspas nao separa (o separador e' o ;)")
    f = _csv('Nome;Obs\nAna;"linha 1\nlinha 2"\nBia;"diz ""oi"""\n')
    checa_igual(f.registros, [("Ana", "linha 1\nlinha 2"), ("Bia", 'diz "oi"')],
                "quebra de linha e aspas duplas dentro da celula")
    f = _csv("Nome;Cidade\r\nAna;Rio\r\nBia;Lima\r\n")
    checa_igual(len(f), 2, "fim de linha do Windows")
    f = fonte_dados.ler_csv_bytes("\ufeffNome;Cidade\nÁgata;São Paulo\n".encode("utf-8"), "d.csv")
    checa_igual((f.campos[0], f.registros[0]), ("Nome", ("Ágata", "São Paulo")), "UTF-8 com BOM")
    f = fonte_dados.ler_csv_bytes("Nome;Cidade\nÁgata;São Paulo\n".encode("utf-8"), "d.csv")
    checa_igual(f.registros[0], ("Ágata", "São Paulo"), "UTF-8 sem BOM")
    f = fonte_dados.ler_csv_bytes("Nome;Cidade\nJoão;São Paulo\n".encode("cp1252"), "d.csv")
    checa_igual(f.registros[0], ("João", "São Paulo"), "cp1252 (o do Excel brasileiro)")
    f = fonte_dados.ler_csv_bytes("Nome;Cidade\nJoão;Maçã\n".encode("utf-16"), "d.csv")
    checa_igual(f.registros[0], ("João", "Maçã"), "UTF-16 com BOM")

    f = _csv("Nome;;Nome;NOME\nA;B;C;D\n")
    checa(len(set(c.casefold() for c in f.campos)) == 4 and f.campos[0] == "Nome",
          f"cabecalho vazio e repetido ganham nomes unicos ({f.campos})")
    checa(any("renomeado" in a for a in f.avisos), "e a tela e' avisada")
    f = _csv("A;B;;\n1;2;;\n")
    checa_igual(f.campos, ("A", "B"), "colunas vazias no fim do cabecalho (Excel) saem")
    f = _csv("A;B\n1\n1;2;3\n4;5;6;7\n")
    checa_igual(f.registros, [("1", ""), ("1", "2"), ("4", "5")],
                "linha curta e' completada; a longa perde o que passa das colunas")
    checa(any("mais valores" in a for a in f.avisos), "a linha longa (com valor a mais) gera aviso")
    f = _csv("A;B\n1;2;;\n")
    checa(not f.avisos, "coluna a mais so' vazia nao gera aviso")

    f = _csv("A\n=1+1\n@SUM(A1)\n=cmd|' /C calc'!A0\n+1\n")
    checa_igual([r[0] for r in f.registros], ["=1+1", "@SUM(A1)", "=cmd|' /C calc'!A0", "+1"],
                "valor que parece formula e' so' texto: nada e' avaliado")
    f = _csv("A\nx\x00y\x0bz\ufffcw\n".replace("\x00", ""))
    checa_igual(f.registros, [("xyzw",)], "controle de XML some do valor")

    for ruim, trecho, nome in ((b"", "vazio", "arquivo vazio"), (b"   \n \n", "vazio", "so' espaco"),
                               (b"A;B\x00C\nx;y\n", "bytes nulos", "binario"),
                               (b"\n\n", "vazio", "so' quebras")):
        checa(trecho in _erro(fonte_dados.ler_csv_bytes, ruim, "x.csv"), f"recusa: {nome}")
    checa(isinstance(_csv('A;B\n"sem fechar;x\n"y"z;w\n'), mod.Fonte),
          "aspas sem fechar: le o que da' e nao derruba")
    checa("1 MB" in _erro(_csv, "A\n" + "x" * (mod.LIMITE_CELULA + 5) + "\n"),
          "celula acima de 1 MB: mensagem")
    checa(f"{mod.LIMITE_CAMPOS}" in _erro(_csv, ";".join(f"c{i}" for i in range(mod.LIMITE_CAMPOS + 1)) + "\n"),
          "mais de 256 campos: mensagem com o limite")
    f = _csv(";".join(f"c{i}" for i in range(mod.LIMITE_CAMPOS)) + "\n")
    checa_igual(len(f.campos), mod.LIMITE_CAMPOS, "exatamente 256 campos passa")
    linhas = [["A"]] + [[str(i)] for i in range(mod.LIMITE_REGISTROS + 1)]
    checa("registros" in _erro(mod.montar_fonte, linhas), "mais de 100 mil registros: mensagem")
    f = mod.montar_fonte(linhas[:mod.LIMITE_REGISTROS + 1])
    checa_igual(len(f), mod.LIMITE_REGISTROS, "exatamente 100 mil registros passa")
    antes = mod.LIMITE_CELULAS
    mod.LIMITE_CELULAS = 10
    try:
        checa("células" in _erro(mod.montar_fonte, [["A", "B"]] + [["1", "2"]] * 6),
              "celulas demais (registros x campos): mensagem")
    finally:
        mod.LIMITE_CELULAS = antes
    import csv as _csvmod
    campo_antes = _csvmod.field_size_limit()
    _csv("A\nx\n")
    checa_igual(_csvmod.field_size_limit(), campo_antes, "o limite global do modulo csv e' devolvido")


# -- XLSX -----------------------------------------------------------------------------------------

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _xlsx(linhas_xml: str, compartilhados: list[str] | None = None, estilos: str | None = None,
          extras: dict | None = None, segunda: str | None = None, workbook_pr: str = "",
          alvo: str = "worksheets/sheet1.xml") -> bytes:
    sst = ""
    if compartilhados is not None:
        sst = (f'<sst xmlns="{_NS}">' + "".join(f"<si><t>{t}</t></si>" for t in compartilhados)
               + "</sst>")
    partes = [
        ("[Content_Types].xml", b'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'),
        ("_rels/.rels", (f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         f'<Relationship Id="rId1" Type="{_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>').encode()),
        ("xl/workbook.xml", (f'<?xml version="1.0"?><workbook xmlns="{_NS}" xmlns:r="{_REL}">{workbook_pr}<sheets>'
                             f'<sheet name="Dados" sheetId="1" r:id="rId1"/>'
                             + ('<sheet name="Outra" sheetId="2" r:id="rId2"/>' if segunda else "")
                             + '</sheets></workbook>').encode()),
        ("xl/_rels/workbook.xml.rels", (
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{_REL}/worksheet" Target="{alvo}"/>'
            + ('<Relationship Id="rId2" Type="x/worksheet" Target="worksheets/sheet2.xml"/>' if segunda else "")
            + (f'<Relationship Id="rId8" Type="{_REL}/sharedStrings" Target="sharedStrings.xml"/>' if sst else "")
            + (f'<Relationship Id="rId9" Type="{_REL}/styles" Target="styles.xml"/>' if estilos else "")
            + "</Relationships>").encode()),
        ("xl/" + alvo.lstrip("/").replace("xl/", ""),
         f'<?xml version="1.0"?><worksheet xmlns="{_NS}"><sheetData>{linhas_xml}</sheetData></worksheet>'.encode()),
    ]
    if segunda:
        partes.append(("xl/worksheets/sheet2.xml",
                       f'<?xml version="1.0"?><worksheet xmlns="{_NS}"><sheetData>{segunda}</sheetData></worksheet>'.encode()))
    if sst:
        partes.append(("xl/sharedStrings.xml", sst.encode()))
    if estilos:
        partes.append(("xl/styles.xml", estilos.encode()))
    for nome, dados in (extras or {}).items():
        partes.append((nome, dados))
    return fx.zip_com(partes)


def _linha(*celulas: str) -> str:
    return "<row>" + "".join(celulas) + "</row>"


ESTILOS = (f'<styleSheet xmlns="{_NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy hh:mm"/>'
           '</numFmts><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="164"/>'
           '<xf numFmtId="2"/></cellXfs></styleSheet>')


def testar_xlsx() -> None:
    secao("fonte .xlsx: primeira planilha, valores, e arquivo hostil")
    dados = _xlsx(
        _linha('<c r="A1" t="s"><v>0</v></c>', '<c r="B1" t="s"><v>1</v></c>', '<c r="C1" t="inlineStr"><is><t>Texto</t></is></c>',
               '<c r="D1" t="s"><v>2</v></c>')
        + _linha('<c r="A2" t="s"><v>3</v></c>', '<c r="B2"><v>1234.5</v></c>', '<c r="C2"><v>0.30000000000000004</v></c>',
                 '<c r="D2" s="1"><v>45292</v></c>')
        + _linha('<c r="A3" t="str"><f>CONCAT("a","b")</f><v>ab</v></c>', '<c r="B3" t="b"><v>1</v></c>',
                 '<c r="C3"><v>12</v></c>', '<c r="D3" s="2"><v>45292.5625</v></c>')
        + _linha('<c r="A4" t="s"><v>4</v></c>', '<c r="D4" t="e"><v>#N/A</v></c>')
        + _linha('<c r="A5" t="s"><v>3</v></c>', '<c r="C5"><v>7</v></c>'),
        compartilhados=["Nome", "Valor", "Data", "Ana &amp; Bia", "x\x01y".replace("\x01", "")],
        estilos=ESTILOS, segunda=_linha('<c r="A1" t="inlineStr"><is><t>NAO</t></is></c>'))
    f = fonte_dados.ler_xlsx_bytes(dados, "d.xlsx")
    checa_igual(f.campos, ("Nome", "Valor", "Texto", "Data"), "cabecalho: texto compartilhado e inline")
    checa_igual(f.registros[0], ("Ana & Bia", "1234.5", "0.3", "01/01/2024"),
                "texto com entidade, numero sem ruido de ponto flutuante, data pelo formato da celula")
    checa_igual(f.registros[1], ("ab", "VERDADEIRO", "12", "01/01/2024 13:30"),
                "formula: so' o resultado guardado; logico; inteiro sem .0; data com hora")
    checa_igual(f.registros[2], ("xy", "", "", ""), "erro (#N/A) e celula vazia: vazio")
    checa_igual(f.registros[3], ("Ana & Bia", "", "7", ""), "celula vazia no meio da linha")
    checa("NAO" not in str(f.registros) and "NAO" not in str(f.campos), "so' a primeira planilha")

    f = fonte_dados.ler_xlsx_bytes(_xlsx(_linha('<c r="A1" t="inlineStr"><is><t>N</t></is></c>')
                                         + _linha('<c r="A2"><v>1</v></c>'),
                                         workbook_pr='<workbookPr date1904="1"/>'), "d.xlsx")
    checa_igual(f.registros, [("1",)], "arquivo com workbookPr date1904")
    f = fonte_dados.ler_xlsx_bytes(_xlsx(_linha('<c r="A1" t="inlineStr"><is><t>N</t></is></c>')
                                         + _linha('<c r="A2" s="1"><v>0</v></c>'),
                                         estilos=ESTILOS, workbook_pr='<workbookPr date1904="1"/>'), "d.xlsx")
    checa_igual(f.registros, [("01/01/1904",)], "base 1904: o dia zero e' 01/01/1904")
    f = fonte_dados.ler_xlsx_bytes(_xlsx(_linha('<c r="A1" t="inlineStr"><is><t>N</t></is></c>')
                                         + _linha('<c r="A2" t="inlineStr"><is><r><t>Rico </t></r><r><t>texto</t></r></is></c>'),
                                         ), "d.xlsx")
    checa_igual(f.registros, [("Rico texto",)], "texto em varios trechos formatados")

    celulas = "".join(f'<c r="{c}1" t="inlineStr"><is><t>c</t></is></c>' for c in ("A", "B"))
    longe = _xlsx(_linha(celulas) + _linha('<c r="A2" t="inlineStr"><is><t>1</t></is></c>',
                                           '<c r="XFD2" t="inlineStr"><is><t>muito longe</t></is></c>'))
    checa(f"{mod.LIMITE_CAMPOS}" in _erro(fonte_dados.ler_xlsx_bytes, longe), "celula alem da coluna 256: mensagem")
    vazio_longe = _xlsx(_linha(celulas) + _linha('<c r="A2" t="inlineStr"><is><t>1</t></is></c>', '<c r="XFD2"/>'))
    checa_igual(len(fonte_dados.ler_xlsx_bytes(vazio_longe)), 1, "celula vazia alem da coluna 256 e' ignorada")

    entidade = _xlsx('', extras=None).replace(b"<sheetData></sheetData>", b"")
    xxe = fx.zip_com([("_rels/.rels", fx.partes_de(_xlsx(""))["_rels/.rels"]),
                      ("xl/workbook.xml", fx.partes_de(_xlsx(""))["xl/workbook.xml"]),
                      ("xl/_rels/workbook.xml.rels", fx.partes_de(_xlsx(""))["xl/_rels/workbook.xml.rels"]),
                      ("xl/worksheets/sheet1.xml",
                       b'<?xml version="1.0"?><!DOCTYPE x [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;">]>'
                       b'<worksheet xmlns="' + _NS.encode() + b'"><sheetData><row><c r="A1" t="inlineStr"><is><t>&b;</t></is></c></row></sheetData></worksheet>')])
    checa("não são aceitas" in _erro(fonte_dados.ler_xlsx_bytes, xxe), "DOCTYPE com entidade: recusado")
    checa("não é um .xlsx" in _erro(fonte_dados.ler_xlsx_bytes, b"isto nao e' zip"), "nao e' zip: mensagem")
    checa("senha" in _erro(fonte_dados.ler_xlsx_bytes, b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"0" * 100),
          "arquivo do Office com senha (OLE): mensagem que cita a senha")
    checa(_erro(fonte_dados.ler_xlsx_bytes, fx.zip_com([("a.txt", b"x")])) != "", "zip sem planilha: mensagem")
    caminho_ruim = _xlsx(_linha('<c r="A1" t="inlineStr"><is><t>N</t></is></c>'), alvo="../../x.xml")
    checa(_erro(fonte_dados.ler_xlsx_bytes, caminho_ruim) != "", "alvo da planilha fora do pacote (..): recusado")
    nome_ruim = fx.zip_com([("../fora.xml", b"x"), ("xl/workbook.xml", b"<a/>")])
    checa(_erro(fonte_dados.ler_xlsx_bytes, nome_ruim) != "", "nome de parte com ..: recusado")
    xml_ruim = fx.zip_com([("_rels/.rels", fx.partes_de(_xlsx(""))["_rels/.rels"]),
                           ("xl/workbook.xml", b"<workbook><sheets>")])
    checa("malformado" in _erro(fonte_dados.ler_xlsx_bytes, xml_ruim), "XML quebrado: mensagem")
    grande = _xlsx(_linha('<c r="A1" t="inlineStr"><is><t>N</t></is></c>') + _linha('<c r="A2"><v>1</v></c>') * 50)
    antes = fonte_dados.PARTE_MAXIMA_BYTES
    fonte_dados.PARTE_MAXIMA_BYTES = 500
    try:
        checa("grande demais" in _erro(fonte_dados.ler_xlsx_bytes, grande), "parte acima do limite (bomba): recusada")
    finally:
        fonte_dados.PARTE_MAXIMA_BYTES = antes
    antes_p = fonte_dados.PARTES_MAXIMAS
    fonte_dados.PARTES_MAXIMAS = 3
    try:
        checa("partes demais" in _erro(fonte_dados.ler_xlsx_bytes, grande), "partes demais: recusado")
    finally:
        fonte_dados.PARTES_MAXIMAS = antes_p
    linhas = _linha('<c r="A1" t="inlineStr"><is><t>N</t></is></c>') + "".join(
        f'<row><c r="A{i}"><v>{i}</v></c></row>' for i in range(2, 12))
    antes_r = mod.LIMITE_REGISTROS
    mod.LIMITE_REGISTROS = 5
    try:
        checa("registros" in _erro(fonte_dados.ler_xlsx_bytes, _xlsx(linhas)), "registros demais no .xlsx: mensagem")
    finally:
        mod.LIMITE_REGISTROS = antes_r

    with pasta_temporaria() as tmp:
        (tmp / "d.csv").write_bytes("Nome;Idade\nAna;30\n".encode("utf-8"))
        (tmp / "d.xlsx").write_bytes(dados)
        (tmp / "d.xlsm").write_bytes(dados)
        (tmp / "d.xls").write_bytes(b"x")
        (tmp / "d.docx").write_bytes(b"x")
        f = fonte_dados.ler_fonte(str(tmp / "d.csv"))
        checa_igual((f.origem, len(f)), ("d.csv", 1), "ler_fonte: CSV; a origem e' so' o nome do arquivo")
        checa(str(tmp) not in f.origem, "a pasta do usuario nao vai para a fonte")
        checa_igual(len(fonte_dados.ler_fonte(str(tmp / "d.xlsx"))), 4, "ler_fonte: .xlsx")
        for nome, trecho in (("d.xlsm", "macros"), ("d.xls", "macros"), ("d.docx", "CSV"),
                             ("nao_existe.csv", "não foi encontrado"), ("nul.csv", "não é válido"),
                             ("CON", "não é válido")):
            checa(trecho in _erro(fonte_dados.ler_fonte, str(tmp / nome) if nome[0] != "C" and nome != "nul.csv" else nome),
                  f"ler_fonte recusa {nome}")
        checa("não é válido" in _erro(fonte_dados.ler_fonte, "a\x01b.csv"), "caminho com controle: recusado")
        antes_a = mod.LIMITE_ARQUIVO_BYTES
        mod.LIMITE_ARQUIVO_BYTES = 5
        fonte_dados.LIMITE_ARQUIVO_BYTES = 5
        try:
            checa("limite" in _erro(fonte_dados.ler_fonte, str(tmp / "d.csv")), "arquivo acima do limite de tamanho")
        finally:
            mod.LIMITE_ARQUIVO_BYTES = antes_a
            fonte_dados.LIMITE_ARQUIVO_BYTES = antes_a


# -- mesclagem (modelo) ---------------------------------------------------------------------------

def _campo(nome_ou_instrucao: str, resultado: str | None = None, **fmt) -> list[Run]:
    instrucao = (nome_ou_instrucao if nome_ou_instrucao.startswith(" ")
                 else mod.instrucao_mergefield(nome_ou_instrucao))
    res = mod.resultado_na_tela(nome_ou_instrucao) if resultado is None else resultado
    return [Run(marca=MarcaCampo("inicio", Campo(codigo=(instrucao,))), **fmt),
            Run(res, **fmt), Run(marca=MarcaCampo("fim"), **fmt)]


def _modelo(**kw) -> Documento:
    corpo = [
        Paragrafo(runs=[Run("Prezado(a) ")] + _campo("Nome", negrito=True, cor_hex="FF0000") + [Run(", de ")]
                  + _campo("Cidade") + [Run(".")]),
        Paragrafo(runs=[Run("Contrato")]),
        Tabela(linhas=[Linha(celulas=[
            Celula(blocos=[Paragrafo(runs=[Run("Valor: ")] + _campo("Valor"))]),
            Celula(blocos=[Paragrafo(runs=[Run("fixo")])])])], colunas_tw=[4000, 4000]),
        Paragrafo(runs=[Run("Fim")]),
    ]
    return Documento(paragrafos=corpo, estilos=catalogo_padrao(), **kw)


def _fonte() -> mod.Fonte:
    return mod.montar_fonte([["Nome", "Cidade", "Valor"], ["Ana", "Rio", "10"], ["Bia", "Lima", "20"],
                             ["Caio", "Natal", "30"]], "d.csv")


def _textos(doc: Documento) -> list[str]:
    return ["".join(r.texto for r in p.runs) for p in paragrafos_de(doc.paragrafos)]


def _campos_do(doc: Documento) -> int:
    return sum(1 for p in paragrafos_de(doc.paragrafos) for r in p.runs
               if isinstance(r.marca, MarcaCampo))


def testar_mesclagem() -> None:
    secao("mesclagem (modelo): copias, formatacao, tabela, quebras, secoes, limites e seguranca")
    modelo = _modelo()
    antes = copy.deepcopy(modelo)
    fonte = _fonte()
    saida, rel = mesclagem.mesclar(modelo, fonte, [0, 1, 2])
    checa_igual(modelo.paragrafos, antes.paragrafos, "o modelo nao e' alterado")
    checa_igual((rel.copias, rel.campos, rel.avisos), (3, 3, []), "relatorio: 3 copias, 3 campos por copia, sem aviso")
    textos = _textos(saida)
    checa_igual(textos[:4], ["Prezado(a) Ana, de Rio.", "Contrato", "Valor: 10", "fixo"],
                "primeira copia: valores no lugar dos campos")
    checa_igual([t for t in textos if t.startswith("Prezado")],
                ["Prezado(a) Ana, de Rio.", "Prezado(a) Bia, de Lima.", "Prezado(a) Caio, de Natal."],
                "uma copia por registro, na ordem dada")
    checa_igual(_campos_do(saida), 0, "nenhum campo sobra nas copias")
    nome = next(r for r in saida.paragrafos[0].runs if r.texto == "Ana")
    checa_igual((nome.negrito, nome.cor_hex), (True, "FF0000"), "o valor leva a formatacao do campo")
    cidade = next(r for r in saida.paragrafos[0].runs if r.texto == "Rio")
    checa_igual((cidade.negrito, cidade.cor_hex), (None, None), "campo sem formato: valor sem formato")
    quebras = [(i, p.quebra_antes) for i, p in enumerate(saida.paragrafos) if isinstance(p, Paragrafo)
               and p.runs and p.runs[0].texto.startswith("Prezado")]
    checa_igual([q for _i, q in quebras], [False, True, True],
                "quebra de pagina antes da segunda copia em diante, nao antes da primeira")
    checa(isinstance(saida.paragrafos[2], Tabela), "a tabela vem inteira na copia")
    ultimo = saida.paragrafos[-1]
    checa(isinstance(ultimo, Paragrafo), "o corpo termina em paragrafo")
    ordem_pedida, _r = mesclagem.mesclar(modelo, fonte, [2, 0])
    checa_igual([t for t in _textos(ordem_pedida) if t.startswith("Prezado")],
                ["Prezado(a) Caio, de Natal.", "Prezado(a) Ana, de Rio."], "a ordem dos registros e' a pedida")

    # Valor hostil: e' texto.
    hostil = mod.montar_fonte([["Nome", "Cidade", "Valor"],
                               ["{ MERGEFIELD Nome }", "=cmd|' /C calc'!A0", "<w:r>x</w:r>\x00\x0b"]])
    h, _r = mesclagem.mesclar(modelo, hostil, [0])
    checa_igual(_campos_do(h), 0, "valor que parece campo nao vira campo")
    checa(h.paragrafos[0].runs[1].texto == "{ MERGEFIELD Nome }" and h.paragrafos[0].runs[1].marca is None
          and h.paragrafos[0].runs[1].campo is None, "o valor e' so' o texto do run")
    xml = fx.partes_de(escrever(h))["word/document.xml"].decode("utf-8")
    checa("instrText" not in xml and "fldChar" not in xml and "{ MERGEFIELD Nome }" in xml,
          "no arquivo, o valor e' so' texto de w:t: sem instrText nem fldChar")
    checa("&lt;w:r&gt;x&lt;/w:r&gt;" in xml, "o texto com '<' e' escapado, nunca interpretado como XML")

    # Opcoes da instrucao.
    corpo = Documento(paragrafos=[Paragrafo(runs=(
        _campo(' MERGEFIELD Nome \\b "Sr. " \\f "!" \\* Upper \\* MERGEFORMAT ', "«Nome»")
        + [Run(" / ")] + _campo(" MERGEFIELD cidade \\* Caps ", "«cidade»")
        + [Run(" / ")] + _campo(' MERGEFIELD Vazio \\b "[" \\f "]" ', "«Vazio»")))], estilos=catalogo_padrao())
    com_vazio = mod.montar_fonte([["Nome", "Cidade", "Vazio"], ["ana silva", "são PAULO", ""]])
    o, _r = mesclagem.mesclar(corpo, com_vazio, [0])
    checa_igual(_textos(o)[0], "Sr. ANA SILVA! / São Paulo / ", "\\b, \\f, Upper, Caps (nome sem diferenciar caixa); vazio sem \\b e \\f")

    # Erros com mensagem.
    checa("não tem o campo" in _erro(mesclagem.mesclar, _modelo(), mod.montar_fonte([["Nome"], ["x"]]), [0]),
          "campo que a fonte nao tem: mensagem com o nome")
    checa("Cidade" in _erro(mesclagem.mesclar, _modelo(), mod.montar_fonte([["Nome"], ["x"]]), [0]),
          "e a mensagem diz qual campo falta")
    checa("não tem campos de mesclagem" in _erro(mesclagem.mesclar, Documento(paragrafos=[Paragrafo(runs=[Run("a")])]), fonte, [0]),
          "documento sem campo: mensagem")
    checa("ao menos um" in _erro(mesclagem.mesclar, modelo, fonte, []), "nenhum registro: mensagem")
    checa("não existe" in _erro(mesclagem.mesclar, modelo, fonte, [0, 9]), "registro fora da fonte: mensagem")
    grande = mod.montar_fonte([["Nome", "Cidade", "Valor"]] + [["a", "b", "c"]] * (mod.LIMITE_MESCLAGEM + 1))
    checa(f"{mod.LIMITE_MESCLAGEM}" in _erro(mesclagem.mesclar, modelo, grande, list(range(mod.LIMITE_MESCLAGEM + 1))),
          "registros demais numa mesclagem: mensagem com o limite")
    _s, _r = mesclagem.mesclar(modelo, grande, list(range(mod.LIMITE_MESCLAGEM)))
    checa_igual(_r.copias, mod.LIMITE_MESCLAGEM, "exatamente o limite passa")
    antes_p = mesclagem.PARAGRAFOS_MAXIMOS
    mesclagem.PARAGRAFOS_MAXIMOS = 10
    try:
        checa("parágrafos" in _erro(mesclagem.mesclar, modelo, fonte, [0, 1, 2]),
              "resultado com parágrafos demais: mensagem")
    finally:
        mesclagem.PARAGRAFOS_MAXIMOS = antes_p

    # Comentario, nota, marcador, campos de logica, cabecalho.
    com_extras = Documento(paragrafos=[
        Paragrafo(runs=[Run(marca=Marcador("inicio", "Alvo")), Run("Texto "), Run(marca=Marcador("fim", "Alvo"))]
                  + _campo("Nome") + [Run(marca=MarcaComentario("inicio", 1)), Run("c"),
                                      Run(marca=MarcaComentario("fim", 1)),
                                      Run(marca=MarcaComentario("referencia", 1))]),
        Paragrafo(runs=_campo(" IF { MERGEFIELD Nome } = \"Ana\" \"sim\" \"nao\" ", "sim")
                  + _campo(" NEXT ", "")),
    ], estilos=catalogo_padrao(), cabecalhos={"padrao": [Paragrafo(runs=_campo("Nome"))]})
    com_extras.comentarios = object()
    com_extras.notas = object()
    s, r = mesclagem.mesclar(com_extras, fonte, [0, 1])
    nomes = [x.marca.nome for p in s.paragrafos for x in p.runs if isinstance(x.marca, Marcador)]
    checa_igual(nomes, ["Alvo", "Alvo", "Alvo_2", "Alvo_2"], "marcador repetido ganha sufixo na copia")
    checa(not any(isinstance(x.marca, MarcaComentario) for p in s.paragrafos for x in p.runs),
          "ancoras de comentario nao vao para as copias")
    checa_igual((s.comentarios, s.notas), (None, None), "catalogo de comentarios e notas sai")
    checa(any("comentários" in a for a in r.avisos), "aviso dos comentarios que nao foram levados")
    checa(any("cabeçalho" in a for a in r.avisos), "aviso do campo em cabecalho")
    checa(any("IF, NEXT" in a for a in r.avisos), "aviso dos campos de logica preservados")
    logicos = [x.marca.campo.tipo() for p in s.paragrafos for x in p.runs
               if isinstance(x.marca, MarcaCampo) and x.marca.tipo == "inicio"]
    checa_igual(logicos, ["IF", "NEXT", "IF", "NEXT"], "IF e NEXT continuam como campos (nao avaliados)")
    checa_igual(mesclagem.campos_de_logica(com_extras.paragrafos), ["IF", "NEXT"], "campos_de_logica")
    checa_igual(mesclagem.nomes_de_campos(com_extras.paragrafos), ["Nome"], "nomes_de_campos, sem repetir")

    # MERGEFIELD sem a marca de fim no paragrafo: fica como esta'.
    aberto = Documento(paragrafos=[Paragrafo(runs=[Run(marca=MarcaCampo("inicio", Campo(codigo=(" MERGEFIELD Nome ",)))),
                                                   Run("«Nome»")])], estilos=catalogo_padrao())
    s, r = mesclagem.mesclar(aberto, fonte, [0])
    checa_igual((r.sem_fechar, _campos_do(s)), (1, 1), "campo sem fim no paragrafo: fica como esta', com contagem")

    # Varias secoes: a ultima fecha cada copia.
    sec = Secao(tipo="nextPage")
    duas = Documento(paragrafos=[
        Paragrafo(runs=[Run("Capa ")] + _campo("Nome"), secao=copy.deepcopy(sec)),
        Paragrafo(runs=[Run("Corpo ")] + _campo("Cidade")),
    ], estilos=catalogo_padrao(), cabecalhos={"padrao": [Paragrafo(runs=[Run("Cab")])]})
    s, r = mesclagem.mesclar(duas, fonte, [0, 1, 2])
    secoes = [p for p in s.paragrafos if isinstance(p, Paragrafo) and p.secao is not None]
    checa_igual(len(secoes), 5, "2 secoes por copia: 1 propria + a final que fecha cada copia (menos a ultima)")
    checa_igual([bool(p.quebra_antes) for p in s.paragrafos if isinstance(p, Paragrafo)], [False] * 6,
                "com secao proxima pagina nao precisa de quebra de pagina extra")
    fim = [p for p in secoes if "Corpo" in "".join(x.texto for x in p.runs)]
    checa_igual(len(fim), 2, "a secao final vira secao de corpo no fim das duas primeiras copias")
    checa("padrao" in fim[0].secao.cabecalhos, "e leva o cabecalho dela")
    ultima_secao = s.paragrafos[-1]
    checa(ultima_secao.secao is None, "a ultima copia nao fecha secao (e' a secao do documento)")
    continua = Documento(paragrafos=[
        Paragrafo(runs=[Run("a ")] + _campo("Nome"), secao=Secao(tipo="continuous")),
        Paragrafo(runs=[Run("b")])], estilos=catalogo_padrao())
    s, _r = mesclagem.mesclar(continua, fonte, [0, 1])
    checa(any(p.quebra_antes for p in s.paragrafos if isinstance(p, Paragrafo)),
          "primeira secao continua: a quebra de pagina entre copias vem do paragrafo")

    # Corpo que comeca por tabela.
    so_tabela = Documento(paragrafos=[Tabela(linhas=[Linha(celulas=[Celula(blocos=[
        Paragrafo(runs=_campo("Nome"))])])], colunas_tw=[4000])], estilos=catalogo_padrao())
    s, _r = mesclagem.mesclar(so_tabela, fonte, [0, 1])
    paginas = [p for p in s.paragrafos if isinstance(p, Paragrafo) and p.quebra_antes]
    checa_igual(len(paginas), 1, "tabela no comeco: um paragrafo vazio leva a quebra de pagina")

    # Vai e volta pelo arquivo.
    saida, _r = mesclagem.mesclar(modelo, fonte, [0, 1, 2])
    dados = escrever(saida)
    partes = fx.partes_de(dados)
    checa_igual(ordem.validar(partes), [], "o resultado passa no validador de pacote")
    lido, avisos = ler(dados)
    checa_igual(avisos, [], "e abre sem aviso")
    checa_igual(texto_do_documento(lido).count("Prezado"), 3, "tres cartas no arquivo lido")
    checa(b"MERGEFIELD" not in partes["word/document.xml"], "o arquivo nao tem campo de mesclagem")
    checa_igual(mesclagem.previa(modelo, fonte, 1).splitlines()[0], "Prezado(a) Bia, de Lima.",
                "previa: o texto do registro")

    # Settings com a ligacao da fonte de dados.
    cfg = ('<w:mailMerge xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           '<w:mainDocumentType w:val="formLetters"/><w:dataType w:val="textFile"/>'
           '<w:dataSource r:id="rId77"/></w:mailMerge>')
    docx = fx.docx_com_xml("<w:p><w:r><w:t>x</w:t></w:r></w:p>", settings_extra=cfg, partes_extra={
        "word/_rels/settings.xml.rels": (
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/mailMergeSource" '
            'Target="file:///C:/dados/clientes.csv" TargetMode="External"/></Relationships>').encode()})
    do_word, _a = ler(docx)
    pac = do_word.pacote
    checa(b"mailMerge" in (pac.configuracoes or b""), "o modelo do Word guarda o mailMerge no settings")
    limpo = sem_fonte_de_dados(pac)
    checa(b"mailMerge" not in limpo.configuracoes and not any(r[0] == "rId77" for r in limpo.relacoes_configuracoes),
          "sem_fonte_de_dados tira o mailMerge e a relacao do arquivo de dados")
    checa(sem_fonte_de_dados(None) is None and sem_fonte_de_dados(limpo) is limpo,
          "sem nada a tirar devolve o mesmo pacote")
    do_word.pacote = limpo
    gravado = fx.partes_de(escrever(do_word))
    checa(b"mailMerge" not in gravado["word/settings.xml"] and b"clientes.csv" not in b"".join(gravado.values()),
          "o arquivo gravado nao leva a ligacao nem o caminho da fonte de dados")


# -- janela ---------------------------------------------------------------------------------------

def _abrir_janela(gerente, modelo: Documento, tmp, nome: str = "carta.docx"):
    arquivo = tmp / nome
    arquivo.write_bytes(escrever(modelo))
    j = gerente.abrir(str(arquivo))
    drenar_eventos()
    j.painel.setFocus()
    return j, arquivo


def _fechar(gerente) -> None:
    import teste_sumario as ts
    ts._fechar(gerente)


def _csv_de_teste(tmp) -> str:
    caminho = tmp / "clientes.csv"
    caminho.write_bytes("Nome;Cidade;Valor\nAna;Rio;10\nBia;Lima;20\nCaio;Natal;30\n".encode("utf-8"))
    return str(caminho)


def _fim(painel) -> None:
    c = painel.textCursor()
    c.movePosition(c.MoveOperation.End)
    painel.setTextCursor(c)


class _Avisos:
    """Troca o aviso modal da mala direta: guarda o texto em vez de abrir o dialogo."""

    def __init__(self, j) -> None:
        self.j = j
        self.itens: list[tuple[str, str]] = []

    def __enter__(self):
        self.original = self.j.mala_direta._avisar
        self.j.mala_direta._avisar = lambda titulo, texto: self.itens.append((titulo, texto))
        return self

    def __exit__(self, *_a):
        self.j.mala_direta._avisar = self.original


def testar_janela() -> None:
    secao("janela: fonte, campo, desfazer, salvar e reabrir, visualizar e mesclar")
    from editdoc import configuracao
    from editdoc.edicao import mala_direta as ed
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.interface.janela_principal import JanelaPrincipal

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        base = Documento(paragrafos=[Paragrafo(runs=[Run("Prezado(a) ")]), Paragrafo(runs=[Run("Obrigado.")])],
                         estilos=catalogo_padrao())
        j, _arq = _abrir_janela(gerente, base, tmp)
        md = j.mala_direta
        p = j.painel
        doc = p.documento_corpo()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)

        # Sem fonte: o comando avisa e nao insere.
        j.comandos.acao("mala_campo").trigger()
        drenar_eventos(2)
        checa(ed.campos(doc) == [] and "fonte de dados" in j.statusBar().currentMessage(),
              "sem fonte de dados o campo nao entra e a barra de status diz o que fazer")

        # Fonte ruim: aviso em portugues, nada muda.
        ruim = tmp / "ruim.csv"
        ruim.write_bytes(b"")
        with _Avisos(j) as av:
            checa(not md.selecionar_fonte(str(ruim)) and "vazio" in av.itens[-1][1],
                  "fonte vazia: aviso em portugues e o estado nao muda")
        checa(md.fonte is None, "e a fonte continua sem estar escolhida")

        # Fonte boa pelo dialogo (trocado).
        md._pedir_fonte = lambda: _csv_de_teste(tmp)
        j.comandos.acao("mala_fonte").trigger()
        drenar_eventos(2)
        checa(md.fonte is not None and len(md.fonte) == 3, "Selecionar fonte de dados: 3 registros")
        checa("clientes.csv, 3 registros e 3 campos" in j.statusBar().currentMessage(),
              "a barra de status diz o arquivo, os registros e os campos")
        checa(str(tmp) not in j.statusBar().currentMessage(), "sem a pasta do usuario na barra de status")

        # Inserir campo.
        _fim(p)
        c = p.textCursor()
        c.movePosition(c.MoveOperation.StartOfBlock)
        c.movePosition(c.MoveOperation.EndOfBlock)
        p.setTextCursor(c)
        escolhas: list[list[str]] = []
        md._pedir_campo = lambda campos: (escolhas.append(campos), "Nome")[1]
        passos = doc.availableUndoSteps()
        j.comandos.acao("mala_campo").trigger()
        drenar_eventos(2)
        checa_igual(escolhas, [["Nome", "Cidade", "Valor"]], "o dialogo recebe os campos da fonte")
        achados = ed.campos(doc)
        checa_igual([(m.nome) for _i, _f, m in achados], ["Nome"], "o campo MERGEFIELD esta' no documento")
        plano = doc.toPlainText().replace("\ufffc", "")
        checa("Obrigado.\u00abNome\u00bb" in plano.replace("\n", ""), f"resultado «Nome» na tela ({plano!r})")
        checa(doc.isModified(), "inserir campo marca o documento como alterado")
        p.undo()
        drenar_eventos(2)
        checa_igual(ed.campos(doc), [], "um Ctrl+Z desfaz o campo inteiro")
        checa_igual(doc.availableUndoSteps(), passos, "e volta ao mesmo passo de desfazer")
        p.redo()
        drenar_eventos(2)
        checa_igual(len(ed.campos(doc)), 1, "refazer traz o campo de volta")

        # Mais dois campos, em outros lugares.
        c = p.textCursor()
        c.setPosition(len(" "))
        p.setTextCursor(c)
        md.inserir_campo("Cidade")
        _fim(p)
        md.inserir_campo("Valor")
        drenar_eventos(2)
        checa_igual(sorted(m.nome for _i, _f, m in ed.campos(doc)), ["Cidade", "Nome", "Valor"],
                    "tres campos no documento")
        checa_igual(ed.nomes(doc), ["Cidade", "Nome", "Valor"], "nomes(): na ordem do texto")

        # Salvar e reabrir.
        modelo = j._modelo_atual()
        dados = escrever(modelo)
        partes = fx.partes_de(dados)
        xml = partes["word/document.xml"].decode("utf-8")
        checa(' MERGEFIELD Nome \\* MERGEFORMAT ' in xml, "o instrText e' o que o Word grava")
        checa("\u00abNome\u00bb" in xml and 'w:fldCharType="separate"' in xml,
              "begin, separate, resultado «Nome» e end")
        checa_igual(ordem.validar(partes), [], "o arquivo passa no validador")
        lido, avisos = ler(dados)
        checa_igual(avisos, [], "abre sem aviso")
        checa_igual(mesclagem.nomes_de_campos(lido.paragrafos), mesclagem.nomes_de_campos(modelo.paragrafos),
                    "reaberto: os mesmos campos")
        checa_igual(escrever(lido), dados, "regravar da' os mesmos bytes")

        # Campo do Word (opcoes) e logica: voltam como vieram.
        corpo = ("<w:p><w:r><w:t xml:space=\"preserve\">Caro </w:t></w:r>"
                 + fx.campo_complexo('MERGEFIELD  "Nome Completo"  \\b "Sr. " \\* Upper \\* MERGEFORMAT', "«Nome_Completo»")
                 + fx.campo_complexo("NEXT", "«Próximo registro»")
                 + fx.campo_complexo('IF { MERGEFIELD Cidade } = "Rio" "Carioca" "Outro"', "Carioca")
                 + "</w:p>")
        do_word = fx.docx_com_xml(corpo)
        arq2 = tmp / "word.docx"
        arq2.write_bytes(do_word)
        j2 = gerente.abrir(str(arq2))
        drenar_eventos()
        d2 = j2.painel.documento_corpo()
        pedidos = [m for _i, _f, m in ed.campos(d2)]
        checa(len(pedidos) == 1 and pedidos[0].nome == "Nome Completo" and pedidos[0].caixa == "Upper"
              and pedidos[0].antes == "Sr. ", f"MERGEFIELD do Word e' reconhecido, com as opcoes ({pedidos})")
        salvo = fx.partes_de(escrever(j2._modelo_atual()))["word/document.xml"]
        origem = fx.partes_de(do_word)["word/document.xml"]

        def paragrafo_c14n(xml: bytes) -> bytes:
            return etree.tostring(etree.fromstring(xml).find(f"{{{W}}}body")[0], method="c14n")
        checa_igual(paragrafo_c14n(salvo), paragrafo_c14n(origem),
                    "MERGEFIELD com opcoes, NEXT e IF voltam como o Word gravou (c14n)")
        _fechar_so(gerente, j2)

        # Visualizar resultados: nao altera o documento.
        texto_antes = doc.toPlainText()
        passos = doc.availableUndoSteps()
        sujo = doc.isModified()
        j.comandos.acao("mala_previa").trigger()
        drenar_eventos(2)
        checa(md.previa is not None and md.previa.isVisible(), "Visualizar resultados abre a janela da previa")
        checa(j.comandos.acao("mala_previa").isChecked(), "e o botao fica marcado")
        txt = md.previa.texto.toPlainText()
        checa("Ana" in txt and "Rio" in txt and "10" in txt and "\u00ab" not in txt,
              f"a previa mostra os valores do registro 1 ({txt!r})")
        checa_igual((doc.toPlainText(), doc.availableUndoSteps(), doc.isModified()), (texto_antes, passos, sujo),
                    "o documento, o desfazer e o 'alterado' nao mudam")
        checa_igual((md.previa.numero.value(), md.previa.total.text()), (1, "de 3"), "registro 1 de 3")
        checa(not md.previa.botoes["anterior"].isEnabled() and md.previa.botoes["proximo"].isEnabled(),
              "no primeiro registro: anterior desligado")
        from PySide6.QtCore import Qt
        from PySide6.QtTest import QTest
        QTest.mouseClick(md.previa.botoes["proximo"], Qt.MouseButton.LeftButton)
        drenar_eventos(2)
        checa("Bia" in md.previa.texto.toPlainText() and md.previa.numero.value() == 2, "proximo: registro 2 (Bia)")
        j.comandos.acao("mala_ultimo").trigger()
        drenar_eventos(2)
        checa("Caio" in md.previa.texto.toPlainText() and not md.previa.botoes["proximo"].isEnabled(),
              "ultimo: Caio, e proximo desligado")
        j.comandos.acao("mala_anterior").trigger()
        drenar_eventos(2)
        checa("Bia" in md.previa.texto.toPlainText(), "anterior: Bia")
        j.comandos.acao("mala_primeiro").trigger()
        drenar_eventos(2)
        checa("Ana" in md.previa.texto.toPlainText(), "primeiro: Ana")
        md._pedir_registro = lambda total, atual: 2
        j.comandos.acao("mala_ir").trigger()
        drenar_eventos(2)
        checa("Caio" in md.previa.texto.toPlainText(), "ir ao registro 3: Caio")
        md.previa.numero.setValue(2)
        md.previa.numero.editingFinished.emit()
        drenar_eventos(2)
        checa("Bia" in md.previa.texto.toPlainText(), "o campo de numero tambem leva ao registro")
        md.navegar("proximo")
        md.navegar("proximo")
        checa_igual(md.registro, 2, "proximo no ultimo registro nao passa do fim")
        checa_igual((doc.toPlainText(), doc.availableUndoSteps(), doc.isModified()), (texto_antes, passos, sujo),
                    "depois de navegar, o documento continua igual")
        md.previa.close()
        drenar_eventos(2)
        checa(md.previa is None and not j.comandos.acao("mala_previa").isChecked(),
              "fechar a janela da previa desmarca o botao")
        j.comandos.acao("mala_previa").trigger()
        drenar_eventos(2)
        checa(md.previa is not None, "ligar de novo abre outra vez")
        j.comandos.acao("mala_previa").trigger()
        drenar_eventos(2)
        checa(md.previa is None and not j.comandos.acao("mala_previa").isChecked(), "desligar o botao fecha a janela")
        j.comandos.acao("mala_proximo").trigger()
        drenar_eventos(2)
        checa(md.previa is not None and j.comandos.acao("mala_previa").isChecked(),
              "navegar com a visualizacao desligada liga a visualizacao")
        md.previa.close()
        drenar_eventos(2)

        # Mesclar.
        janelas = len(gerente.janelas())
        escolhido: list = []
        md._pedir_intervalo = lambda total, atual, pdf: (escolhido.append((total, atual, pdf)), [0, 1, 2])[1]
        with _Avisos(j) as av:
            nova = md.mesclar()
        drenar_eventos(2)
        checa(nova is not None and len(gerente.janelas()) == janelas + 1, "Editar documentos individuais abre uma janela nova")
        checa_igual(escolhido, [(3, 2, False)], "o dialogo recebe o total e o registro atual")
        nd = nova.painel.documento_corpo()
        tn = nd.toPlainText().replace("\ufffc", "")
        checa(all(x in tn for x in ("Ana", "Rio", "Bia", "Lima", "Caio", "Natal")) and "\u00ab" not in tn,
              f"as tres cartas, sem campo ({tn!r})")
        checa_igual(ed.campos(nd), [], "o documento novo nao tem campo de mesclagem")
        checa(nd.isModified() and nova.caminho is None, "sem arquivo e alterado (fechar pergunta se salva)")
        checa("Documentos mesclados" in nova.windowTitle(), f"titulo da janela nova ({nova.windowTitle()})")
        checa(nova.painel.total_de_paginas() >= 3, f"pelo menos uma pagina por registro ({nova.painel.total_de_paginas()})")
        checa(len(ed.campos(doc)) == 3 and doc.toPlainText() == texto_antes, "o documento de origem nao mudou")
        checa(not av.itens, f"mesclagem limpa nao mostra aviso ({av.itens})")
        salvo_novo = escrever(nova._modelo_atual())
        checa_igual(ordem.validar(fx.partes_de(salvo_novo)), [], "o resultado gravado passa no validador")
        _m, avisos_novo = ler(salvo_novo)
        checa_igual(avisos_novo, [], "e abre sem aviso")
        checa(tn.count("Obrigado.") == 3, "o corpo inteiro foi repetido por registro")

        # Intervalo e PDF.
        chamadas: list[str] = []
        original = JanelaPrincipal.exportar_pdf
        JanelaPrincipal.exportar_pdf = lambda self: chamadas.append(self.windowTitle()) or True
        try:
            md._pedir_intervalo = lambda total, atual, pdf: (escolhido.append(pdf), [1])[1]
            with _Avisos(j):
                nova2 = md.mesclar(pdf=True)
        finally:
            JanelaPrincipal.exportar_pdf = original
        drenar_eventos(2)
        checa(nova2 is not None and len(chamadas) == 1 and "Documentos mesclados" in chamadas[0],
              "Mesclar e exportar PDF abre o Exportar PDF do resultado")
        t2 = nova2.painel.documento_corpo().toPlainText()
        checa("Bia" in t2 and "Ana" not in t2 and "Caio" not in t2, "so' o registro escolhido")
        checa_igual(escolhido[-1], True, "o dialogo sabe que e' para PDF")

        # Erros em aviso, sem janela nova.
        n = len(gerente.janelas())
        md._pedir_intervalo = lambda total, atual, pdf: []
        checa(md.mesclar() is None and len(gerente.janelas()) == n, "intervalo vazio: nada acontece")
        md._pedir_intervalo = lambda total, atual, pdf: [0]
        md.fonte = mod.montar_fonte([["Nome"], ["so' um"]], "x.csv")
        with _Avisos(j) as av:
            checa(md.mesclar() is None, "fonte sem o campo que o documento usa: nao mescla")
        checa(av.itens and "não tem o campo" in av.itens[0][1], f"e diz qual campo falta ({av.itens})")
        checa_igual(len(gerente.janelas()), n, "e nenhuma janela nova abre")
        md.fonte = None
        j.comandos.acao("mala_mesclar").trigger()
        drenar_eventos(2)
        checa("fonte de dados" in j.statusBar().currentMessage(), "mesclar sem fonte: a barra de status diz o que fazer")
        j.comandos.acao("mala_previa").trigger()
        drenar_eventos(2)
        checa(md.previa is None and not j.comandos.acao("mala_previa").isChecked(),
              "visualizar sem fonte: nao abre e o botao volta a desmarcado")

        # Documento sem campo, com fonte.
        j3, _ = _abrir_janela(gerente, base, tmp, "semcampo.docx")
        j3.mala_direta.selecionar_fonte(_csv_de_teste(tmp))
        j3.mala_direta._pedir_intervalo = lambda total, atual, pdf: [0]
        with _Avisos(j3) as av:
            checa(j3.mala_direta.mesclar() is None and "não tem campos de mesclagem" in av.itens[0][1],
                  "documento sem campo: aviso que manda inserir o campo")
        j3.mala_direta.fonte = mod.montar_fonte([["A"], ["1"]], "z.csv")
        j3.mala_direta.registro = 0
        checa("não tem campos" in j3.mala_direta.texto_da_previa(), "a previa tambem explica")

        # Campo no cabecalho/nota nao entra.
        _fechar(gerente)


def _fechar_so(gerente, janela) -> None:
    import teste_sumario as ts
    with ts.dialogos(pedir_descartar=lambda *_a: "descartar"):
        janela.painel.documento_corpo().setModified(False)
        janela.close()
    drenar_eventos()


# -- faixa e dialogos -----------------------------------------------------------------------------

def testar_faixa_e_dialogos() -> None:
    secao("faixa e dialogos: aba Correspondencias e nomes de todo controle")
    from PySide6.QtWidgets import QToolButton

    import teste_acessibilidade as ta
    from editdoc import configuracao
    from editdoc.interface import dialogo_mala_direta
    from editdoc.interface.faixa import ABA_CORRESPONDENCIAS, ABAS
    from editdoc.interface.gerente import GerenteDeJanelas

    checa(ABA_CORRESPONDENCIAS in ABAS and ABAS.index(ABA_CORRESPONDENCIAS) == ABAS.index("Referências") + 1,
          "a aba Correspondencias vem depois de Referencias, como no Word")
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, _modelo(), tmp)
        j.faixa.abrir_aba(ABA_CORRESPONDENCIAS)
        drenar_eventos(2)
        botoes = [b.text() for b in j.faixa._correspondencias.findChildren(QToolButton)]
        for esperado in ("Selecionar Dados", "Inserir Campo", "Visualizar Resultados", "Ir ao Registro",
                         "|◂", "◂", "▸", "▸|", "Concluir e Mesclar ▾"):
            checa(esperado in botoes, f"a aba tem '{esperado}'")
        nomes = {b.accessibleName() for b in j.faixa._correspondencias.findChildren(QToolButton)}
        for inicio in ("Escolher a fonte de dados", "Inserir no cursor um campo de mesclagem",
                       "Visualizar resultados", "Visualizar o primeiro registro", "Visualizar o próximo registro"):
            checa(any(n.startswith(inicio) for n in nomes), f"nome acessivel do botao: {inicio}...")
        checa(j.comandos.acao("mala_previa").isCheckable(), "Visualizar resultados e' liga e desliga")
        faltam = ta.nomes_faltando(j)
        checa(not faltam, "nenhum controle da janela sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        with ta.Capturador() as capt:
            dialogo_mala_direta.pedir_campo(None, ["Nome", "Cidade"])
            dialogo_mala_direta.pedir_intervalo(None, 5, 2)
        checa_igual(len(capt.dialogos), 2, "os dois dialogos modais foram examinados")
        d = dialogo_mala_direta.DialogoCampo(None, ["Nome", "Cidade"])
        checa_igual(d.escolha(), "Nome", "o primeiro campo ja' vem escolhido")
        d.lista.setCurrentRow(1)
        checa_igual(d.escolha(), "Cidade", "a escolha do dialogo")
        d.deleteLater()
        vazio = dialogo_mala_direta.DialogoCampo(None, [])
        checa(not vazio._ok.isEnabled() and vazio.escolha() is None, "sem campos: nada a inserir")
        vazio.deleteLater()
        m = dialogo_mala_direta.DialogoMesclar(None, 5, 2)
        checa_igual(m.indices(), [0, 1, 2, 3, 4], "todos os registros")
        m.atual.setChecked(True)
        checa_igual(m.indices(), [2], "o registro atual")
        m.intervalo.setChecked(True)
        m.de.setValue(4)
        m.ate.setValue(2)
        checa_igual(m.indices(), [1, 2, 3], "intervalo, mesmo digitado ao contrario")
        grande = dialogo_mala_direta.DialogoMesclar(None, 5000, 0)
        checa(not grande._ok.isEnabled() and "limite" in grande.aviso.text(),
              "mais registros que o limite: o botao Mesclar desliga e o aviso diz o limite")
        grande.intervalo.setChecked(True)
        grande.de.setValue(1)
        grande.ate.setValue(100)
        checa(grande._ok.isEnabled() and "100 documentos" in grande.aviso.text(), "um intervalo menor libera")
        m.deleteLater()
        grande.deleteLater()
        previa = dialogo_mala_direta.JanelaDaPrevia(None)
        previa.definir(0, 3, "texto")
        previa.show()
        drenar_eventos(2)
        faltam = ta.nomes_faltando(previa)
        checa(not faltam, "a janela da previa: nenhum controle sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        previa.close()
        previa.deleteLater()
        _fechar(gerente)


def main() -> int:
    testar_modelo()
    testar_csv()
    testar_xlsx()
    testar_mesclagem()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_janela()
    testar_faixa_e_dialogos()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
