"""Bibliografia: referencias ABNT, APA e numerico, o XML das fontes e o campo BIBLIOGRAPHY.

- referencias: o texto exato de cada tipo (livro, artigo, capitulo, site, relatorio, tese) em ABNT e
  APA, negrito e italico, ordem alfabetica sem acento, letra do ano, numerico pela primeira citacao;
- fontes no arquivo: `customXml/itemN.xml` com `b:Sources`, itemProps com o GUID, relacao e tipo de
  conteudo; tag, autores, campos por tipo; c14n na volta; uma parte so' (nada duplica);
- documento do Word: fontes de terceiros e customXml de outros programas ficam como vieram; a fonte
  que nao mudou volta byte a byte e a que mudou mantem o que o EditDoc nao modela; modelo (.dotx);
- arquivo hostil: GUID invalido, fonte sem tag, mais de 5000 fontes, DTD, lixo, texto enorme: aviso,
  nunca excecao;
- janela: inserir (com e sem titulo), um Ctrl+Z, atualizar, F9, lista vazia, opcao que o EditDoc nao
  refaz, numerico; negrito no arquivo; estilo "Bibliography".

Cada familia de verificacao tem uma sabotagem de proposito que precisa ser acusada.
"""

from __future__ import annotations

import re

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

import teste_citacoes as tc  # noqa: E402
from editdoc.formato_docx import citacoes as fxc  # noqa: E402
from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.escritor import escrever, escrever_modelo  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import citacoes as mod  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run  # noqa: E402
from editdoc.modelo.estilos import catalogo_padrao  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
B = fxc.NS_B
NS = {"w": W, "b": B}
A = mod.Autor
F = mod.Fonte

CAPITULO = F("Lima2017", "capitulo", (A("Lima", "Pedro"),), "Capítulo um", "2017", editora="Atlas",
             cidade="São Paulo", titulo_obra="Manual de direito",
             autores_obra=(A("Rocha", "Ana"), A("Dias", "Bia")), paginas="30-45", edicao="3")
SITE = F("IBGE2022", "site", (A(entidade="IBGE"),), "Censo 2022", "2022", url="https://ibge.gov.br/censo",
         acesso_dia="5", acesso_mes="3", acesso_ano="2024", titulo_site="Portal do IBGE")
RELATORIO = F("Costa2021", "relatorio", (A("Costa", "Lia"),), "Relatório anual", "2021", cidade="Brasília",
              instituicao="Ministério da Saúde")
TESE = F("Pereira2019", "tese", (A("Pereira", "José"),), "Estudos de campo: uma abordagem", "2019",
         cidade="São Paulo", instituicao="Universidade de São Paulo",
         tipo_trabalho="Tese (Doutorado em Física)")
TODAS = dict(tc.FONTES, capitulo=CAPITULO, site=SITE, relatorio=RELATORIO, tese=TESE)


# -- referencias ----------------------------------------------------------------------------------

ABNT = {
    "livro": ("SILVA, João Carlos. Teoria geral: uma introdução. 2. ed. São Paulo: Atlas, 2020.",
              [("Teoria geral", "negrito")]),
    "livro3": ("SILVA, João; SOUZA, Maria; LIMA, Pedro. Obra coletiva. Rio: Saraiva, 2018.",
               [("Obra coletiva", "negrito")]),
    "livro4": ("SILVA, João et al. Obra grande. [S. l.: s. n.], 2018.", [("Obra grande", "negrito")]),
    "semdata": ("ALVES, Rui. Sem dados. [S. l.: s. n.], [s. d.].", [("Sem dados", "negrito")]),
    "entidade": ("INSTITUTO BRASILEIRO DE GEOGRAFIA E ESTATÍSTICA. Anuário estatístico. Rio de Janeiro: "
                 "IBGE, 2019.", [("Anuário estatístico", "negrito")]),
    "semautor": ("O ESTADO da arte em estudos. São Paulo: Edusp, 2015.",
                 [("O ESTADO da arte em estudos", "negrito")]),
    "artigo": ("SOUZA, Maria. Um estudo de caso. Revista Brasileira de X, Rio de Janeiro, v. 10, n. 2, "
               "p. 10-20, 2019.", [("Revista Brasileira de X", "negrito")]),
    "capitulo": ("LIMA, Pedro. Capítulo um. In: ROCHA, Ana; DIAS, Bia. Manual de direito. 3. ed. São "
                 "Paulo: Atlas, 2017. p. 30-45.", [("Manual de direito", "negrito")]),
    "site": ("IBGE. Censo 2022. Portal do IBGE, 2022. Disponível em: https://ibge.gov.br/censo. "
             "Acesso em: 5 mar. 2024.", [("Censo 2022", "negrito")]),
    "relatorio": ("COSTA, Lia. Relatório anual. Brasília: Ministério da Saúde, 2021.",
                  [("Relatório anual", "negrito")]),
    "tese": ("PEREIRA, José. Estudos de campo: uma abordagem. 2019. Tese (Doutorado em Física) – "
             "Universidade de São Paulo, São Paulo, 2019.", [("Estudos de campo", "negrito")]),
}
APA = {
    "livro": ("Silva, J. C. (2020). Teoria geral: uma introdução (2. ed.). Atlas.",
              [("Teoria geral: uma introdução", "italico")]),
    "livro3": ("Silva, J., Souza, M., & Lima, P. (2018). Obra coletiva. Saraiva.",
               [("Obra coletiva", "italico")]),
    "semdata": ("Alves, R. (s.d.). Sem dados.", [("Sem dados", "italico")]),
    "semautor": ("O estado da arte em estudos. (2015). Edusp.",
                 [("O estado da arte em estudos", "italico")]),
    "artigo": ("Souza, M. (2019). Um estudo de caso. Revista Brasileira de X, 10(2), 10-20.",
               [("Revista Brasileira de X", "italico"), ("10", "italico")]),
    "capitulo": ("Lima, P. (2017). Capítulo um. Em A. Rocha & B. Dias (Org.), Manual de direito "
                 "(3. ed., pp. 30-45). Atlas.", [("Manual de direito", "italico")]),
    "site": ("IBGE. (2022). Censo 2022. Portal do IBGE. Recuperado em 5 de março de 2024, de "
             "https://ibge.gov.br/censo", [("Censo 2022", "italico")]),
    "tese": ("Pereira, J. (2019). Estudos de campo: uma abordagem [Tese (Doutorado em Física), "
             "Universidade de São Paulo].", [("Estudos de campo: uma abordagem", "italico")]),
}


def _confere(chave: str, estilo: str, texto: str, destaques: list) -> list[str]:
    """O que esta' errado na referencia (vazio = certa). O mesmo checador pega a sabotagem."""
    r = mod.referencia(TODAS[chave], estilo)
    erros = []
    if r.texto != texto:
        erros.append(f"texto: {r.texto!r}")
    if [(t, f) for t, f in r.partes if f] != destaques:
        erros.append(f"destaques: {[(t, f) for t, f in r.partes if f]}")
    return erros


def testar_referencias() -> None:
    secao("referencias: texto exato e destaque de cada tipo, ABNT e APA")
    for chave, (texto, destaques) in ABNT.items():
        checa_igual(_confere(chave, "abnt", texto, destaques), [], f"ABNT {chave}")
    for chave, (texto, destaques) in APA.items():
        checa_igual(_confere(chave, "apa", texto, destaques), [], f"APA {chave}")
    r = mod.referencia(TODAS["livro"], "numerico", numero=3)
    checa_igual(r.texto, "[3] " + ABNT["livro"][0], "numerico: o [n] na frente da referencia")
    checa_igual(r.partes[0], ("[3] ", ""), "o [n] nao e' negrito")
    # Sabotagem: texto e destaque adulterados sao acusados.
    checa(bool(_confere("livro", "abnt", ABNT["livro"][0].replace("2020", "2021"), ABNT["livro"][1]))
          and bool(_confere("livro", "abnt", ABNT["livro"][0], [("Teoria geral", "italico")])),
          "sabotagem: ano trocado e destaque trocado sao acusados")
    # Negrito so' no titulo do livro (NBR 6023), nunca no autor nem na editora.
    negritos = [t for t, f in mod.referencia(TODAS["livro"], "abnt").partes if f == "negrito"]
    checa_igual(negritos, ["Teoria geral"], "ABNT: so' o titulo (ate' os dois-pontos) em negrito")
    # Texto com sinais e espacos sobrando nao quebra o formato.
    sujo = TODAS["livro"].com(titulo="  Com   espaços.  ", editora=" Atlas ")
    checa("Com espaços." in mod.referencia(mod.limpar_fonte(sujo), "abnt").texto
          and ".." not in mod.referencia(mod.limpar_fonte(sujo), "abnt").texto,
          "titulo que ja' termina em ponto nao ganha dois pontos")


def testar_ordem() -> None:
    secao("ordem: por autor sem acento nem caixa, letra do ano, numerico, estilo desconhecido")
    fontes = [F("t1", "livro", (A("Zeca", "Ana"),), "Z", "2000"), F("t2", "livro", (A("Ávila", "Bia"),), "A", "2001"),
              F("t3", "livro", (A("Alves", "Rui"),), "B", "1999"), F("t4", "livro", (A("Álvares", "Eva"),), "C", "2002")]
    refs = mod.referencias(fontes, "abnt")
    checa_igual([r.tag for r in refs], ["t4", "t3", "t2", "t1"], "Álvares, Alves, Ávila, Zeca (acento nao pesa)")
    checa_igual([r.tag for r in mod.referencias(fontes, "apa")], ["t4", "t3", "t2", "t1"], "o mesmo em APA")
    mesmos = [F("m1", "livro", (A("Silva", "João"),), "Beta", "2020"),
              F("m2", "livro", (A("Silva", "João"),), "Alfa", "2020"),
              F("m3", "livro", (A("Silva", "João"),), "Gama", "2019")]
    refs = mod.referencias(mesmos, "abnt")
    checa_igual([(r.tag, r.texto.split()[-1]) for r in refs], [("m3", "2019."), ("m2", "2020a."), ("m1", "2020b.")],
                "mesmo autor: pelo ano; mesmo ano ganha a letra pela ordem do titulo")
    checa_igual([r.tag for r in mod.referencias(fontes, "numerico", {"t1": 1, "t2": 2, "t3": 3, "t4": 4})],
                ["t1", "t2", "t3", "t4"], "numerico: pela primeira citacao")
    checa_igual([r.texto[:4] for r in mod.referencias(fontes, "numerico", {"t1": 1, "t2": 2, "t3": 3, "t4": 4})],
                ["[1] ", "[2] ", "[3] ", "[4] "], "numerico: [n] em cada linha")
    checa_igual(mod.referencias(fontes, None), [], "estilo que o EditDoc nao formata: lista vazia")
    checa_igual(mod.referencias([], "abnt"), [], "nenhuma fonte citada: lista vazia")
    # Sabotagem: a ordem errada e' acusada.
    checa([r.tag for r in refs] != ["m1", "m2", "m3"], "sabotagem: a ordem de entrada nao e' a de saida")


# -- fontes no arquivo ----------------------------------------------------------------------------

def _modelo_simples(corpo: str = "Texto.") -> Documento:
    return Documento(paragrafos=[Paragrafo(runs=[Run(corpo)])], estilos=catalogo_padrao())


def _gravar(modelo, catalogo):
    modelo.pacote = fxc.aplicar(modelo.pacote, catalogo)
    return escrever(modelo)


def _item(partes: dict[str, bytes]) -> str | None:
    return next((n for n in sorted(partes) if re.fullmatch(r"customXml/item\d+\.xml", n)
                 and b"bibliography" in partes[n]), None)


def _c14n(dados: bytes) -> bytes:
    return etree.tostring(etree.fromstring(dados), method="c14n")


def testar_xml_das_fontes() -> None:
    secao("fontes no arquivo: b:Sources, itemProps, relacao, tipo de conteudo, c14n e sem duplicar")
    modelo, _avisos = ler(escrever(_modelo_simples()))
    cat = mod.Catalogo()
    checa(fxc.aplicar(modelo.pacote, cat) is modelo.pacote, "catalogo intocado: o pacote volta o mesmo")
    for f in TODAS.values():
        cat.adicionar(f)
    cat.definir_estilo("apa")
    dados = _gravar(modelo, cat)
    partes = fx.partes_de(dados)
    nome = _item(partes)
    checa(nome is not None, f"a parte das fontes existe ({nome})")
    raiz = etree.fromstring(partes[nome])
    checa_igual((raiz.tag, raiz.get("SelectedStyle"), raiz.get("StyleName"), raiz.get("Version")),
                ("{%s}Sources" % B, "\\APASixthEditionOfficeOnline.xsl", "APA", "6"), "raiz e estilo APA")
    fontes = raiz.findall("b:Source", NS)
    checa_igual(len(fontes), len(TODAS), "uma b:Source por fonte")
    tipos = {s.findtext("b:Tag", namespaces=NS): s.findtext("b:SourceType", namespaces=NS) for s in fontes}
    checa_igual(tipos, {"Silva2020": "Book", "Silva2018": "Book", "Silva2018b": "Book", "Alves": "Book",
                        "IBGE2019": "Book", "Estado2015": "Book", "Souza2019": "JournalArticle",
                        "Lima2017": "BookSection", "IBGE2022": "InternetSite", "Costa2021": "Report",
                        "Pereira2019": "Report"}, "SourceType de cada tipo")
    livro = next(s for s in fontes if s.findtext("b:Tag", namespaces=NS) == "Silva2020")
    checa_igual([livro.findtext(f"b:{x}", namespaces=NS) for x in ("Title", "Year", "Edition", "Publisher", "City", "LCID")],
                ["Teoria geral: uma introdução", "2020", "2", "Atlas", "São Paulo", "1046"], "campos do livro")
    checa_igual(livro.findtext("b:Author/b:Author/b:NameList/b:Person/b:Last", namespaces=NS), "Silva",
                "autor: b:Last")
    checa_igual(livro.findtext("b:Author/b:Author/b:NameList/b:Person/b:First", namespaces=NS), "João Carlos",
                "autor: b:First")
    tese = next(s for s in fontes if s.findtext("b:Tag", namespaces=NS) == "Pereira2019")
    checa_igual(tese.findtext("b:ThesisType", namespaces=NS), "Tese (Doutorado em Física)", "tese: ThesisType")
    ent = next(s for s in fontes if s.findtext("b:Tag", namespaces=NS) == "IBGE2019")
    checa_igual(ent.findtext("b:Author/b:Author/b:Corporate", namespaces=NS),
                "Instituto Brasileiro de Geografia e Estatística", "instituicao: b:Corporate")
    guids = [s.findtext("b:Guid", namespaces=NS) for s in fontes]
    checa(all(mod.guid_valido(g) for g in guids) and len(set(guids)) == len(guids),
          "cada fonte tem GUID valido e diferente")
    props = next(n for n in partes if re.fullmatch(r"customXml/itemProps\d+\.xml", n))
    checa(mod.guid_valido(etree.fromstring(partes[props]).get("{%s}itemID" % fxc.NS_DS)), "itemProps com itemID")
    checa_igual(ordem.validar(partes), [], "o pacote passa no validador")
    # Volta: as mesmas fontes, o mesmo estilo e c14n estavel.
    modelo2, avisos2 = ler(dados)
    cat2, av = fxc.ler(modelo2.pacote)
    checa_igual((av, avisos2), ([], []), "abre sem aviso")
    checa_igual([f.com(guid="") for f in cat2.fontes], [f for f in TODAS.values()], "as fontes voltam iguais")
    checa_igual(cat2.estilo, "apa", "o estilo volta")
    checa(not cat2.modificado and fxc.aplicar(modelo2.pacote, cat2) is modelo2.pacote,
          "aberto e nao mexido: o pacote volta o mesmo objeto")
    dados2 = escrever(modelo2)
    checa(_c14n(fx.partes_de(dados2)[nome]) == _c14n(partes[nome]), "regravar: o XML das fontes igual (c14n)")
    # Gravar duas vezes o mesmo catalogo: uma parte so', mesmos bytes.
    modelo3, _ = ler(dados)
    cat3, _ = fxc.ler(modelo3.pacote)
    cat3.definir_estilo("abnt")
    d3 = _gravar(modelo3, cat3)
    modelo4, _ = ler(d3)
    cat4, _ = fxc.ler(modelo4.pacote)
    cat4.definir_estilo("apa")
    cat4.definir_estilo("abnt")
    d4 = _gravar(modelo4, cat4)
    p3, p4 = fx.partes_de(d3), fx.partes_de(d4)
    checa_igual(sorted(n for n in p4 if n.startswith("customXml/")), sorted(n for n in partes if n.startswith("customXml/")),
                "gravar de novo nao cria parte nova")
    checa(p3[nome] == p4[nome], "a mesma mudanca regravada: mesmos bytes")
    checa(etree.fromstring(p4[nome]).get("SelectedStyle") == "\\ABNT.XSL", "o estilo mudou para ABNT")
    rels = p4["word/_rels/document.xml.rels"].decode("utf-8")
    checa_igual(rels.count(fxc.RT_CUSTOM_XML + '"'), 1, "uma relacao customXml so'")
    ct = p4["[Content_Types].xml"].decode("utf-8")
    checa(ct.count("itemProps") == 1, "um Override de itemProps so'")
    # Sabotagem: ler() acusa uma fonte adulterada (outro ano) como diferente.
    adulterado = partes[nome].replace(b"<b:Year>2020</b:Year>", b"<b:Year>1999</b:Year>")
    checa(adulterado != partes[nome], "a adulteracao mudou o arquivo")
    outro, _ = ler(fx.montar({**partes, nome: adulterado}))
    cat5, _ = fxc.ler(outro.pacote)
    checa([f.com(guid="") for f in cat5.fontes] != [f for f in TODAS.values()],
          "sabotagem: o ano adulterado no arquivo aparece como fonte diferente")
    # Modelo (.dotx): as fontes tambem ficam.
    modelo6, _ = ler(dados)
    dotx, _avisos = escrever_modelo(modelo6)
    pdotx = fx.partes_de(dotx)
    checa(_item(pdotx) is not None and _c14n(pdotx[_item(pdotx)]) == _c14n(partes[nome]),
          ".dotx: o item de fontes continua")


# -- documento do Word ----------------------------------------------------------------------------

BIB = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
PESSOA = ('<b:Author><b:Author><b:NameList><b:Person><b:Last>{}</b:Last><b:First>{}</b:First></b:Person>'
          '</b:NameList></b:Author></b:Author>')
FONTE_A = ('<b:Source><b:Tag>Pereira12</b:Tag><b:SourceType>Book</b:SourceType>'
           '<b:Guid>{11111111-1111-1111-1111-111111111111}</b:Guid>' + PESSOA.format("Pereira", "Ana")
           + '<b:Title>Um livro</b:Title><b:Year>2012</b:Year><b:City>Lisboa</b:City>'
           '<b:Publisher>Editora X</b:Publisher><b:Month>3</b:Month><b:Comments>nota do autor</b:Comments>'
           '<b:LCID>1046</b:LCID></b:Source>')
FONTE_B = ('<b:Source><b:Tag>Moreira15</b:Tag><b:SourceType>JournalArticle</b:SourceType>'
           '<b:Guid>{22222222-2222-2222-2222-222222222222}</b:Guid>' + PESSOA.format("Moreira", "Caio")
           + '<b:Title>Um artigo</b:Title><b:JournalName>Revista Y</b:JournalName><b:Year>2015</b:Year>'
           '<b:Pages>3-9</b:Pages><b:Volume>4</b:Volume><b:Issue>1</b:Issue><b:LCID>1046</b:LCID></b:Source>')
GUID_DO_ITEM = "{7B1E0C52-3F0B-4A7C-9D2E-1A2B3C4D5E6F}"


def fontes_do_word(fontes: str = FONTE_A + FONTE_B, estilo: str = 'SelectedStyle="\\APASixthEditionOfficeOnline.xsl" '
                   'StyleName="APA" Version="6"', extra: str = "") -> bytes:
    return ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\r\n'
            f'<b:Sources xmlns:b="{BIB}" xmlns="{BIB}" {estilo}>' + fontes + extra
            + "</b:Sources>").encode("utf-8")


def docx_do_word_com_fontes(fontes: bytes | None = None, guid: str = GUID_DO_ITEM,
                            nome: str = "customXml/item2.xml", corpo: str | None = None) -> bytes:
    """Um .docx com o pacote do Word (customXml/item1 de outro programa) e as fontes em item2."""
    base = fx.docx_com_pacote_do_word(corpo) if corpo else fx.docx_com_pacote_do_word()
    partes = fx.partes_de(base)
    numero = re.search(r"item(\d+)\.xml", nome).group(1)
    partes[nome] = fontes if fontes is not None else fontes_do_word()
    partes[f"customXml/itemProps{numero}.xml"] = (
        fx._XML + f'<ds:datastoreItem ds:itemID="{guid}" xmlns:ds="http://schemas.openxmlformats.org/'
        'officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="' + BIB
        + '"/></ds:schemaRefs></ds:datastoreItem>').encode("utf-8")
    partes[f"customXml/_rels/item{numero}.xml.rels"] = (
        fx._XML + fx._RELS + f'<Relationship Id="rId1" Type="{fx.RT_CUSTOM_XML_PROPS}" '
        f'Target="itemProps{numero}.xml"/></Relationships>').encode("utf-8")
    rels = partes["word/_rels/document.xml.rels"].decode("utf-8")
    partes["word/_rels/document.xml.rels"] = rels.replace(
        "</Relationships>", f'<Relationship Id="rId90" Type="{fx.RT_CUSTOM_XML}" Target="../{nome}"/>'
        "</Relationships>").encode("utf-8")
    ct = partes["[Content_Types].xml"].decode("utf-8")
    partes["[Content_Types].xml"] = ct.replace(
        "</Types>", f'<Override PartName="/customXml/itemProps{numero}.xml" '
        f'ContentType="{fx.CT_CUSTOM_XML_PROPS}"/></Types>').encode("utf-8")
    return fx.montar(partes)


def testar_documento_do_word() -> None:
    secao("documento do Word: fontes de terceiros, customXml alheio, fonte que nao mudou volta igual")
    dados = docx_do_word_com_fontes()
    antes = fx.partes_de(dados)
    modelo, avisos = ler(dados)
    cat, av = fxc.ler(modelo.pacote)
    checa_igual(([a.codigo for a in avisos if a.codigo.startswith("FONTES")], av), ([], []),
                "abre sem aviso das fontes")
    checa_igual([f.tag for f in cat.fontes], ["Pereira12", "Moreira15"], "as duas fontes do Word")
    checa_igual((cat.estilo, cat.guid), ("apa", GUID_DO_ITEM), "estilo APA e o GUID do item")
    a = cat.por_tag("Pereira12")
    checa_igual((a.tipo, a.titulo, a.ano, a.cidade, a.editora, a.autores), ("livro", "Um livro", "2012", "Lisboa",
                                                                         "Editora X", (A("Pereira", "Ana"),)),
                "campos da fonte do Word")
    checa_igual(cat.por_tag("Moreira15").paginas, "3-9", "o artigo: paginas")
    # Sem mudanca: nada e' regravado.
    checa(fxc.aplicar(modelo.pacote, cat) is modelo.pacote, "sem mudanca: o mesmo pacote")
    d0 = escrever(modelo)
    p0 = fx.partes_de(d0)
    for nome in ("customXml/item1.xml", "customXml/itemProps1.xml", "customXml/item2.xml", "customXml/itemProps2.xml"):
        checa(p0.get(nome) is not None and _c14n(p0[nome]) == _c14n(antes[nome]), f"{nome} igual (c14n) ao salvar sem mudar")
    # Muda uma fonte (titulo da primeira) e acrescenta outra.
    cat.substituir("Pereira12", a.com(titulo="Outro titulo"))
    cat.adicionar(F("Nova99", "livro", (A("Nova", "Eva"),), "Obra nova", "1999"))
    modelo.pacote = fxc.aplicar(modelo.pacote, cat)
    d1 = escrever(modelo)
    p1 = fx.partes_de(d1)
    checa_igual(ordem.validar(p1), [], "o pacote regravado passa no validador")
    checa(_c14n(p1["customXml/item1.xml"]) == _c14n(antes["customXml/item1.xml"])
          and p1["customXml/itemProps1.xml"] == antes["customXml/itemProps1.xml"],
          "o customXml de outro programa fica intacto")
    raiz = etree.fromstring(p1["customXml/item2.xml"])
    fontes = {s.findtext("b:Tag", namespaces=NS): s for s in raiz.findall("b:Source", NS)}
    checa_igual(list(fontes), ["Pereira12", "Moreira15", "Nova99"], "as fontes na ordem, a nova no fim")
    original = etree.fromstring(antes["customXml/item2.xml"]).findall("b:Source", NS)
    checa(etree.tostring(fontes["Moreira15"], method="c14n", exclusive=True)
          == etree.tostring(original[1], method="c14n", exclusive=True),
          "a fonte que nao mudou volta byte a byte (c14n)")
    editada = fontes["Pereira12"]
    checa_igual((editada.findtext("b:Title", namespaces=NS), editada.findtext("b:Month", namespaces=NS),
                 editada.findtext("b:Comments", namespaces=NS), editada.findtext("b:Guid", namespaces=NS)),
                ("Outro titulo", "3", "nota do autor", "{11111111-1111-1111-1111-111111111111}"),
                "a fonte editada: titulo novo e o que o EditDoc nao modela (Month, Comments, Guid) mantido")
    checa_igual(raiz.get("SelectedStyle"), "\\APASixthEditionOfficeOnline.xsl", "o estilo do arquivo mantido")
    checa(not [n for n in p1 if n not in antes and n.startswith("customXml/")], "nenhuma parte customXml nova")
    checa_igual(etree.fromstring(p1["customXml/itemProps2.xml"]).get("{%s}itemID" % fxc.NS_DS), GUID_DO_ITEM,
                "o GUID do item continua o mesmo")
    # Sabotagem: perder o Month seria acusado pelo mesmo teste.
    sem_mes = p1["customXml/item2.xml"].replace(b"<b:Month>3</b:Month>", b"")
    checa(sem_mes != p1["customXml/item2.xml"] and etree.fromstring(sem_mes).find(
        "b:Source/b:Month", NS) is None, "sabotagem: sem o Month o checador acusaria a perda")
    # Outro estilo do Word (Chicago): nao e' formatado; fica como veio.
    chicago = docx_do_word_com_fontes(fontes_do_word(estilo='SelectedStyle="\\Chicago.XSL" StyleName="Chicago" Version="15"'))
    mc, _ = ler(chicago)
    cc, _ = fxc.ler(mc.pacote)
    checa(cc.estilo is None, "estilo Chicago: o EditDoc nao o formata (estilo None)")
    checa_igual(mod.texto_da_citacao(mod.Citacao(("Pereira12",)), cc.mapa(), cc.estilo), None,
                "... e a citacao nesse estilo nao e' refeita")
    # Fonte de outro tipo do Word: aparece, e volta igual.
    outro = docx_do_word_com_fontes(fontes_do_word(
        FONTE_A.replace("<b:SourceType>Book", "<b:SourceType>Film") + FONTE_B))
    mo, avo = ler(outro)
    co, _ = fxc.ler(mo.pacote)
    checa_igual((len(co.fontes), co.por_tag("Pereira12").tipo), (2, "outro"), "tipo do Word desconhecido: 'outro'")
    co.adicionar(F("Z1", "livro", (A("Z", "Z"),), "Zeta"))
    mo.pacote = fxc.aplicar(mo.pacote, co)
    novo = etree.fromstring(fx.partes_de(escrever(mo))["customXml/item2.xml"])
    checa_igual(novo.findtext("b:Source/b:SourceType", namespaces=NS), "Film", "o SourceType Film volta como estava")


# -- arquivo hostil -------------------------------------------------------------------------------

def testar_hostil() -> None:
    secao("arquivo hostil: GUID, fonte sem tag, excesso, DTD, lixo e texto enorme viram aviso")
    # GUID do item invalido.
    d = docx_do_word_com_fontes(guid="{nao-e-guid}")
    m, avisos = ler(d)
    cat, av = fxc.ler(m.pacote)
    checa(any(a.codigo == "FONTES_GUID" for a in av), "itemID invalido: aviso FONTES_GUID")
    checa_igual(len(cat.fontes), 2, "... e as fontes continuam legiveis")
    cat.adicionar(F("Novo1", "livro", (A("N", "N"),), "Novo"))
    m.pacote = fxc.aplicar(m.pacote, cat)
    novo = etree.fromstring(fx.partes_de(escrever(m))["customXml/itemProps2.xml"]).get("{%s}itemID" % fxc.NS_DS)
    checa(mod.guid_valido(novo) and novo != "{nao-e-guid}", f"ao gravar o GUID invalido e' trocado por um valido ({novo})")
    # GUID de fonte invalido.
    d = docx_do_word_com_fontes(fontes_do_word(FONTE_A.replace("{11111111-1111-1111-1111-111111111111}", "xx")))
    cat, av = fxc.ler(ler(d)[0].pacote)
    checa(any(a.codigo == "FONTES_GUID_FONTE" for a in av), "Guid de fonte invalido: aviso FONTES_GUID_FONTE")
    # Fonte sem tag e fonte repetida: ficam no arquivo.
    sem_tag = '<b:Source><b:SourceType>Book</b:SourceType><b:Title>Sem etiqueta</b:Title></b:Source>'
    d = docx_do_word_com_fontes(fontes_do_word(FONTE_A + sem_tag + FONTE_A))
    m, _ = ler(d)
    cat, av = fxc.ler(m.pacote)
    checa(any(a.codigo == "FONTES_SEM_TAG" and a.contagem == 2 for a in av), "sem tag e repetida: aviso com a contagem")
    checa_igual([f.tag for f in cat.fontes], ["Pereira12"], "so' a primeira de cada tag vira fonte")
    cat.substituir("Pereira12", cat.por_tag("Pereira12").com(ano="2013"))
    m.pacote = fxc.aplicar(m.pacote, cat)
    raiz = etree.fromstring(fx.partes_de(escrever(m))["customXml/item2.xml"])
    checa_igual(len(raiz.findall("b:Source", NS)), 3, "as tres b:Source continuam no arquivo")
    checa(any(s.findtext("b:Title", namespaces=NS) == "Sem etiqueta" for s in raiz.findall("b:Source", NS)),
          "a fonte sem tag ficou como veio")
    # Mais de 5000 fontes: bloqueio.
    muitas = "".join(f"<b:Source><b:Tag>T{i}</b:Tag><b:SourceType>Book</b:SourceType><b:Title>t{i}</b:Title></b:Source>"
                     for i in range(mod.FONTES_MAXIMAS + 5))
    d = docx_do_word_com_fontes(fontes_do_word(muitas))
    m, avisos = ler(d)
    cat, av = fxc.ler(m.pacote)
    checa(cat.bloqueio and any(a.codigo == "FONTES_LIMITE" for a in av), "mais de 5000 fontes: bloqueio e aviso")
    cat.adicionar(F("Tx", "livro", (A("A", "B"),), "C"))
    checa(fxc.aplicar(m.pacote, cat) is m.pacote, "catalogo bloqueado: o arquivo nao e' regravado")
    # DTD com entidade, XML quebrado, lixo.
    dtd = ('<?xml version="1.0"?><!DOCTYPE b:Sources [<!ENTITY x "EXPANDIU">]><b:Sources xmlns:b="' + BIB
           + '"><b:Source><b:Tag>A1</b:Tag><b:Title>&x;</b:Title></b:Source></b:Sources>').encode()
    for nome, bruto in (("DTD com entidade", dtd), ("XML quebrado", b"<b:Sources xmlns:b='" + BIB.encode() + b"'><b:Source>"),
                        ("lixo binario", b"\x00\xff\xfe" * 50 + b"Sources"), ("vazio", b"")):
        try:
            m, avisos_do_arquivo = ler(docx_do_word_com_fontes(bruto))
            checa(any(a.codigo == "PARTE_PERDIDA" for a in avisos_do_arquivo),
                  f"{nome}: o leitor do pacote avisa que a parte ilegivel nao e' mantida")
            cat, av = fxc.ler(m.pacote)
            visto = "".join(f.titulo for f in cat.fontes)
            checa("EXPANDIU" not in visto, f"{nome}: nenhuma excecao e a entidade nao e' expandida")
            cat.adicionar(F("Seguro1", "livro", (A("S", "S"),), "Seguro"))
            m.pacote = fxc.aplicar(m.pacote, cat)
            partes = fx.partes_de(escrever(m))
            checa("EXPANDIU" not in b"".join(partes[n] for n in partes if n.startswith("customXml/")).decode("utf-8", "replace"),
                  f"{nome}: a entidade nao vai para o arquivo gravado")
            checa_igual(ordem.validar(partes), [], f"{nome}: o arquivo gravado passa no validador")
            cat2, _ = fxc.ler(ler(fx.montar(partes))[0].pacote)
            checa([f.tag for f in cat2.fontes] == ["Seguro1"], f"{nome}: a fonte nova foi gravada e le' de volta")
        except Exception as exc:  # noqa: BLE001 - a prova e' justamente nao levantar
            checa(False, f"{nome}: levantou {type(exc).__name__}: {exc}")
    # ParteOpaca solta e pacote None.
    checa(fxc.ler(None)[0].fontes == [] and fxc.aplicar(None, mod.Catalogo()) is None, "sem pacote: catalogo vazio, nada a gravar")
    # Texto enorme e caracteres de controle.
    f = mod.limpar_fonte(F("T9", "livro", (A("A" * 5000, "b\x00c\x0b"),), "x" * 9000 + "\x00y"))
    checa(len(f.titulo) <= mod.TEXTO_MAXIMO and "\x00" not in f.titulo, "titulo enorme e' cortado e sem controle")
    checa(len(f.autores[0].sobrenome) <= 200 and f.autores[0].nome == "bc", "autor: cortado e sem controle")
    # Sabotagem: o checador de "aviso" nao passa quando o arquivo e' bom.
    cat_ok, av_ok = fxc.ler(ler(docx_do_word_com_fontes())[0].pacote)
    checa(not av_ok and not cat_ok.bloqueio, "sabotagem: o arquivo bom nao gera aviso (o aviso dos hostis e' real)")


# -- janela ---------------------------------------------------------------------------------------

def _bibliografia(doc) -> list[str]:
    """O texto de cada paragrafo do resultado do BIBLIOGRAPHY (sem as marcas)."""
    from editdoc.edicao import citacoes as ed
    lista = ed.bibliografias(doc)
    if not lista:
        return []
    ini, fim, _campo = lista[0]
    texto = doc.toPlainText()[ini:fim + 1]
    return [t.replace("￼", "") for t in texto.split("\n") if t.replace("￼", "")]


def _esperadas(j, estilo: str | None = None) -> list[str]:
    """As referencias esperadas das fontes citadas (outro caminho que o da bibliografia da janela)."""
    doc = j.painel.documento_corpo()
    cat = j.citacoes.catalogo
    tags = [t for tags, _x in tc._citacoes(doc) if tags for t in tags]
    numeros = mod.numeros_de_citacao(tags)
    citadas = [cat.por_tag(t) for t in dict.fromkeys(tags) if cat.por_tag(t)]
    return [r.texto for r in mod.referencias(citadas, estilo or cat.estilo, numeros)]


def _inserir(j, id_: str = "inserir_bibliografia") -> None:
    j.comandos.acao(id_).trigger()
    drenar_eventos(2)


def testar_janela() -> None:
    secao("janela: inserir bibliografia, um Ctrl+Z, atualizar, F9, lista vazia, numerico")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.ponte_qt import estilos as pq_estilos

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = tc._abrir_janela(gerente, tc.documento(), tmp, "bibliografia.docx")
        p = j.painel
        doc = p.documento_corpo()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        tc._cadastrar(j, "livro", "artigo", "entidade", "livro3")
        # Sem citacao nenhuma: o aviso.
        tc._fim(p)
        _inserir(j)
        checa_igual(_bibliografia(doc), [mod.SEM_FONTES], "nenhuma fonte citada: o aviso no lugar da lista")
        checa("sem fontes citadas" in mensagens[-1], f"a barra de status avisa ({mensagens[-1]!r})")
        _tecla_z = lambda: tc._tecla(p, Qt.Key.Key_Z, ctrl)  # noqa: E731
        _tecla_z()
        checa_igual(_bibliografia(doc), [], "um Ctrl+Z desfaz a bibliografia inteira")
        # Citar duas e inserir.
        tc._cursor_depois(p, "Segundo parágrafo")
        tc._citar(j, ["Souza2019"])
        tc._cursor_depois(p, "Primeiro")
        tc._citar(j, ["Silva2020"])
        tc._fim(p)
        passos = doc.availableUndoSteps()
        antes = doc.toPlainText()
        _inserir(j)
        esperado = _esperadas(j)
        checa_igual(esperado, [tc.FONTES["livro"] and ABNT["livro"][0], ABNT["artigo"][0]],
                    "as duas referencias esperadas: ordem alfabetica (SILVA, SOUZA)")
        checa_igual(_bibliografia(doc), esperado, "a bibliografia da janela confere com o modelo")
        cat = pq_estilos.catalogo(doc)
        checa(cat.por_nome(mod.ESTILO_BIBLIOGRAFIA) is not None, "o estilo 'Bibliography' existe no catalogo")
        _tecla_z()
        checa_igual(doc.toPlainText(), antes, "Ctrl+Z desfaz")
        tc._tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(_bibliografia(doc), esperado, "Ctrl+Y refaz")
        checa("2 referências" in mensagens[-1] or "Bibliografia inserida" in "".join(mensagens),
              "a barra de status conta as referencias")
        # Recusa dentro da bibliografia.
        from editdoc.edicao import citacoes as ed
        ini, _fim_, _c = ed.bibliografias(doc)[0]
        c = p.textCursor()
        c.setPosition(ini + 5)
        p.setTextCursor(c)
        passos = doc.availableUndoSteps()
        _inserir(j)
        checa_igual((len(ed.bibliografias(doc)), doc.availableUndoSteps()), (1, passos),
                    "inserir dentro da bibliografia: recusado")
        # Nova citacao + Atualizar bibliografia.
        tc._cursor_depois(p, "Terceiro")
        tc._citar(j, ["IBGE2019"])
        checa_igual(_bibliografia(doc), esperado, "a bibliografia nao muda sozinha ao citar")
        c = p.textCursor()
        ini, _fim_, _c = ed.bibliografias(doc)[0]
        c.setPosition(ini + 5)
        p.setTextCursor(c)
        passos = doc.availableUndoSteps()
        _inserir(j, "atualizar_bibliografia")
        novo = _esperadas(j)
        checa_igual(len(novo), 3, "tres referencias agora")
        checa_igual(_bibliografia(doc), novo, "Atualizar bibliografia: refeita")
        _tecla_z()
        checa_igual(_bibliografia(doc), esperado, "Ctrl+Z volta a lista anterior")
        tc._tecla(p, Qt.Key.Key_Y, ctrl)
        # F9: adulterar e refazer; F9 certo nao cria passo.
        ini, fim, _c = ed.bibliografias(doc)[0]
        c = p.textCursor()
        c.setPosition(ini + 1)
        c.setPosition(ini + 8, c.MoveMode.KeepAnchor)
        c.insertText("ADULTER")
        checa(_bibliografia(doc) != novo, "sabotagem: o texto adulterado difere do esperado")
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(_bibliografia(doc), novo, "F9 refaz a bibliografia adulterada")
        passos = doc.availableUndoSteps()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(doc.availableUndoSteps(), passos, "F9 com tudo certo: nenhum passo novo")
        # Fonte mudada no catalogo: F9 acompanha tambem a bibliografia.
        j.citacoes.catalogo.substituir("Silva2020", tc.FONTES["livro"].com(titulo="Titulo trocado"))
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa(any("Titulo trocado" in t for t in _bibliografia(doc)), "F9 acompanha a fonte editada")
        j.citacoes.catalogo.substituir("Silva2020", tc.FONTES["livro"])
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        # Salvar: negrito no arquivo, estilo no styles.xml, campo BIBLIOGRAPHY.
        _ok, perdas, partes = tc._gravar_e_ler(j, arquivo)
        checa(_ok and not perdas, "salvar sem aviso de perda")
        checa_igual(ordem.validar(partes), [], "o pacote passa no validador")
        raiz = etree.fromstring(partes["word/document.xml"])
        instr = [t for t in raiz.xpath("//w:instrText/text()", namespaces=NS) if "BIBLIOGRAPHY" in t]
        checa_igual(instr, [" BIBLIOGRAPHY \\l 1046 "], "o campo BIBLIOGRAPHY \\l 1046")
        paragrafos = raiz.xpath("//w:p[w:pPr/w:pStyle/@w:val='Bibliography']", namespaces=NS)
        checa_igual(len(paragrafos), 3, "tres paragrafos no estilo Bibliography")
        negritos = [t for p_ in paragrafos for r in p_.xpath("w:r[w:rPr/w:b]", namespaces=NS)
                    for t in ["".join(x.text or "" for x in r.iter(f"{{{W}}}t"))]]
        checa_igual(sorted(negritos), sorted(["Teoria geral", "Anuário estatístico", "Revista Brasileira de X"]),
                    "no arquivo, so' o titulo (e o periodico) em negrito")
        nomes = etree.fromstring(partes["word/styles.xml"]).xpath("//w:style/w:name/@w:val", namespaces=NS)
        checa("Bibliography" in nomes, "styles.xml tem o estilo Bibliography")
        tc._fechar(gerente)
        # Reabrir: campo, estilo e fontes voltam.
        gerente = GerenteDeJanelas(configuracao.padrao())
        j2 = gerente.abrir(str(arquivo))
        drenar_eventos()
        doc2 = j2.painel.documento_corpo()
        checa_igual(_bibliografia(doc2), novo, "reaberto: a mesma bibliografia")
        passos = doc2.availableUndoSteps()
        j2.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(doc2.availableUndoSteps(), passos, "reaberto: F9 nao muda nada")
        tc._fechar(gerente)


def testar_titulo_e_numerico() -> None:
    secao("com titulo 'Referencias' (Titulo 1), numerico pela ordem das citacoes, estilo APA")
    from editdoc import configuracao
    from editdoc.edicao import citacoes as ed
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.ponte_qt import estilos as pq_estilos

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = tc._abrir_janela(gerente, tc.documento(), tmp, "titulo.docx")
        p = j.painel
        doc = p.documento_corpo()
        tc._cadastrar(j, "livro", "artigo", estilo="numerico")
        tc._fim(p)
        tc._citar(j, ["Souza2019"])
        tc._citar(j, ["Silva2020"])
        _inserir(j, "inserir_referencias")
        bloco = next(b for b in (doc.findBlockByNumber(i) for i in range(doc.blockCount()))
                     if b.text() == "Referências")
        estilo = pq_estilos.catalogo(doc).itens[pq_estilos.estilo_do_bloco(bloco.blockFormat())].nome
        checa_igual(estilo, "heading 1", "o titulo 'Referências' em Titulo 1")
        checa(not any(ini <= bloco.position() <= fim for ini, fim, _c in ed.bibliografias(doc)),
              "o titulo fica fora do resultado do campo")
        checa_igual(_bibliografia(doc), _esperadas(j), "numerico: confere com o modelo")
        checa(_bibliografia(doc)[0].startswith("[1] SOUZA") and _bibliografia(doc)[1].startswith("[2] SILVA"),
              f"numerico: na ordem da primeira citacao ({[t[:12] for t in _bibliografia(doc)]})")
        # APA pelo menu: tudo refeito, e o titulo continua.
        j.comandos.acao("estilo_citacao_apa").trigger()
        drenar_eventos(2)
        checa_igual(_bibliografia(doc), _esperadas(j), "APA: a bibliografia refeita pelo menu")
        checa(_bibliografia(doc)[0].startswith("Silva, J. C. (2020)") and _bibliografia(doc)[1].startswith("Souza, M."),
              "APA: alfabetica de novo")
        checa_igual(tc._erros_de_citacao(j), [], "as citacoes tambem em APA")
        tc._fechar(gerente)


def testar_campo_de_terceiros() -> None:
    secao("BIBLIOGRAPHY com opcao que o EditDoc nao refaz fica como veio")
    from editdoc import configuracao
    from editdoc.interface.gerente import GerenteDeJanelas

    corpo = ('<w:p><w:r><w:t>Antes.</w:t></w:r></w:p>'
             '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">'
             ' BIBLIOGRAPHY \\z "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
             '<w:r><w:t>Lista feita no Word</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
             '<w:p><w:r><w:t>Depois.</w:t></w:r></w:p>')
    checa(bool(mod.reconstruivel_bibliografia(' BIBLIOGRAPHY \\z "x" ')), "\\z: o EditDoc nao reconstroi")
    checa(mod.reconstruivel_bibliografia(" BIBLIOGRAPHY \\l 1046 ") == ""
          and mod.reconstruivel_bibliografia(" BIBLIOGRAPHY ") == "", "\\l e sem opcao: reconstroi")
    with pasta_temporaria() as tmp:
        arquivo = tmp / "word.docx"
        arquivo.write_bytes(fx.docx_com_xml(corpo))
        gerente = GerenteDeJanelas(configuracao.padrao())
        j = gerente.abrir(str(arquivo))
        drenar_eventos()
        doc = j.painel.documento_corpo()
        j.citacoes.catalogo.adicionar(tc.FONTES["livro"])
        tc._citar(j, ["Silva2020"])
        passos = doc.availableUndoSteps()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(_bibliografia(doc), ["Lista feita no Word"], "F9: a lista com opcao desconhecida nao muda")
        j.comandos.acao("atualizar_bibliografia").trigger()
        drenar_eventos(2)
        checa_igual(_bibliografia(doc), ["Lista feita no Word"], "Atualizar bibliografia: tambem nao muda")
        checa_igual(doc.availableUndoSteps(), passos, "sem passo de desfazer extra")
        tc._fechar(gerente)


def main() -> int:
    testar_referencias()
    testar_ordem()
    testar_xml_das_fontes()
    testar_documento_do_word()
    testar_hostil()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_janela()
    testar_titulo_e_numerico()
    testar_campo_de_terceiros()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
