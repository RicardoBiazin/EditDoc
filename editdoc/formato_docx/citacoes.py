"""As fontes bibliograficas no pacote: `customXml/itemN.xml` com `b:Sources`. Sem Qt.

Como o Word grava: uma parte `customXml/item1.xml` cuja raiz e' `b:Sources` (espaco de nomes
`.../officeDocument/2006/bibliography`, atributos `SelectedStyle` e `StyleName`), com um
`b:Source` por fonte (`b:Tag`, `b:SourceType`, `b:Guid`, `b:Author`, `b:Title`, `b:Year`...); a
parte tem a relacao `customXmlProps` para `customXml/itemProps1.xml`, cujo `ds:itemID` e' o GUID da
bibliografia e cujo `ds:schemaRef` cita o espaco de nomes. O documento aponta para o item por uma
relacao `customXml` do `document.xml.rels` e o `[Content_Types].xml` tem um Override para cada parte.

O EditDoc ja' guarda `customXml` como parte preservada (`formato_docx/pacote.py`, byte a byte):
esta parte so' mexe na parte `b:Sources`, e so' se o usuario mudou as fontes ou o estilo
(`Catalogo.modificado`). As outras partes `customXml` (metadados do SharePoint, XML de terceiros) nao
sao tocadas. Uma fonte que o usuario nao mudou volta com os bytes de origem; o que o EditDoc nao
modela numa fonte que mudou (`b:Month`, `b:Editor`...) volta junto.

Arquivo de terceiros e' dado hostil: o XML passa pelo parser seguro do projeto (`opacos.parser_seguro`,
sem DTD nem entidades), o GUID invalido, a fonte sem tag, o texto enorme e o numero excessivo de
fontes viram AVISO (nunca excecao), e o que nao pode ser lido nem regravado sem perda bloqueia a
edicao (`Catalogo.bloqueio`) e volta como veio.
"""

from __future__ import annotations

import re
import uuid
from copy import deepcopy
from dataclasses import replace

from lxml import etree

from editdoc.formato_docx.avisos import Aviso
from editdoc.formato_docx.nomes import RT
from editdoc.formato_docx.opacos import parser_seguro
from editdoc.modelo import citacoes as mod
from editdoc.modelo.documento import PacoteOriginal, ParteOpaca

NS_B = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
NS_DS = "http://schemas.openxmlformats.org/officeDocument/2006/customXml"
RT_CUSTOM_XML = RT + "customXml"
RT_CUSTOM_XML_PROPS = RT + "customXmlProps"
CT_PROPS = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"
CT_ITEM = "application/xml"

#: Estilo -> (SelectedStyle, StyleName, Version) como o Word escreve (o ABNT nao e' do Word: o
#: arquivo de estilo `ABNT.XSL` so' existe onde o usuario o instalou; sem ele o Word usa o padrao).
ESTILOS_DO_WORD = {
    "abnt": ("\\ABNT.XSL", "ABNT", ""),
    "apa": ("\\APASixthEditionOfficeOnline.xsl", "APA", "6"),
    "numerico": ("\\ISO690Nmerical.xsl", "ISO 690 - Numerical Reference", ""),
}
#: Parte maxima lida do item (a parte ja' passou pelo limite do pacote).
BYTES_MAXIMOS = 32 * 1024 * 1024

_TIPOS_DO_WORD = {
    "Book": "livro", "JournalArticle": "artigo", "ArticleInAPeriodical": "artigo",
    "BookSection": "capitulo", "InternetSite": "site", "DocumentFromInternetSite": "site",
    "ElectronicSource": "site", "Report": "relatorio",
}
_SOURCE_TYPE = {"livro": "Book", "artigo": "JournalArticle", "capitulo": "BookSection",
                "site": "InternetSite", "relatorio": "Report", "tese": "Report"}
#: Os filhos de b:Source que o EditDoc modela (o resto volta como veio).
_CONHECIDOS = {"Tag", "SourceType", "Guid", "LCID", "Author", "Title", "Year", "Edition",
               "Publisher", "City", "JournalName", "Volume", "Issue", "Pages", "URL",
               "YearAccessed", "MonthAccessed", "DayAccessed", "BookTitle", "InternetSiteTitle",
               "Institution", "ThesisType", "RefOrder"}
_TEXTOS = (("Title", "titulo"), ("Year", "ano"), ("Edition", "edicao"), ("Publisher", "editora"),
           ("City", "cidade"), ("JournalName", "periodico"), ("Volume", "volume"),
           ("Issue", "numero"), ("Pages", "paginas"), ("URL", "url"),
           ("YearAccessed", "acesso_ano"), ("MonthAccessed", "acesso_mes"),
           ("DayAccessed", "acesso_dia"), ("BookTitle", "titulo_obra"),
           ("InternetSiteTitle", "titulo_site"), ("Institution", "instituicao"),
           ("ThesisType", "tipo_trabalho"))


def _b(local: str) -> str:
    return "{%s}%s" % (NS_B, local)


def _aviso(codigo: str, texto: str, n: int = 1) -> Aviso:
    return Aviso(codigo=codigo, texto=texto, contagem=n, perde_ao_salvar=False)


def _xml(raiz) -> bytes:
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def _canonico(el) -> bytes:
    return etree.tostring(el, method="c14n")


# -- achar a parte ----------------------------------------------------------------------------------

def _raiz_de(parte: ParteOpaca):
    """A raiz da parte se ela e' `b:Sources`; None se nao e' (ou se o XML nao abre)."""
    if len(parte.dados) > BYTES_MAXIMOS or b"Sources" not in parte.dados:
        return None
    try:
        raiz = etree.fromstring(parte.dados, parser_seguro())
    except (etree.XMLSyntaxError, ValueError):
        return None
    return raiz if raiz.tag == _b("Sources") else None


def achar(pacote: PacoteOriginal | None) -> tuple[ParteOpaca | None, ParteOpaca | None]:
    """(a parte `b:Sources`, o itemProps dela) do pacote; None onde nao ha'."""
    if pacote is None:
        return None, None
    for parte in pacote.partes:
        if not parte.nome.lower().startswith("customxml/") or parte.nome.lower().endswith(".rels"):
            continue
        if _raiz_de(parte) is None:
            continue
        nomes = {p.nome: p for p in pacote.partes}
        props = next((nomes.get(alvo) for _rid, tipo, alvo, externo in parte.relacoes
                      if not externo and tipo.endswith("/customXmlProps")), None)
        return parte, props
    return None, None


def guid_do_item(props: ParteOpaca | None) -> str:
    """O `ds:itemID` do itemProps ("" se nao tem ou se o XML nao abre)."""
    if props is None:
        return ""
    try:
        raiz = etree.fromstring(props.dados, parser_seguro())
    except (etree.XMLSyntaxError, ValueError):
        return ""
    return raiz.get("{%s}itemID" % NS_DS) or ""


def novo_guid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


# -- leitura ----------------------------------------------------------------------------------------

def _texto(el, local: str) -> str:
    achado = el.find(_b(local))
    return mod.limpar(achado.text if achado is not None else "")


def _pessoas(lista_de_nomes) -> list[mod.Autor]:
    saida = []
    if lista_de_nomes is None:
        return saida
    for pessoa in lista_de_nomes.iter(_b("Person")):
        meio = mod.limpar(pessoa.findtext(_b("Middle")), 200)
        nome = " ".join(x for x in (mod.limpar(pessoa.findtext(_b("First")), 200), meio) if x)
        saida.append(mod.Autor(mod.limpar(pessoa.findtext(_b("Last")), 200), nome))
    return saida


def _autores(el, ramo: str) -> tuple:
    """Os autores de `b:Author/b:<ramo>`: pessoas (`b:NameList`) e instituicao (`b:Corporate`)."""
    bloco = el.find(_b("Author"))
    alvo = bloco.find(_b(ramo)) if bloco is not None else None
    if alvo is None:
        return ()
    saida = _pessoas(alvo.find(_b("NameList")))
    corporativo = mod.limpar(alvo.findtext(_b("Corporate")), 400)
    if corporativo:
        saida.append(mod.Autor(entidade=corporativo))
    return tuple(a for a in saida if not a.vazio())[:mod.AUTORES_MAXIMOS]


def _fonte(el) -> mod.Fonte | None:
    """A fonte do `b:Source`; None se nao tem tag valida (vira resto, volta como veio)."""
    tag = _texto(el, "Tag")
    if not mod.tag_valida(tag):
        return None
    tipo_word = _texto(el, "SourceType")
    tipo = _TIPOS_DO_WORD.get(tipo_word, "outro")
    campos = {campo: _texto(el, local) for local, campo in _TEXTOS}
    if tipo == "relatorio" and campos["tipo_trabalho"]:
        tipo = "tese"
    guid = _texto(el, "Guid")
    return mod.Fonte(tag=tag, tipo=tipo, autores=_autores(el, "Author"),
                     autores_obra=_autores(el, "BookAuthor"), guid=guid, tipo_word=tipo_word,
                     bruto=_canonico(el), **campos)


def estilo_de(selecionado: str, nome: str) -> str | None:
    """O estilo do EditDoc que o `SelectedStyle` e o `StyleName` pedem; None se e' outro."""
    texto = f"{selecionado} {nome}".casefold()
    if "abnt" in texto:
        return "abnt"
    if "apa" in texto:
        return "apa"
    if "iso690n" in texto or "numerical" in texto or "numeric" in texto or "ieee" in texto:
        return "numerico"
    return None


def ler(pacote: PacoteOriginal | None) -> tuple[mod.Catalogo, list[Aviso]]:
    """O catalogo de fontes do pacote e os avisos do que nao serviu. Nunca levanta excecao: o
    arquivo ilegivel ou hostil vira catalogo bloqueado (volta como veio) e aviso."""
    try:
        return _ler(pacote)
    except Exception:  # noqa: BLE001 - dado de terceiros: nada aqui pode derrubar o abrir
        catalogo = mod.Catalogo()
        catalogo.bloqueio = "As fontes bibliográficas do arquivo não puderam ser lidas."
        catalogo.existe = True
        return catalogo, [_aviso("FONTES_ILEGIVEIS", catalogo.bloqueio + " Elas voltam ao arquivo "
                                 "como estão e o gerenciador de fontes fica indisponível.")]


def _ler(pacote: PacoteOriginal | None) -> tuple[mod.Catalogo, list[Aviso]]:
    parte, props = achar(pacote)
    catalogo = mod.Catalogo()
    avisos: list[Aviso] = []
    if parte is None:
        return catalogo, avisos
    raiz = _raiz_de(parte)
    catalogo.existe = True
    selecionado = raiz.get("SelectedStyle") or ""
    nome = raiz.get("StyleName") or ""
    catalogo.estilo_original = selecionado
    catalogo.estilo = catalogo.estilo_lido = estilo_de(selecionado, nome) if (
        selecionado or nome) else "abnt"
    guid = guid_do_item(props)
    if props is not None and not mod.guid_valido(guid):
        avisos.append(_aviso(
            "FONTES_GUID", "O identificador (GUID) da bibliografia do arquivo é inválido. "
            "Um novo é gravado ao salvar, se as fontes forem mudadas."))
        guid = ""
    catalogo.guid = guid
    filhos = [f for f in raiz if isinstance(f.tag, str)]
    fontes: list[mod.Fonte] = []
    restos: list[bytes] = []
    sem_tag = repetidas = guids = 0
    for filho in filhos:
        if filho.tag != _b("Source"):
            restos.append(_canonico(filho))
            continue
        if len(fontes) >= mod.FONTES_MAXIMAS:
            catalogo.bloqueio = (f"O arquivo tem mais de {mod.FONTES_MAXIMAS} fontes "
                                 "bibliográficas.")
            break
        f = _fonte(filho)
        if f is None:
            sem_tag += 1
            restos.append(_canonico(filho))
        elif any(x.tag.casefold() == f.tag.casefold() for x in fontes):
            repetidas += 1
            restos.append(_canonico(filho))
        else:
            if f.guid and not mod.guid_valido(f.guid):
                guids += 1
                f = replace(f, guid="")
            fontes.append(f)
    if catalogo.bloqueio:
        avisos.append(_aviso("FONTES_LIMITE", catalogo.bloqueio + " O EditDoc não as modifica: "
                             "elas voltam ao arquivo como estão."))
    catalogo.fontes = fontes
    catalogo.restos = tuple(restos)
    if sem_tag + repetidas:
        n = sem_tag + repetidas
        avisos.append(_aviso(
            "FONTES_SEM_TAG", f"{n} {'fonte bibliográfica não tem' if n == 1 else 'fontes bibliográficas não têm'} "
            "etiqueta (tag) válida ou repete outra. Ficam no arquivo, mas não aparecem no "
            "gerenciador de fontes.", n))
    if guids:
        avisos.append(_aviso(
            "FONTES_GUID_FONTE", f"{guids} {'fonte tem' if guids == 1 else 'fontes têm'} um "
            "identificador (GUID) inválido. Um novo é gravado ao salvar, se as fontes forem mudadas.",
            guids))
    return catalogo, avisos


# -- escrita ----------------------------------------------------------------------------------------

def _filho(pai, local: str, texto: str | None = None):
    el = etree.SubElement(pai, _b(local))
    if texto is not None:
        el.text = texto
    return el


def _pessoas_xml(pai, autores: tuple) -> None:
    pessoas = [a for a in autores if not a.entidade]
    corporativos = [a for a in autores if a.entidade]
    if pessoas:
        lista = _filho(pai, "NameList")
        for a in pessoas:
            p = _filho(lista, "Person")
            _filho(p, "Last", a.sobrenome)
            if a.nome:
                _filho(p, "First", a.nome)
    if corporativos:
        _filho(pai, "Corporate", corporativos[0].entidade)


def _autor_xml(raiz, f: mod.Fonte, original) -> None:
    """O `b:Author` da fonte: `b:Author` (autores) e `b:BookAuthor` (autores da obra); o que o
    bloco original tinha alem disso (`b:Editor`) volta."""
    if not f.autores and not f.autores_obra and original is None:
        return
    bloco = _filho(raiz, "Author")
    if f.autores:
        _pessoas_xml(_filho(bloco, "Author"), f.autores)
    if f.autores_obra:
        _pessoas_xml(_filho(bloco, "BookAuthor"), f.autores_obra)
    if original is not None:
        for filho in original:
            if isinstance(filho.tag, str) and filho.tag not in (_b("Author"), _b("BookAuthor")):
                bloco.append(deepcopy(filho))
    if len(bloco) == 0:
        raiz.remove(bloco)


def _elemento(f: mod.Fonte, ordem: int):
    """O `b:Source` da fonte. Parte do XML de origem, se havia: o que o EditDoc nao modela
    permanece; o que modela e' refeito."""
    original = None
    if f.bruto:
        try:
            original = etree.fromstring(f.bruto, parser_seguro())
        except (etree.XMLSyntaxError, ValueError):
            original = None
    raiz = etree.Element(_b("Source"), nsmap={"b": NS_B})
    _filho(raiz, "Tag", f.tag)
    tipo_word = f.tipo_word if _TIPOS_DO_WORD.get(f.tipo_word) == f.tipo or (
        f.tipo == "outro" and f.tipo_word) else ""
    _filho(raiz, "SourceType", tipo_word or _SOURCE_TYPE.get(f.tipo, "Book"))
    _filho(raiz, "Guid", f.guid if mod.guid_valido(f.guid) else novo_guid())
    _autor_xml(raiz, f, original.find(_b("Author")) if original is not None else None)
    for local, campo in _TEXTOS:
        valor = getattr(f, campo)
        if campo == "tipo_trabalho":
            valor = (valor or "Tese") if f.tipo == "tese" else ""
        if valor:
            _filho(raiz, local, valor)
    _filho(raiz, "LCID", mod.LCID)
    _filho(raiz, "RefOrder", str(ordem))
    if original is not None:
        for filho in original:
            if isinstance(filho.tag, str) and etree.QName(filho).namespace == NS_B \
                    and etree.QName(filho).localname in _CONHECIDOS:
                continue
            raiz.append(deepcopy(filho))
    return raiz


def _inalterada(f: mod.Fonte) -> bool:
    """A fonte lida do arquivo que o usuario nao mudou: volta com os bytes de origem."""
    if not f.bruto:
        return False
    try:
        lida = _fonte(etree.fromstring(f.bruto, parser_seguro()))
    except (etree.XMLSyntaxError, ValueError):
        return False
    return lida is not None and lida == f and lida.guid == f.guid and mod.guid_valido(f.guid)


def _dados_das_fontes(catalogo: mod.Catalogo, original) -> bytes:
    """O `b:Sources` novo: a raiz de origem (atributos, namespaces), as fontes, e o resto que nao
    foi lido."""
    if original is not None:
        raiz = etree.Element(original.tag, attrib=dict(original.attrib), nsmap=original.nsmap)
    else:
        raiz = etree.Element(_b("Sources"), nsmap={"b": NS_B})
    estilo = catalogo.estilo
    if estilo in mod.ESTILOS and (estilo != catalogo.estilo_lido or original is None):
        selecionado, nome, versao = ESTILOS_DO_WORD[estilo]
        raiz.set("SelectedStyle", selecionado)
        raiz.set("StyleName", nome)
        if versao:
            raiz.set("Version", versao)
        elif "Version" in raiz.attrib:
            del raiz.attrib["Version"]
    elif original is None:
        raiz.set("SelectedStyle", "")
        raiz.set("StyleName", "")
    for i, f in enumerate(catalogo.fontes, 1):
        if _inalterada(f):
            raiz.append(etree.fromstring(f.bruto, parser_seguro()))
        else:
            raiz.append(_elemento(f, i))
    for resto in catalogo.restos:
        raiz.append(etree.fromstring(resto, parser_seguro()))
    etree.cleanup_namespaces(raiz)  # a arvore e' nossa (nao e' o document.xml)
    return _xml(raiz)


def _props_novo(guid: str) -> bytes:
    raiz = etree.Element("{%s}datastoreItem" % NS_DS, nsmap={"ds": NS_DS})
    raiz.set("{%s}itemID" % NS_DS, guid)
    refs = etree.SubElement(raiz, "{%s}schemaRefs" % NS_DS)
    etree.SubElement(refs, "{%s}schemaRef" % NS_DS).set("{%s}uri" % NS_DS, NS_B)
    return _xml(raiz)


def _numero_livre(pacote: PacoteOriginal) -> int:
    usados = {p.nome.casefold() for p in pacote.partes}
    n = 1
    while f"customxml/item{n}.xml" in usados or f"customxml/itemprops{n}.xml" in usados:
        n += 1
    return n


def aplicar(pacote: PacoteOriginal | None, catalogo: mod.Catalogo) -> PacoteOriginal | None:
    """O pacote com as fontes e o estilo do catalogo. Sem mudanca (`modificado` falso), catalogo
    bloqueado ou nada para gravar: o pacote volta o mesmo objeto. Nunca levanta excecao por causa
    do arquivo de origem."""
    if catalogo.bloqueio or not catalogo.modificado:
        return pacote
    pacote = pacote if pacote is not None else PacoteOriginal()
    parte, props = achar(pacote)
    if parte is None and not catalogo.fontes and not catalogo.restos:
        return pacote
    original = _raiz_de(parte) if parte is not None else None
    # Cada fonte tem GUID valido, e fica o mesmo nas gravacoes seguintes.
    catalogo.fontes = [f if mod.guid_valido(f.guid) else replace(f, guid=novo_guid())
                       for f in catalogo.fontes]
    dados = _dados_das_fontes(catalogo, original)
    guid = catalogo.guid if mod.guid_valido(catalogo.guid) else (
        guid_do_item(props) if mod.guid_valido(guid_do_item(props)) else novo_guid())
    catalogo.guid = guid
    if parte is not None:
        trocadas = {parte.nome: replace(parte, dados=dados)}
        if props is not None and guid_do_item(props) != guid:
            trocadas[props.nome] = replace(props, dados=_props_novo(guid))
        elif props is None:
            pass  # o item nao tem itemProps: o Word o abre assim, nao inventamos relacao
        return replace(pacote, partes=tuple(trocadas.get(p.nome, p) for p in pacote.partes))
    n = _numero_livre(pacote)
    nome_item, nome_props = f"customXml/item{n}.xml", f"customXml/itemProps{n}.xml"
    item = ParteOpaca(nome=nome_item, tipo_conteudo=CT_ITEM, dados=dados,
                      relacoes=(("rId1", RT_CUSTOM_XML_PROPS, nome_props, False),))
    propriedades = ParteOpaca(nome=nome_props, tipo_conteudo=CT_PROPS, dados=_props_novo(guid))
    return replace(pacote, partes=(*pacote.partes, item, propriedades),
                   do_documento=(*pacote.do_documento, (RT_CUSTOM_XML, nome_item, False)))
