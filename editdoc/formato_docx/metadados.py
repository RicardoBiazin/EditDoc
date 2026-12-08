"""Propriedades do documento e "marcado como final" (0.1.43). Sem Qt.

Arquivo > Informacoes mostra e muda as propriedades que o .docx guarda em `docProps/core.xml`
(titulo, assunto, autor, palavras-chave, comentarios, categoria, ultima modificacao por, datas)
e `docProps/app.xml` (empresa). Desde a 0.1.3 essas duas partes voltam ao arquivo; aqui o
usuario passa a poder mexer nelas, com a regra de sempre: so' muda o que ele mudou, e o resto
da parte (as outras propriedades, a ordem, os espacos de nomes) volta como veio.

- `ler`: as propriedades de um `PacoteOriginal` (e o titulo e o autor, que a janela guarda).
- `aplicar`: um `PacoteOriginal` novo com os campos mudados; campo vazio tira o elemento. O
  titulo e o autor NAO passam por aqui: o escritor os grava a partir de `Documento.titulo` e
  `Documento.autor`, que a janela atualiza. As datas sao do programa (criado = o do arquivo,
  modificado = agora, a cada gravacao): so' aparecem, nao se editam.
- "Marcar como final" (o `_MarkAsFinal` de `docProps/custom.xml`, como o Word grava):
  `marcado_como_final` e `definir_final`. O custom.xml original volta byte a byte; so' a
  propriedade `_MarkAsFinal` entra ou sai. Sem custom.xml, o programa cria um.

Todo texto vem de teclado ou de arquivo de terceiros: caractere que o XML 1.0 nao aceita sai,
e cada campo tem um teto de tamanho (o Word aceita bem menos nos campos de uma linha).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, replace

from lxml import etree

from editdoc.formato_docx.nomes import CP, DC, DCT, EP, XSI
from editdoc.formato_docx.opacos import parser_seguro
from editdoc.modelo.documento import PacoteOriginal, ParteOpaca

RT_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
CT_CUSTOM = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
NS_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
FMTID_PADRAO = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
NOME_FINAL = "_MarkAsFinal"
PARTE_CUSTOM = "docProps/custom.xml"

#: Campo -> (espaco de nomes, nome local) no core.xml.
_CORE = {
    "assunto": (DC, "subject"),
    "palavras_chave": (CP, "keywords"),
    "comentarios": (DC, "description"),
    "categoria": (CP, "category"),
}
#: Campos que `aplicar` aceita (os do core, sem titulo e autor, e a empresa do app.xml).
CAMPOS = ("assunto", "palavras_chave", "comentarios", "categoria", "empresa")
#: Maior tamanho de cada campo, em caracteres.
LIMITES = {"titulo": 1000, "autor": 1000, "assunto": 1000, "palavras_chave": 1000,
           "comentarios": 8000, "categoria": 1000, "empresa": 1000}

#: Caracteres que o XML 1.0 nao admite (e o lxml recusa).
_PROIBIDOS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff￾￿]")


def limpar_texto(texto: str, campo: str = "") -> str:
    """O texto como entra no XML: sem caractere proibido, sem quebra de linha nos campos de uma
    linha, no maximo `LIMITES[campo]` caracteres."""
    texto = _PROIBIDOS.sub("", texto or "")
    if campo != "comentarios":
        texto = " ".join(texto.split())
    return texto[:LIMITES.get(campo, 1000)]


@dataclass(frozen=True)
class Propriedades:
    titulo: str = ""
    assunto: str = ""
    autor: str = ""
    palavras_chave: str = ""
    comentarios: str = ""
    categoria: str = ""
    empresa: str = ""
    modificado_por: str = ""
    criado_em: str | None = None
    modificado_em: str | None = None


def _texto(raiz, ns: str, local: str) -> str:
    el = raiz.find("{%s}%s" % (ns, local)) if raiz is not None else None
    return (el.text or "") if el is not None else ""


def _raiz(dados: bytes | None, esperado: str):
    if not dados:
        return None
    try:
        raiz = etree.fromstring(dados, parser_seguro())
    except etree.XMLSyntaxError:
        return None
    return raiz if raiz.tag == esperado else None


def ler(pacote: PacoteOriginal | None, titulo: str = "", autor: str = "",
        criado_em: str | None = None, modificado_em: str | None = None) -> Propriedades:
    """As propriedades do documento. `titulo`, `autor` e as datas vem do `Documento` (o leitor
    ja' os leu); o resto, do core.xml e do app.xml preservados."""
    core = _raiz(pacote.propriedades if pacote else None, "{%s}coreProperties" % CP)
    app = _raiz(pacote.aplicativo if pacote else None, "{%s}Properties" % EP)
    return Propriedades(
        titulo=titulo, autor=autor,
        assunto=_texto(core, DC, "subject"),
        palavras_chave=_texto(core, CP, "keywords"),
        comentarios=_texto(core, DC, "description"),
        categoria=_texto(core, CP, "category"),
        empresa=_texto(app, EP, "Company"),
        modificado_por=_texto(core, CP, "lastModifiedBy"),
        criado_em=criado_em, modificado_em=modificado_em)


def _core_novo() -> bytes:
    raiz = etree.Element("{%s}coreProperties" % CP,
                         nsmap={"cp": CP, "dc": DC, "dcterms": DCT, "xsi": XSI})
    return _xml(raiz)


def _app_novo() -> bytes:
    return _xml(etree.Element("{%s}Properties" % EP, nsmap={None: EP}))


def _xml(raiz) -> bytes:
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


def _definir(raiz, ns: str, local: str, valor: str) -> None:
    el = raiz.find("{%s}%s" % (ns, local))
    if not valor:
        if el is not None:
            raiz.remove(el)
        return
    if el is None:
        el = etree.SubElement(raiz, "{%s}%s" % (ns, local))
    el.text = valor


def aplicar(pacote: PacoteOriginal | None, mudancas: dict[str, str]) -> PacoteOriginal:
    """O pacote com as propriedades de `mudancas` (so' as chaves de `CAMPOS`). O que nao esta'
    em `mudancas` nao e' tocado; valor vazio tira o elemento."""
    pacote = pacote if pacote is not None else PacoteOriginal()
    desconhecidas = set(mudancas) - set(CAMPOS)
    if desconhecidas:
        raise KeyError(sorted(desconhecidas)[0])
    novos = {k: limpar_texto(v, k) for k, v in mudancas.items()}
    campos_core = {k: v for k, v in novos.items() if k in _CORE}
    saida = {}
    if campos_core:
        core = _raiz(pacote.propriedades, "{%s}coreProperties" % CP)
        if core is None:
            core = etree.fromstring(_core_novo(), parser_seguro())
        for campo, valor in campos_core.items():
            _definir(core, *_CORE[campo], valor)
        saida["propriedades"] = _xml(core)
    if "empresa" in novos:
        app = _raiz(pacote.aplicativo, "{%s}Properties" % EP)
        if app is None:
            app = etree.fromstring(_app_novo(), parser_seguro())
        _definir(app, EP, "Company", novos["empresa"])
        saida["aplicativo"] = _xml(app)
    return replace(pacote, **saida) if saida else pacote


# -- marcado como final ----------------------------------------------------------------------

def _parte_custom(pacote: PacoteOriginal | None) -> ParteOpaca | None:
    if pacote is None:
        return None
    for parte in pacote.partes:
        if parte.tipo_conteudo == CT_CUSTOM:
            return parte
    return None


def _propriedade_final(raiz):
    for prop in raiz.findall("{%s}property" % NS_CUSTOM):
        if prop.get("name") == NOME_FINAL:
            return prop
    return None


def marcado_como_final(pacote: PacoteOriginal | None) -> bool:
    """O custom.xml tem o `_MarkAsFinal` ligado (como o Word grava: vt:bool true)."""
    parte = _parte_custom(pacote)
    raiz = _raiz(parte.dados, "{%s}Properties" % NS_CUSTOM) if parte else None
    prop = _propriedade_final(raiz) if raiz is not None else None
    if prop is None:
        return False
    for filho in prop:
        if isinstance(filho.tag, str) and etree.QName(filho).localname == "bool":
            return (filho.text or "").strip().lower() in ("true", "1")
        if isinstance(filho.tag, str) and etree.QName(filho).localname in ("i4", "i2", "int"):
            return (filho.text or "").strip() not in ("", "0")
    return False


def definir_final(pacote: PacoteOriginal | None, final: bool) -> PacoteOriginal:
    """O pacote com o `_MarkAsFinal` ligado (`final=True`) ou tirado. O resto do custom.xml
    fica como estava; sem custom.xml e com `final=False`, nada muda."""
    pacote = pacote if pacote is not None else PacoteOriginal()
    parte = _parte_custom(pacote)
    raiz = _raiz(parte.dados, "{%s}Properties" % NS_CUSTOM) if parte else None
    if raiz is None:
        if not final:
            return pacote
        raiz = etree.Element("{%s}Properties" % NS_CUSTOM,
                             nsmap={None: NS_CUSTOM, "vt": NS_VT})
        parte = None  # custom.xml ilegivel: o programa grava um novo
    prop = _propriedade_final(raiz)
    if not final:
        if prop is None:
            return pacote
        raiz.remove(prop)
    else:
        if prop is not None:
            raiz.remove(prop)
        pids = [int(p.get("pid")) for p in raiz.findall("{%s}property" % NS_CUSTOM)
                if (p.get("pid") or "").isdigit()]
        novo = etree.SubElement(raiz, "{%s}property" % NS_CUSTOM)
        novo.set("fmtid", FMTID_PADRAO)
        novo.set("pid", str(max(pids + [1]) + 1))
        novo.set("name", NOME_FINAL)
        etree.SubElement(novo, "{%s}bool" % NS_VT).text = "true"
    dados = _xml(raiz)
    if parte is not None:
        trocada = replace(parte, dados=dados)
        return replace(pacote, partes=tuple(trocada if p is parte else p for p in pacote.partes))
    existente = _parte_custom(pacote)
    nome = existente.nome if existente is not None else PARTE_CUSTOM
    nova = ParteOpaca(nome=nome, tipo_conteudo=CT_CUSTOM, dados=dados)
    partes = tuple(p for p in pacote.partes if p is not existente) + (nova,)
    do_pacote = pacote.do_pacote
    if not any(t == RT_CUSTOM or t.endswith("/custom-properties") for t, _a, _e in do_pacote):
        do_pacote = do_pacote + ((RT_CUSTOM, nome, False),)
    return replace(pacote, partes=partes, do_pacote=do_pacote)
