"""O tema do documento no .docx (0.1.48): `word/theme/theme1.xml`. Sem Qt.

O tema tem o esquema de cores (`a:clrScheme`: dk1, lt1, dk2, lt2, accent1 a 6, hlink, folHlink) e o
de fontes (`a:fontScheme`: `a:majorFont` e `a:minorFont`, cada um com `a:latin`). Aqui ficam:

- ler o tema (`ler`), trocar so' o esquema de cores (`com_cores`) ou so' o par de fontes
  (`com_fontes`), sem tocar no resto (`a:fmtScheme`, `a:extLst`, as fontes por escrita): o que o
  EditDoc nao muda volta como veio;
- um tema Office minimo e valido (`tema_padrao`) para o documento que nao tem tema;
- o validador (`problemas`), chamado por `ordem.validar` antes de gravar;
- sincronizar com o tema novo o que cita o tema (`sincronizar_estilos`, `sincronizar_extras`,
  `sincronizar_fundo`): o Word grava o valor resolvido junto do nome do tema (`w:color w:val` com
  `w:themeColor`), e o EditDoc le o valor; trocar o tema sem reescrever o valor deixaria o
  arquivo contraditorio (o Word usa o tema; o EditDoc e os outros leitores, o valor).

O XML do arquivo e' dado: o parser nao resolve entidades nem abre rede, e nada aqui avalia texto.
"""

from __future__ import annotations

from dataclasses import dataclass

from lxml import etree

from editdoc.formato_docx.nomes import A_NS, W, q
from editdoc.formato_docx.opacos import parser_seguro
from editdoc.modelo import temas as mod

CT_TEMA = "application/vnd.openxmlformats-officedocument.theme+xml"
PARTE_TEMA = "word/theme/theme1.xml"


def _a(nome: str) -> str:
    return "{%s}%s" % (A_NS, nome)


def _xml(raiz) -> bytes:
    return etree.tostring(raiz, xml_declaration=True, encoding="UTF-8", standalone=True)


@dataclass(frozen=True)
class InfoTema:
    cores: dict  # slot -> "RRGGBB" (so' os slots que tem cor legivel)
    titulo: str | None  # a:majorFont/a:latin
    corpo: str | None  # a:minorFont/a:latin
    nome_cores: str
    nome_fontes: str


def _raiz(dados: bytes):
    try:
        raiz = etree.fromstring(dados, parser_seguro())
    except (etree.LxmlError, ValueError) as erro:
        raise ValueError("tema ilegivel") from erro
    if raiz.tag != _a("theme"):
        raise ValueError("tema sem a:theme")
    return raiz


def _cor_do_elemento(el) -> str | None:
    for filho in el:
        if filho.tag == _a("srgbClr") and mod.hex_valido(filho.get("val")):
            return filho.get("val").upper()
        if filho.tag == _a("sysClr") and mod.hex_valido(filho.get("lastClr")):
            return filho.get("lastClr").upper()
    return None


def ler(dados: bytes | None) -> InfoTema | None:
    """O que o tema define; None se nao ha tema ou ele nao e' legivel. Nunca levanta."""
    if not dados:
        return None
    try:
        raiz = _raiz(dados)
    except ValueError:
        return None
    esquema = next(raiz.iter(_a("clrScheme")), None)
    cores = {}
    if esquema is not None:
        for slot in mod.SLOTS:
            el = esquema.find(_a(slot))
            cor = _cor_do_elemento(el) if el is not None else None
            if cor:
                cores[slot] = cor
    fontes = next(raiz.iter(_a("fontScheme")), None)

    def latina(nome):
        if fontes is None:
            return None
        el = fontes.find(_a(nome) + "/" + _a("latin"))
        face = el.get("typeface") if el is not None else None
        return face[:64] if face else None

    return InfoTema(cores, latina("majorFont"), latina("minorFont"),
                    (esquema.get("name") if esquema is not None else "") or "",
                    (fontes.get("name") if fontes is not None else "") or "")


def cores_efetivas(dados: bytes | None) -> dict:
    """As 12 cores do tema; o que faltar vem do esquema Office."""
    info = ler(dados)
    return {**mod.CORES_DO_OFFICE, **(info.cores if info else {})}


def fontes_efetivas(dados: bytes | None) -> dict:
    """{"major": ..., "minor": ...} do tema (o Office no que faltar)."""
    info = ler(dados)
    return {"major": (info.titulo if info and info.titulo else mod.FONTES_DO_OFFICE.titulo),
            "minor": (info.corpo if info and info.corpo else mod.FONTES_DO_OFFICE.corpo)}


# -- tema padrao -------------------------------------------------------------------------------

def tema_padrao() -> bytes:
    """Um tema Office minimo e valido (CT_OfficeStyleSheet), para o documento que nao tem tema.

    As 12 cores e as duas fontes sao as do Office; o `a:fmtScheme` tem os tres estilos de
    preenchimento, de linha, de efeito e de fundo que o esquema exige, simples."""
    raiz = etree.Element(_a("theme"), nsmap={"a": A_NS})
    raiz.set("name", "Office")
    elementos = etree.SubElement(raiz, _a("themeElements"))
    esquema = etree.SubElement(elementos, _a("clrScheme"))
    esquema.set("name", "Office")
    _preencher_cores(esquema, mod.CORES_DO_OFFICE)
    fontes = etree.SubElement(elementos, _a("fontScheme"))
    fontes.set("name", "Office")
    for nome, face in (("majorFont", mod.FONTES_DO_OFFICE.titulo),
                       ("minorFont", mod.FONTES_DO_OFFICE.corpo)):
        grupo = etree.SubElement(fontes, _a(nome))
        etree.SubElement(grupo, _a("latin")).set("typeface", face)
        etree.SubElement(grupo, _a("ea")).set("typeface", "")
        etree.SubElement(grupo, _a("cs")).set("typeface", "")
    fmt = etree.SubElement(elementos, _a("fmtScheme"))
    fmt.set("name", "Office")

    def cheio(pai):
        etree.SubElement(etree.SubElement(pai, _a("solidFill")), _a("schemeClr")).set("val", "phClr")

    preenchimentos = etree.SubElement(fmt, _a("fillStyleLst"))
    for _ in range(3):
        cheio(preenchimentos)
    linhas = etree.SubElement(fmt, _a("lnStyleLst"))
    for largura in (6350, 12700, 19050):
        ln = etree.SubElement(linhas, _a("ln"))
        ln.set("w", str(largura))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        cheio(ln)
        etree.SubElement(ln, _a("prstDash")).set("val", "solid")
        etree.SubElement(ln, _a("miter")).set("lim", "800000")
    efeitos = etree.SubElement(fmt, _a("effectStyleLst"))
    for _ in range(3):
        etree.SubElement(etree.SubElement(efeitos, _a("effectStyle")), _a("effectLst"))
    fundos = etree.SubElement(fmt, _a("bgFillStyleLst"))
    for _ in range(3):
        cheio(fundos)
    etree.SubElement(raiz, _a("objectDefaults"))
    etree.SubElement(raiz, _a("extraClrSchemeLst"))
    return _xml(raiz)


# -- trocar cores e fontes -----------------------------------------------------------------------

def _preencher_cores(esquema, cores: dict) -> None:
    for slot in mod.SLOTS:
        el = etree.SubElement(esquema, _a(slot))
        etree.SubElement(el, _a("srgbClr")).set("val", str(cores[slot]).upper())


def com_cores(dados: bytes, nome: str, cores: dict) -> bytes:
    """O tema com o esquema de cores trocado pelas 12 de `cores`. O resto fica como esta'.

    ValueError se o tema nao abre ou `cores` nao tem as 12 cores validas."""
    if not all(mod.hex_valido(cores.get(s)) for s in mod.SLOTS):
        raise ValueError("esquema de cores incompleto")
    raiz = _raiz(dados)
    esquema = next(raiz.iter(_a("clrScheme")), None)
    if esquema is None:
        elementos = raiz.find(_a("themeElements"))
        if elementos is None:
            raise ValueError("tema sem a:themeElements")
        esquema = etree.Element(_a("clrScheme"))
        elementos.insert(0, esquema)
    esquema.set("name", nome[:64])
    outros = [f for f in esquema if f.tag not in {_a(s) for s in mod.SLOTS}]
    for f in list(esquema):
        esquema.remove(f)
    _preencher_cores(esquema, cores)
    for f in outros:  # a:extLst e afins vao no fim
        esquema.append(f)
    return _xml(raiz)


def com_fontes(dados: bytes, nome: str, titulo: str, corpo: str) -> bytes:
    """O tema com as fontes latinas de titulo e de corpo trocadas. As fontes por escrita
    (`a:font script=...`) e o resto ficam. ValueError se o tema nao abre."""
    raiz = _raiz(dados)
    fontes = next(raiz.iter(_a("fontScheme")), None)
    if fontes is None:
        elementos = raiz.find(_a("themeElements"))
        if elementos is None:
            raise ValueError("tema sem a:themeElements")
        fontes = etree.Element(_a("fontScheme"))
        indice = elementos.index(elementos.find(_a("clrScheme"))) + 1 \
            if elementos.find(_a("clrScheme")) is not None else 0
        elementos.insert(indice, fontes)
    fontes.set("name", nome[:64])
    for grupo_nome, face in (("majorFont", titulo), ("minorFont", corpo)):
        grupo = fontes.find(_a(grupo_nome))
        if grupo is None:
            grupo = etree.Element(_a(grupo_nome))
            fontes.append(grupo) if grupo_nome == "minorFont" else fontes.insert(0, grupo)
        latina = grupo.find(_a("latin"))
        if latina is None:
            latina = etree.Element(_a("latin"))
            grupo.insert(0, latina)
        latina.attrib.clear()
        latina.set("typeface", face[:64])  # o panose do tema antigo nao vale para a fonte nova
        for extra in ("ea", "cs"):
            if grupo.find(_a(extra)) is None:
                etree.SubElement(grupo, _a(extra)).set("typeface", "")
        # Ordem do esquema: latin, ea, cs e depois as fontes por escrita.
        for posicao, nome_filho in enumerate(("latin", "ea", "cs")):
            filho = grupo.find(_a(nome_filho))
            grupo.remove(filho)
            grupo.insert(posicao, filho)
    return _xml(raiz)


# -- validador -------------------------------------------------------------------------------------

def problemas(dados: bytes, estrito: bool = True) -> list[str]:
    """O tema esta' no esquema? Lista vazia = sim.

    Sem `estrito` so' confere que o XML abre: o tema que veio do arquivo volta como veio, e um tema
    esquisito de outro programa (ate' de raiz diferente) nao pode impedir o salvar. O estrito vale
    para o tema que o EditDoc monta (`tema_padrao`, `com_cores`, `com_fontes`)."""
    saida: list[str] = []
    if not estrito:
        try:
            etree.fromstring(dados, parser_seguro())
        except (etree.LxmlError, ValueError) as erro:
            return [f"{PARTE_TEMA}: ilegivel ({type(erro).__name__})"]
        return saida
    try:
        raiz = _raiz(dados)
    except ValueError as erro:
        return [f"{PARTE_TEMA}: {erro}"]
    elementos = raiz.find(_a("themeElements"))
    if elementos is None:
        return [f"{PARTE_TEMA}: sem a:themeElements"]
    nomes = [etree.QName(f).localname for f in elementos if isinstance(f.tag, str)]
    esperada = ["clrScheme", "fontScheme", "fmtScheme"]
    if [n for n in nomes if n in esperada] != [n for n in esperada if n in nomes]:
        saida.append(f"{PARTE_TEMA}: themeElements fora de ordem ({nomes[:4]})")
    esquema = elementos.find(_a("clrScheme"))
    if esquema is not None:
        slots = [etree.QName(f).localname for f in esquema if isinstance(f.tag, str)]
        if slots[:len(mod.SLOTS)] != list(mod.SLOTS):
            saida.append(f"{PARTE_TEMA}: as 12 cores fora de ordem ou incompletas")
        for f in esquema:
            if isinstance(f.tag, str) and etree.QName(f).localname in mod.SLOTS \
                    and _cor_do_elemento(f) is None:
                saida.append(f"{PARTE_TEMA}: cor {etree.QName(f).localname} sem valor valido")
    fontes = elementos.find(_a("fontScheme"))
    if fontes is not None:
        for nome in ("majorFont", "minorFont"):
            grupo = fontes.find(_a(nome))
            if grupo is None or grupo.find(_a("latin")) is None \
                    or not grupo.find(_a("latin")).get("typeface"):
                saida.append(f"{PARTE_TEMA}: {nome} sem a:latin com typeface")
    return saida


def validar(partes: dict) -> list[str]:
    """Para `ordem.validar`: o tema do pacote gravado, se ha."""
    dados = partes.get(PARTE_TEMA)
    return problemas(dados, estrito=False) if dados is not None else []


# -- sincronizar o que cita o tema -----------------------------------------------------------------

def _tem_tema(valor: str | None) -> bool:
    return bool(valor and valor in mod.SLOT_DO_THEMECOLOR)


def _atualizar_cores(el, cores: dict) -> bool:
    """Reescreve o valor resolvido (`w:val`/`w:color` e `w:fill`) de cada elemento que cita o
    tema; o nome do tema, o tint e o shade ficam. True se algum valor mudou."""
    mudou = False
    for e in el.iter():
        if not isinstance(e.tag, str):
            continue
        nome = e.get(q("themeColor"))
        if _tem_tema(nome):
            novo = mod.cor_do_tema(cores, nome, e.get(q("themeTint")), e.get(q("themeShade")))
            alvo = q("val") if e.tag == q("color") else q("color")
            if novo and (e.get(alvo) or "").upper() != novo:
                e.set(alvo, novo)
                mudou = True
        nome = e.get(q("themeFill"))
        if _tem_tema(nome):
            novo = mod.cor_do_tema(cores, nome, e.get(q("themeFillTint")),
                                   e.get(q("themeFillShade")))
            if novo and (e.get(q("fill")) or "").upper() != novo:
                e.set(q("fill"), novo)
                mudou = True
    return mudou


def _fonte_do_tema(nome: str | None, fontes: dict) -> str | None:
    if not nome:
        return None
    return fontes.get("major" if nome.startswith("major") else "minor")


def _atualizar_fontes(el, fontes: dict) -> bool:
    """O `w:ascii`/`w:hAnsi` literal que acompanha o `w:asciiTheme`/`w:hAnsiTheme` vale o do
    tema novo (o EditDoc le o literal primeiro). Nao cria atributo."""
    mudou = False
    for rf in el.iter(q("rFonts")):
        for tema, literal in (("asciiTheme", "ascii"), ("hAnsiTheme", "hAnsi")):
            face = _fonte_do_tema(rf.get(q(tema)), fontes)
            if face and rf.get(q(literal)) is not None and rf.get(q(literal)) != face:
                rf.set(q(literal), face)
                mudou = True
    return mudou


def sincronizar_estilos(dados: bytes | None, cores: dict, fontes: dict) -> bytes | None:
    """O `styles.xml` com os valores resolvidos do tema novo. Os mesmos bytes se nada mudou."""
    if not dados:
        return dados
    try:
        raiz = etree.fromstring(dados, parser_seguro())
    except (etree.LxmlError, ValueError):
        return dados
    mudou = _atualizar_cores(raiz, cores)
    mudou = _atualizar_fontes(raiz, fontes) or mudou
    return _xml(raiz) if mudou else dados


def trocar_fonte_literal_do_padrao(dados: bytes | None, de: str | None, para: str) -> bytes | None:
    """O docDefaults de um styles.xml sem ligacao com o tema, com a fonte literal `de` trocada
    por `para` (so' nos atributos que valiam `de`)."""
    if not dados or not de:
        return dados
    try:
        raiz = etree.fromstring(dados, parser_seguro())
    except (etree.LxmlError, ValueError):
        return dados
    mudou = False
    for rf in raiz.iterfind(q("docDefaults") + "/" + q("rPrDefault") + "/" + q("rPr")
                            + "/" + q("rFonts")):
        for atributo in ("ascii", "hAnsi", "eastAsia", "cs"):
            if (rf.get(q(atributo)) or "").lower() == de.lower() and rf.get(q(atributo)) != para:
                rf.set(q(atributo), para)
                mudou = True
    return _xml(raiz) if mudou else dados


def sincronizar_extras(extras: str | None, cores: dict, fontes: dict) -> tuple[str | None, dict]:
    """Os extras (w:rPr ou w:pPr em forma canonica) de um run ou de um paragrafo com os valores
    do tema novo. Devolve (extras, {"cor_hex": ..., "fonte": ...}): o que o run passa a ter,
    so' o que o tema define nele. Sem nada que cite o tema, devolve os mesmos extras e {}."""
    if not extras or ("theme" not in extras and "Theme" not in extras):
        return extras, {}
    try:
        raiz = etree.fromstring(extras.encode("utf-8"), parser_seguro())
    except (etree.LxmlError, ValueError):
        return extras, {}
    derivados: dict = {}
    mudou = _atualizar_cores(raiz, cores)
    mudou = _atualizar_fontes(raiz, fontes) or mudou
    if raiz.tag == q("rPr"):
        cor = raiz.find(q("color"))
        if cor is not None and _tem_tema(cor.get(q("themeColor"))):
            valor = cor.get(q("val"))
            if mod.hex_valido(valor):
                derivados["cor_hex"] = valor.upper()
        rf = raiz.find(q("rFonts"))
        if rf is not None and (rf.get(q("asciiTheme")) or rf.get(q("hAnsiTheme"))):
            from editdoc.formato_docx.estilos import fonte_de_rfonts
            face = fonte_de_rfonts(rf, fontes)
            if face:
                derivados["fonte"] = face
    if not mudou:
        return extras, derivados
    etree.cleanup_namespaces(raiz, top_nsmap={"w": W})
    return etree.tostring(raiz, method="c14n").decode("utf-8"), derivados


def sincronizar_fundo(fundo: str | None, cores: dict) -> str | None:
    """O `w:background` (texto canonico) com a cor resolvida do tema novo, se cita o tema."""
    if not fundo or "themeColor" not in fundo:
        return fundo
    try:
        el = etree.fromstring(fundo.encode("utf-8"), parser_seguro())
    except (etree.LxmlError, ValueError):
        return fundo
    if not _atualizar_cores(el, cores):
        return fundo
    return etree.tostring(el, method="c14n").decode("utf-8")

