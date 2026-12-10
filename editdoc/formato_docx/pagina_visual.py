"""Bordas de pagina, numeros de linha, marca d'agua e paragrafo sem numero de linha no .docx. Sem Qt.

- `w:pgBorders` e `w:lnNumType` ficam no w:sectPr da secao, e ate' aqui voltavam ao arquivo pelos
  `extras` da `Secao` sem a tela entender nada. `bordas_de` e `linhas_de` leem o texto canonico
  (`Secao.original` ou `Secao.extras`); `aplicar` troca o que o usuario mudou e DEIXA como esta' o que
  ele nao tocou (lado de borda igual, atributo que o EditDoc nao conhece, estilo de arte do Word).
  Troca `original` e `extras` juntos: o escritor parte do `original`, e a comparacao do modelo olha
  os `extras`.
- A marca d'agua e' o desenho VML que o Word poe no cabecalho (`PowerPlusWaterMarkObject`, o tipo
  de objeto opaco "marca_dagua"). `marca_de` le o desenho (texto, fonte, cor, transparencia, giro) e
  `criar_objeto` monta o mesmo desenho que o Word grava, para inserir num cabecalho. O resto do
  desenho (o que o EditDoc nao entende) volta como veio: o objeto e' opaco.
- `w:suppressLineNumbers` do paragrafo vai nos extras do `w:pPr` (`ppr_suprime_linhas`,
  `ppr_com_suprime_linhas`).
"""

from __future__ import annotations

import hashlib
import re

from lxml import etree

from editdoc.formato_docx import flutuantes as fx_flut
from editdoc.formato_docx import opacos as fx_opacos
from editdoc.formato_docx import propriedades as fx_prop
from editdoc.formato_docx import secoes as fx_secoes
from editdoc.formato_docx.nomes import O_NS, R_NS, RT_IMAGEM, V_NS, W, q
from editdoc.formato_docx.ordem import ORDEM_PPR
from editdoc.modelo import pagina_visual as mod
from editdoc.modelo.documento import ObjetoOpaco, ParteOpaca
from editdoc.modelo.pagina_visual import Borda, BordasPagina, MarcaDagua, NumeroLinhas

W10_NS = "urn:schemas-microsoft-com:office:word"
#: Valor de `aplicar` que quer dizer "nao mexa" (None quer dizer "tire").
MANTER = object()
#: Valores de w:val que nao sao borda (o Word tambem le assim).
_SEM_BORDA = ("nil", "none")
_CACHE_BORDAS: dict = {}
_CACHE_LINHAS: dict = {}


def _inteiro(valor, padrao=None):
    try:
        return int(valor)
    except (TypeError, ValueError):
        return padrao


def _onoff(valor: str | None) -> bool:
    return valor is not None and valor.lower() in ("1", "true", "on")


# -- w:pgBorders -------------------------------------------------------------------------------

def _borda_de(el) -> Borda | None:
    """Um w:top, w:left, w:bottom ou w:right. None: sem borda (val nil/none, ou ausente)."""
    estilo = el.get(q("val"))
    if not estilo or estilo in _SEM_BORDA:
        return None
    sz = _inteiro(el.get(q("sz")), 4)
    espaco = _inteiro(el.get(q("space")), 0)
    cor = (el.get(q("color")) or "auto").strip()
    if cor.lower() != "auto":
        cor = cor.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", cor) else "auto"
    return Borda(estilo=estilo, espessura_8=sz, cor=cor, espaco_pt=espaco,
                 sombra=_onoff(el.get(q("shadow")))).limitada()


def _bordas_do_elemento(pg) -> BordasPagina | None:
    lados = {}
    for nome, xml in mod.LADOS_XML.items():
        el = pg.find(q(xml))
        lados[nome] = _borda_de(el) if el is not None else None
    ref = pg.get(q("offsetFrom"))
    exibir = pg.get(q("display"))
    z = pg.get(q("zOrder"))
    bordas = BordasPagina(a_partir_de=ref if ref in mod.REFERENCIAS else "page",
                          exibir=exibir if exibir in mod.EXIBIR else "allPages",
                          z=z if z in ("front", "back") else "front", **lados)
    return None if bordas.vazia() else bordas


def bordas_de(texto: str | None) -> BordasPagina | None:
    """As bordas de pagina do w:sectPr em texto (`Secao.original` ou `Secao.extras`); em cache."""
    if not texto or "pgBorders" not in texto:
        return None
    if texto not in _CACHE_BORDAS:
        if len(_CACHE_BORDAS) > 256:
            _CACHE_BORDAS.clear()
        try:
            pg = fx_secoes.elemento(texto).find(q("pgBorders"))
            _CACHE_BORDAS[texto] = _bordas_do_elemento(pg) if pg is not None else None
        except etree.XMLSyntaxError:
            _CACHE_BORDAS[texto] = None
    return _CACHE_BORDAS[texto]


def _elemento_da_borda(xml: str, borda: Borda) -> etree._Element:
    el = etree.Element(q(xml))
    el.set(q("val"), borda.estilo)
    el.set(q("sz"), str(borda.espessura_8))
    el.set(q("space"), str(borda.espaco_pt))
    el.set(q("color"), borda.cor)
    if borda.sombra:
        el.set(q("shadow"), "1")
    return el


def _gravar_bordas(sect, bordas: BordasPagina | None) -> None:
    pg = sect.find(q("pgBorders"))
    if bordas is None or bordas.vazia():
        if pg is not None:
            sect.remove(pg)
        return
    if pg is None:
        pg = etree.Element(q("pgBorders"))
        fx_secoes._inserir_em_ordem(sect, pg)
    # Os atributos de pgBorders: o EditDoc conhece zOrder, display e offsetFrom; outro fica.
    for chave in ("zOrder", "display", "offsetFrom"):
        pg.attrib.pop(q(chave), None)
    if bordas.z == "back":
        pg.set(q("zOrder"), "back")
    if bordas.exibir != "allPages":
        pg.set(q("display"), bordas.exibir)
    pg.set(q("offsetFrom"), bordas.a_partir_de)
    for nome, xml in mod.LADOS_XML.items():
        nova = getattr(bordas, nome)
        antigo = pg.find(q(xml))
        if antigo is not None and (_borda_de(antigo) == (nova.limitada() if nova else None)):
            continue  # o lado nao mudou: o elemento fica como veio (estilo de arte, themeColor...)
        if antigo is not None:
            pg.remove(antigo)
        if nova is not None:
            novo = _elemento_da_borda(xml, nova.limitada())
            posicao = [x for x in mod.LADOS_XML.values()]
            depois = [f for f in pg if isinstance(f.tag, str) and
                      etree.QName(f).localname in posicao[:posicao.index(xml)]]
            if depois:
                depois[-1].addnext(novo)
            else:
                pg.insert(0, novo)


# -- w:lnNumType -------------------------------------------------------------------------------

def _linhas_do_elemento(el) -> NumeroLinhas:
    start = _inteiro(el.get(q("start")), 0)
    return NumeroLinhas(
        intervalo=max(1, _inteiro(el.get(q("countBy")), 1)),
        inicio=max(0, start) + 1,
        distancia_tw=_inteiro(el.get(q("distance"))),
        reinicio=el.get(q("restart")) if el.get(q("restart")) in mod.REINICIOS else "newPage",
    ).limitado()


def linhas_de(texto: str | None) -> NumeroLinhas | None:
    """A numeracao de linhas do w:sectPr em texto; em cache. None = sem numeracao."""
    if not texto or "lnNumType" not in texto:
        return None
    if texto not in _CACHE_LINHAS:
        if len(_CACHE_LINHAS) > 256:
            _CACHE_LINHAS.clear()
        try:
            el = fx_secoes.elemento(texto).find(q("lnNumType"))
            _CACHE_LINHAS[texto] = _linhas_do_elemento(el) if el is not None else None
        except etree.XMLSyntaxError:
            _CACHE_LINHAS[texto] = None
    return _CACHE_LINHAS[texto]


def _gravar_linhas(sect, linhas: NumeroLinhas | None) -> None:
    el = sect.find(q("lnNumType"))
    if linhas is None:
        if el is not None:
            sect.remove(el)
        return
    linhas = linhas.limitado()
    if el is not None and _linhas_do_elemento(el) == linhas:
        return
    if el is None:
        el = etree.Element(q("lnNumType"))
        fx_secoes._inserir_em_ordem(sect, el)
    for chave in ("countBy", "start", "distance", "restart"):
        el.attrib.pop(q(chave), None)
    el.set(q("countBy"), str(linhas.intervalo))
    if linhas.inicio != 1:
        el.set(q("start"), str(linhas.inicio - 1))
    if linhas.distancia_tw is not None:
        el.set(q("distance"), str(linhas.distancia_tw))
    el.set(q("restart"), linhas.reinicio)


# -- a secao ------------------------------------------------------------------------------------

def aplicar(secao, bordas=MANTER, linhas=MANTER) -> bool:
    """Troca as bordas e/ou a numeracao de linhas da `secao` (`modelo.secoes.Secao`), no lugar.

    `MANTER`: nao mexe; None: tira; senao o valor novo. True se o texto da secao mudou."""
    original = secao.original or secao.extras
    sect = fx_secoes.elemento(original)
    antes = fx_secoes.canonico(sect)
    if bordas is not MANTER:
        _gravar_bordas(sect, bordas)
    if linhas is not MANTER:
        _gravar_linhas(sect, linhas)
    depois = fx_secoes.canonico(sect)
    if depois == antes:
        return False
    secao.original = depois
    # `extras` e' o sectPr sem o que o modelo representa; sem pgSz/pgMar no original (secao nova)
    # o calculo continua valendo: so' tira o que existir.
    secao.extras = fx_secoes.extras_de(sect)
    return True


# -- paragrafo sem numero de linha ---------------------------------------------------------------

def ppr_suprime_linhas(extras: str | None) -> bool:
    """O w:pPr dos extras do paragrafo tem w:suppressLineNumbers ligado."""
    for f in fx_prop.filhos_de(extras):
        if f.tag == q("suppressLineNumbers"):
            v = f.get(q("val"))
            return v is None or v.lower() not in ("0", "false", "off")
    return False


def ppr_com_suprime_linhas(extras: str | None, ligado: bool) -> str | None:
    """Os extras com o w:suppressLineNumbers ligado ou desligado, os outros filhos como estao."""
    filhos = [f for f in fx_prop.filhos_de(extras) if f.tag != q("suppressLineNumbers")]
    if ligado:
        filhos.append(etree.Element(q("suppressLineNumbers")))
        filhos.sort(key=lambda f: ORDEM_PPR.index(etree.QName(f).localname)
                    if etree.QName(f).localname in ORDEM_PPR else len(ORDEM_PPR))
    return fx_prop.canonico("pPr", filhos)


# -- marca d'agua ---------------------------------------------------------------------------------

def eh_marca_dagua(xml: bytes | str | None) -> bool:
    """O XML do objeto e' o desenho de marca d'agua do Word (`PowerPlusWaterMarkObject`)?"""
    if not xml:
        return False
    texto = xml.decode("utf-8", "ignore") if isinstance(xml, bytes) else xml
    return mod.NOME_MARCA in texto


def _estilo(el) -> dict:
    return fx_flut.estilo_vml(el.get("style") or "")


def _forma_da_marca(raiz):
    for x in raiz.iter():
        if isinstance(x.tag, str) and etree.QName(x).namespace == V_NS and \
                etree.QName(x).localname != "shapetype" and \
                (x.get("id") or "").startswith(mod.NOME_MARCA):
            return x
    return None


def marca_de(xml: bytes | None) -> MarcaDagua | None:
    """A marca d'agua descrita pelo XML do objeto (o w:r com o w:pict), ou None se nao e' uma."""
    if not eh_marca_dagua(xml):
        return None
    try:
        raiz = fx_flut._parse(xml)
    except (etree.LxmlError, ValueError):
        return None
    forma = _forma_da_marca(raiz)
    if forma is None:
        return None
    est = _estilo(forma)
    try:
        giro = float(est.get("rotation", "0")) % 360
    except ValueError:
        giro = 0.0
    diagonal = 270 < giro < 360 or 0 < giro < 90
    preench = forma.find("{%s}fill" % V_NS)
    opacidade = (preench.get("opacity") or "").strip() if preench is not None else ""
    semi = bool(opacidade) and opacidade not in ("1", "1.0", "100%", "65536f")
    imagem = forma.find("{%s}imagedata" % V_NS)
    if imagem is not None:
        return MarcaDagua(tipo="imagem", texto="", diagonal=diagonal, semitransparente=semi,
                          descolorida=imagem.get("gain") is not None
                          or imagem.get("blacklevel") is not None)
    caminho = forma.find("{%s}textpath" % V_NS)
    if caminho is None:
        return None
    texto = caminho.get("string") or ""
    cp = fx_flut.estilo_vml(caminho.get("style") or "")
    fonte = (cp.get("font-family") or "Calibri").strip().strip('"').strip("'")
    cor = fx_flut.cor_vml(forma.get("fillcolor"))
    tamanho = 0
    m = re.fullmatch(r"([0-9.]+)pt", cp.get("font-size", ""))
    if m and float(m.group(1)) > 1.5:  # font-size:1pt e' o "automatico" do Word
        tamanho = round(float(m.group(1)))
    return MarcaDagua(tipo="texto", texto=texto, fonte=fonte, tamanho_pt=tamanho,
                      cor=cor.valor if cor is not None else mod.COR_PADRAO_MARCA,
                      semitransparente=semi, diagonal=diagonal)


_SHAPETYPE_TEXTO = (
    '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" '
    'path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/>'
    '<v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/>'
    '<v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/>'
    '<v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/>'
    '<v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/>'
    '<v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" '
    'o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>'
    '<v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" '
    'xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/>'
    '</v:shapetype>')
_SHAPETYPE_IMAGEM = (
    '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
    'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>'
    '<v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
    '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/>'
    '<v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
    '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
    '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>'
    '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
    '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>')
_POSICAO = ("position:absolute;margin-left:0;margin-top:0;width:{w:.2f}pt;height:{h:.2f}pt;"
            "{giro}z-index:{z};mso-position-horizontal:center;mso-position-horizontal-relative:"
            "margin;mso-position-vertical:center;mso-position-vertical-relative:margin")


def _xml_do_texto(marca: MarcaDagua, largura_pt: float, ident: int) -> str:
    n = max(1, len(marca.texto))
    tamanho = marca.tamanho_pt or mod.tamanho_automatico_pt(marca.texto, largura_pt, marca.diagonal)
    w = max(20.0, 0.6 * n * tamanho)
    h = max(10.0, 1.8 * tamanho if marca.tamanho_pt == 0 else 1.2 * tamanho)
    giro = "rotation:315;" if marca.diagonal else ""
    estilo = _POSICAO.format(w=w, h=h, giro=giro, z=-251658752 - ident)
    cor = "#" + marca.cor.lower() if re.fullmatch(r"[0-9A-Fa-f]{6}", marca.cor) else "silver"
    if cor == "#c0c0c0":
        cor = "silver"
    fonte = marca.fonte.replace('"', "").replace("&", "").replace("<", "").replace(">", "")
    texto = (marca.texto.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
             .replace('"', "&quot;"))
    preench = '<v:fill opacity=".5"/>' if marca.semitransparente else ""
    tam_css = f"{marca.tamanho_pt}pt" if marca.tamanho_pt else "1pt"
    return (f'<v:shape id="{mod.NOME_MARCA}{ident}" o:spid="_x0000_s{2049 + ident % 1000}" '
            f'type="#_x0000_t136" style="{estilo}" o:allowincell="f" fillcolor="{cor}" '
            f'stroked="f">{preench}<v:textpath style="font-family:&quot;{fonte}&quot;;'
            f'font-size:{tam_css}" string="{texto}"/><w10:wrap anchorx="margin" anchory="margin"/>'
            f'</v:shape>')


def _xml_da_imagem(marca: MarcaDagua, largura_pt: float, altura_pt: float, ident: int,
                   rid: str, titulo: str) -> str:
    w = max(10.0, largura_pt * marca.escala)
    h = max(10.0, altura_pt * marca.escala)
    giro = "rotation:315;" if marca.diagonal else ""
    estilo = _POSICAO.format(w=w, h=h, giro=giro, z=-251658752 - ident)
    lavado = ' gain="19661f" blacklevel="22938f"' if marca.descolorida else ""
    titulo = titulo.replace("&", "").replace('"', "").replace("<", "").replace(">", "")[:80]
    return (f'<v:shape id="{mod.NOME_MARCA}{ident}" o:spid="_x0000_s{2049 + ident % 1000}" '
            f'type="#_x0000_t75" style="{estilo}" o:allowincell="f"><v:imagedata r:id="{rid}" '
            f'o:title="{titulo}"{lavado}/><w10:wrap anchorx="margin" anchory="margin"/></v:shape>')


def _identificador(semente: str, ocupados: set[int]) -> int:
    """Numero (9 digitos) do nome do desenho, como o Word faz, sem repetir os dos cabecalhos."""
    n = int(hashlib.sha256(semente.encode("utf-8")).hexdigest()[:8], 16) % 900000000 + 100000000
    while n in ocupados:
        n += 1
    return n


def numeros_usados(xmls) -> set[int]:
    """Os numeros dos desenhos de marca d'agua que os XML ja' usam."""
    usados: set[int] = set()
    for xml in xmls:
        texto = xml.decode("utf-8", "ignore") if isinstance(xml, bytes) else str(xml)
        for m in re.finditer(mod.NOME_MARCA + r"(\d+)", texto):
            usados.add(int(m.group(1)))
    return usados


def criar_objeto(marca: MarcaDagua, largura_util_pt: float, usados: set[int] = frozenset(),
                 imagem: tuple | None = None) -> ObjetoOpaco:
    """O objeto opaco (um `w:r` com o `w:pict`) que o Word grava para a marca d'agua.

    `largura_util_pt`: a largura do corpo, para o tamanho automatico. `imagem`: (bytes PNG ou JPEG,
    largura em pontos, altura em pontos, nome) da imagem; so' para a marca de imagem."""
    marca = marca.limitada()
    ident = _identificador(f"{marca}", set(usados))
    partes: tuple = ()
    relacoes: tuple = ()
    if marca.tipo == "imagem":
        if imagem is None:
            raise ValueError("a marca d'agua de imagem precisa da imagem")
        dados, w, h, nome = imagem
        corpo = _SHAPETYPE_IMAGEM + _xml_da_imagem(marca, w, h, ident, "rId1", nome)
        ext = "png" if dados[:8] == b"\x89PNG\r\n\x1a\n" else "jpeg"
        alvo = f"word/media/marcadagua{ident}.{ext}"
        partes = (ParteOpaca(nome=alvo, tipo_conteudo=f"image/{ext}", dados=dados),)
        relacoes = (("rId1", RT_IMAGEM, alvo, False),)
    else:
        corpo = _SHAPETYPE_TEXTO + _xml_do_texto(marca, largura_util_pt, ident)
    xml = (f'<w:r xmlns:w="{W}" xmlns:v="{V_NS}" xmlns:o="{O_NS}" xmlns:w10="{W10_NS}" '
           f'xmlns:r="{R_NS}"><w:rPr><w:noProof/></w:rPr><w:pict>{corpo}</w:pict></w:r>')
    raiz = etree.fromstring(xml.encode("utf-8"), fx_opacos.parser_seguro())
    item = raiz.find(q("pict"))
    largura, altura, flutuante = fx_opacos.medidas(item)
    return ObjetoOpaco(xml=etree.tostring(raiz), tipo="marca_dagua",
                       resumo=marca.texto if marca.tipo == "texto" else "imagem",
                       flutuante=flutuante, largura_emu=largura, altura_emu=altura,
                       relacoes=relacoes, partes=partes)


__all__ = ["MANTER", "aplicar", "bordas_de", "linhas_de", "marca_de", "criar_objeto",
           "eh_marca_dagua", "numeros_usados", "ppr_suprime_linhas", "ppr_com_suprime_linhas"]
