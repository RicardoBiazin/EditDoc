"""Equacoes (0.1.49): OMML <-> arvore de `modelo/equacao.py`. Sem Qt.

Dois leitores sobre o mesmo codigo:

- `ler(xml, estrito=True)`: so' devolve a arvore se TUDO que o XML tem cabe no que o EditDoc
  regrava (elementos e propriedades conhecidos; a formatacao de fonte de `m:ctrlPr` e de `w:rPr`
  e' a unica coisa que se descarta, e a regravacao a refaz como o Word). E' o que decide se a
  equacao e' editavel. Qualquer outra coisa (`m:eqArr`, `m:groupChr`, `m:box`, `w:ins` dentro da
  equacao, propriedade desconhecida...) devolve `(None, motivo)`: a equacao fica preservada inteira.
- `ler(xml, estrito=False)`: leitura tolerante para a TELA: o que nao entende vira o que tem
  dentro, para pintar alguma coisa.

Os dois respeitam os limites (profundidade e numero de elementos) e nunca levantam excecao: arquivo
hostil devolve `(None, motivo)`.

`gerar(equacao)` escreve o OMML como o Word (m:oMath, ou m:oMathPara com m:oMathParaPr/m:jc, e
`m:ctrlPr` em cada propriedade) com os namespaces `m` e `w` declarados na raiz do elemento; a raiz
do documento passa a declarar o `m` (`GravadorOpacos.preparar`).
"""

from __future__ import annotations

import functools

from lxml import etree

from editdoc.formato_docx.nomes import MATH_NS, W
from editdoc.modelo import equacao as eq
from editdoc.modelo.documento import ObjetoOpaco

_M = "{%s}" % MATH_NS
_W = "{%s}" % W
#: Elementos do `m:` e profundidade/tamanho que o leitor aceita (a arvore do Qt e a do XML).
ELEMENTOS_MAXIMOS = 4000
PROFUNDIDADE_MAXIMA = 48
_FALSOS = ("0", "false", "off")


class _Fora(Exception):
    """O XML tem algo que a edicao nao regrava (modo estrito) ou excedeu um limite."""


class _Excedido(Exception):
    pass


def _loc(el) -> str:
    """Nome local de um elemento `m:`; "" para outro namespace, comentario, instrucao."""
    tag = el.tag
    if isinstance(tag, str) and tag.startswith(_M):
        return tag[len(_M):]
    return ""


def _liga(valor: str | None, padrao: bool = True) -> bool:
    if valor is None:
        return padrao
    return valor.strip().lower() not in _FALSOS


def _val(el, nome: str) -> str | None:
    """`m:val` do filho `m:<nome>` de `el` (propriedades), ou None se nao tem o filho."""
    f = el.find(_M + nome)
    if f is None:
        return None
    v = f.get(_M + "val")
    return v if v is not None else ""


class _Leitor:
    def __init__(self, estrito: bool) -> None:
        self.estrito = estrito
        self.n = 0

    def fora(self, motivo: str) -> None:
        if self.estrito:
            raise _Fora(motivo)

    def conferir(self, el, props: tuple, nome_do_pr: str) -> None:
        """Estrito: o elemento de propriedades so' tem filhos conhecidos."""
        if not self.estrito:
            return
        for f in el:
            if not isinstance(f.tag, str):
                continue
            if _loc(f) in props or _loc(f) == "ctrlPr":
                continue
            raise _Fora(f"propriedade {_loc(f) or f.tag} em {nome_do_pr}")

    # -- conteudo
    def conteudo(self, el, prof: int, ignorar: tuple = ()) -> object:
        """Os elementos de matematica dentro de `el` (m:e, m:num, m:oMath...) como um no."""
        if prof > PROFUNDIDADE_MAXIMA:
            raise _Excedido("aninhamento")
        itens = []
        for c in el:
            if not isinstance(c.tag, str):
                continue
            nome = _loc(c)
            if not nome:
                itens.extend(self.estranho(c, prof))
                continue
            if nome.endswith("Pr") and nome != "ctrlPr" or nome in ("ctrlPr", "argPr"):
                continue
            if nome in ignorar:
                continue
            itens.append(self.no(c, nome, prof + 1))
        return eq.juntar(itens)

    def estranho(self, c, prof: int) -> list:
        """Filho que nao e' do namespace `m:`: `w:ins`, `w:del`, `w:r`, `w:proofErr`..."""
        tag = c.tag
        if isinstance(tag, str) and tag in (_W + "proofErr", _W + "bookmarkStart",
                                            _W + "bookmarkEnd", _W + "permStart",
                                            _W + "permEnd"):
            return []
        self.fora("elemento do Word dentro da equação")
        if tag == _W + "del":
            return []
        if tag in (_W + "ins", _W + "moveTo"):
            x = self.conteudo(c, prof + 1)
            return [x] if not (isinstance(x, eq.Seq) and not x.itens) else []
        return []

    def no(self, el, nome: str, prof: int) -> object:
        self.n += 1
        if self.n > ELEMENTOS_MAXIMOS:
            raise _Excedido("elementos demais")
        metodo = getattr(self, "_" + nome, None)
        if metodo is None:
            self.fora(f"elemento m:{nome}")
            return self.conteudo(el, prof)
        return metodo(el, prof)

    def _filho(self, el, nome: str, prof: int, ausente=eq.VAZIO) -> object:
        f = el.find(_M + nome)
        if f is None:
            return ausente
        self.n += 1
        return self.conteudo(f, prof)

    # -- elementos
    def _r(self, el, prof: int) -> object:
        sty = None
        for f in el:
            if not isinstance(f.tag, str):
                continue
            nome = _loc(f)
            if nome == "rPr":
                self.conferir(f, ("sty", "nor"), "m:rPr")
                s = _val(f, "sty")
                if s in ("p", "b", "i", "bi"):
                    sty = s
                elif s is not None:
                    self.fora("estilo de texto " + s)
                n = f.find(_M + "nor")
                if n is not None and _liga(n.get(_M + "val")):
                    sty = "nor"
            elif nome == "t" or f.tag == _W + "rPr":
                continue
            else:
                self.fora(f"elemento {nome or f.tag} dentro de m:r")
        texto = "".join(f.text or "" for f in el.findall(_M + "t"))
        return eq.Txt(texto, sty) if texto else eq.VAZIO

    def _f(self, el, prof: int) -> object:
        pr = el.find(_M + "fPr")
        tipo = "bar"
        if pr is not None:
            self.conferir(pr, ("type",), "m:fPr")
            t = _val(pr, "type")
            if t is not None:
                if t not in ("bar", "noBar", "skw", "lin"):
                    self.fora("tipo de fração " + t)
                else:
                    tipo = t.lower() if t != "noBar" else "nobar"
        return eq.Frac(self._filho(el, "num", prof), self._filho(el, "den", prof), tipo)

    def _rad(self, el, prof: int) -> object:
        pr = el.find(_M + "radPr")
        oculto = False
        if pr is not None:
            self.conferir(pr, ("degHide",), "m:radPr")
            d = pr.find(_M + "degHide")
            oculto = d is not None and _liga(d.get(_M + "val"))
        grau = None if oculto else self._filho(el, "deg", prof)
        if isinstance(grau, eq.Seq) and not grau.itens:
            grau = None
        return eq.Rad(self._filho(el, "e", prof), grau)

    def _sSup(self, el, prof: int) -> object:
        self._pr(el, "sSupPr", ())
        return eq.Sup(self._filho(el, "e", prof), self._filho(el, "sup", prof))

    def _sSub(self, el, prof: int) -> object:
        self._pr(el, "sSubPr", ())
        return eq.Sub(self._filho(el, "e", prof), self._filho(el, "sub", prof))

    def _sSubSup(self, el, prof: int) -> object:
        pr = el.find(_M + "sSubSupPr")
        if pr is not None:
            self.conferir(pr, ("alnScr",), "m:sSubSupPr")
        return eq.SubSup(self._filho(el, "e", prof), self._filho(el, "sub", prof),
                         self._filho(el, "sup", prof))

    def _sPre(self, el, prof: int) -> object:
        self.fora("índices antes da base")
        return eq.SPre(self._filho(el, "sub", prof), self._filho(el, "sup", prof),
                       self._filho(el, "e", prof))

    def _pr(self, el, nome: str, props: tuple) -> None:
        pr = el.find(_M + nome)
        if pr is not None:
            self.conferir(pr, props, "m:" + nome)

    def _nary(self, el, prof: int) -> object:
        pr = el.find(_M + "naryPr")
        chr_ = "∫"
        embaixo = None
        sub_oculto = sup_oculto = False
        if pr is not None:
            self.conferir(pr, ("chr", "limLoc", "grow", "subHide", "supHide"), "m:naryPr")
            c = pr.find(_M + "chr")
            if c is not None:
                chr_ = c.get(_M + "val") or ""
            loc = _val(pr, "limLoc")
            if loc is not None:
                embaixo = loc == "undOvr"
            h = pr.find(_M + "subHide")
            sub_oculto = h is not None and _liga(h.get(_M + "val"))
            h = pr.find(_M + "supHide")
            sup_oculto = h is not None and _liga(h.get(_M + "val"))
        if embaixo is None:
            embaixo = eq.EMBAIXO_PADRAO.get(chr_, False)
        sub = None if sub_oculto else self._filho(el, "sub", prof)
        sup = None if sup_oculto else self._filho(el, "sup", prof)
        if not chr_:
            self.fora("operador sem caractere")
            chr_ = "∫"
        return eq.Nary(chr_, sub, sup, self._filho(el, "e", prof), embaixo)

    def _d(self, el, prof: int) -> object:
        pr = el.find(_M + "dPr")
        abre, fecha, sep = "(", ")", "|"
        if pr is not None:
            self.conferir(pr, ("begChr", "endChr", "sepChr", "grow", "shp"), "m:dPr")
            for nome, atual in (("begChr", "abre"), ("endChr", "fecha"), ("sepChr", "sep")):
                v = _val(pr, nome)
                if v is not None:
                    if atual == "abre":
                        abre = v
                    elif atual == "fecha":
                        fecha = v
                    else:
                        sep = v
        itens = []
        for f in el.findall(_M + "e"):
            self.n += 1
            itens.append(self.conteudo(f, prof))
        if not itens:
            itens = [eq.VAZIO]
        return eq.Delim(abre, fecha, tuple(itens), sep)

    def _m(self, el, prof: int) -> object:
        pr = el.find(_M + "mPr")
        if pr is not None:
            self.conferir(pr, ("mcs", "baseJc", "plcHide", "rSpRule", "rSp", "cSp", "cGpRule",
                               "cGp"), "m:mPr")
            mcs = pr.find(_M + "mcs")
            if mcs is not None and self.estrito:
                for mc in mcs.iter(_M + "mcJc"):
                    if (mc.get(_M + "val") or "center") != "center":
                        raise _Fora("alinhamento de coluna da matriz")
        linhas = []
        for mr in el.findall(_M + "mr"):
            self.n += 1
            linha = []
            for e in mr.findall(_M + "e"):
                self.n += 1
                linha.append(self.conteudo(e, prof))
            linhas.append(linha)
        if not linhas:
            return eq.Mat(((eq.VAZIO,),))
        colunas = max(len(r) for r in linhas)
        if len(linhas) * colunas > 4000:
            raise _Excedido("matriz grande")
        return eq.Mat(tuple(tuple(r + [eq.VAZIO] * (colunas - len(r))) for r in linhas))

    def _func(self, el, prof: int) -> object:
        self._pr(el, "funcPr", ())
        return eq.Func(self._filho(el, "fName", prof), self._filho(el, "e", prof))

    def _limLow(self, el, prof: int) -> object:
        self._pr(el, "limLowPr", ())
        return eq.Limite(self._filho(el, "e", prof), self._filho(el, "lim", prof), False)

    def _limUpp(self, el, prof: int) -> object:
        self.fora("limite acima")
        self._pr(el, "limUppPr", ())
        return eq.Limite(self._filho(el, "e", prof), self._filho(el, "lim", prof), True)

    def _acc(self, el, prof: int) -> object:
        pr = el.find(_M + "accPr")
        chr_ = "̂"
        if pr is not None:
            self.conferir(pr, ("chr",), "m:accPr")
            v = _val(pr, "chr")
            if v is not None:
                chr_ = v
        return eq.Acc(chr_, self._filho(el, "e", prof))

    def _bar(self, el, prof: int) -> object:
        pr = el.find(_M + "barPr")
        topo = False
        if pr is not None:
            self.conferir(pr, ("pos",), "m:barPr")
            topo = _val(pr, "pos") == "top"
        return eq.Barra(self._filho(el, "e", prof), topo)

    # So' leitura tolerante (a tela): o estrito recusa.
    def _eqArr(self, el, prof: int) -> object:
        self.fora("sistema de equações")
        linhas = []
        for e in el.findall(_M + "e"):
            self.n += 1
            linhas.append((self.conteudo(e, prof),))
        return eq.Mat(tuple(linhas)) if linhas else eq.VAZIO

    def _borderBox(self, el, prof: int) -> object:
        self.fora("moldura")
        return eq.Moldura(self._filho(el, "e", prof))

    def _box(self, el, prof: int) -> object:
        self.fora("caixa")
        return self._filho(el, "e", prof)

    def _phant(self, el, prof: int) -> object:
        self.fora("fantasma")
        return self._filho(el, "e", prof)

    def _groupChr(self, el, prof: int) -> object:
        self.fora("agrupamento")
        return self._filho(el, "e", prof)

    def _oMath(self, el, prof: int) -> object:
        return self.conteudo(el, prof)


def _raiz(xml) -> etree._Element | None:
    if isinstance(xml, (bytes, bytearray)):
        from editdoc.formato_docx.opacos import parser_seguro
        try:
            return etree.fromstring(bytes(xml), parser_seguro())
        except (etree.XMLSyntaxError, ValueError, RecursionError):
            return None
    return xml


def ler(xml, estrito: bool = True) -> tuple[eq.Equacao | None, str | None]:
    """(Equacao, None) ou (None, motivo). `xml`: bytes do objeto, ou o elemento. Nunca levanta."""
    try:
        raiz = _raiz(xml)
        if raiz is None:
            return None, "XML inválido"
        return _ler(raiz, estrito)
    except _Fora as e:
        return None, str(e)
    except _Excedido as e:
        return None, "equação grande demais (" + str(e) + ")"
    except (RecursionError, MemoryError, ValueError, etree.LxmlError) as e:
        return None, "equação ilegível (" + type(e).__name__ + ")"


def _ler(raiz, estrito: bool) -> tuple[eq.Equacao | None, str | None]:
    leitor = _Leitor(estrito)
    nome = _loc(raiz)
    if nome == "oMath":
        return eq.Equacao(leitor.conteudo(raiz, 0), False), None
    if nome != "oMathPara":
        return None, "não é uma equação"
    jc = "center"
    pr = raiz.find(_M + "oMathParaPr")
    if pr is not None:
        leitor.conferir(pr, ("jc",), "m:oMathParaPr")
        j = _val(pr, "jc")
        if j is not None:
            jc = {"left": "left", "right": "right", "center": "center",
                  "centerGroup": "center"}.get(j, "center")
            if estrito and j not in ("left", "right", "center", "centerGroup"):
                raise _Fora("alinhamento " + j)
    caixas = [c for c in raiz if isinstance(c.tag, str) and _loc(c) == "oMath"]
    for c in raiz:
        if isinstance(c.tag, str) and _loc(c) not in ("oMath", "oMathParaPr"):
            leitor.fora("elemento " + (_loc(c) or c.tag) + " no bloco")
    if estrito and len(caixas) != 1:
        raise _Fora("bloco com várias equações")
    corpos = [leitor.conteudo(c, 1) for c in caixas]
    if not corpos:
        return eq.Equacao(eq.VAZIO, True, jc), None
    corpo = corpos[0] if len(corpos) == 1 else eq.Mat(tuple((c,) for c in corpos))
    return eq.Equacao(corpo, True, jc), None


@functools.lru_cache(maxsize=256)
def _ler_guardado(xml: bytes, estrito: bool):
    return ler(xml, estrito)


#: Acima disto a leitura nao fica em cache (256 entradas de 4 MB seriam 1 GB).
_CACHE_MAXIMO_BYTES = 64 * 1024


def _ler_cache(xml: bytes, estrito: bool):
    if len(xml) > _CACHE_MAXIMO_BYTES:
        return ler(xml, estrito)
    return _ler_guardado(xml, estrito)


def da_tela(obj: ObjetoOpaco) -> eq.Equacao | None:
    """A arvore para pintar (leitura tolerante), com cache por XML."""
    return _ler_cache(obj.xml, False)[0]


def para_editar(obj: ObjetoOpaco) -> tuple[eq.Equacao | None, str | None, str | None]:
    """(arvore, texto linear, motivo): o texto linear so' vem se a equacao e' editavel (a leitura
    estrita deu uma arvore e o texto linear volta nela). Sem texto, o motivo diz por que nao."""
    a, motivo = _ler_cache(obj.xml, True)
    if a is None:
        return None, None, motivo
    texto = eq.editavel(a)
    if texto is None:
        return a, None, "a equação tem uma forma que o texto linear não representa"
    return a, texto, None


def texto_do_objeto(obj: ObjetoOpaco) -> str:
    """O texto linear (ou, no que nao cabe, os textos de dentro): .txt, busca, leitor de tela."""
    a = da_tela(obj)
    if a is None:
        return obj.resumo
    return eq.texto_simples(a)


# -- escrita --------------------------------------------------------------------------------

_FONTE = "Cambria Math"


def _m(nome: str, pai=None, **atr):
    el = etree.Element(_M + nome) if pai is None else etree.SubElement(pai, _M + nome)
    for k, v in atr.items():
        el.set(_M + k, v)
    return el


def _ctrl(pr) -> None:
    c = _m("ctrlPr", pr)
    rpr = etree.SubElement(c, _W + "rPr")
    f = etree.SubElement(rpr, _W + "rFonts")
    f.set(_W + "ascii", _FONTE)
    f.set(_W + "hAnsi", _FONTE)
    etree.SubElement(rpr, _W + "i")


class ErroEquacao(ValueError):
    """A arvore nao pode virar OMML (a mensagem e' para o usuario)."""


class _Gerador:
    def __init__(self) -> None:
        self.n = 0

    def conta(self) -> None:
        self.n += 1
        if self.n > ELEMENTOS_MAXIMOS:
            raise ErroEquacao("A equação é complexa demais.")

    def conteudo(self, pai, no) -> None:
        itens = no.itens if isinstance(no, eq.Seq) else (no,)
        for x in itens:
            self.no(pai, x)

    def arg(self, pai, nome: str, no) -> None:
        self.conteudo(_m(nome, pai), no)

    def no(self, pai, x) -> None:
        self.conta()
        if isinstance(x, eq.Txt):
            if "\n" in x.texto:
                raise ErroEquacao("A quebra de linha \\\\ só vale dentro de uma matriz.")
            r = _m("r", pai)
            if x.sty in ("p", "b", "i", "bi"):
                rpr = _m("rPr", r)
                _m("sty", rpr, val=x.sty)
            elif x.sty == "nor":
                rpr = _m("rPr", r)
                _m("nor", rpr)
            if x.sty != "nor":
                w = etree.SubElement(r, _W + "rPr")
                f = etree.SubElement(w, _W + "rFonts")
                f.set(_W + "ascii", _FONTE)
                f.set(_W + "hAnsi", _FONTE)
            t = _m("t", r)
            t.text = x.texto
            if x.texto != x.texto.strip() or "  " in x.texto:
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        elif isinstance(x, eq.Seq):
            self.conteudo(pai, x)
        elif isinstance(x, eq.Frac):
            f = _m("f", pai)
            pr = _m("fPr", f)
            if x.tipo != "bar":
                _m("type", pr, val={"nobar": "noBar"}.get(x.tipo, x.tipo))
            _ctrl(pr)
            self.arg(f, "num", x.num)
            self.arg(f, "den", x.den)
        elif isinstance(x, eq.Rad):
            r = _m("rad", pai)
            pr = _m("radPr", r)
            if x.grau is None:
                _m("degHide", pr, val="1")
            _ctrl(pr)
            d = _m("deg", r)
            if x.grau is not None:
                self.conteudo(d, x.grau)
            self.arg(r, "e", x.corpo)
        elif isinstance(x, eq.Sup):
            s = _m("sSup", pai)
            _ctrl(_m("sSupPr", s))
            self.arg(s, "e", x.base)
            self.arg(s, "sup", x.sup)
        elif isinstance(x, eq.Sub):
            s = _m("sSub", pai)
            _ctrl(_m("sSubPr", s))
            self.arg(s, "e", x.base)
            self.arg(s, "sub", x.sub)
        elif isinstance(x, eq.SubSup):
            s = _m("sSubSup", pai)
            _ctrl(_m("sSubSupPr", s))
            self.arg(s, "e", x.base)
            self.arg(s, "sub", x.sub)
            self.arg(s, "sup", x.sup)
        elif isinstance(x, eq.Nary):
            n = _m("nary", pai)
            pr = _m("naryPr", n)
            _m("chr", pr, val=x.chr)
            _m("limLoc", pr, val="undOvr" if x.embaixo else "subSup")
            if x.sub is None:
                _m("subHide", pr, val="1")
            if x.sup is None:
                _m("supHide", pr, val="1")
            _ctrl(pr)
            self.arg(n, "sub", x.sub if x.sub is not None else eq.VAZIO)
            self.arg(n, "sup", x.sup if x.sup is not None else eq.VAZIO)
            self.arg(n, "e", x.corpo)
        elif isinstance(x, eq.Delim):
            d = _m("d", pai)
            pr = _m("dPr", d)
            if x.abre != "(":
                _m("begChr", pr, val=x.abre)
            if len(x.itens) > 1 and x.sep != "|":
                _m("sepChr", pr, val=x.sep)
            if x.fecha != ")":
                _m("endChr", pr, val=x.fecha)
            _ctrl(pr)
            for it in x.itens:
                self.arg(d, "e", it)
        elif isinstance(x, eq.Mat):
            m = _m("m", pai)
            pr = _m("mPr", m)
            colunas = len(x.linhas[0]) if x.linhas else 0
            mcs = _m("mcs", pr)
            mc = _m("mc", mcs)
            mcpr = _m("mcPr", mc)
            _m("count", mcpr, val=str(colunas))
            _m("mcJc", mcpr, val="center")
            _ctrl(pr)
            for linha in x.linhas:
                mr = _m("mr", m)
                for cel in linha:
                    self.arg(mr, "e", cel)
        elif isinstance(x, eq.Func):
            f = _m("func", pai)
            _ctrl(_m("funcPr", f))
            self.arg(f, "fName", x.nome)
            self.arg(f, "e", x.arg)
        elif isinstance(x, eq.Limite):
            nome = "limUpp" if x.acima else "limLow"
            l = _m(nome, pai)
            _ctrl(_m(nome + "Pr", l))
            self.arg(l, "e", x.base)
            self.arg(l, "lim", x.lim)
        elif isinstance(x, eq.Acc):
            a = _m("acc", pai)
            pr = _m("accPr", a)
            _m("chr", pr, val=x.chr)
            _ctrl(pr)
            self.arg(a, "e", x.base)
        elif isinstance(x, eq.Barra):
            b = _m("bar", pai)
            pr = _m("barPr", b)
            _m("pos", pr, val="top" if x.topo else "bot")
            _ctrl(pr)
            self.arg(b, "e", x.base)
        else:
            raise ErroEquacao("Elemento da equação sem escrita: " + type(x).__name__)


def gerar(equacao: eq.Equacao) -> bytes:
    """O OMML (m:oMath, ou m:oMathPara) de `equacao`, serializado com os namespaces m e w."""
    if eq.profundidade(equacao) > eq.PROFUNDIDADE_MAXIMA + 2 or \
            eq.contar_nos(equacao) > eq.NOS_MAXIMOS:
        raise ErroEquacao("A equação é complexa demais.")
    nsmap = {"m": MATH_NS, "w": W}
    g = _Gerador()
    if equacao.bloco:
        raiz = etree.Element(_M + "oMathPara", nsmap=nsmap)
        pr = _m("oMathParaPr", raiz)
        _m("jc", pr, val=equacao.jc)
        omath = _m("oMath", raiz)
    else:
        raiz = etree.Element(_M + "oMath", nsmap=nsmap)
        omath = raiz
    g.conteudo(omath, equacao.corpo)
    return etree.tostring(raiz)


def novo_objeto(equacao: eq.Equacao) -> ObjetoOpaco:
    """O objeto opaco da equacao nova ou editada (o resumo e' o formato linear, que a tela e o
    leitor de tela mostram)."""
    xml = gerar(equacao)
    texto = eq.texto_simples(equacao)
    texto = " ".join(texto.split())
    if len(texto) > 80:
        texto = texto[:79] + "…"
    return ObjetoOpaco(xml=xml, tipo="equacao", resumo=texto)
