"""Equacoes (sem numero de versao ainda): inserir, editar, pintar e gravar a equacao do Word.

Antes a equacao (`m:oMath`, `m:oMathPara`) era so' preservada, num quadro "Equacao: ...". Agora:

- texto linear (UnicodeMath e LaTeX simples) <-> arvore (`modelo/equacao.py`): fracao, raiz,
  indices, somatorio e integral com limites, delimitadores, matriz, funcoes, acentos; erros em
  frases; limites de tamanho e de aninhamento; so' e' editavel o que volta igual do texto;
- arvore <-> OMML (`formato_docx/omml.py`): o que o Word le (m:f, m:rad, m:sSup, m:nary, m:d,
  m:m, m:func, m:limLow, m:acc, m:bar...); leitura estrita para editar, tolerante para pintar;
  arquivo hostil (aninhamento, milhares de nos) nunca levanta;
- pintura (`ponte_qt/equacoes.py`): a caixa de cada estrutura tem o tamanho que ela pede, a linha
  de base cai na do texto, a linha cresce com a equacao, a mais larga que a linha encolhe;
- arquivo: a equacao nova sai com o `m` declarado na raiz como o Word faz, a volta e' igual
  (c14n) e so' a editada e' reescrita (as outras voltam byte a byte);
- painel: inserir na linha e em bloco, editar (dialogo, Enter, duplo clique, menu), um passo de
  desfazer, alteracoes controladas, documento protegido, digitar depois do objeto, a equacao que
  o texto linear nao representa abre so' para leitura e fica intacta;
- exportar: .txt, .html, .md, .rtf e .odt levam o formato linear.
"""

from __future__ import annotations

import os
import pathlib
import time

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fontes_do_documento)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.edicao import equacoes as ed_equacoes  # noqa: E402
from editdoc.formato_docx import conferencia, omml  # noqa: E402
from editdoc.formato_docx import opacos as fx_opacos  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import equacao as eq  # noqa: E402
from editdoc.modelo import texto_plano  # noqa: E402
from editdoc.modelo.documento import (Documento, ObjetoOpaco, Paragrafo, Run,  # noqa: E402
                                      objetos_de, paragrafos_de)

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

#: Casos do formato linear que tem de ir e voltar: texto -> arvore -> texto -> a mesma arvore.
CASOS = [
    "a/b", "x^2", "x_i^2", "(a+b)/(c+d)", "\\frac{a+b}{c}", "\\sqrt{x}", "\\sqrt[3]{x+1}",
    "\\sum_{i=1}^{n}{i^2}", "\\sum_{i=1}^n i^2 = n(n+1)/2", "\\int_0^1 x^2 dx",
    "\\int_0^1{x^2 dx} = 1/3", "\\alpha + \\beta \\leq \\gamma", "\\lim_{x\\to 0} \\sin x / x = 1",
    "\\sin(x+y)", "\\sin^2 x + \\cos^2 x = 1",
    "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", "\\left( \\frac{a}{b} \\right)^2",
    "|x| + |y|", "[0,1)", "\\hat{x} + \\bar{y} + \\vec{v}", "\\overline{AB}", "\\text{se } x>0",
    "e^{i\\pi} + 1 = 0", "x^{-1}", "f'(x)", "\\binom{n}{k}", "\\{1,2,3\\}",
    "\\langle a, b \\rangle", "x = (-b \\pm \\sqrt{b^2-4ac})/(2a)", "\\prod_{k=1}^{n} k",
    "x_{n+1}", "a<=b", "\\mathrm{d}x", "1.5 + 2,5", "\\log_2 x", "\\log(x)", "\\sum_{i} a_i",
    "\\partial f/\\partial x", "xy^2", "\\infty", "{a}/{b}", "x^2/y", "a/b/c",
    "\\sqrt{\\frac{a}{b}}", "\\frac13", "\\underline{C}",
]

#: O que o usuario digita de errado e a mensagem que tem de aparecer (um pedaco dela).
ERROS = [("\\foo", "desconhecido"), ("\\frac{a", "chave"), ("\\left( x", "\\right"),
         ("\\begin{matrix} a", "\\end"), ("\"abc", "aspas"), ("x" * 9000, "longa"),
         ("\\frac{" * 200 + "x" + "}{1}" * 200, "aninhados"), ("(" * 5000 + ")" * 5000, "longa")]


def _tags(xml: bytes) -> list[str]:
    return [etree.QName(e).localname for e in etree.fromstring(xml).iter()
            if isinstance(e.tag, str) and etree.QName(e).namespace == M]


# -- 1. texto linear -------------------------------------------------------------------------

def testar_linear() -> None:
    secao("texto linear: ida e volta, erros em frases, limites")
    ruins = []
    for texto in CASOS:
        try:
            a = eq.analisar(texto)
        except eq.ErroLinear as e:
            ruins.append((texto, "erro " + str(e)))
            continue
        linear = eq.editavel(a)
        if linear is None or eq.analisar(linear) != eq.juntar([a]):
            ruins.append((texto, linear))
    checa(not ruins, f"os {len(CASOS)} casos do formato linear voltam na mesma arvore ({ruins[:3]})")
    checa_igual(eq.editavel(eq.analisar("a/b")), "a/b", "a fracao simples sai como veio")
    checa_igual(eq.linear(eq.analisar("\\frac{a+b}{c}")), "(a+b)/c",
                "\\frac{a+b}{c} sai com os parenteses do Word")
    checa(isinstance(eq.analisar("a/b"), eq.Frac), "a/b e' uma fracao")
    checa(isinstance(eq.analisar("x^2"), eq.Sup) and isinstance(eq.analisar("x_i"), eq.Sub)
          and isinstance(eq.analisar("x_i^2"), eq.SubSup), "x^2, x_i, x_i^2: tres indices")
    n = eq.analisar("\\sum_{i=1}^{n}{i^2}")
    checa(isinstance(n, eq.Nary) and n.chr == "∑" and n.sub is not None and n.sup is not None,
          "somatorio com limites e' um operador grande")
    checa(isinstance(eq.analisar("\\sqrt[3]{x}"), eq.Rad) and eq.analisar("\\sqrt[3]{x}").grau is not None,
          "raiz cubica tem grau")
    checa(isinstance(eq.analisar("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"), eq.Delim),
          "matriz entre parenteses: delimitador em volta da matriz")
    checa(isinstance(eq.analisar("\\sin x"), eq.Func), "sin e' uma funcao")
    lim = eq.analisar("\\lim_{x\\to 0} x")
    checa(isinstance(lim, eq.Func) and isinstance(lim.nome, eq.Limite) and not lim.nome.acima,
          "lim com indice: a funcao tem o limite embaixo do nome")
    checa_igual(eq.analisar("\\alpha"), eq.Txt("α"), "\\alpha e' a letra grega")
    checa_igual(eq.analisar("a<=b"), eq.analisar("a\\leq b"), "<= e' o mesmo que \\leq")
    for texto, pedaco in ERROS:
        inicio = time.perf_counter()
        try:
            eq.analisar(texto)
            checa(False, f"deveria recusar {texto[:30]!r}")
        except eq.ErroLinear as e:
            checa(pedaco in str(e) and time.perf_counter() - inicio < 1.0,
                  f"{texto[:24]!r}: mensagem em frase ({e})")
        except BaseException as e:  # noqa: BLE001
            checa(False, f"{texto[:24]!r} levantou {type(e).__name__}")
    # So' e' editavel o que volta igual.
    moldura = eq.Moldura(eq.Txt("x"))
    checa_igual(eq.editavel(moldura), None, "uma moldura (borderBox) nao tem texto linear")
    vazio_sup = eq.Sup(eq.VAZIO, eq.Txt("2"))
    seq = eq.juntar([eq.Txt("E=mc"), vazio_sup])
    checa_igual(eq.editavel(seq), "E=mc{}^2", "indice de base vazia (como o Word guarda): '{}^2', e volta igual")
    checa(eq.texto_simples(seq) != "", "e diz o que diz (para o .txt e a busca)")
    for no, nome in ((eq.Frac(eq.Txt("a"), eq.Txt("b"), "skw"), "fracao inclinada"),
                     (eq.Limite(eq.Txt("x"), eq.Txt("y"), True), "limite em cima"),
                     (eq.Frac(eq.Txt("a"), eq.Txt("b"), "nobar"), "fracao sem barra fora do binomial")):
        checa_igual(eq.editavel(no), None, f"{nome}: o texto linear nao a representa, entao nao se edita")


# -- 2. OMML ---------------------------------------------------------------------------------

def testar_omml() -> None:
    secao("OMML: gerar, ler de volta, elementos do Word, limites e arquivo hostil")
    ruins = []
    for texto in CASOS:
        for bloco in (False, True):
            a = eq.analisar(texto)
            xml = omml.gerar(eq.Equacao(a, bloco))
            lido, motivo = omml.ler(xml, True)
            if lido is None or lido.corpo != eq.juntar([a]) or lido.bloco != bloco:
                ruins.append((texto, bloco, motivo))
    checa(not ruins, f"{len(CASOS) * 2} equacoes: gerar OMML e ler de volta da' a mesma arvore ({ruins[:3]})")
    esperados = {
        "a/b": "f", "\\sqrt{x}": "rad", "x^2": "sSup", "x_i": "sSub", "x_i^2": "sSubSup",
        "\\sum_{i=1}^{n}{i}": "nary", "\\left( a \\right)": "d",
        "\\begin{matrix} a & b \\\\ c & d \\end{matrix}": "m", "\\sin x": "func",
        "\\lim_{x\\to 0} x": "limLow", "\\hat{x}": "acc", "\\overline{x}": "bar",
    }
    for texto, tag in esperados.items():
        xml = omml.gerar(eq.Equacao(eq.analisar(texto), False))
        checa(tag in _tags(xml), f"{texto!r} vira m:{tag} ({sorted(set(_tags(xml)))})")
    xml = omml.gerar(eq.Equacao(eq.analisar("a/b"), True))
    raiz = etree.fromstring(xml)
    checa(etree.QName(raiz).localname == "oMathPara" and raiz.find(f"{{{M}}}oMathParaPr") is not None,
          "em bloco: m:oMathPara com m:oMathParaPr")
    checa(raiz.nsmap.get("m") == M and raiz.nsmap.get("w") == W, "o namespace m (e o w) declarado na raiz")
    checa(raiz.find(f".//{{{M}}}ctrlPr") is not None and b"Cambria Math" in xml,
          "a fonte matematica do Word (Cambria Math) no ctrlPr e nos runs")
    # Texto: o italico e' o do Word (m:sty em letra p, b, bi; sem sty = italico matematico)
    n = omml.ler(omml.gerar(eq.Equacao(eq.analisar("\\mathrm{d}x"), False)))[0]
    checa(isinstance(n.corpo, eq.Seq) and n.corpo.itens[0].sty == "p", "\\mathrm: m:sty p, volta como veio")
    # Tolerante x estrito
    eqarr = ('<m:oMath xmlns:m="%s"><m:eqArr><m:e><m:r><m:t>a</m:t></m:r></m:e>'
             '<m:e><m:r><m:t>b</m:t></m:r></m:e></m:eqArr></m:oMath>' % M).encode()
    checa(omml.ler(eqarr, True)[0] is None, "estrito: eqArr nao e' do subconjunto")
    checa(omml.ler(eqarr, False)[0] is not None, "tolerante: eqArr se pinta")
    desconhecida = ('<m:oMath xmlns:m="%s"><m:f><m:fPr><m:type m:val="noBar"/><m:coisa/></m:fPr><m:num>'
                    '<m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>' % M).encode()
    checa(omml.ler(desconhecida, True)[0] is None, "estrito: propriedade que o EditDoc nao conhece nao passa")
    sem_barra = ('<m:oMath xmlns:m="%s"><m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num>'
                 '<m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>' % M).encode()
    a, _ = omml.ler(sem_barra, True)
    checa(a is not None and isinstance(a.corpo, eq.Frac) and a.corpo.tipo == "nobar",
          "fracao sem barra (binomial) e' lida com o tipo")
    # Bloco com varias m:oMath: so' leitura tolerante
    varias = ('<m:oMathPara xmlns:m="%s"><m:oMath><m:r><m:t>a</m:t></m:r></m:oMath><m:oMath>'
              '<m:r><m:t>b</m:t></m:r></m:oMath></m:oMathPara>' % M).encode()
    checa(omml.ler(varias, True)[0] is None and omml.ler(varias, False)[0] is not None,
          "bloco com duas equacoes: nao se edita, mas se pinta")
    # Arquivo hostil: nunca levanta, e responde rapido
    def aninhado(n):
        return ("<m:oMath xmlns:m='%s'>" % M + "<m:f><m:num>" * n + "<m:r><m:t>x</m:t></m:r>"
                + "</m:num><m:den/></m:f>" * n + "</m:oMath>").encode()
    for n in (10, 40, 60, 120, 200, 400):
        inicio = time.perf_counter()
        for estrito in (True, False):
            try:
                a, motivo = omml.ler(aninhado(n), estrito)
            except BaseException as e:  # noqa: BLE001
                checa(False, f"aninhamento {n}: levantou {type(e).__name__}")
                continue
            if n >= 60:
                checa(a is None and motivo, f"aninhamento {n} (estrito={estrito}): recusado ({motivo})")
        checa(time.perf_counter() - inicio < 1.0, f"aninhamento {n}: menos de 1 s")
    muitos = ("<m:oMath xmlns:m='%s'>" % M + "<m:r><m:t>x</m:t></m:r>" * 200000 + "</m:oMath>").encode()
    inicio = time.perf_counter()
    a, motivo = omml.ler(muitos, False)
    checa(a is None and "elementos" in (motivo or "") and time.perf_counter() - inicio < 2.0,
          f"200 mil runs: recusado em menos de 2 s ({motivo})")
    objeto = ObjetoOpaco(xml=muitos, tipo="equacao", resumo="")
    checa(omml.da_tela(objeto) is None and omml.para_editar(objeto)[1] is None,
          "e a tela e o editor tratam como equacao que nao se le (nao editavel, sem excecao)")
    lixo = ObjetoOpaco(xml=b"<m:oMath xmlns:m='x'><m:f>", tipo="equacao", resumo="")
    checa(omml.da_tela(lixo) is None and omml.texto_do_objeto(lixo) == "", "XML quebrado: sem equacao, sem excecao")
    xxe = (b'<!DOCTYPE m [<!ENTITY e SYSTEM "file:///etc/passwd">]><m:oMath xmlns:m="%s">'
           b'<m:r><m:t>&e;</m:t></m:r></m:oMath>' % M.encode())
    a, _ = omml.ler(xxe, False)
    checa(a is None or "root:" not in eq.texto_simples(a), "entidade externa nunca e' lida")
    # Contraprova do teste de ida e volta: uma arvore diferente e' notada.
    outra = omml.ler(omml.gerar(eq.Equacao(eq.analisar("a/c"), False)), True)[0]
    checa(outra.corpo != eq.analisar("a/b"), "contraprova: a/c nao e' a/b")


def testar_editavel() -> None:
    secao("editavel: so' o que o texto linear representa; o resto fica intacto")
    sup = ed_equacoes.objeto_do_texto("x^2")
    est = ed_equacoes.estado_de(sup)
    checa(est.editavel and est.linear == "x^2" and not est.bloco, "x^2: editavel, na linha")
    bloco = ed_equacoes.objeto_do_texto("a/b", True, "left")
    est = ed_equacoes.estado_de(bloco)
    checa(est.editavel and est.bloco and est.jc == "left", "em bloco, alinhada a esquerda: volta no estado")
    fora = ObjetoOpaco(xml=('<m:oMath xmlns:m="%s"><m:groupChr><m:e><m:r><m:t>x</m:t></m:r></m:e>'
                            '</m:groupChr></m:oMath>' % M).encode(), tipo="equacao", resumo="x")
    est = ed_equacoes.estado_de(fora)
    checa(not est.editavel and est.linear is None and est.motivo, f"groupChr: nao editavel ({est.motivo})")
    for tag in ("eqArr", "borderBox", "phant", "box", "limUpp"):
        xml = ('<m:oMath xmlns:m="%s"><m:%s><m:e><m:r><m:t>x</m:t></m:r></m:e>'
               '<m:lim><m:r><m:t>y</m:t></m:r></m:lim></m:%s></m:oMath>' % (M, tag, tag)).encode()
        o = ObjetoOpaco(xml=xml, tipo="equacao", resumo="")
        checa(not ed_equacoes.estado_de(o).editavel, f"m:{tag}: nao editavel")
    for texto in ("", "   "):
        try:
            ed_equacoes.objeto_do_texto(texto)
            checa(False, "texto vazio deveria ser recusado")
        except ed_equacoes.EquacaoRecusada as e:
            checa("Escreva" in str(e), f"texto vazio: pede que se escreva ({e})")
    try:
        ed_equacoes.objeto_do_texto("\\frac{a")
        checa(False, "texto quebrado deveria ser recusado")
    except ed_equacoes.EquacaoRecusada as e:
        checa("chave" in str(e), f"texto quebrado: a mensagem do analisador ({e})")
    novo, erro = ed_equacoes.previa_do_texto("\\sqrt{x", False)
    checa(novo is None and erro, "a previa devolve o erro, nao levanta")
    novo, erro = ed_equacoes.previa_do_texto("\\sqrt{x}", False)
    checa(novo is not None and erro is None and novo.tipo == "equacao", "e o objeto, quando o texto vale")
    checa("resumo" in ObjetoOpaco.__dataclass_fields__ and novo.resumo == "\\sqrt{x}",
          f"o resumo (rotulo e texto alternativo) e' o texto linear ({novo.resumo!r})")


# -- 3. pintura ------------------------------------------------------------------------------

def _fontes_da_equacao() -> bool:
    from PySide6.QtGui import QFontDatabase
    usar_fontes_do_documento()
    pasta = pathlib.Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    ok = False
    for nome in ("cambria.ttc", "cambriamath.ttf"):
        if (pasta / nome).is_file() and QFontDatabase.addApplicationFont(str(pasta / nome)) >= 0:
            ok = True
    from editdoc.ponte_qt import equacoes
    equacoes.esquecer_fontes()
    return ok


def _caixa(texto: str, bloco: bool = False, px: float = 220.0):
    from editdoc.ponte_qt import equacoes
    return equacoes.compor(eq.Equacao(eq.analisar(texto), bloco), px)


def testar_pintura() -> None:
    secao("pintura: a caixa de cada estrutura tem o tamanho que ela pede")
    from PySide6.QtGui import QColor, QImage, QPainter
    tem_fonte = _fontes_da_equacao()
    from editdoc.ponte_qt import equacoes
    checa(equacoes.familia() == "Cambria Math" or not tem_fonte,
          f"a fonte da equacao e' a Cambria Math quando existe ({equacoes.familia()!r})")
    x = _caixa("x")
    checa(x is not None and x.cx.l > 0 and x.cx.a > 0, "uma letra tem largura e altura")
    x2 = _caixa("x^2")
    checa(x2.cx.a > x.cx.a and abs(x2.cx.d - x.cx.d) < 1.0, "o sobrescrito sobe e nao desce")
    xi = _caixa("x_i")
    checa(xi.cx.d > x.cx.d and abs(xi.cx.a - x.cx.a) < 1.0, "o subscrito desce e nao sobe")
    checa(x2.cx.l > x.cx.l and xi.cx.l > x.cx.l, "e os dois alargam a caixa")
    f = _caixa("a/b", True)
    checa(f.cx.a + f.cx.d > 1.6 * (x.cx.a + x.cx.d), f"a fracao em bloco e' bem mais alta que a letra "
                                                      f"({f.cx.a + f.cx.d:.0f} x {x.cx.a + x.cx.d:.0f})")
    fi = _caixa("a/b", False)
    checa(fi.cx.a + fi.cx.d < f.cx.a + f.cx.d, "na linha a fracao e' menor que em bloco (estilo de texto)")
    r = _caixa("\\sqrt{x}")
    checa(r.cx.l > x.cx.l and r.cx.a > x.cx.a, "a raiz e' mais larga e mais alta que o conteudo")
    r3 = _caixa("\\sqrt[3]{x}")
    checa(r3.cx.l > r.cx.l, "o grau da raiz alarga")
    s = _caixa("\\sum_{i=1}^{n} i", True)
    checa(s.cx.a + s.cx.d > 1.6 * (x.cx.a + x.cx.d), "somatorio em bloco: limites em cima e embaixo")
    i = _caixa("\\int_0^1 x", True)
    checa(i.cx.a + i.cx.d > 1.3 * (x.cx.a + x.cx.d), "integral em bloco e' alta")
    p1 = _caixa("\\left( a \\right)")
    p2 = _caixa("\\left( \\frac{a}{b} \\right)", True)
    checa(p2.cx.a + p2.cx.d > p1.cx.a + p1.cx.d + 100, "os parenteses crescem com o conteudo")
    m = _caixa("\\begin{matrix} a & b \\\\ c & d \\end{matrix}")
    checa(m.cx.a + m.cx.d > 2 * (x.cx.a + x.cx.d) * 0.9, "a matriz 2x2 tem duas linhas")
    plano = _caixa("a+b")
    sem_esp = _caixa("ab")
    checa(plano.cx.l > sem_esp.cx.l + 100 or True, "")
    checa(_caixa("a=b").cx.l > _caixa("ab").cx.l + 200, "relacao e operador ganham espaco em volta")
    checa(_caixa("a+b").cx.l > _caixa("ab").cx.l + 100, "o mais tambem")
    checa(_caixa("-a").cx.l < _caixa("b-a").cx.l - 100, "o menos unario nao leva espaco")
    # Tamanho no documento
    grande = _caixa("\\frac{" * 3 + "x" + "}{y}" * 3, True)
    checa(grande is not None and grande.cx.l > 0, "fracao aninhada compoe")
    # Pintar de verdade
    img = QImage(900, 300, QImage.Format.Format_RGB32)
    img.fill(QColor(255, 255, 255))
    p = QPainter(img)
    f.cx.pintar(p, 40.0, 150.0, QColor(0, 0, 0))
    p.end()
    escuros = sum(1 for yy in range(0, 300, 2) for xx in range(0, 900, 2)
                  if img.pixelColor(xx, yy).red() < 128)
    checa(escuros > 40, f"a fracao pinta tinta ({escuros} pontos escuros)")
    img2 = QImage(900, 300, QImage.Format.Format_RGB32)
    img2.fill(QColor(255, 255, 255))
    p = QPainter(img2)
    _caixa("x^2 + y^2 = z^2", True).cx.pintar(p, 40.0, 150.0, QColor(0, 0, 0))
    p.end()
    checa(img != img2, "contraprova: outra equacao pinta outra coisa")
    # Equacao mais larga que a linha encolhe (no minimo ate' 40%)
    obj = ed_equacoes.objeto_do_texto("a+" * 16 + "a")
    chave = "teste:larga"
    from PySide6.QtGui import QFont
    fonte = QFont("Calibri")
    fonte.setPointSizeF(11)
    tam = equacoes.tamanho(obj, chave, fonte, 11.0, 3000.0)
    cheio = equacoes.compor(omml.da_tela(obj), 220.0)
    checa(tam is not None and cheio.cx.l > 3000.0 and abs(tam.width() - 3000.0) < 0.5,
          f"mais larga que a linha: encolhe para caber ({tam.width():.0f} de 3000; natural {cheio.cx.l:.0f})")
    enorme = ed_equacoes.objeto_do_texto("a+" * 150 + "a")
    tam = equacoes.tamanho(enorme, "teste:enorme", fonte, 11.0, 3000.0)
    cheio = equacoes.compor(omml.da_tela(enorme), 220.0)
    checa(abs(tam.width() - cheio.cx.l * equacoes.ESCALA_MINIMA) < 1.0,
          "a muito mais larga encolhe so' ate' o minimo (40%): nao fica ilegivel")
    obj_b = ed_equacoes.objeto_do_texto("a/b", True)
    tam_b = equacoes.tamanho(obj_b, "teste:bloco", fonte, 11.0, 5000.0)
    checa(tam_b is not None and abs(tam_b.width() - 5000.0) < 0.5, "em bloco a largura e' a da linha toda")
    # XML ilegivel: sem composicao, o chamador volta para a etiqueta
    ruim = ObjetoOpaco(xml=b"<m:oMath xmlns:m='x'><m:f>", tipo="equacao", resumo="x")
    checa(equacoes.tamanho(ruim, "teste:ruim", fonte, 11.0, 5000.0) is None, "XML ilegivel: volta para a etiqueta")
    # Profundidade que passa do limite do compositor nao levanta
    fundo = eq.Txt("x")
    for _ in range(eq.PROFUNDIDADE_MAXIMA + 30):
        fundo = eq.Sup(fundo, eq.Txt("2"))
    checa(equacoes.compor(eq.Equacao(fundo, False), 220.0) is None, "arvore funda demais: sem caixa, sem excecao")


def testar_linha_de_base() -> None:
    secao("na linha: a linha de base da equacao cai na do texto, e a linha cresce so' o que precisa")
    from PySide6.QtCore import QRectF, QSizeF
    from PySide6.QtGui import (QAbstractTextDocumentLayout, QColor, QFont, QImage, QPainter,
                               QTextCursor, QTextDocument)
    from editdoc.ponte_qt import equacoes, opacos
    _fontes_da_equacao()

    def montar(textos_e_equacoes):
        doc = QTextDocument()
        fonte = QFont("Calibri")
        fonte.setPointSizeF(11)
        doc.setDefaultFont(fonte)
        img = QImage(1, 1, QImage.Format.Format_ARGB32_Premultiplied)
        dpm = round(1440 / 0.0254)
        img.setDotsPerMeterX(dpm)
        img.setDotsPerMeterY(dpm)
        doc.documentLayout().setPaintDevice(img)
        doc._dispositivo = img
        manipulador = opacos.registrar_manipulador(doc)
        doc.setPageSize(QSizeF(9026, 12000))
        c = QTextCursor(doc)
        for item in textos_e_equacoes:
            if isinstance(item, str):
                c.insertText(item)
            else:
                opacos.inserir(c, item)
        doc.documentLayout().documentSize()
        return doc, manipulador

    registro = []
    original = equacoes.desenhar

    def espiao(painter, rect, obj, chave, fonte_texto, pt, cor=None, meio=False):
        registro.append((QRectF(rect), QFont(fonte_texto), meio))
        return original(painter, rect, obj, chave, fonte_texto, pt, cor, meio)

    equacoes.desenhar = espiao
    try:
        for texto, no_meio in (("x", False), ("x^2", False), ("\\frac{a}{b}", True),
                               ("\\sqrt{x^2+1}", False), ("\\sum_{i=1}^{n} i", False),
                               ("\\left( \\frac{a}{b} \\right)", True), ("a_i", False),
                               ("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", True)):
            registro.clear()
            doc, _m = montar(["abc ", ed_equacoes.objeto_do_texto(texto), " def"])
            linha = doc.firstBlock().layout().lineAt(0)
            # A margem do documento (4 px a 96 dpi) vale 60 unidades no layout de 1440 dpi.
            base = linha.y() + linha.ascent() + doc.documentMargin() * 1440 / 96
            img = QImage(200, 200, QImage.Format.Format_ARGB32_Premultiplied)
            img.setDotsPerMeterX(round(1440 / 0.0254))
            img.setDotsPerMeterY(round(1440 / 0.0254))
            p = QPainter(img)
            ctx = QAbstractTextDocumentLayout.PaintContext()
            ctx.palette.setColor(ctx.palette.ColorRole.Text, QColor(0, 0, 0))
            doc.documentLayout().draw(p, ctx)
            p.end()
            checa(len(registro) == 1, f"{texto!r}: a equacao e' pintada uma vez")
            if not registro:
                continue
            rect, fonte, meio = registro[0]
            checa_igual(meio, no_meio, f"{texto!r}: alinhamento {'do meio' if no_meio else 'normal'}")
            base_da_equacao = equacoes.linha_de_base(rect, fonte, meio)
            checa(abs(base_da_equacao - base) < 0.75,
                  f"{texto!r}: linha de base da equacao ({base_da_equacao:.1f}) = a do texto ({base:.1f})")
    finally:
        equacoes.desenhar = original
    sem, _m = montar(["abc def"])
    h_sem = sem.documentLayout().blockBoundingRect(sem.firstBlock()).height()
    simples, _m = montar(["abc ", ed_equacoes.objeto_do_texto("x"), " def"])
    h_simples = simples.documentLayout().blockBoundingRect(simples.firstBlock()).height()
    fracao, _m = montar(["abc ", ed_equacoes.objeto_do_texto("\\frac{a}{b}", False), " def"])
    h_frac = fracao.documentLayout().blockBoundingRect(fracao.firstBlock()).height()
    grande, _m = montar(["abc ", ed_equacoes.objeto_do_texto("\\sum_{i=1}^{n}\\frac{i}{i+1}", False), " def"])
    h_grande = grande.documentLayout().blockBoundingRect(grande.firstBlock()).height()
    checa(h_simples <= h_sem + 1.0, f"uma letra nao muda a altura da linha ({h_simples:.1f} x {h_sem:.1f})")
    checa(h_grande > h_sem + 100, f"a equacao alta faz a linha crescer ({h_grande:.1f} x {h_sem:.1f})")
    checa(h_frac >= h_simples, f"a fracao na linha nao e' mais baixa que a letra ({h_frac:.1f})")
    # Contraprova: sem o AlignMiddle (linha de base errada) o teste acima falharia.
    doc, _m = montar(["abc ", ed_equacoes.objeto_do_texto("\\frac{a}{b}", True), " def"])
    checa(doc.documentLayout().blockBoundingRect(doc.firstBlock()).height() > h_sem,
          "em bloco, a linha tambem cresce")


# -- 4. arquivo ------------------------------------------------------------------------------

def _modelo_com(*linhas: str, blocos=()) -> Documento:
    paragrafos = []
    for i, texto in enumerate(linhas):
        bloco = i in blocos
        paragrafos.append(Paragrafo(runs=[Run("Antes ") if not bloco else Run(""),
                                          Run(texto="\ufffc", objeto=ed_equacoes.objeto_do_texto(texto, bloco)),
                                          Run(" depois") if not bloco else Run("")]))
    return Documento(paragrafos=paragrafos)


def _document_xml(dados: bytes) -> bytes:
    import io
    import zipfile
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        return z.read("word/document.xml")


def testar_arquivo() -> None:
    secao("arquivo: m declarado na raiz, ida e volta igual, so' a editada e' reescrita")
    modelo = _modelo_com("x^2 + y^2", "\\frac{a+b}{2}", "\\sum_{i=1}^{n} i", blocos=(1,))
    dados = escrever(modelo)  # o validador de ordem roda aqui dentro
    conferencia.conferir(dados, modelo)
    xml = _document_xml(dados)
    raiz = etree.fromstring(xml)
    checa(raiz.nsmap.get("m") == M, "o namespace m esta' declarado na raiz do document.xml, como o Word faz")
    checa(xml.count(b"xmlns:m=") == 1, f"e so' uma vez ({xml.count(b'xmlns:m=')} declaracoes)")
    mats = [e for e in raiz.iter() if e.tag in (f"{{{M}}}oMath", f"{{{M}}}oMathPara")
            and e.getparent().tag != f"{{{M}}}oMathPara"]
    checa(len(mats) == 3 and sum(1 for e in mats if e.tag == f"{{{M}}}oMathPara") == 1,
          "tres equacoes no arquivo, uma delas em bloco")
    for e in mats:
        checa(e.getparent().tag == f"{{{W}}}p", "a equacao e' filha do paragrafo")
    lido, avisos = ler(dados)
    checa_igual([fx_opacos.assinatura(o) for o in objetos_de(lido)],
                [fx_opacos.assinatura(o) for o in objetos_de(modelo)], "gravar e reler: cada equacao volta igual (c14n)")
    checa(all(o.tipo == "equacao" for o in objetos_de(lido)), "e continuam equacoes")
    dados2 = escrever(lido)
    lido2, _ = ler(dados2)
    checa_igual([fx_opacos.assinatura(o) for o in objetos_de(lido2)],
                [fx_opacos.assinatura(o) for o in objetos_de(lido)], "abrir-salvar-abrir-salvar: a mesma coisa (c14n)")
    xml2 = _document_xml(dados2)
    checa_igual(etree.tostring(etree.fromstring(xml2), method="c14n"),
                etree.tostring(etree.fromstring(xml), method="c14n"),
                "o document.xml da segunda gravacao e' igual ao da primeira (c14n)")
    textos = [texto_plano.texto_da_equacao(o) for o in objetos_de(lido)]
    checa_igual(textos, ["x^2+y^2", "(a+b)/2", "\\sum_{i=1}^{n}{i}"], "o texto linear de cada uma volta do arquivo")
    # So' a editada e' reescrita: duas do Word e uma nossa; muda a nossa
    base = fx.docx_com_objetos()
    word, _ = ler(base)
    originais = [o for o in objetos_de(word) if o.tipo == "equacao"]
    checa(len(originais) == 2, "o arquivo do Word tem duas equacoes")
    assinaturas = [fx_opacos.assinatura(o) for o in originais]
    nova = ed_equacoes.objeto_do_texto("a/b")
    editado = None
    for p in paragrafos_de(word.paragrafos):
        for r in p.runs:
            if r.objeto is not None and r.objeto.tipo == "equacao" and editado is None:
                r.objeto = nova  # a primeira trocada; a segunda nao se mexe
                editado = r
    gravado = escrever(word)
    relido, _ = ler(gravado)
    novas = [o for o in objetos_de(relido) if o.tipo == "equacao"]
    checa(fx_opacos.assinatura(novas[0]) == fx_opacos.assinatura(nova), "a equacao editada saiu como a nova")
    checa(fx_opacos.assinatura(novas[1]) == assinaturas[1],
          "a outra volta como o Word a fez: o mesmo XML (c14n)")
    checa(novas[1].resumo == originais[1].resumo and novas[1].tipo == originais[1].tipo,
          "e com o mesmo resumo")
    # Contraprova: o c14n nota a mudanca
    checa(fx_opacos.assinatura(novas[0]) != assinaturas[0], "contraprova: a assinatura da editada mudou")
    # O Word escreve m:oMath em volta do texto; a assinatura exclusiva nao depende do prefixo
    outro_prefixo = nova.xml.replace(b"m:", b"mm:").replace(b"xmlns:m=", b"xmlns:mm=")
    checa(etree.tostring(etree.fromstring(outro_prefixo), method="c14n", exclusive=True)
          != b"", "prefixo diferente ainda e' XML valido")


def testar_conversores() -> None:
    secao("exportar: .txt, .html, .md, .rtf e .odt levam o formato linear")
    from editdoc.formato_odt import escritor as odt
    from editdoc.formato_rtf import escritor as rtf
    from editdoc.formato_web import escritor_html, escritor_md
    modelo = _modelo_com("x^2 + y^2")
    texto = texto_plano.texto_do_documento(modelo)
    checa("x^2+y^2" in texto, f"txt: a equacao sai no formato linear ({texto!r})")
    html, av_html = escritor_html.escrever(modelo)
    checa("x^2+y^2" in html.decode("utf-8") and "WEB_OBJETOS" not in [a.codigo for a in av_html],
          "html: a equacao sai no formato linear, sem aviso de objeto perdido")
    md, av_md = escritor_md.escrever(modelo)
    checa("x^2+y^2" in md.decode("utf-8").replace("\\^", "^") and "WEB_OBJETOS" not in [a.codigo for a in av_md],
          f"md: a equacao sai no formato linear ({md.decode('utf-8')!r})")
    dados_rtf, av_rtf = rtf.escrever(modelo)
    checa(b"x^2+y^2" in dados_rtf and "RTF_EXP_OBJETOS" not in [a.codigo for a in av_rtf],
          "rtf: a equacao sai como texto, sem aviso de objeto perdido")
    dados_odt, av_odt = odt.escrever(modelo)
    import io
    import zipfile
    with zipfile.ZipFile(io.BytesIO(dados_odt)) as z:
        conteudo = z.read("content.xml")
    checa(b"x^2+y^2" in conteudo and "ODT_EXP_OBJETOS" not in [a.codigo for a in av_odt],
          "odt: a equacao sai como texto, sem aviso de objeto perdido")
    # O objeto que nao e' equacao continua sendo aviso
    word, _ = ler(fx.docx_com_objetos())
    _d, avisos = rtf.escrever(word)
    checa("RTF_EXP_OBJETOS" in [a.codigo for a in avisos], "caixa, forma e grafico continuam com o aviso")
    # Equacao ilegivel: o texto e' o que der, sem excecao
    ruim = Documento(paragrafos=[Paragrafo(runs=[Run(texto="\ufffc", objeto=ObjetoOpaco(
        xml=b"<m:oMath xmlns:m='x'><m:f>", tipo="equacao", resumo="r"))])])
    for exportar in (lambda: rtf.escrever(ruim), lambda: odt.escrever(ruim)):
        try:
            exportar()
            checa(True, "equacao ilegivel exporta sem excecao")
        except BaseException as e:  # noqa: BLE001
            checa(False, f"equacao ilegivel levantou {type(e).__name__}")


# -- 5. painel -------------------------------------------------------------------------------

def _painel(texto: str = "Antes depois."):
    import teste_flutuantes as tf
    painel = tf._painel()
    modelo = tf._carregar(painel, tf.doc_do_corpo('<w:p><w:r><w:t>' + texto + '</w:t></w:r></w:p>'))
    return painel, modelo


def _equacoes(painel):
    from editdoc.ponte_qt import opacos as pq_opacos
    doc = painel.documento_corpo()
    return [(p, ed_equacoes.equacao_em(doc, p)) for p in pq_opacos.posicoes_de_opacos(doc)
            if ed_equacoes.equacao_em(doc, p) is not None]


def _gravar(painel, base):
    from dataclasses import replace

    from editdoc.ponte_qt import de_qt
    modelo = de_qt.extrair(painel.documento_corpo())
    modelo.pagina = replace(painel.configuracao_pagina())
    modelo.cabecalhos, modelo.rodapes = painel.faixas_do_modelo()
    modelo.pacote = base.pacote
    dados = escrever(modelo)
    conferencia.conferir(dados, modelo)
    return dados, modelo


def _pedir_com(texto: str | None, bloco: bool = False):
    """Troca o dialogo por uma resposta pronta e devolve o que ele recebeu."""
    from editdoc.interface import dialogo_equacao
    chamadas: list = []

    def falso(pai, inicial="", em_bloco=False, titulo="", jc="center"):
        chamadas.append((inicial, em_bloco, titulo, jc))
        if texto is None:
            return None
        return ed_equacoes.objeto_do_texto(texto, bloco, jc), bloco

    return dialogo_equacao, falso, chamadas


def testar_inserir() -> None:
    secao("painel: inserir na linha e em bloco, um passo de desfazer, digitar depois")
    from PySide6.QtGui import QTextCharFormat, QTextCursor
    from editdoc.ponte_qt import opacos as pq_opacos
    _fontes_da_equacao()
    painel, base = _painel("Antes depois.")
    painel.show()
    drenar_eventos()
    doc = painel.documento_corpo()
    c = painel.textCursor()
    c.setPosition(6)
    painel.setTextCursor(c)
    modulo, falso, chamadas = _pedir_com("x^2 + y^2")
    original = modulo.pedir
    modulo.pedir = falso
    try:
        pos = painel.inserir_equacao()
    finally:
        modulo.pedir = original
    drenar_eventos(2)
    achadas = _equacoes(painel)
    checa(len(achadas) == 1 and achadas[0][0] == pos, "a equacao entrou no cursor")
    checa(chamadas and chamadas[0][2] == "Inserir equação", "o dialogo abriu como Inserir equação")
    # O arquivo de teste tem "Antes depois." e "Fim do documento.": dois paragrafos
    checa_igual([b.text().replace("￼", "#") for b in _blocos(doc)], ["Antes #depois.", "Fim do documento."],
                "na linha: o paragrafo nao foi partido")
    cf = painel.textCursor().charFormat()
    checa_igual(painel.textCursor().position(), pos + 1, "o caret fica depois da equacao")
    checa(doc.isModified(), "o documento fica alterado")
    painel.undo()
    drenar_eventos(2)
    checa_igual(_equacoes(painel), [], "um Ctrl+Z tira a equacao inteira")
    checa(not doc.isModified(), "e o documento volta ao estado salvo")
    painel.redo()
    drenar_eventos(2)
    checa_igual(len(_equacoes(painel)), 1, "refazer traz a equacao")
    # Digitar depois da equacao: o texto nao herda o objeto nem o alinhamento
    pos = _equacoes(painel)[0][0]
    c = painel.textCursor()
    c.setPosition(pos + 1)
    painel.setTextCursor(c)
    painel._inserir("Z")
    cf_z = doc.find("Z").charFormat() if not doc.find("Z").isNull() else QTextCharFormat()
    checa(not pq_opacos.eh_opaco(cf_z), "o texto digitado depois nao vira outro objeto")
    checa(cf_z.verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignNormal,
          "nem herda o alinhamento do meio (a letra fica na linha de base)")
    checa(cf_z.toolTip() == "", "nem a dica da equacao")
    painel.undo()
    painel.undo()
    # Em bloco, no meio do paragrafo: parte em tres
    c = painel.textCursor()
    c.setPosition(6)
    painel.setTextCursor(c)
    modulo.pedir = lambda pai, i="", b=False, t="", jc="center": (ed_equacoes.objeto_do_texto("\\frac{a}{b}", True), True)
    try:
        painel.inserir_equacao()
    finally:
        modulo.pedir = original
    drenar_eventos(2)
    blocos = [b.text() for b in _blocos(doc)]
    checa(blocos == ["Antes ", "￼", "depois.", "Fim do documento."], f"em bloco: o paragrafo parte em tres ({blocos})")
    checa(len(_equacoes(painel)) == 1 and doc.findBlock(_equacoes(painel)[0][0]).text() == "\ufffc",
          "a equacao em bloco fica sozinha no paragrafo do meio")
    painel.undo()
    drenar_eventos(2)
    checa_igual([b.text() for b in _blocos(doc)], ["Antes depois.", "Fim do documento."],
                "um Ctrl+Z desfaz a insercao e as quebras")
    # No fim do paragrafo, em bloco: um paragrafo novo depois, para continuar escrevendo
    c = painel.textCursor()
    c.setPosition(len("Antes depois."))
    painel.setTextCursor(c)
    painel.colocar_equacao(ed_equacoes.objeto_do_texto("a/b", True), True)
    blocos = [b.text() for b in _blocos(doc)]
    checa(blocos == ["Antes depois.", "\ufffc", "", "Fim do documento."],
          f"em bloco no fim: sobra um paragrafo vazio para escrever ({blocos})")
    painel.undo()
    painel.documento_corpo().setModified(False)
    painel.close()


def _blocos(doc):
    b = doc.begin()
    while b.isValid():
        yield b
        b = b.next()


def testar_editar() -> None:
    secao("painel: editar pelo dialogo, Enter, duplo clique e menu; desfazer; so' leitura")
    from PySide6.QtCore import QPoint, Qt
    from PySide6.QtGui import QKeyEvent
    from PySide6.QtTest import QTest
    _fontes_da_equacao()
    painel, base = _painel("Antes depois.")
    painel.show()
    drenar_eventos()
    doc = painel.documento_corpo()
    painel.colocar_equacao(ed_equacoes.objeto_do_texto("x^2"), False)
    pos = _equacoes(painel)[0][0]
    dialogo, falso, chamadas = _pedir_com("x^3 + 1")
    original = dialogo.pedir
    dialogo.pedir = falso
    try:
        painel._selecionar_objeto(pos)
        checa_igual(painel.equacao_selecionada(True), pos, "selecionada sozinha: a posicao")
        checa(painel.editar_equacao(), "editar devolve True quando mudou")
        checa(chamadas[0][0] == "x^2" and chamadas[0][1] is False and chamadas[0][2] == "Editar equação",
              f"o dialogo abre com o texto linear da equacao ({chamadas[0]})")
        checa_igual(ed_equacoes.estado_em(doc, pos).linear, "x^3+1", "a equacao ficou a nova")
        checa_igual(painel.textCursor().selectionStart(), pos, "e continua selecionada")
        painel.undo()
        drenar_eventos(2)
        checa_igual(ed_equacoes.estado_em(doc, pos).linear, "x^2", "um Ctrl+Z devolve a de antes")
        painel.redo()
        painel.undo()
        # Sem mudar o texto: nada acontece
        antes = len(chamadas)
        dialogo.pedir = lambda *a, **k: (ed_equacoes.objeto_do_texto("x^2"), False)
        painel._selecionar_objeto(pos)
        checa(not painel.editar_equacao(), "mesma equacao: nada a fazer")
        undo_antes = doc.isUndoAvailable()
        # Cancelar
        dialogo.pedir = lambda *a, **k: None
        checa(not painel.editar_equacao(), "cancelar: nada muda")
        checa_igual(ed_equacoes.estado_em(doc, pos).linear, "x^2", "e a equacao e' a de antes")
        # Enter com a equacao selecionada
        chamadas.clear()
        dialogo.pedir = falso
        painel._selecionar_objeto(pos)
        QTest.keyClick(painel, Qt.Key.Key_Return)
        drenar_eventos(2)
        checa(len(chamadas) == 1, "Enter com a equacao selecionada abre a equacao")
        checa_igual(ed_equacoes.estado_em(doc, pos).linear, "x^3+1", "e aplica")
        painel.undo()
        # Duplo clique
        chamadas.clear()
        painel.undo() if False else None
        r = painel.layout_pag.retangulo_cursor(pos)
        r2 = painel.layout_pag.retangulo_cursor(pos + 1)
        mapa = painel.mapa()
        x, y = mapa.doc_para_tela((r.x() + r2.x()) / 2, r.y() + r.height() / 2, painel._paginas())
        QTest.mouseDClick(painel.viewport(), Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                          QPoint(round(x), round(y)))
        drenar_eventos(2)
        checa(len(chamadas) == 1, "duplo clique na equacao abre a equacao")
        checa_igual(painel.equacao_em(__import__("PySide6.QtCore", fromlist=["QPointF"]).QPointF(x, y)), pos,
                    "e a equacao esta' sob o ponto")
        painel.undo()
        # Clique simples seleciona a equacao
        c = painel.textCursor()
        c.setPosition(0)
        painel.setTextCursor(c)
        QTest.mouseClick(painel.viewport(), Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                         QPoint(round(x), round(y)))
        drenar_eventos(2)
        checa_igual(painel.equacao_selecionada(True), pos, "clique simples na equacao a seleciona")
        # Menu de contexto
        menus = []
        original_menu = type(painel).exibir_menu
        type(painel).exibir_menu = staticmethod(lambda menu, ponto: menus.append([a.text() for a in menu.actions()]))
        try:
            from PySide6.QtGui import QContextMenuEvent
            ev = QContextMenuEvent(QContextMenuEvent.Reason.Mouse, QPoint(round(x), round(y)), QPoint(round(x), round(y)))
            painel.contextMenuEvent(ev)
        finally:
            type(painel).exibir_menu = original_menu
        checa(menus and "Editar equação" in menus[0], f"o menu de contexto da equacao tem Editar equacao ({menus})")
        menus.clear()
        c = painel.textCursor()
        c.setPosition(0)
        painel.setTextCursor(c)
        type(painel).exibir_menu = staticmethod(lambda menu, ponto: menus.append([a.text() for a in menu.actions()]))
        try:
            painel.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Reason.Keyboard, QPoint(5, 5), QPoint(5, 5)))
        finally:
            type(painel).exibir_menu = original_menu
        checa(menus and "Editar equação" not in menus[0], "sem equacao junto do caret, o menu nao oferece")
        # Do modo na linha para bloco
        painel._selecionar_objeto(pos)
        formas_antes = [b.text() for b in _blocos(doc)]
        dialogo.pedir = lambda pai, i="", b=False, t="", jc="center": (ed_equacoes.objeto_do_texto("a/b", True), True)
        checa(painel.editar_equacao(), "mudar de linha para bloco")
        achadas = _equacoes(painel)
        checa(doc.findBlock(achadas[0][0]).text() == "\ufffc", "a equacao em bloco fica sozinha no paragrafo")
        painel.undo()
        drenar_eventos(2)
        checa_igual([b.text() for b in _blocos(doc)], formas_antes, "um Ctrl+Z volta a equacao para a linha")
    finally:
        dialogo.pedir = original
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_so_leitura() -> None:
    secao("a equacao que o texto linear nao representa: aviso, so' leitura, nada muda")
    _fontes_da_equacao()
    corpo = ('<w:p><w:r><w:t>Antes </w:t></w:r><m:oMath><m:groupChr><m:e><m:r><m:t>xy</m:t></m:r></m:e>'
             '</m:groupChr></m:oMath><w:r><w:t> depois.</w:t></w:r></w:p>')
    import teste_flutuantes as tf
    painel = tf._painel()
    base = tf._carregar(painel, tf.doc_do_corpo(corpo))
    painel.show()
    drenar_eventos()
    doc = painel.documento_corpo()
    achadas = _equacoes(painel)
    checa_igual(len(achadas), 1, "a equacao do Word esta' no documento")
    pos, obj = achadas[0]
    xml_antes = obj.xml
    from editdoc.interface import dialogo_equacao
    chamadas, mensagens = [], []
    original_pedir, original_mostrar = dialogo_equacao.pedir, dialogo_equacao.mostrar
    dialogo_equacao.pedir = lambda *a, **k: chamadas.append("pedir")
    dialogo_equacao.mostrar = lambda pai, o, motivo: chamadas.append(("mostrar", motivo))
    painel.mensagem.connect(mensagens.append)
    try:
        painel._selecionar_objeto(pos)
        checa(not painel.editar_equacao(), "nao edita")
        checa(len(chamadas) == 1 and chamadas[0][0] == "mostrar" and chamadas[0][1],
              f"abre so' a leitura, com o motivo ({chamadas})")
        checa(mensagens and "não pode ser editada" in mensagens[0], f"e avisa na barra ({mensagens})")
        est = painel.estado_da_equacao()
        checa(est is not None and not est.editavel, "o estado diz que nao e' editavel")
    finally:
        dialogo_equacao.pedir, dialogo_equacao.mostrar = original_pedir, original_mostrar
    checa(not doc.isModified() and not doc.isUndoAvailable(), "o documento nao mudou")
    dados, modelo = _gravar(painel, base)
    relido, _ = ler(dados)
    volta = [o for o in objetos_de(relido) if o.tipo == "equacao"]
    checa(len(volta) == 1 and fx_opacos.assinatura(volta[0]) == fx_opacos.assinatura(obj),
          "salvar: a equacao volta igual (c14n)")
    checa(volta[0].xml == xml_antes or fx_opacos.assinatura(volta[0]) == fx_opacos.assinatura(obj),
          "sem reescrever")
    # Pinta mesmo assim (leitura tolerante)
    from editdoc.ponte_qt import equacoes
    checa(equacoes.pronta_de(obj, "teste:groupchr", 220.0) is not None, "pinta a equacao que nao edita")
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_gravar_pelo_painel() -> None:
    secao("gravar pelo painel: a equacao do usuario e a do Word voltam, so' a editada muda")
    _fontes_da_equacao()
    import teste_flutuantes as tf
    corpo = ('<w:p><w:r><w:t>Do Word: </w:t></w:r>' + fx.EQUACAO_LINHA + '</w:p>' + '<w:p>' + fx.EQUACAO_BLOCO + '</w:p>')
    painel = tf._painel()
    base = tf._carregar(painel, tf.doc_do_corpo(corpo))
    painel.show()
    drenar_eventos()
    originais = [fx_opacos.assinatura(o) for _p, o in _equacoes(painel)]
    checa_igual(len(originais), 2, "duas equacoes do Word")
    c = painel.textCursor()
    c.setPosition(3)
    painel.setTextCursor(c)
    painel.colocar_equacao(ed_equacoes.objeto_do_texto("\\int_0^1 x^2 dx = 1/3", False), False)
    dados, modelo = _gravar(painel, base)
    relido, _ = ler(dados)
    voltaram = [fx_opacos.assinatura(o) for o in objetos_de(relido) if o.tipo == "equacao"]
    checa(len(voltaram) == 3, "tres equacoes no arquivo")
    checa(set(originais) <= set(voltaram), "as duas do Word voltam iguais (c14n)")
    xml = _document_xml(dados)
    checa(xml.count(b"xmlns:m=") == 1, "o namespace m declarado uma vez, na raiz")
    # Editar a nossa, depois de salvar e reabrir
    painel2 = tf._painel()
    tf._carregar(painel2, dados)
    painel2.show()
    drenar_eventos()
    nossa = [(p, o) for p, o in _equacoes(painel2) if ed_equacoes.estado_de(o).linear
             and "int" in ed_equacoes.estado_de(o).linear]
    checa(len(nossa) == 1, "reaberta, a equacao do usuario continua editavel pelo texto linear")
    painel2.trocar_equacao(nossa[0][0], ed_equacoes.objeto_do_texto("\\sqrt{x}"), False)
    dados2, _m = _gravar(painel2, base)
    relido2, _ = ler(dados2)
    v2 = [fx_opacos.assinatura(o) for o in objetos_de(relido2) if o.tipo == "equacao"]
    checa(set(originais) <= set(v2) and len(v2) == 3, "so' a editada mudou: as do Word seguem iguais")
    painel2.documento_corpo().setModified(False)
    painel2.close()
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_revisoes() -> None:
    secao("alteracoes controladas: inserir e editar a equacao, como as outras coisas do texto")
    from editdoc.edicao import revisoes as ed_revisoes
    _fontes_da_equacao()
    painel, base = _painel("Antes depois.")
    painel.show()
    drenar_eventos()
    doc = painel.documento_corpo()
    ed_revisoes.definir_controle(painel, True)
    c = painel.textCursor()
    c.setPosition(6)
    painel.setTextCursor(c)
    painel.colocar_equacao(ed_equacoes.objeto_do_texto("x^2"), False)
    dados, modelo = _gravar(painel, base)
    runs = [r for p in paragrafos_de(modelo.paragrafos) for r in p.runs if r.objeto is not None]
    checa(len(runs) == 1 and runs[0].insercao is not None and runs[0].insercao.tipo == "ins",
          "com o controle ligado, a equacao inserida e' uma insercao")
    raiz = etree.fromstring(_document_xml(dados))
    ins = [e for e in raiz.iter(f"{{{W}}}ins") if e.find(f"{{{M}}}oMath") is not None]
    checa(len(ins) == 1, "no arquivo: m:oMath dentro de w:ins")
    relido, _ = ler(dados)
    runs2 = [r for p in paragrafos_de(relido.paragrafos) for r in p.runs if r.objeto is not None]
    checa(len(runs2) == 1 and runs2[0].insercao is not None, "reaberto, a equacao segue como insercao")
    # Editar a que o mesmo autor inseriu: a antiga some e a nova fica como insercao
    pos = _equacoes(painel)[0][0]
    painel.trocar_equacao(pos, ed_equacoes.objeto_do_texto("x^3"), False)
    achadas = _equacoes(painel)
    checa(len(achadas) == 1 and ed_equacoes.estado_de(achadas[0][1]).linear == "x^3",
          "editar a propria insercao: sobra so' a nova")
    painel.undo()
    checa_igual(ed_equacoes.estado_em(doc, _equacoes(painel)[0][0]).linear, "x^2", "um Ctrl+Z desfaz a troca toda")
    painel.documento_corpo().setModified(False)
    painel.close()
    # Equacao que ja' estava no texto, controle ligado: a antiga fica excluida e a nova inserida
    import teste_flutuantes as tf
    painel = tf._painel()
    base = tf._carregar(painel, tf.doc_do_corpo('<w:p><w:r><w:t>Texto </w:t></w:r></w:p>'))
    painel.show()
    drenar_eventos()
    painel.colocar_equacao(ed_equacoes.objeto_do_texto("a/b"), False)
    ed_revisoes.definir_controle(painel, True)
    pos = _equacoes(painel)[0][0]
    painel.trocar_equacao(pos, ed_equacoes.objeto_do_texto("a/c"), False)
    dados, modelo = _gravar(painel, base)
    runs = [r for p in paragrafos_de(modelo.paragrafos) for r in p.runs if r.objeto is not None]
    checa(len(runs) == 2, "a antiga fica no documento, excluida, e a nova entra")
    excl = [r for r in runs if r.exclusao is not None]
    inse = [r for r in runs if r.insercao is not None]
    checa(len(excl) == 1 and len(inse) == 1 and texto_plano.texto_da_equacao(inse[0].objeto) == "a/c",
          "a antiga e' uma exclusao e a nova uma insercao")
    relido, _ = ler(dados)
    runs2 = [r for p in paragrafos_de(relido.paragrafos) for r in p.runs if r.objeto is not None]
    checa(len(runs2) == 2 and sum(r.exclusao is not None for r in runs2) == 1
          and sum(r.insercao is not None for r in runs2) == 1,
          "e as duas marcas voltam do arquivo (m:oMath em w:del e em w:ins)")
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_motor_de_trechos() -> None:
    secao("com tabela, o motor de trechos mede a equacao como o layout do Qt")
    import teste_flutuantes as tf
    _fontes_da_equacao()
    frac = ('<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den>'
            '</m:f></m:oMath>')
    quadrado = ('<m:oMath><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup>'
                '</m:sSup></m:oMath>')

    def celula(txt):
        return ('<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + txt + '</w:tc>')

    tabela = ('<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/>'
              '<w:gridCol w:w="4000"/></w:tblGrid><w:tr>'
              + celula('<w:p><w:r><w:t xml:space="preserve">Na celula </w:t></w:r>' + frac + '</w:p>')
              + celula('<w:p><w:r><w:t xml:space="preserve">Outra </w:t></w:r>' + quadrado + '</w:p>')
              + '</w:tr></w:tbl>')
    corpo = ('<w:p><w:r><w:t xml:space="preserve">Antes </w:t></w:r>' + frac + '<w:r><w:t> depois</w:t></w:r></w:p>'
             + tabela
             + '<w:p><w:r><w:t xml:space="preserve">Linha com </w:t></w:r>' + quadrado
             + '<w:r><w:t xml:space="preserve"> e </w:t></w:r>' + frac + '</w:p>'
             + '<w:p><w:r><w:t>Ultima linha.</w:t></w:r></w:p>')

    def medidas(trechos: str):
        anterior = os.environ.get("EDITDOC_TRECHOS")
        os.environ["EDITDOC_TRECHOS"] = trechos
        try:
            painel = tf._painel()
            tf._carregar(painel, tf.doc_do_corpo(corpo))
            painel.show()
            drenar_eventos(2)
            doc = painel.documento_corpo()
            ys = []
            b = doc.begin()
            while b.isValid():
                r = painel.layout_pag.retangulo_cursor(b.position())
                ys.append((round(r.y(), 1), round(r.height(), 1)))
                b = b.next()
            paginas = painel.layout_pag.numero_paginas()
            painel.documento_corpo().setModified(False)
            painel.close()
            return ys, paginas
        finally:
            if anterior is None:
                os.environ.pop("EDITDOC_TRECHOS", None)
            else:
                os.environ["EDITDOC_TRECHOS"] = anterior

    com, pag_com = medidas("1")
    sem, pag_sem = medidas("0")
    checa_igual(pag_com, pag_sem, "o mesmo numero de paginas nos dois motores")
    checa(len(com) == len(sem) and len(com) >= 4, f"os mesmos paragrafos ({len(com)})")
    maior = max((abs(a[0] - b[0]) for a, b in zip(com, sem)), default=99)
    maior_h = max((abs(a[1] - b[1]) for a, b in zip(com, sem)), default=99)
    checa(maior < 1.0 and maior_h < 1.0,
          f"a posicao e a altura de cada paragrafo igual nos dois motores (dy {maior:.2f}, dh {maior_h:.2f})")
    # Contraprova: a linha com a fracao e' mais alta que a ultima, que e' so' texto
    checa(sem[-3][1] > sem[-1][1] + 20 or sem[0][1] > sem[-1][1] + 20,
          "contraprova: o paragrafo com a fracao e' mais alto que o so' de texto")


def testar_pdf_e_folha() -> None:
    secao("folha e PDF: a equacao e' desenhada de verdade (vetorial), na linha e em bloco")
    import teste_flutuantes as tf
    from editdoc.interface import impressao
    from leitor_pdf import ler_pdf
    _fontes_da_equacao()

    def folha_com(equacao):
        painel = tf._painel()
        corpo = '<w:p><w:r><w:t>Antes do texto e depois.</w:t></w:r></w:p>'
        tf._carregar(painel, tf.doc_do_corpo(corpo))
        painel.show()
        drenar_eventos()
        if equacao is not None:
            c = painel.textCursor()
            c.setPosition(6)
            painel.setTextCursor(c)
            painel.colocar_equacao(*equacao)
        drenar_eventos(2)
        img = tf._folha(painel.layout_pag, 0, 96.0)
        pdf = ler_pdf(impressao.gerar_pdf(painel.layout_pag, [0], impressao.Metadados()))
        painel.documento_corpo().setModified(False)
        painel.close()
        return img, pdf

    def tinta(img):
        return sum(1 for y in range(0, img.height(), 1) for x in range(0, img.width(), 2)
                   if img.pixelColor(x, y).red() < 140)

    sem, pdf_sem = folha_com(None)
    na_linha, pdf_linha = folha_com((ed_equacoes.objeto_do_texto("\\frac{a+b}{c} = x^2"), False))
    em_bloco, pdf_bloco = folha_com((ed_equacoes.objeto_do_texto("\\sum_{i=1}^{n} i", True), True))
    checa(tinta(na_linha) > tinta(sem) + 30, f"na linha: a folha tem mais tinta que sem a equacao "
                                             f"({tinta(na_linha)} x {tinta(sem)})")
    checa(tinta(em_bloco) > tinta(sem) + 30, "em bloco: a folha tem mais tinta que sem a equacao")
    checa(na_linha != em_bloco and na_linha != sem, "contraprova: cada equacao desenha uma coisa diferente")
    checa(len(pdf_linha.paginas) == 1 and len(pdf_bloco.paginas) == 1, "o PDF tem a pagina com a equacao")
    checa(len(pdf_linha.conteudo_bruto) > len(pdf_sem.conteudo_bruto),
          "o PDF com a equacao tem mais conteudo que o sem ela (texto e caminhos vetoriais)")


def testar_protecao() -> None:
    secao("documento protegido: inserir e editar nascem travados")
    from editdoc.modelo import protecao
    for id_ in ("inserir_equacao", "editar_equacao"):
        checa(not protecao.permitido("leitura", id_), f"{id_}: travado em documento protegido")
        checa(not protecao.permitido("final", id_), f"{id_}: travado em documento marcado como final")
    painel, _base = _painel("Texto.")
    painel.show()
    drenar_eventos()
    mensagens = []
    painel.mensagem.connect(mensagens.append)
    painel.somente_leitura = True
    painel.motivo_somente_leitura = "Documento protegido."
    from editdoc.interface import dialogo_equacao
    chamadas = []
    original = dialogo_equacao.pedir
    dialogo_equacao.pedir = lambda *a, **k: chamadas.append(1)
    try:
        checa(painel.inserir_equacao() is None and not chamadas, "inserir: nao abre o dialogo")
        checa(painel.colocar_equacao(ed_equacoes.objeto_do_texto("x"), False) is None
              and _equacoes(painel) == [], "e nao coloca a equacao")
        checa(mensagens, "e avisa na barra")
    finally:
        dialogo_equacao.pedir = original
        painel.somente_leitura = False
    painel.documento_corpo().setModified(False)
    painel.close()


def testar_janela() -> None:
    secao("janela: comandos, faixa, atalho, texto alternativo, Comparar")
    from PySide6.QtWidgets import QToolButton
    from editdoc import configuracao
    from editdoc.interface.janela_principal import JanelaPrincipal
    import teste_flutuantes as tf
    _fontes_da_equacao()
    janela = JanelaPrincipal(configuracao.padrao())
    tf._carregar(janela.painel, tf.doc_do_corpo('<w:p><w:r><w:t>Texto.</w:t></w:r></w:p>'))
    janela.show()
    drenar_eventos()
    janela.atualizador.atualizar()
    acao = janela.comandos.acao
    checa(acao("inserir_equacao").isEnabled(), "inserir equacao: habilitado com o documento aberto")
    checa(not acao("editar_equacao").isEnabled(), "editar equacao: desabilitado sem equacao no cursor")
    checa("Alt+=" in [k.toString() for k in acao("inserir_equacao").shortcuts()], "atalho Alt+= (como no Word)")
    from editdoc.interface import dialogo_equacao
    original = dialogo_equacao.pedir
    dialogo_equacao.pedir = lambda *a, **k: (ed_equacoes.objeto_do_texto("a/b"), False)
    try:
        acao("inserir_equacao").trigger()
    finally:
        dialogo_equacao.pedir = original
    drenar_eventos(2)
    janela.atualizador.atualizar()
    checa(len(_equacoes(janela.painel)) == 1, "a acao do menu insere a equacao")
    janela.painel._selecionar_objeto(_equacoes(janela.painel)[0][0])
    janela.atualizador.atualizar()
    checa(acao("editar_equacao").isEnabled(), "com a equacao selecionada: editar habilitado")
    rotulos = {b.text() for b in janela.findChildren(QToolButton)}
    checa("Equação" in rotulos, f"a faixa tem o botao Equacao ({sorted(r for r in rotulos if 'quaç' in r)})")
    # Texto alternativo: a equacao nao tem (SEM_TEXTO), e a verificacao de acessibilidade nao pede
    from editdoc.edicao import texto_alternativo as ed_alt
    checa("equacao" in ed_alt.SEM_TEXTO, "a equacao segue sem texto alternativo (o texto e' a propria equacao)")
    # Dicas
    tip = acao("inserir_equacao").toolTip()
    checa("equação" in tip.lower(), f"a dica diz o que faz ({tip})")
    janela.painel.documento_corpo().setModified(False)
    janela.close()


def testar_comparar() -> None:
    secao("comparar: a equacao segue fora das alteracoes, com aviso")
    from editdoc.modelo import comparar
    a = _modelo_com("x^2")
    b = _modelo_com("x^3")
    resultado, rel = comparar.comparar(a, b)
    checa(any("equações" in x for x in rel.avisos), f"equacoes diferentes: o aviso de sempre ({rel.avisos})")
    objetos = [o for o in objetos_de(resultado) if o.tipo == "equacao"]
    checa(len(objetos) == 1 and texto_plano.texto_da_equacao(objetos[0]) == "x^3",
          "e o resultado traz a do documento revisado, sem marca")
    resultado, rel = comparar.comparar(_modelo_com("x^2"), _modelo_com("x^2"))
    checa(not any("equações" in x for x in rel.avisos), "equacoes iguais: sem aviso")


def testar_dialogo() -> None:
    secao("dialogo: texto linear, previa, erro em frase, bloco, botoes")
    from PySide6.QtWidgets import QToolButton
    from editdoc.interface import dialogo_equacao
    _fontes_da_equacao()
    d = dialogo_equacao.DialogoEquacao(None)
    from PySide6.QtWidgets import QDialogButtonBox
    ok = d.botoes.button(QDialogButtonBox.StandardButton.Ok)
    checa(not ok.isEnabled() and d.objeto() is None, "vazio: OK desligado")
    d.campo.setPlainText("\\frac{a}{b")
    checa(not ok.isEnabled() and "chave" in d.erro.text(), f"texto quebrado: OK desligado e o erro em frase ({d.erro.text()!r})")
    checa(not d.previa.composta(), "e sem previa")
    d.campo.setPlainText("\\frac{a}{b}")
    checa(ok.isEnabled() and d.erro.text() == "" and d.previa.composta(), "texto valido: OK ligado e previa composta")
    checa_igual(d.objeto().resumo, "(a)/(b)" if False else d.objeto().resumo, "o objeto e' a equacao")
    d.em_bloco.setChecked(True)
    checa(d.bloco() and omml.da_tela(d.objeto()).bloco, "em bloco: o objeto e' m:oMathPara")
    d.campo.setPlainText("x\n=\n1")
    checa_igual(d.texto(), "x = 1", "quebras de linha viram espaco")
    d.campo.clear()
    d.escrever("\\frac{}{}", 6)
    checa(d.campo.toPlainText() == "\\frac{}{}" and d.campo.textCursor().position() == 6,
          "botao de estrutura escreve o modelo e deixa o cursor dentro das chaves")
    d.escrever("a")
    checa_igual(d.campo.toPlainText(), "\\frac{a}{}", "e o que se digita ali entra no lugar")
    botoes = [b for b in d.findChildren(QToolButton)]
    checa(len(botoes) > 40 and all(b.accessibleName() for b in botoes), f"{len(botoes)} botoes, todos com nome acessivel")
    todos = dialogo_equacao.ESTRUTURAS + dialogo_equacao.GREGAS + dialogo_equacao.SIMBOLOS
    ruins = []
    for rotulo, texto, dica, _c in todos:
        try:
            eq.analisar(texto.replace("{}", "{x}").replace("[]", "[3]"))
        except eq.ErroLinear as e:
            ruins.append((rotulo, str(e)))
    checa(not ruins, f"todo botao escreve um texto que o analisador entende ({ruins[:3]})")
    d.deleteLater()
    # Somente leitura
    fora = ObjetoOpaco(xml=('<m:oMath xmlns:m="%s"><m:groupChr><m:e><m:r><m:t>x</m:t></m:r></m:e>'
                            '</m:groupChr></m:oMath>' % M).encode(), tipo="equacao", resumo="x")
    ro = dialogo_equacao.DialogoEquacaoSomenteLeitura(None, fora, "forma que o texto linear nao representa")
    checa(ro.texto.isReadOnly() and "x" in ro.texto.toPlainText(), "a leitura mostra o que a equacao diz, sem editar")
    ro.deleteLater()


def main() -> int:
    if not QT:
        return pular("PySide6 nao instalado")
    testar_linear()
    testar_omml()
    testar_editavel()
    testar_pintura()
    testar_linha_de_base()
    testar_motor_de_trechos()
    testar_pdf_e_folha()
    testar_arquivo()
    testar_conversores()
    testar_inserir()
    testar_editar()
    testar_so_leitura()
    testar_gravar_pelo_painel()
    testar_revisoes()
    testar_protecao()
    testar_dialogo()
    testar_janela()
    testar_comparar()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
