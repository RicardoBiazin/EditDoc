"""Pincel de formatacao e Colar especial (0.1.43).

- sem Qt (`edicao/colar.py`): o HTML de fora e' dado hostil. So' passa o que o EditDoc entende
  (enfase, titulos, listas, tabelas, links http/https/mailto/tel); script, estilo, imagem, quadro,
  evento, javascript: e CSS nunca passam; pagina funda ou grande demais vira texto puro;
- colar: manter, mesclar e so' texto, na formatacao do ponto de colagem, em UM passo de desfazer;
  HTML de navegador vira texto com negrito, italico, link, lista e tabela, sem lixo; o Ctrl+V
  obedece a preferencia; Ctrl+Shift+V e Ctrl+Alt+V com teclas reais; botao Colar com menu;
- pincel: copiar do cursor ou da selecao, aplicar na selecao ou na palavra clicada, substituir (nao
  somar) a formatacao, levar os extras preservados, um passo de desfazer, duplo clique ate' o Esc,
  cursor de pincel, botao da faixa.

Cada verificacao nova tem a contraprova: o que NAO deve acontecer, e o caso em que o mesmo
codigo, sem a protecao, aconteceria.
"""

from __future__ import annotations

import contextlib

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import QMimeData, QPoint, Qt  # noqa: E402
from PySide6.QtGui import QTextCursor, QTextDocumentFragment  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication, QToolButton  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import colar, pincel  # noqa: E402
from editdoc.edicao import tabelas as ed_tabelas  # noqa: E402
from editdoc.formato_docx.leitor import ler as ler_docx  # noqa: E402
from editdoc.interface import dialogo_opcoes, dialogos_modais  # noqa: E402
from editdoc.interface.cursor_pincel import cursor_pincel  # noqa: E402
from editdoc.interface.faixa import BotaoPincel  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.interface.painel_documento import MIME_ORIGEM, PainelDocumento  # noqa: E402
from editdoc.modelo.documento import CARACTERE_OBJETO, Documento, Paragrafo, Run  # noqa: E402
from editdoc.ponte_qt import de_qt, para_qt  # noqa: E402

CTRL = Qt.KeyboardModifier.ControlModifier
SHIFT = Qt.KeyboardModifier.ShiftModifier
ALT = Qt.KeyboardModifier.AltModifier
FIM = QTextCursor.MoveOperation.End
INICIO = QTextCursor.MoveOperation.Start
Selecionar = QTextCursor.MoveMode.KeepAnchor

PPR = ('<w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="C00000"/></w:pBdr>'
       '<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>'
       '<w:tabs><w:tab w:val="left" w:pos="2880"/></w:tabs></w:pPr>')
RPR = '<w:rPr><w:caps/><w:highlight w:val="yellow"/><w:spacing w:val="20"/></w:rPr>'

HTML_DE_NAVEGADOR = """<html><head><title>Pagina</title>
<style>p { color: red } body { background: url(http://rede.invalid/fundo.png) }</style>
<script>var x = "SCRIPTRODOU";</script></head>
<body onload="alert(1)"><!--StartFragment-->
<div class="a" style="color:red;font-family:Comic Sans MS;font-size:40px">
<h2 id="t" onclick="alert(2)">Titulo da pagina</h2>
<p>Um <b>negrito</b> e <em>italico</em> e <u>sublinhado</u> e <s>tachado</s>,
<a href="https://exemplo.invalid/a?b=1&amp;c=2" onclick="alert(3)" target="_blank">link bom</a>,
<a href="javascript:alert(4)">link de script</a>,
<a href="file:///C:/segredo.txt">link de arquivo</a>,
<a href="data:text/html,x">link de dados</a>,
<a href="pagina-relativa.html">link relativo</a>.</p>
<img src="http://rede.invalid/imagem.png" alt="IMAGEMDEFORA">
<img src="file:///C:/segredo.png">
<iframe src="http://rede.invalid/quadro"></iframe>
<object data="http://rede.invalid/o.swf"></object><embed src="http://rede.invalid/e.swf">
<link rel="stylesheet" href="http://rede.invalid/estilo.css">
<svg><text>SVGTEXTO</text></svg>
<form action="http://rede.invalid/enviar"><input value="CAMPO"><button>BOTAO</button></form>
<ul><li>um</li><li>dois<ol start="3"><li>tres</li></ol></li></ul>
<table><tr><th colspan="2">Cabeca</th></tr><tr><td>a</td><td>b</td></tr></table>
<b style="font-weight:normal" id="docs-internal-guid-1"><span style="font-weight:700">gdocs</span> normal</b>
</div><!--EndFragment--></body></html>"""


# -- ajudantes --------------------------------------------------------------------------------

def _painel(modelo: Documento | None = None) -> PainelDocumento:
    painel = PainelDocumento("Calibri", 11)
    if modelo is not None:
        para_qt.preencher(painel.documento_corpo(), modelo)
    painel.resize(900, 700)
    painel.show()
    drenar_eventos()
    painel.document().clearUndoRedoStacks()
    painel.viewport().grab()
    return painel


def _janela(modelo: Documento | None = None):
    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1400, 800)
    janela.show()
    if modelo is not None:
        janela.carregar(modelo, [], None)
    janela.painel.setFocus()
    drenar_eventos()
    janela.painel.viewport().grab()
    return janela


def _modelo(painel) -> Documento:
    return de_qt.extrair(painel.documento_corpo())


def _selecionar(painel, ini: int, fim: int) -> None:
    c = QTextCursor(painel.document())
    c.setPosition(ini)
    c.setPosition(fim, Selecionar)
    painel.setTextCursor(c)


def _posicao(painel, texto: str, ocorrencia: int = 0) -> int:
    corpo = painel.documento_corpo().toPlainText()
    pos = -1
    for _ in range(ocorrencia + 1):
        pos = corpo.index(texto, pos + 1)
    return pos


def _fora_da_selecao(painel) -> None:
    c = painel.textCursor()
    c.clearSelection()
    painel.setTextCursor(c)


def _borda(painel, pos: int, deslocamento: int = 0) -> QPoint:
    """O ponto da tela na borda esquerda do caractere `pos` (o do meio da linha)."""
    r = painel.layout_pag.retangulo_cursor(pos)
    x, y = painel._mapa().doc_para_tela(r.x(), r.y() + r.height() / 2, painel._paginas())
    return QPoint(round(x) + deslocamento, round(y))


def _arrastar(painel, ini: int, fim: int) -> None:
    """Seleciona [ini, fim) com o mouse (apertar, mover, soltar)."""
    vp = painel.viewport()
    a, b = _borda(painel, ini, 1), _borda(painel, fim, -1)
    QTest.mousePress(vp, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, a)
    QTest.mouseMove(vp, b)
    QTest.mouseRelease(vp, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, b)
    drenar_eventos()


def _clicar_na_palavra(painel, palavra: str, ocorrencia: int = 0) -> None:
    pos = _posicao(painel, palavra, ocorrencia) + len(palavra) // 2
    r = painel.layout_pag.retangulo_cursor(pos)
    r2 = painel.layout_pag.retangulo_cursor(pos + 1)
    x, y = painel._mapa().doc_para_tela((r.x() + r2.x()) / 2, r.y() + r.height() / 2,
                                        painel._paginas())
    QTest.mouseClick(painel.viewport(), Qt.MouseButton.LeftButton,
                     Qt.KeyboardModifier.NoModifier, QPoint(round(x), round(y)))
    drenar_eventos()


def _html_na_area(html: str, texto: str | None = None, origem: bool = False) -> None:
    md = QMimeData()
    md.setHtml(html)
    if texto is not None:
        md.setText(texto)
    if origem:
        md.setData(MIME_ORIGEM, b"1")
    QApplication.clipboard().setMimeData(md)


def _texto_na_area(texto: str) -> None:
    md = QMimeData()
    md.setText(texto)
    QApplication.clipboard().setMimeData(md)


def _runs(painel) -> list:
    return [r for p in _modelo(painel).paragrafos if isinstance(p, Paragrafo) for r in p.runs]


def _run_de(painel, texto: str):
    for r in _runs(painel):
        if texto in r.texto:
            return r
    return None


def _paragrafos(painel) -> list[Paragrafo]:
    return [p for p in _modelo(painel).paragrafos if isinstance(p, Paragrafo)]


@contextlib.contextmanager
def _dialogos(**trocas):
    originais = {n: getattr(dialogos_modais, n) for n in trocas}
    for nome, funcao in trocas.items():
        setattr(dialogos_modais, nome, funcao)
    try:
        yield
    finally:
        for nome, funcao in originais.items():
            setattr(dialogos_modais, nome, funcao)


# -- sem Qt: o HTML de fora -------------------------------------------------------------------

def testar_html_de_fora() -> None:
    secao("limpar_html: so' passa o que o EditDoc entende")
    limpo = colar.limpar_html(HTML_DE_NAVEGADOR)
    checa(limpo is not None, "a pagina de navegador e' aceita")
    for ficou in ("<b>negrito</b>", "<i>italico</i>", "<u>sublinhado</u>", "<s>tachado</s>",
                  '<a href="https://exemplo.invalid/a?b=1&amp;c=2">link bom</a>', "<h2>Titulo da pagina</h2>",
                  "<li>um</li>", '<ol start="3">', '<th colspan="2">Cabeca</th>', "<b>gdocs</b> normal"):
        checa(ficou in limpo, f"passa: {ficou}")
    for sumiu in ("SCRIPTRODOU", "SVGTEXTO", "CAMPO", "BOTAO", "IMAGEMDEFORA", "rede.invalid",
                  "<img", "<script", "<style", "<iframe", "<object", "<embed", "<link", "<svg",
                  "<form", "<input", "onclick", "onload", "style=", "class=", "id=", "color",
                  "Comic", "javascript", "segredo", "file:", "data:", "pagina-relativa", "target"):
        checa(sumiu not in limpo, f"nao passa: {sumiu}")
    checa("link de script" in limpo and "link de arquivo" in limpo and "link relativo" in limpo,
          "o texto dos links recusados fica (so' o link some)")
    checa("<b>normal</b>" not in limpo and "</b> normal" in limpo,
          "o <b style=font-weight:normal> do Google Docs nao negrita o que esta' fora do span")

    secao("limpar_html: o Qt nunca recebe imagem nem recurso de rede")
    frag = QTextDocumentFragment.fromHtml(limpo)
    doc = frag.toHtml()
    checa("<img" not in doc and "rede.invalid" not in doc and "file:" not in doc,
          "o fragmento que o Qt monta nao tem imagem nem endereco de rede")
    cru = QTextDocumentFragment.fromHtml(
        '<p>a</p><img src="file:///C:/segredo.png"><p onclick="x">b</p>').toHtml()
    checa("<img" in cru, "contraprova: o HTML cru dado ao Qt deixaria a imagem entrar")

    secao("limpar_html: limites e hostilidade")
    checa(colar.limpar_html("<div>" * (colar.MAXIMO_DE_PROFUNDIDADE + 5)) is None,
          "aninhamento fundo demais: None (texto puro)")
    checa(colar.limpar_html("<div>" * (colar.MAXIMO_DE_PROFUNDIDADE - 5) + "x") is not None,
          "contraprova: aninhamento razoavel passa")
    checa(colar.limpar_html("<b>x</b>" * (colar.MAXIMO_DE_TAGS + 10)) is None,
          "tags demais: None")
    checa(colar.limpar_html("a" * (colar.MAXIMO_DE_CARACTERES + 1)) is None, "pagina grande demais: None")
    ruim = colar.limpar_html('<p>a</b></i></div></p></p><b><i>x</b></i><table><td>y</table>')
    checa(ruim is not None and ruim.count("<") == ruim.count(">"), "tags mal fechadas nao quebram")
    com_nulo = colar.limpar_html("<p>a\x00b\x1fc\u2028d\ufffce</p>")
    checa("\x00" not in com_nulo and "\x1f" not in com_nulo and "\u2028" not in com_nulo
          and "\ufffc" not in com_nulo, "controles, separador de linha e o caractere de objeto saem")
    escapado = colar.limpar_html("<p>&lt;script&gt;alert(1)&lt;/script&gt; &amp; <</p>")
    checa("<script" not in escapado and "&lt;script&gt;" in escapado, "o texto que parece tag segue texto")
    span = colar.limpar_html('<p>x<span colspan="999999999" rowspan="-1">y</span><td colspan="99999">z</td></p>')
    checa('colspan="99999"' not in span and "rowspan" not in span, "colspan e rowspan absurdos saem")
    checa(colar.limpar_html("") == "<html><body></body></html>", "pagina vazia")

    secao("href_seguro")
    for url, esperado in (("https://a.invalid/x", "https://a.invalid/x"), ("HTTP://A.invalid", "HTTP://A.invalid"),
                          ("mailto:a@b.invalid", "mailto:a@b.invalid"), ("tel:+5548999999999", "tel:+5548999999999"),
                          ("java\tscript:alert(1)", None), ("  javascript:alert(1)", None),
                          ("vbscript:x", None), ("data:text/html,x", None), ("file:///x", None),
                          ("//rede.invalid/x", None), ("relativo.html", None), ("#ancora", None),
                          ("", None), (None, None), ("https://a.invalid/" + "x" * 3000, None)):
        checa_igual(colar.href_seguro(url), esperado, f"href_seguro({str(url)[:40]!r})")

    secao("texto_da_area")
    md = QMimeData()
    md.setHtml("<p>so' html <b>forte</b></p><script>RUIM</script>")
    checa_igual(colar.texto_da_area(md).strip(), "so' html forte", "sem texto, o do HTML limpo")
    md.setText("texto puro")
    checa_igual(colar.texto_da_area(md), "texto puro", "com texto, o texto")
    checa_igual(colar.texto_da_area(QMimeData()), "", "area vazia")


# -- colar ------------------------------------------------------------------------------------

def _painel_com_destino() -> PainelDocumento:
    """"alvo" em Arial 14 pt vermelho, negrito desligado, o cursor no fim."""
    painel = _painel(Documento(paragrafos=[Paragrafo(runs=[
        Run("alvo", fonte="Arial", tamanho_meio_pt=28, cor_hex="FF0000")])]))
    painel.moveCursor(FIM)
    return painel


def testar_colar_html_de_navegador() -> None:
    secao("colar HTML de navegador: negrito, italico, link, lista e tabela, sem lixo")
    painel = _painel()
    _html_na_area(HTML_DE_NAVEGADOR, "texto puro que o navegador manda junto")
    painel.paste()
    texto = painel.documento_corpo().toPlainText()
    for sumiu in ("SCRIPTRODOU", "SVGTEXTO", "CAMPO", "BOTAO", "IMAGEMDEFORA", "alert",
                  "rede.invalid", "segredo", CARACTERE_OBJETO):
        checa(sumiu not in texto, f"o texto colado nao tem: {sumiu!r}")
    checa("Titulo da pagina" in texto and "link bom" in texto and "tres" in texto, "o texto fica")
    forte = _run_de(painel, "negrito")
    checa(forte is not None and forte.negrito is True, "negrito vira negrito")
    checa(_run_de(painel, "italico").italico is True, "italico vira italico")
    checa(_run_de(painel, "sublinhado").sublinhado is True, "sublinhado vira sublinhado")
    checa(_run_de(painel, "tachado").tachado is True, "tachado vira tachado")
    checa(_run_de(painel, "gdocs").negrito is True and not _run_de(painel, " normal").negrito,
          "o <b style=font-weight:normal> do Google Docs: so' o span interno fica em negrito")
    bom = _run_de(painel, "link bom")
    checa(bom is not None and bom.link is not None and bom.link.url == "https://exemplo.invalid/a?b=1&c=2",
          "o link http vira link")
    for rotulo in ("link de script", "link de arquivo", "link de dados", "link relativo"):
        checa(_run_de(painel, rotulo) is not None and _run_de(painel, rotulo).link is None,
              f"{rotulo}: o texto fica, o link nao")
    checa(not any(r.imagem for r in _runs(painel)), "nenhuma imagem entrou")
    checa(all(r.fonte is None and r.tamanho_meio_pt is None for r in _runs(painel))
          and all(r.cor_hex is None for r in _runs(painel) if r.link is None),
          "cor, fonte e tamanho de CSS nao entram (so' a cor de link do proprio Qt)")
    tabelas = ed_tabelas.tabelas_do_documento(painel.document())
    checa_igual(len(tabelas), 1, "a tabela simples entra")
    checa(tabelas and tabelas[0].format().hasProperty(para_qt.PROP_TABELA),
          "e vira tabela do EditDoc (largura e bordas)")
    rotulos = [p for p in _paragrafos(painel) if p.numeracao is not None or p.lista]
    checa(len(rotulos) >= 3, f"os itens de <ul> e <ol> viram lista do EditDoc ({len(rotulos)})")
    painel.undo()
    checa_igual(painel.documento_corpo().toPlainText(), "", "um Ctrl+Z desfaz o colar inteiro")
    painel.undo()
    QApplication.clipboard().clear()

    secao("colar HTML hostil gigante: cai no texto puro, sem travar")
    painel = _painel()
    _html_na_area("<div>" * 500 + "fundo" + "</div>" * 500, "texto de reserva")
    painel.paste()
    checa_igual(painel.documento_corpo().toPlainText(), "texto de reserva",
                "aninhamento absurdo: o texto puro da area de transferencia")
    QApplication.clipboard().clear()

    secao("HTML copiado no proprio EditDoc continua igual (de confianca)")
    painel = _painel(Documento(paragrafos=[Paragrafo(runs=[
        Run("grande", negrito=True, fonte="Arial", tamanho_meio_pt=40, cor_hex="00AA00")])]))
    _selecionar(painel, 0, 6)
    painel.copy()
    painel.moveCursor(FIM)
    painel.paste()
    colado = _runs(painel)[-1]
    checa(colado.fonte == "Arial" and colado.tamanho_meio_pt == 40 and colado.cor_hex == "00AA00"
          and colado.negrito, "copiar e colar no EditDoc leva fonte, tamanho, cor e negrito")
    md = QApplication.clipboard().mimeData()
    checa(md.hasFormat(MIME_ORIGEM), "a copia leva a marca de origem")
    # Contraprova: o mesmo HTML, sem a marca, e' de fora e perde fonte, tamanho e cor.
    _html_na_area(md.html(), None, origem=False)
    painel.moveCursor(FIM)
    painel.paste()
    colado = _runs(painel)[-1]
    checa(colado.fonte is None and colado.cor_hex is None and colado.tamanho_meio_pt is None,
          "contraprova: o mesmo HTML sem a marca passa pela limpeza (sem fonte, tamanho e cor)")
    QApplication.clipboard().clear()


def testar_modos_de_colar() -> None:
    secao("colar: manter, mesclar e so' texto")
    html = '<p>Texto <b>forte</b> <i>tom</i> <a href="https://exemplo.invalid/x">link</a></p>'

    painel = _painel_com_destino()
    _html_na_area(html)
    painel.colar_como("manter")
    forte = _run_de(painel, "forte")
    checa(forte.negrito is True and forte.fonte is None and forte.cor_hex is None,
          "manter: o colado fica como veio (sem a fonte e a cor do destino)")
    checa(_run_de(painel, "link").link is not None, "manter: o link fica")

    painel = _painel_com_destino()
    _html_na_area(html)
    painel.colar_como("mesclar")
    for trecho in ("Texto", "forte", "tom", "link"):
        r = _run_de(painel, trecho)
        checa(r.fonte == "Arial" and r.tamanho_meio_pt == 28
              and (r.cor_hex == "FF0000" or trecho == "link"),
              f"mesclar: '{trecho}' usa a fonte, o tamanho e a cor do destino (o link guarda a cor de link)")
    checa(_run_de(painel, "forte").negrito is True and _run_de(painel, "tom").italico is True,
          "mesclar: negrito e italico ficam")
    checa(_run_de(painel, "link").link is not None, "mesclar: o link fica")
    checa(_run_de(painel, "Texto").negrito is not True, "mesclar: o que nao era negrito nao vira")

    painel = _painel_com_destino()
    _html_na_area(html, "Texto forte tom link")
    painel.colar_como("texto")
    colado = painel.documento_corpo().toPlainText()
    checa_igual(colado, "alvoTexto forte tom link", "so' texto: o texto puro entra")
    r = _run_de(painel, "forte")
    checa(r.fonte == "Arial" and r.tamanho_meio_pt == 28 and r.cor_hex == "FF0000"
          and not r.negrito and not r.italico and r.link is None,
          "so' texto: na formatacao do destino, sem negrito, italico nem link")
    painel.undo()
    checa_igual(painel.documento_corpo().toPlainText(), "alvo", "so' texto: um Ctrl+Z")

    secao("so' texto: o texto vem do HTML quando a area nao tem texto, e nunca traz lixo")
    painel = _painel_com_destino()
    _html_na_area("<p>so html</p><script>RUIM</script><style>.x{}</style>")
    painel.colar_como("texto")
    checa_igual(painel.documento_corpo().toPlainText(), "alvoso html", "texto vindo do HTML limpo")

    secao("so' texto: area so' com imagem ou vazia avisa e nao cola nada")
    painel = _painel_com_destino()
    avisos = []
    painel.mensagem.connect(avisos.append)
    QApplication.clipboard().clear()
    painel.colar_como("texto")
    checa_igual(painel.documento_corpo().toPlainText(), "alvo", "area vazia: nada entra")
    checa(avisos and "texto" in avisos[-1], f"e avisa ({avisos[-1:]})")

    secao("so' texto: lista, extras e nota do EditDoc nao voltam")
    painel = _painel(ler_docx(fx.docx_com_xml(
        f'<w:p>{PPR}<w:r>{RPR}<w:t>abc</w:t></w:r></w:p><w:p><w:r><w:t>fim</w:t></w:r></w:p>'))[0])
    _selecionar(painel, 0, 3)
    painel.copy()
    c = painel.textCursor()
    c.setPosition(painel.documento_corpo().characterCount() - 1)
    painel.setTextCursor(c)
    painel.colar_como("texto")
    ultimo = _paragrafos(painel)[-1]
    checa(ultimo.runs[-1].extras is None, "so' texto: o realce e o espacamento (extras) nao voltam")
    painel.undo()
    painel.moveCursor(FIM)
    painel.colar_como("manter")
    checa(_paragrafos(painel)[-1].runs[-1].extras is not None,
          "contraprova: em manter os extras voltam")
    painel.undo()
    painel.moveCursor(FIM)
    painel.colar_como("mesclar")
    checa(_paragrafos(painel)[-1].runs[-1].extras is None,
          "mesclar: os extras do texto (realce, maiusculas) tambem nao voltam")
    QApplication.clipboard().clear()

    secao("colar substitui a selecao, em um passo, em qualquer modo")
    for modo in colar.MODOS:
        painel = _painel_com_destino()
        _selecionar(painel, 0, 4)
        _html_na_area("<p>novo <b>forte</b></p>", "novo forte")
        painel.colar_como(modo)
        checa("alvo" not in painel.documento_corpo().toPlainText()
              and "novo forte" in painel.documento_corpo().toPlainText(), f"{modo}: a selecao sai")
        painel.undo()
        checa_igual(painel.documento_corpo().toPlainText(), "alvo", f"{modo}: um Ctrl+Z devolve tudo")
    QApplication.clipboard().clear()

    secao("modo desconhecido volta a manter")
    painel = _painel_com_destino()
    _html_na_area("<p>x <b>y</b></p>")
    painel.colar_como("inexistente")
    checa(_run_de(painel, "y").negrito is True, "modo invalido cola como manter")
    painel.definir_modo_colar("lixo")
    checa_igual(painel.modo_colar_padrao, "manter", "definir_modo_colar recusa o que nao e' modo")
    QApplication.clipboard().clear()


def testar_atalhos_e_menu_de_colar() -> None:
    secao("Ctrl+Shift+V, Ctrl+Alt+V e o botao Colar, com teclas e cliques reais")
    janela = _janela(Documento(paragrafos=[Paragrafo(runs=[
        Run("alvo", fonte="Arial", tamanho_meio_pt=28, cor_hex="FF0000")])]))
    painel = janela.painel
    painel.moveCursor(FIM)
    _html_na_area("<p>cola <b>forte</b></p>", "cola forte")
    QTest.keyClick(painel, Qt.Key.Key_V, CTRL | SHIFT)
    drenar_eventos()
    checa_igual(painel.documento_corpo().toPlainText(), "alvocola forte", "Ctrl+Shift+V cola o texto")
    checa(not _run_de(painel, "forte").negrito and _run_de(painel, "forte").fonte == "Arial",
          "e sem formatacao: usa a do destino")
    painel.undo()
    painel.moveCursor(FIM)
    QTest.keyClick(painel, Qt.Key.Key_V, CTRL)
    checa(_run_de(painel, "forte").negrito is True, "contraprova: Ctrl+V cola com a formatacao")
    painel.undo()

    perguntas = []

    def escolher(modo):
        def _pedir(_pai, atual):
            perguntas.append(atual)
            return modo
        return _pedir

    painel.moveCursor(FIM)
    with _dialogos(pedir_modo_colar=escolher("mesclar")):
        QTest.keyClick(painel, Qt.Key.Key_V, CTRL | ALT)
        drenar_eventos()
    checa_igual(perguntas, ["manter"], "Ctrl+Alt+V abre o Colar especial (e mostra o modo atual)")
    checa(_run_de(painel, "forte").negrito is True and _run_de(painel, "forte").cor_hex == "FF0000",
          "e cola no modo escolhido (mesclar)")
    painel.undo()
    painel.moveCursor(FIM)
    with _dialogos(pedir_modo_colar=lambda _p, _a: None):
        QTest.keyClick(painel, Qt.Key.Key_V, CTRL | ALT)
    checa_igual(painel.documento_corpo().toPlainText(), "alvo", "cancelar o Colar especial nao cola")
    QApplication.clipboard().clear()

    secao("botao Colar da faixa: o clique cola, a seta abre o menu")
    botoes = [b for b in janela.faixa.findChildren(QToolButton)
              if b.text() == "Colar" and b.menu() is not None]
    checa_igual(len(botoes), 1, "ha' um botao Colar com menu")
    botao = botoes[0]
    nomes = [a.text() for a in botao.menu().actions() if not a.isSeparator()]
    checa_igual(nomes, ["Manter a formatação de origem", "Mesclar a formatação",
                        "Manter somente o texto", "Colar especial..."], "o menu do Colar")
    checa(botao.popupMode() == QToolButton.ToolButtonPopupMode.MenuButtonPopup,
          "o botao e' dividido: o clique cola, a seta abre o menu")
    _html_na_area("<p>menu <b>forte</b></p>", "menu forte")
    painel.moveCursor(FIM)
    botao.menu().actions()[2].trigger()
    checa(not _run_de(painel, "forte").negrito, "o item 'Manter somente o texto' cola so' o texto")
    painel.undo()
    botao.menu().actions()[0].trigger()
    checa(_run_de(painel, "forte").negrito is True, "o item 'Manter a formatacao de origem' cola como veio")
    painel.undo()
    botao.click()
    checa(_run_de(painel, "forte") is not None, "o clique no botao cola")
    QApplication.clipboard().clear()

    secao("menu de contexto: Colar somente o texto")
    capturado = []
    original = PainelDocumento.exibir_menu
    PainelDocumento.exibir_menu = staticmethod(lambda menu, ponto: capturado.append(menu))
    try:
        from PySide6.QtGui import QContextMenuEvent
        painel.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Reason.Keyboard, QPoint(10, 10)))
    finally:
        PainelDocumento.exibir_menu = original
    itens = [a.text() for a in capturado[0].actions()] if capturado else []
    checa("Colar" in itens and "Colar somente o texto" in itens, f"o menu de contexto tem os dois ({itens})")
    painel.documento_corpo().setModified(False)
    janela.close()


def testar_preferencia_do_colar() -> None:
    secao("Arquivo > Opcoes: como o Ctrl+V cola")
    checa_igual(configuracao.padrao()["colar_padrao"], "manter", "o padrao e' manter")
    checa_igual(configuracao.MODOS_DE_COLAR, colar.MODOS, "os modos das Opcoes sao os do colar")
    for valor in ("manter", "mesclar", "texto"):
        checa_igual(configuracao.validar({"colar_padrao": valor})["colar_padrao"], valor,
                    f"{valor} vale")
    for ruim in ("", "outro", None, 3, ["texto"], True):
        checa_igual(configuracao.validar({"colar_padrao": ruim})["colar_padrao"], "manter",
                    f"valor invalido {ruim!r} volta ao padrao")

    dialogo = dialogo_opcoes.DialogoOpcoes({**configuracao.padrao(), "colar_padrao": "mesclar"})
    checa_igual(dialogo.colar.currentData(), "mesclar", "o dialogo mostra o gravado")
    checa_igual(dialogo.valores()["colar_padrao"], "mesclar", "e devolve o que mostra")
    dialogo.colar.setCurrentIndex(dialogo.colar.findData("texto"))
    checa_igual(dialogo.valores()["colar_padrao"], "texto", "devolve a escolha")
    checa(dialogo.colar.accessibleName() != "", "o combo tem nome para o leitor de tela")
    gravado = configuracao.validar({**configuracao.padrao(), **dialogo.valores()})
    checa_igual(gravado["colar_padrao"], "texto", "a escolha sobrevive a validacao")

    janela = _janela(Documento(paragrafos=[Paragrafo(runs=[Run("alvo", fonte="Arial")])]))
    painel = janela.painel
    checa_igual(painel.modo_colar_padrao, "manter", "a janela comeca em manter")
    _html_na_area("<p>x <b>forte</b></p>", "x forte")
    janela.aplicar_preferencias({**configuracao.padrao(), "colar_padrao": "texto"})
    checa_igual(painel.modo_colar_padrao, "texto", "aplicar_preferencias leva o modo ao painel")
    painel.moveCursor(FIM)
    QTest.keyClick(painel, Qt.Key.Key_V, CTRL)
    checa(not _run_de(painel, "forte").negrito, "com 'so' texto' nas Opcoes, o Ctrl+V cola so' o texto")
    painel.undo()
    checa(janela.comandos.acao("colar").isEnabled(), "o comando Colar segue habilitado")
    janela.aplicar_preferencias({**configuracao.padrao(), "colar_padrao": "lixo"})
    checa_igual(painel.modo_colar_padrao, "manter", "valor invalido volta a manter")
    painel.moveCursor(FIM)
    QTest.keyClick(painel, Qt.Key.Key_V, CTRL)
    checa(_run_de(painel, "forte").negrito is True, "e o Ctrl+V volta a manter a formatacao")
    painel.undo()

    # Pelo dialogo de verdade: Arquivo > Opcoes grava e aplica.
    novas = {**configuracao.padrao(), "colar_padrao": "mesclar", "limpar_recentes": False}
    with _dialogos(pedir_opcoes=lambda _p, _v, *_a, **_k: dict(novas)):
        checa(janela.opcoes(), "Arquivo > Opcoes grava")
    checa_igual(painel.modo_colar_padrao, "mesclar", "e o painel passa a usar o modo gravado")
    checa_igual(configuracao.carregar()["colar_padrao"], "mesclar", "o arquivo de preferencias guarda")
    configuracao.gravar_preferencias({"colar_padrao": "manter"})
    QApplication.clipboard().clear()
    painel.documento_corpo().setModified(False)
    janela.close()


# -- pincel -----------------------------------------------------------------------------------

def _documento_do_pincel() -> Documento:
    return Documento(paragrafos=[
        Paragrafo(runs=[Run("Origem", negrito=True, italico=True, fonte="Arial",
                            tamanho_meio_pt=28, cor_hex="FF0000")],
                  alinhamento="centro", recuo_esquerdo_tw=720, espaco_antes_tw=240),
        Paragrafo(runs=[Run("destino um")]),
        Paragrafo(runs=[Run("destino dois", sublinhado=True, tachado=True, cor_hex="0000FF")]),
        Paragrafo(runs=[Run("simples")]),
    ])


def _painel_do_pincel() -> PainelDocumento:
    return _painel(_documento_do_pincel())


def testar_pincel_capturar() -> None:
    secao("pincel: a amostra do cursor e da selecao")
    painel = _painel_do_pincel()
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    a = pincel.capturar(painel)
    checa(a.com_paragrafo, "cursor sem selecao: caractere e paragrafo")
    checa_igual(a.caractere.fontFamilies(), ["Arial"], "a fonte")
    checa_igual(a.caractere.fontPointSize(), 14.0, "o tamanho")
    checa(a.caractere.fontWeight() >= 600 and a.caractere.fontItalic(), "negrito e italico")
    checa_igual(a.caractere.foreground().color().name().upper(), "#FF0000", "a cor")

    _selecionar(painel, 1, 4)
    a = pincel.capturar(painel)
    checa(not a.com_paragrafo, "selecao so' de um pedaco da palavra: so' o caractere")
    checa(a.caractere.fontWeight() >= 600, "e o caractere e' o do primeiro selecionado")

    _selecionar(painel, 0, 6)
    checa(pincel.capturar(painel).com_paragrafo, "selecao do texto inteiro do paragrafo: com paragrafo")
    _selecionar(painel, 3, 12)
    checa(pincel.capturar(painel).com_paragrafo, "selecao de mais de um paragrafo: com paragrafo")

    secao("pincel: a amostra so' leva formatacao")
    _selecionar(painel, 0, 6)
    a = pincel.capturar(painel)
    nomes = {int(p) for p in a.caractere.properties().keys()}
    checa(nomes <= {int(p) for p in pincel.PROPS_DO_CARACTERE},
          "o formato de caractere da amostra so' tem propriedades de formatacao")
    checa(not a.caractere.isAnchor() and not a.caractere.isImageFormat(),
          "sem link nem imagem na amostra")
    painel.close()


def testar_pincel_aplicar() -> None:
    secao("pincel: aplicar na selecao arrastando o mouse")
    painel = _painel_do_pincel()
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    antes = _modelo(painel)
    painel.iniciar_pincel()
    checa(painel.pincel_ligado() and not painel.pincel_fixo(), "um clique: ligado para um uso")
    ini = _posicao(painel, "destino um")
    _arrastar(painel, ini, ini + len("destino"))
    r = _run_de(painel, "destino")
    checa(r.negrito is True and r.italico is True and r.fonte == "Arial"
          and r.tamanho_meio_pt == 28 and r.cor_hex == "FF0000",
          "a palavra recebe negrito, italico, fonte, tamanho e cor")
    checa(_run_de(painel, " um") is not None and not _run_de(painel, " um").negrito,
          "o resto do paragrafo nao muda")
    p1 = _paragrafos(painel)[1]
    checa(p1.alinhamento == "centro" and p1.recuo_esquerdo_tw == 720 and p1.espaco_antes_tw == 240,
          "amostra do cursor leva tambem o paragrafo (alinhamento, recuo, espaco)")
    checa(_paragrafos(painel)[3].alinhamento is None, "os outros paragrafos nao mudam")
    checa(not painel.pincel_ligado(), "um uso: o pincel desliga depois")
    painel.undo()
    checa_igual(_modelo(painel), antes, "UM Ctrl+Z desfaz tudo (caractere e paragrafo)")
    painel.redo()
    checa(_run_de(painel, "destino").negrito is True, "e Ctrl+Y refaz")
    painel.undo()

    secao("pincel: um clique numa palavra formata a palavra")
    painel.iniciar_pincel()
    _clicar_na_palavra(painel, "dois")
    checa_igual(_run_de(painel, "dois").negrito, True, "a palavra clicada recebe")
    checa(_run_de(painel, "destino") is not None and _run_de(painel, "destino").fonte != "Arial",
          "e so' ela")
    checa(not painel.pincel_ligado(), "desligou depois do uso")
    painel.undo()
    checa_igual(_modelo(painel), antes, "o clique tambem e' um passo so'")

    secao("pincel: substitui a formatacao do destino, nao soma")
    c = painel.textCursor()
    c.setPosition(_posicao(painel, "simples") + 2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "destino dois")
    _arrastar(painel, ini, ini + len("destino dois"))
    r = _run_de(painel, "destino dois")
    checa(not r.sublinhado and not r.tachado and r.cor_hex is None,
          "amostra simples: sublinhado, tachado e cor do destino saem")
    checa(r.negrito is not True, "e nada novo entra")
    painel.undo()
    r = _run_de(painel, "destino dois")
    checa(r.sublinhado is True and r.tachado is True and r.cor_hex == "0000FF",
          "contraprova: desfeito, o destino tinha tudo isso")

    secao("pincel: amostra so' de caractere nao mexe no paragrafo")
    _selecionar(painel, 1, 4)
    painel.iniciar_pincel()
    ini = _posicao(painel, "destino um")
    _arrastar(painel, ini, ini + 7)
    checa(_run_de(painel, "destino").negrito is True, "o caractere vai")
    p1 = _paragrafos(painel)[1]
    checa(p1.alinhamento is None and p1.recuo_esquerdo_tw is None and p1.espaco_antes_tw is None,
          "o paragrafo do destino fica como estava")
    painel.undo()

    secao("pincel: um destino que atravessa paragrafos, num passo")
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "destino um")
    fim = _posicao(painel, "simples") + len("simples")
    _arrastar(painel, ini, fim)
    ps = _paragrafos(painel)
    checa(all(p.alinhamento == "centro" for p in ps[1:]) and all(p.runs[0].negrito for p in ps[1:]),
          "tres paragrafos recebem caractere e paragrafo")
    painel.undo()
    checa_igual(_modelo(painel), antes, "e um Ctrl+Z devolve os tres")
    painel.close()


def testar_pincel_fixo_e_esc() -> None:
    secao("pincel: duplo clique deixa ligado ate' o Esc")
    painel = _painel_do_pincel()
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    estados = []
    painel.pincelAlterado.connect(estados.append)
    painel.iniciar_pincel(True)
    checa(painel.pincel_ligado() and painel.pincel_fixo(), "ligado e fixo")
    _clicar_na_palavra(painel, "destino", 0)
    checa(_run_de(painel, "destino").negrito is True, "primeiro uso")
    checa(painel.pincel_ligado(), "continua ligado")
    _clicar_na_palavra(painel, "simples")
    checa(_run_de(painel, "simples").negrito is True, "segundo uso")
    checa(painel.pincel_ligado(), "e ainda ligado")
    QTest.keyClick(painel, Qt.Key.Key_Escape)
    checa(not painel.pincel_ligado(), "Esc desliga")
    _clicar_na_palavra(painel, "dois")
    checa(not _run_de(painel, "destino dois").negrito, "depois do Esc, clicar nao formata")
    checa_igual(estados, [True, False], "o sinal avisou ligou e desligou, uma vez cada")

    secao("pincel: Esc desliga tambem o de um uso, e o clique no botao liga e desliga")
    painel.setTextCursor(painel.textCursor())
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.alternar_pincel()
    checa(painel.pincel_ligado(), "alternar liga")
    painel.alternar_pincel()
    checa(not painel.pincel_ligado(), "alternar de novo desliga")
    painel.alternar_pincel()
    QTest.keyClick(painel, Qt.Key.Key_Escape)
    checa(not painel.pincel_ligado(), "Esc desliga o de um uso")
    antes = _modelo(painel)
    _clicar_na_palavra(painel, "simples")
    checa_igual(_modelo(painel), antes, "e nada muda")

    secao("pincel: contraprova sem fixo, o segundo clique nao formata")
    painel.alternar_pincel()
    _clicar_na_palavra(painel, "destino", 0)
    antes = _modelo(painel)
    _clicar_na_palavra(painel, "simples")
    checa_igual(_modelo(painel), antes, "um uso so': o segundo clique nao muda nada")
    painel.close()


def testar_cursor_do_pincel() -> None:
    secao("pincel: cursor de pincel enquanto ligado")
    painel = _painel_do_pincel()
    vp = painel.viewport()
    checa(vp.cursor().shape() != Qt.CursorShape.BitmapCursor, "desligado: cursor normal")
    painel.iniciar_pincel()
    checa(vp.cursor().shape() == Qt.CursorShape.BitmapCursor, "ligado: cursor de pincel")
    QTest.mouseMove(vp, QPoint(50, 50))
    QTest.mouseMove(vp, QPoint(60, 55))
    checa(vp.cursor().shape() == Qt.CursorShape.BitmapCursor, "e ele fica ao mexer o mouse")
    cur = cursor_pincel()
    checa(not cur.pixmap().isNull() and cur.pixmap().width() == 32, "o cursor e' uma imagem de 32 px")
    checa(0 <= cur.hotSpot().x() < 32 and 0 <= cur.hotSpot().y() < 32, "com o ponto ativo dentro dela")
    # O pincel tem tinta: nao e' um quadro vazio (contraprova de que desenha de verdade).
    img = cur.pixmap().toImage()
    tinta = sum(1 for y in range(32) for x in range(32) if img.pixelColor(x, y).alpha() > 0)
    checa(40 < tinta < 600, f"o desenho do pincel tem tinta ({tinta} pontos)")
    painel.encerrar_pincel()
    checa(vp.cursor().shape() != Qt.CursorShape.BitmapCursor, "desligado: volta ao cursor normal")
    painel.close()


def testar_pincel_extras_preservados() -> None:
    secao("pincel: leva tambem a formatacao preservada (realce, maiusculas, bordas, tabulacoes)")
    painel = _painel(ler_docx(fx.docx_com_xml(
        f'<w:p>{PPR}<w:r>{RPR}<w:t>origem</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>destino</w:t></w:r></w:p>'))[0])
    antes = _modelo(painel)
    p0, p1 = _paragrafos(painel)[:2]
    checa(p0.runs[0].extras is not None and p0.extras is not None and p1.runs[0].extras is None
          and p1.extras is None, "ponto de partida: so' a origem tem extras (contraprova)")
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "destino")
    _arrastar(painel, ini, ini + 7)
    p1 = _paragrafos(painel)[1]
    checa(p1.runs[0].extras is not None and "highlight" in p1.runs[0].extras
          and "caps" in p1.runs[0].extras, "os extras do trecho (realce, maiusculas) vao")
    checa(p1.extras is not None and "pBdr" in p1.extras and "shd" in p1.extras
          and "tabs" in p1.extras, "os extras do paragrafo (borda, sombreamento, tabulacoes) vao")
    cf = painel.document().findBlockByNumber(1).begin().fragment().charFormat()
    checa(cf.background().color().name().lower() == "#ffff00", "e a tela mostra o realce")
    painel.undo()
    checa_igual(_modelo(painel), antes, "um Ctrl+Z tira tudo")

    secao("pincel: de volta, sem extras, tira os do destino")
    c.setPosition(_posicao(painel, "destino") + 2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "origem")
    _arrastar(painel, ini, ini + 6)
    p0 = _paragrafos(painel)[0]
    checa(p0.runs[0].extras is None and p0.extras is None,
          "amostra sem extras: o destino perde os dele (substitui, nao soma)")
    painel.close()


def testar_pincel_preserva_o_que_nao_e_formato() -> None:
    secao("pincel: texto, links, imagens e listas do destino ficam")
    from editdoc.modelo.documento import Link
    painel = _painel(Documento(paragrafos=[
        Paragrafo(runs=[Run("Origem", negrito=True, cor_hex="FF0000")], alinhamento="centro"),
        Paragrafo(runs=[Run("ver "), Run("site", link=Link(url="https://exemplo.invalid/")),
                        Run(" fim")]),
        Paragrafo(runs=[Run("item")], lista=None),
    ]))
    antes = painel.documento_corpo().toPlainText()
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "ver site fim")
    _arrastar(painel, ini, ini + len("ver site fim"))
    checa_igual(painel.documento_corpo().toPlainText(), antes, "o texto nao muda")
    site = _run_de(painel, "site")
    checa(site.link is not None and site.link.url == "https://exemplo.invalid/",
          "o link continua link")
    cf = [f for f in _fragmentos(painel) if "site" in f[0]][0][1]
    checa(cf.isAnchor() and cf.foreground().color().name().upper() != "#FF0000",
          "e a cor de link nao e' trocada pela da amostra")
    checa(_run_de(painel, "ver").negrito is True, "o texto em volta recebe a formatacao")
    painel.close()


def _fragmentos(painel) -> list[tuple[str, object]]:
    saida = []
    bloco = painel.documento_corpo().begin()
    while bloco.isValid():
        it = bloco.begin()
        while not it.atEnd():
            f = it.fragment()
            if f.isValid():
                saida.append((f.text(), f.charFormat()))
            it += 1
        bloco = bloco.next()
    return saida


def testar_pincel_em_lista_e_tabela() -> None:
    secao("pincel: item de lista mantem o recuo da lista; tabela e cabecalho funcionam")
    painel = _painel(ler_docx(fx.docx_com_xml(
        '<w:p><w:pPr><w:jc w:val="center"/><w:ind w:left="1440"/></w:pPr><w:r><w:t>origem</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>normal</w:t></w:r></w:p>'))[0])
    from editdoc.edicao import formatacao as fmt
    c = painel.textCursor()
    c.setPosition(_posicao(painel, "normal") + 1)
    painel.setTextCursor(c)
    fmt.alternar_lista(painel, __import__("PySide6.QtGui", fromlist=["QTextListFormat"]
                                         ).QTextListFormat.Style.ListDisc)
    bf = painel.document().findBlockByNumber(1).blockFormat()
    recuo_da_lista = (bf.leftMargin(), bf.textIndent())
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "normal")
    _arrastar(painel, ini, ini + 6)
    bf = painel.document().findBlockByNumber(1).blockFormat()
    checa_igual((bf.leftMargin(), bf.textIndent()), recuo_da_lista,
                "item de lista: o recuo (que e' da lista) nao e' trocado pelo da amostra")
    checa_igual(_paragrafos(painel)[1].alinhamento, "centro", "mas o alinhamento vai")
    checa(_paragrafos(painel)[1].numeracao is not None or _paragrafos(painel)[1].lista,
          "e o item continua na lista")
    painel.close()

    painel = _painel(Documento(paragrafos=[
        Paragrafo(runs=[Run("Origem", negrito=True, cor_hex="FF0000")]), fx.tabela_mesclada()]))
    tabelas = ed_tabelas.tabelas_do_documento(painel.document())
    checa_igual(len(tabelas), 1, "ponto de partida: uma tabela")
    celula = tabelas[0].cellAt(1, 1)
    ini = celula.firstCursorPosition().position()
    fim = celula.lastCursorPosition().position()
    checa(fim > ini, "a celula tem texto")
    antes = _modelo(painel)
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    _arrastar(painel, ini, fim)
    checa(_modelo(painel) != antes, "o pincel formata o texto de dentro da tabela")
    checa_igual(len(ed_tabelas.tabelas_do_documento(painel.document())), 1, "e a tabela continua")
    painel.undo()
    checa_igual(_modelo(painel), antes, "um Ctrl+Z desfaz")
    painel.close()


def testar_pincel_controle_de_alteracoes() -> None:
    secao("pincel: com o controle de alteracoes ligado vira alteracao de formato")
    from editdoc.edicao import revisoes as ed_revisoes
    painel = _painel_do_pincel()
    ed_revisoes.definir_controle(painel, True)
    checa(ed_revisoes.controle_ligado(painel), "controle de alteracoes ligado")
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    painel.iniciar_pincel()
    ini = _posicao(painel, "destino um")
    _arrastar(painel, ini, ini + 7)
    r = _run_de(painel, "destino")
    checa(r.negrito is True and r.mudanca_formato is not None,
          "a formatacao entra com a formatacao de antes guardada (w:rPrChange)")
    checa(_paragrafos(painel)[1].mudanca_formato is not None,
          "e o paragrafo guarda o de antes (w:pPrChange)")
    painel.undo()
    painel.close()


# -- faixa ------------------------------------------------------------------------------------

def testar_botao_do_pincel() -> None:
    secao("faixa: botao Pincel (um clique, duplo clique, Esc)")
    janela = _janela(_documento_do_pincel())
    painel = janela.painel
    botoes = [b for b in janela.faixa.findChildren(BotaoPincel) if b.text() == "Pincel"]
    checa_igual(len(botoes), 1, "ha' um botao Pincel na faixa")
    botao = botoes[0]
    checa("Ctrl+Shift+C" in botao.toolTip() and "Esc" in botao.toolTip(),
          "a dica diz o atalho e o duplo clique")
    checa(botao.isCheckable() and not botao.isChecked(), "e' um botao de marcar, desligado")
    c = painel.textCursor()
    c.setPosition(2)
    painel.setTextCursor(c)
    botao.click()
    checa(painel.pincel_ligado() and not painel.pincel_fixo(), "um clique liga o pincel")
    checa(botao.isChecked() and janela.comandos.acao("pincel").isChecked(),
          "e o botao fica marcado")
    botao.click()
    checa(not painel.pincel_ligado() and not botao.isChecked(), "outro clique desliga")
    QTest.mouseDClick(botao, Qt.MouseButton.LeftButton)
    drenar_eventos()
    checa(painel.pincel_ligado() and painel.pincel_fixo(), "duplo clique: ligado e fixo")
    checa(botao.isChecked(), "e o botao fica marcado")
    ini = _posicao(painel, "destino um")
    _arrastar(painel, ini, ini + 7)
    checa(painel.pincel_ligado() and _run_de(painel, "destino").negrito is True,
          "formata e continua ligado")
    QTest.keyClick(painel, Qt.Key.Key_Escape)
    checa(not painel.pincel_ligado() and not botao.isChecked(), "Esc desliga e desmarca o botao")

    secao("faixa: Ctrl+Shift+C liga o pincel")
    painel.setFocus()
    QTest.keyClick(painel, Qt.Key.Key_C, CTRL | SHIFT)
    checa(painel.pincel_ligado(), "Ctrl+Shift+C liga")
    QTest.keyClick(painel, Qt.Key.Key_Escape)

    secao("faixa: o menu Transf. (recolhido) tem todos os comandos")
    grupos = [g for g in janela.faixa.findChildren(QToolButton) if g.text() == "Transf. ▾"]
    nomes = []
    for g in grupos:
        nomes += [a.text() for a in g.menu().actions()]
    for esperado in ("Pincel de formatação", "Pincel de formatação (vários trechos)",
                     "Colar especial...", "Manter somente o texto", "Mesclar a formatação"):
        checa(esperado in nomes, f"no menu recolhido: {esperado}")
    painel.documento_corpo().setModified(False)
    janela.close()


def testar_atalhos_sem_conflito() -> None:
    secao("atalhos novos nao colidem com os que ja' existiam")
    from editdoc.interface import comandos
    usados: dict[str, str] = {}
    conflitos = []
    for d in comandos.DEFINICOES:
        for a in d.atalhos:
            if a in usados:
                conflitos.append((a, usados[a], d.id))
            usados[a] = d.id
    checa_igual(conflitos, [], "nenhum atalho repetido")
    checa_igual((usados.get("Ctrl+Shift+V"), usados.get("Ctrl+Alt+V"), usados.get("Ctrl+Shift+C")),
                ("colar_texto", "colar_especial", "pincel"), "Ctrl+Shift+V, Ctrl+Alt+V e Ctrl+Shift+C")
    checa_igual(usados.get("Ctrl+V"), "colar", "Ctrl+V continua sendo Colar")


def main() -> int:
    testar_html_de_fora()
    testar_colar_html_de_navegador()
    testar_modos_de_colar()
    testar_atalhos_e_menu_de_colar()
    testar_preferencia_do_colar()
    testar_pincel_capturar()
    testar_pincel_aplicar()
    testar_pincel_fixo_e_esc()
    testar_cursor_do_pincel()
    testar_pincel_extras_preservados()
    testar_pincel_preserva_o_que_nao_e_formato()
    testar_pincel_em_lista_e_tabela()
    testar_pincel_controle_de_alteracoes()
    testar_botao_do_pincel()
    testar_atalhos_sem_conflito()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
