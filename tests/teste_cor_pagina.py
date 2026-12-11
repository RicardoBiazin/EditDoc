"""Cor da pagina (0.1.48): `w:background` e `w:displayBackgroundShape`, pintada so' na tela.

Fixtures em codigo (nenhum documento real): um .docx com `w:background` liso, com cor de tema e com
gradiente VML (que o EditDoc so' preserva). Cobre:

- arquivo: ler o fundo (liso, de tema, gradiente, com imagem, hostil), criar o elemento, o
  validador de `ordem.py` (fundo depois do corpo, repetido, cor invalida) com contraprova, ida e
  volta c14n e `displayBackgroundShape` no settings;
- tela: a folha sai na cor da pagina e a folha branca nao (contraprova); NUNCA no PDF nem na folha
  da impressao;
- edicao: aplicar cor lisa, cor do tema (acompanha o esquema de cores quando ele muda), sem cor,
  desfazer e refazer em um passo, gradiente preservado e aviso antes de trocar;
- salvar e reabrir; tudo isso com o gradiente voltando byte a byte (c14n) quando ninguem o tocou.
"""

from __future__ import annotations

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao, usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from lxml import etree  # noqa: E402
from PySide6.QtGui import QColor, QImage, QPainter, QTransform  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import cor_pagina as ed  # noqa: E402
from editdoc.edicao import temas as ed_temas  # noqa: E402
from editdoc.formato_docx import fundo_pagina as fxf  # noqa: E402
from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx import tema as fx_tema  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler as ler_docx  # noqa: E402
from editdoc.formato_docx.nomes import W  # noqa: E402
from editdoc.interface import dialogos_modais, impressao  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.modelo import temas as mod  # noqa: E402

PERDAS: list[list[str]] = []


def _perda(_pai, _nome, linhas) -> str:
    PERDAS.append(list(linhas))
    return "salvar"


dialogos_modais.pedir_perda = _perda

V = "urn:schemas-microsoft-com:vml"
CORPO = "".join(f"<w:p><w:r><w:t>Linha {i} do texto de teste.</w:t></w:r></w:p>" for i in range(8))
GRADIENTE = (f'<w:background w:color="FFFFFF" xmlns:v="{V}" xmlns:o="urn:schemas-microsoft-com:office:office">'
             '<v:background id="_x0000_s1025" o:bwmode="white" fillcolor="white [3212]" o:targetscreen="1">'
             '<v:fill type="gradient" color2="#c5e0b3" angle="-45" focus="-50%" focussize="" '
             'method="none"/></v:background></w:background>')


# -- fixtures --------------------------------------------------------------------------------------

def _docx(fundo: str = "", com_tema: bool = True, com_flag: bool = True) -> bytes:
    """Um .docx com `fundo` (XML do w:background) antes do corpo e, se `com_flag`, com
    `displayBackgroundShape` nas configuracoes."""
    partes = {"word/styles.xml": fx.ESTILOS_DO_WORD.encode("utf-8"),
              "word/numbering.xml": fx.NUMERACAO_DO_WORD.encode("utf-8")}
    kw = {}
    if com_tema:
        partes["word/theme/theme1.xml"] = fx_tema.tema_padrao()
        kw = dict(relacoes_extra=[("rId90", fx.RT_TEMA, "theme/theme1.xml")],
                  tipos_extra=[("/word/theme/theme1.xml", fx.CT_TEMA)])
    docx = fx.docx_com_xml(CORPO, partes_extra=partes,
                           settings_extra="<w:displayBackgroundShape/>" if com_flag else "", **kw)
    if fundo:
        p = fx.partes_de(docx)
        xml = p["word/document.xml"].decode("utf-8")
        i = xml.index("<w:body>")
        p["word/document.xml"] = (xml[:i] + fundo + xml[i:]).encode("utf-8")
        docx = fx.montar(p)
    return docx


def _fundo_xml(cor: str, extra: str = "") -> str:
    return f'<w:background w:color="{cor}"{extra}/>'


def _janela(docx: bytes):
    usar_fonte_windows(9)
    modelo, avisos = ler_docx(docx)
    j = JanelaPrincipal(configuracao.padrao())
    j.resize(1100, 900)
    j.show()
    j.carregar(modelo, avisos, None)
    j.painel.setFocus()
    drenar_eventos()
    j.painel.viewport().grab()
    j._perdas_na_abertura = [a.texto for a in avisos if a.perde_ao_salvar]
    return j


def _fechar(j) -> None:
    j.painel.sair_da_faixa()
    j.painel.documento_corpo().setModified(False)
    j.close()
    drenar_eventos()


def _gravar(j, tmp, nome: str = "saida.docx") -> bytes:
    alvo = tmp / nome
    j.painel.documento_corpo().setModified(True)
    PERDAS.clear()
    checa(j._gravar(alvo, trocar=True), f"gravar {nome}")
    return alvo.read_bytes()


def _raiz(docx: bytes):
    return etree.fromstring(fx.partes_de(docx)["word/document.xml"])


def _c14n(el) -> bytes:
    return etree.tostring(el, method="c14n")


def _quase(c: QColor, hexa: str, tol: int = 3) -> bool:
    alvo = QColor("#" + hexa)
    return (abs(c.red() - alvo.red()) <= tol and abs(c.green() - alvo.green()) <= tol
            and abs(c.blue() - alvo.blue()) <= tol)


def _contar(img: QImage, hexa: str) -> int:
    n = 0
    for y in range(0, img.height(), 3):
        for x in range(0, img.width(), 3):
            if _quase(img.pixelColor(x, y), hexa):
                n += 1
    return n


def _tela(j) -> QImage:
    j.painel.viewport().update()
    drenar_eventos()
    return j.painel.viewport().grab().toImage()


def _folha_impressa(j, escala: float = 1 / 15) -> QImage:
    layout = j.painel.layout_pag
    pagina = layout.pagina_da_folha(0)
    img = QImage(round(pagina.largura_tw * escala), round(pagina.altura_tw * escala),
                 QImage.Format.Format_RGB32)
    img.fill(QColor("white"))
    pintor = QPainter(img)
    impressao.pintar_pagina(pintor, layout, 0, layout.numero_paginas(), QTransform().scale(escala, escala))
    pintor.end()
    return img


# -- arquivo ---------------------------------------------------------------------------------------

def testar_ler_e_criar() -> None:
    secao("fundo: ler liso, de tema, gradiente, com imagem; criar o elemento")
    raiz = _raiz(_docx(_fundo_xml("FFF2CC")))
    texto = fxf.ler(raiz)
    checa_igual(fxf.cor_hex(texto), "FFF2CC", "cor lisa lida")
    checa(not fxf.complexo(texto), "cor lisa nao e' complexa")
    tema = fxf.ler(_raiz(_docx(_fundo_xml("E2EFD9", ' w:themeColor="accent6" w:themeTint="33"'))))
    checa_igual((fxf.cor_hex(tema), fxf.tema_do_fundo(tema)), ("E2EFD9", "accent6"),
                "cor de tema lida com o themeColor")
    avisos = []

    class Coletor:
        def somar(self, codigo):
            avisos.append(codigo)

    grad = fxf.ler(_raiz(_docx(GRADIENTE)), Coletor())
    checa(grad is not None and fxf.complexo(grad), "gradiente: preservado e marcado como complexo")
    checa_igual(avisos, ["FUNDO_PAGINA_COMPLEXO"], "gradiente: o aviso certo")
    avisos.clear()
    imagem = ('<w:background w:color="FFFFFF" xmlns:v="urn:schemas-microsoft-com:vml" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
              '<v:background id="x"><v:fill r:id="rId9" type="frame"/></v:background></w:background>')
    checa(fxf.ler(_raiz(_docx(imagem)), Coletor()) is None and avisos == ["FUNDO_PAGINA_IMAGEM"],
          "fundo com imagem ligada: nao preservavel, aviso de imagem")
    checa(fxf.ler(_raiz(_docx())) is None, "sem fundo: None")
    checa(fxf.cor_hex(fxf.criar(cor="ABCDEF")) == "ABCDEF", "criar cor lisa")
    checa(fxf.criar(cor="nao-e-hex") is None and fxf.criar(cor="12345") is None,
          "contraprova: cor invalida nao cria fundo")
    checa(fxf.criar(tema="slot-que-nao-existe") is None, "contraprova: slot invalido nao cria fundo")
    el = fxf.elemento(fxf.criar(tema="accent1", cores=mod.CORES_DO_OFFICE, tint="66"))
    checa(el is not None and el.get(f"{{{W}}}themeColor") == "accent1"
          and el.get(f"{{{W}}}themeTint") == "66" and fxf.cor_hex(fxf.criar(
              tema="accent1", cores=mod.CORES_DO_OFFICE, tint="66")) == "B4C7E7",
          "cor do tema com tint grava themeColor, themeTint e a cor calculada")
    for hostil in (None, "", "<lixo", "<w:outro/>", "\x00", "a" * 20000):
        try:
            fxf.cor_hex(hostil)
            fxf.complexo(hostil)
            fxf.tema_do_fundo(hostil)
            fxf.elemento(hostil)
            erro = None
        except Exception as exc:  # noqa: BLE001
            erro = exc
        checa(erro is None, f"texto hostil {str(hostil)[:12]!r}: nada levanta ({erro!r})")
    grande = etree.fromstring(
        f'<w:document xmlns:w="{W}"><w:background w:color="FFFFFF">'
        + "<w:x/>" * 5000 + "</w:background></w:document>")
    checa(fxf.ler(grande) is None, "fundo enorme nao e' guardado")


def testar_validador() -> None:
    secao("validador de ordem: fundo no lugar, unico, cor valida")
    docx = _docx(_fundo_xml("FFF2CC"))
    partes = fx.partes_de(docx)
    checa_igual(ordem.validar(partes), [], "fundo antes do corpo: valido")
    xml = partes["word/document.xml"].decode("utf-8")
    fundo = _fundo_xml("FFF2CC")
    depois = xml.replace(fundo, "").replace("</w:body>", "</w:body>" + fundo)
    ruim = dict(partes)
    ruim["word/document.xml"] = depois.encode("utf-8")
    achados = ordem.validar(ruim)
    checa(any("background" in a for a in achados), f"contraprova: fundo depois do corpo e' acusado ({achados[:1]})")
    repetido = dict(partes)
    repetido["word/document.xml"] = xml.replace(fundo, fundo + fundo).encode("utf-8")
    checa(any("repetido" in a for a in ordem.validar(repetido)), "contraprova: fundo repetido e' acusado")
    cor_ruim = dict(partes)
    cor_ruim["word/document.xml"] = xml.replace('w:color="FFF2CC"', 'w:color="rosa"').encode("utf-8")
    checa(any("cor invalida" in a for a in ordem.validar(cor_ruim)), "contraprova: cor invalida e' acusada")
    checa_igual(ordem.validar(fx.partes_de(_docx())), [], "documento sem fundo: valido")


def testar_ida_e_volta() -> None:
    secao("ida e volta: cor lisa, de tema e gradiente voltam iguais (c14n); settings com a marca")
    for rotulo, fundo in (("lisa", _fundo_xml("FFF2CC")),
                          ("de tema", _fundo_xml("E2EFD9", ' w:themeColor="accent6" w:themeTint="33"')),
                          ("gradiente", GRADIENTE)):
        docx = _docx(fundo)
        modelo, _ = ler_docx(docx)
        checa(modelo.fundo is not None, f"{rotulo}: o modelo guarda o fundo")
        volta = escrever(modelo)
        antes = _raiz(docx).find(f"{{{W}}}background")
        depois = _raiz(volta).find(f"{{{W}}}background")
        checa(depois is not None, f"{rotulo}: o fundo volta ao arquivo")
        etree.cleanup_namespaces(antes)
        etree.cleanup_namespaces(depois)
        checa_igual(_c14n(depois), _c14n(antes), f"{rotulo}: c14n igual ao original")
        checa_igual(ordem.validar(fx.partes_de(volta)), [], f"{rotulo}: pacote gravado valido")
        cfg = fx.partes_de(volta)["word/settings.xml"].decode("utf-8")
        checa("displayBackgroundShape" in cfg, f"{rotulo}: settings tem displayBackgroundShape")
        corpo = _raiz(volta)
        filhos = [etree.QName(f).localname for f in corpo]
        checa_igual(filhos[:2], ["background", "body"], f"{rotulo}: w:background vem antes do w:body")
    sem = escrever(ler_docx(_docx(com_flag=False))[0])
    checa(b"<w:background" not in fx.partes_de(sem)["word/document.xml"], "sem fundo: nada gravado")
    cfg = fx.partes_de(sem)["word/settings.xml"]
    checa(b"displayBackgroundShape" not in cfg, "sem fundo: sem displayBackgroundShape")
    # settings do Word com a marca ja' presente: nao duplica
    com_marca = escrever(ler_docx(_docx(_fundo_xml("FFF2CC"), com_flag=True))[0])
    cfg = fx.partes_de(com_marca)["word/settings.xml"].decode("utf-8")
    checa_igual(cfg.count("displayBackgroundShape"), 1, "a marca nao se repete")
    # a marca nao existia: nasce no lugar certo (o validador de ordem aceita)
    sem_marca = escrever(ler_docx(_docx(_fundo_xml("FFF2CC"), com_flag=False))[0])
    checa("displayBackgroundShape" in fx.partes_de(sem_marca)["word/settings.xml"].decode("utf-8"),
          "arquivo sem a marca: ela e' criada ao gravar com fundo")
    checa_igual(ordem.validar(fx.partes_de(sem_marca)), [], "e na ordem certa do settings")


# -- tela, PDF e impressao -------------------------------------------------------------------------

def testar_tela_e_impressao() -> None:
    secao("a cor pinta a tela; NUNCA o PDF nem a folha da impressao")
    j = _janela(_docx(_fundo_xml("FFF2CC")))
    tela = _tela(j)
    n = _contar(tela, "FFF2CC")
    checa(n > 500, f"na tela a folha sai na cor da pagina ({n} amostras)")
    folha = _folha_impressa(j)
    checa_igual(_contar(folha, "FFF2CC"), 0, "na folha da impressao nenhuma amostra tem a cor da pagina")
    canto = folha.pixelColor(folha.width() // 2, 4)
    checa(canto.red() > 250 and canto.green() > 250 and canto.blue() > 250, "a folha impressa e' branca")
    pdf = impressao.gerar_pdf(j.painel.layout_pag, [0], impressao.Metadados())
    checa(pdf.startswith(b"%PDF") and len(pdf) > 500, "o PDF e' gerado com o fundo no documento")
    pdf_sem = impressao.gerar_pdf(_janela_sem_fundo().painel.layout_pag, [0], impressao.Metadados())
    checa(b"FFF2CC" not in pdf and b"fff2cc" not in pdf,
          "o PDF nao cita a cor da pagina (em hexa)")
    checa(abs(len(pdf) - len(pdf_sem)) < 200, f"o PDF com e sem cor tem o mesmo tamanho ({len(pdf)} / {len(pdf_sem)})")
    # contraprova: sem cor, a tela nao tem a cor
    ed.remover(j.painel)
    drenar_eventos()
    checa_igual(_contar(_tela(j), "FFF2CC"), 0, "contraprova: sem cor, a tela volta branca")
    ed.aplicar_cor(j.painel, "C5E0B3")
    checa(_contar(_tela(j), "C5E0B3") > 500, "trocar a cor repinta a tela (o cache dos tiles saiu)")
    _fechar(j)


_SEM_FUNDO = []


def _janela_sem_fundo():
    j = _janela(_docx())
    _SEM_FUNDO.append(j)
    return j


# -- edicao ----------------------------------------------------------------------------------------

def testar_aplicar_e_desfazer() -> None:
    secao("aplicar cor lisa, de tema, sem cor: um passo de desfazer cada; salvar e reabrir")
    j = _janela(_docx())
    p = j.painel
    checa_igual(ed.atual(p), ed.Atual(None, None, False), "partida: sem cor")
    mudou, _ = ed.aplicar_cor(p, "ffe699")
    checa(mudou and ed.atual(p).cor == "FFE699", "cor lisa aplicada (maiuscula)")
    checa(p.documento_corpo().isModified(), "o documento fica alterado")
    mudou, msg = ed.aplicar_cor(p, "FFE699")
    checa(not mudou, f"a mesma cor de novo nao muda nada ({msg})")
    checa(not ed.aplicar_cor(p, "xyz")[0] and ed.atual(p).cor == "FFE699", "contraprova: cor invalida e' recusada")
    ed.aplicar_cor_do_tema(p, "accent1", tint="66")
    a = ed.atual(p)
    checa(a.tema == "accent1" and a.cor == "B4C7E7", f"cor do tema com tint ({a.tema}, {a.cor})")
    p.undo()
    checa_igual(ed.atual(p).cor, "FFE699", "um desfazer volta a cor anterior")
    p.undo()
    checa_igual(ed.atual(p).cor, None, "o segundo desfazer volta a sem cor")
    p.redo()
    p.redo()
    checa_igual(ed.atual(p).tema, "accent1", "refazer duas vezes traz a cor do tema")
    # a cor do tema acompanha o esquema de cores
    ed_temas.aplicar(p, esquema=mod.esquema_de_cores("verde"))
    esperado = mod.cor_do_tema(mod.esquema_de_cores("verde").cores, "accent1", "66", None)
    checa(mod.quase_igual(ed.atual(p).cor, esperado),
          f"trocar o esquema de cores recalcula a cor da pagina ({ed.atual(p).cor} / {esperado})")
    checa(_contar(_tela(j), ed.atual(p).cor) > 500, "e a tela acompanha")
    p.undo()
    checa_igual(ed.atual(p).cor, "B4C7E7", "desfazer o esquema devolve a cor da pagina junto (um passo)")
    p.redo()
    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp)
    fundo = _raiz(gravado).find(f"{{{W}}}background")
    checa(fundo is not None and fundo.get(f"{{{W}}}themeColor") == "accent1", "gravado: themeColor accent1")
    checa(mod.quase_igual(fundo.get(f"{{{W}}}color"), esperado), "gravado: a cor em cache acompanha o tema novo")
    checa_igual(ordem.validar(fx.partes_de(gravado)), [], "gravado: valido")
    j2 = _janela(gravado)
    checa(mod.quase_igual(ed.atual(j2.painel).cor, esperado), "reabrir: a cor da pagina esta' la")
    checa(_contar(_tela(j2), ed.atual(j2.painel).cor) > 500, "reabrir: a tela esta' pintada")
    _fechar(j2)
    mudou, _ = ed.remover(p)
    checa(mudou and ed.atual(p).cor is None, "sem cor tira o fundo")
    checa(not ed.remover(p)[0], "tirar de novo nao muda nada")
    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp, "sem.docx")
    checa(b"<w:background" not in fx.partes_de(gravado)["word/document.xml"], "gravado sem cor: sem w:background")
    _fechar(j)


def testar_gradiente() -> None:
    secao("gradiente: preservado intacto, aviso antes de trocar")
    j = _janela(_docx(GRADIENTE))
    p = j.painel
    a = ed.atual(p)
    checa(a.complexo, "o gradiente e' reconhecido como complexo")
    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp)
    antes = _raiz(_docx(GRADIENTE)).find(f"{{{W}}}background")
    depois = _raiz(gravado).find(f"{{{W}}}background")
    etree.cleanup_namespaces(antes)
    etree.cleanup_namespaces(depois)
    checa_igual(_c14n(depois), _c14n(antes), "salvar sem tocar: o gradiente volta igual (c14n)")
    perguntas = []
    j.design._confirmar = lambda titulo, texto: perguntas.append(texto) or False
    j.design._recado = lambda texto: None
    j.design.cor_pagina("C00000")
    checa(len(perguntas) == 1 and ed.atual(p).complexo, "recusar o aviso deixa o gradiente como estava")
    j.design._confirmar = lambda titulo, texto: perguntas.append(texto) or True
    j.design.cor_pagina("C00000")
    checa(len(perguntas) == 2 and ed.atual(p).cor == "C00000" and not ed.atual(p).complexo,
          "aceitar o aviso troca o gradiente pela cor lisa")
    p.undo()
    checa(ed.atual(p).complexo, "desfazer traz o gradiente de volta")
    perguntas.clear()
    j.design.cor_pagina_nenhuma()
    checa(ed.atual(p).cor is None and not ed.atual(p).complexo and not perguntas,
          "Sem cor tira tambem o gradiente (e' o que o usuario pediu)")
    _fechar(j)


def testar_comandos_e_dialogo() -> None:
    secao("comandos: cor padrao, cor do tema, Mais cores, Sem cor")
    j = _janela(_docx())
    p = j.painel
    c = j.comandos
    recados = []
    j.design._recado = recados.append
    c.acao("cor_pagina_ffc000").trigger()
    checa_igual(ed.atual(p).cor, "FFC000", "cor padrao pelo comando")
    c.acao("cor_pagina_tema_accent2").trigger()
    checa_igual(ed.atual(p).tema, "accent2", "cor do tema pelo comando")
    j.design._pedir_cor = lambda atual: None
    c.acao("cor_pagina_mais").trigger()
    checa_igual(ed.atual(p).tema, "accent2", "cancelar o seletor nao muda a cor")
    j.design._pedir_cor = lambda atual: "00B050"
    c.acao("cor_pagina_mais").trigger()
    checa_igual(ed.atual(p).cor, "00B050", "o seletor de cor aplica a escolhida")
    c.acao("cor_pagina_nenhuma").trigger()
    checa_igual(ed.atual(p).cor, None, "Sem cor tira a cor")
    checa(len(recados) == 4, f"cada comando que mudou deixa um recado ({len(recados)})")
    _fechar(j)
    for outra in _SEM_FUNDO:
        _fechar(outra)


def testar_arquivo_hostil() -> None:
    secao("arquivo hostil: fundo malformado nunca levanta")
    casos = {
        "cor invalida": _fundo_xml("zzzzzz"),
        "cor auto": _fundo_xml("auto"),
        "tema desconhecido": _fundo_xml("112233", ' w:themeColor="naoexiste"'),
        "filho estranho": '<w:background w:color="FFFFFF"><w:foo/><w:bar w:x="1"/></w:background>',
    }
    for rotulo, fundo in casos.items():
        try:
            j = _janela(_docx(fundo))
            ed.atual(j.painel)
            ed.aplicar_cor(j.painel, "336699")
            ed.remover(j.painel)
            _tela(j)
            with pasta_temporaria() as tmp:
                gravado = _gravar(j, tmp)
            ordem.validar(fx.partes_de(gravado))
            _fechar(j)
            erro = None
        except Exception as exc:  # noqa: BLE001
            erro = exc
        checa(erro is None, f"fundo '{rotulo}': abrir, trocar, tirar e salvar nao levantam ({erro!r})")


def main() -> int:
    testar_ler_e_criar()
    testar_validador()
    testar_ida_e_volta()
    testar_tela_e_impressao()
    testar_aplicar_e_desfazer()
    testar_gradiente()
    testar_arquivo_hostil()
    testar_comandos_e_dialogo()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
