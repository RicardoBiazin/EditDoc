"""Temas (0.1.48): Cores, Fontes e Temas da aba Design.

Fixtures em codigo (nenhum documento real): um .docx no formato do Word, com `theme1.xml` completo
(12 cores, fontes, fmtScheme) e estilos que citam o tema (`themeColor="accent1" themeShade="BF"`,
`asciiTheme="majorHAnsi"`), um texto com cor literal e outro sem tema nenhum. Cobre:

- modelo (sem Qt): as galerias (esquemas, pares, temas) e a conta de tint/shade do Word;
- arquivo: tema padrao valido, trocar cores e fontes sem mexer no resto (c14n), tema hostil (nao XML,
  entidade, raiz errada, sem `clrScheme`) sem levantar, o validador de `ordem.py` e a contraprova de
  que ele acusa um tema quebrado;
- janela: aplicar Cores/Fontes/Tema muda o que esta' na tela (estilos que usam o tema mudam, texto
  com cor literal nao), e' UM passo de desfazer, salva o `theme1.xml`, as cores em cache do
  `styles.xml` e volta igual ao reabrir; aplicar o que ja' vale nao suja o documento;
- documento sem tema: o `theme1.xml` nasce com relacao e tipo de conteudo, sem perder as outras
  partes; documento com tema opaco nao e' trocado;
- comandos e dialogos da aba Design e a faixa (aba na ordem, recolhimento de 1920 a 820 px).
"""

from __future__ import annotations

import io
import re
import zipfile

from ajudantes import (checa, checa_igual, checa_levanta, drenar_eventos, pasta_temporaria,
                       preparar_qt, pular, resumir, secao, usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from lxml import etree  # noqa: E402
from PySide6.QtCore import QPoint, QRect  # noqa: E402
from PySide6.QtWidgets import QComboBox, QFontComboBox, QLabel, QToolButton  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import estilos as ed_estilos  # noqa: E402
from editdoc.edicao import temas as ed  # noqa: E402
from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx import tema as fx_tema  # noqa: E402
from editdoc.formato_docx.erros import ErroDocx  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler as ler_docx  # noqa: E402
from editdoc.interface import comandos, design_acoes, dialogos_modais  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.modelo import protecao  # noqa: E402
from editdoc.modelo import temas as mod  # noqa: E402

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


#: Linhas do aviso de perda que o salvar mostrou (o dialogo e' trocado: um modal travaria a suite).
PERDAS: list[list[str]] = []


def _perda(_pai, _nome, linhas) -> str:
    PERDAS.append(list(linhas))
    return "salvar"


dialogos_modais.pedir_perda = _perda


# -- fixtures --------------------------------------------------------------------------------------

#: Os estilos do Word com a cor em cache do Titulo 1 coerente com o tema padrao (accent1 + BF).
ESTILOS = fx.ESTILOS_DO_WORD.replace('w:val="0F4761" w:themeColor="accent1"',
                                     'w:val="2F5597" w:themeColor="accent1"')


def _docx(com_tema: bool = True, tema: bytes | None = None, corpo: str = fx.CORPO_COM_ESTILOS) -> bytes:
    """Um .docx do Word; `com_tema=False` nao tem `theme1.xml` (nem relacao, nem tipo)."""
    if not com_tema:
        return fx.docx_com_xml(corpo, partes_extra={
            "word/styles.xml": ESTILOS.encode("utf-8"),
            "word/numbering.xml": fx.NUMERACAO_DO_WORD.encode("utf-8")})
    return fx.docx_com_xml(corpo, partes_extra={
        "word/styles.xml": ESTILOS.encode("utf-8"),
        "word/numbering.xml": fx.NUMERACAO_DO_WORD.encode("utf-8"),
        "word/theme/theme1.xml": tema if tema is not None else fx_tema.tema_padrao(),
    }, relacoes_extra=[("rId90", fx.RT_TEMA, "theme/theme1.xml")],
        tipos_extra=[("/word/theme/theme1.xml", fx.CT_TEMA)])


def _c14n(dados: bytes) -> bytes:
    return etree.tostring(etree.fromstring(dados), method="c14n")


def _partes(docx: bytes) -> dict:
    return fx.partes_de(docx)


def _janela(docx: bytes):
    usar_fonte_windows(9)
    modelo, avisos = ler_docx(docx)
    j = JanelaPrincipal(configuracao.padrao())
    j.resize(1100, 900)
    j.show()
    j.carregar(modelo, avisos, None)
    j.painel.setFocus()
    drenar_eventos()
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
    # o que o EditDoc ja' nao preservava ao abrir (estilo raro do Word) nao cresce com o tema
    checa_igual(PERDAS[0] if PERDAS else [], j._perdas_na_abertura,
                f"{nome}: o aviso de perda ao salvar e' o mesmo da abertura (o tema nao perde nada)")
    return alvo.read_bytes()


def _cor_do_bloco(j, n: int, fragmento: int = 0) -> str:
    """A cor (RRGGBB) do `fragmento`-esimo trecho do bloco `n`, como esta' na tela."""
    bloco = j.painel.documento_corpo().findBlockByNumber(n)
    it = bloco.begin()
    for _ in range(fragmento):
        it += 1
    return it.fragment().charFormat().foreground().color().name()[1:].upper()


def _fonte_do_bloco(j, n: int) -> str:
    bloco = j.painel.documento_corpo().findBlockByNumber(n)
    return bloco.begin().fragment().charFormat().font().family()


def _cor_do_titulo(cores: dict) -> str:
    """O que o estilo Titulo 1 do Word usa: accent1 com themeShade BF."""
    return mod.cor_do_tema(cores, "accent1", None, "BF")


# -- modelo ----------------------------------------------------------------------------------------

def testar_galerias() -> None:
    secao("galerias: esquemas, pares e temas prontos")
    checa(len(mod.ESQUEMAS_DE_CORES) >= 8, f"pelo menos 8 esquemas de cores ({len(mod.ESQUEMAS_DE_CORES)})")
    checa(len(mod.PARES_DE_FONTES) >= 8, f"pelo menos 8 pares de fontes ({len(mod.PARES_DE_FONTES)})")
    checa(len(mod.TEMAS) >= 6, f"temas prontos ({len(mod.TEMAS)})")
    checa(all(set(e.cores) == set(mod.SLOTS) and all(mod.hex_valido(v) for v in e.cores.values())
              for e in mod.ESQUEMAS_DE_CORES), "todo esquema tem as 12 cores, cada uma RRGGBB")
    chaves = [e.chave for e in mod.ESQUEMAS_DE_CORES]
    checa_igual(len(set(chaves)), len(chaves), "chaves dos esquemas nao se repetem")
    checa(all(mod.esquema_de_cores(k) for k in chaves), "cada chave de esquema acha o esquema")
    checa(mod.esquema_de_cores("nao-existe") is None, "contraprova: chave desconhecida nao acha esquema")
    checa(all(p.titulo and p.corpo for p in mod.PARES_DE_FONTES), "todo par tem titulo e corpo")
    checa(all(mod.esquema_de_cores(t.cores) and mod.par_de_fontes(t.fontes) for t in mod.TEMAS),
          "todo tema pronto aponta para um esquema e um par que existem")
    checa_igual(mod.esquema_igual_a(mod.CORES_DO_OFFICE), "office", "o esquema Office se reconhece")
    alterado = {**mod.CORES_DO_OFFICE, "accent1": "123456"}
    checa(mod.esquema_igual_a(alterado) is None, "contraprova: uma cor mudada nao e' reconhecida")
    checa_igual(mod.par_igual_a("calibri light", "CALIBRI"), "office",
                "o par se reconhece sem diferenciar maiusculas")
    checa(mod.par_igual_a("Calibri Light", "Arial") is None, "contraprova: par misturado nao e' reconhecido")


def testar_tint_e_shade() -> None:
    secao("cor do tema com tint/shade (a conta do Word)")
    cores = mod.CORES_DO_OFFICE
    checa_igual(mod.cor_do_tema(cores, "accent1"), "4472C4", "sem tint nem shade: a cor do slot")
    escura = mod.cor_do_tema(cores, "accent1", None, "BF")
    checa(mod.quase_igual(escura, "2F5597"), f"accent1 com shade BF fica 2F5597 como no Word ({escura})")
    clara = mod.cor_do_tema(cores, "accent1", "66", None)
    checa(mod.quase_igual(clara, "B4C7E7"), f"accent1 com tint 66 fica B4C7E7 como no Word ({clara})")
    mais_clara = mod.cor_do_tema(cores, "accent1", "33", None)
    checa(mod.quase_igual(mais_clara, "DAE3F3"), f"accent1 com tint 33 fica DAE3F3 como no Word ({mais_clara})")
    checa(escura != "4472C4" and clara != "4472C4", "contraprova: tint e shade mudam a cor")
    checa_igual(mod.cor_do_tema(cores, "lt1", None, "BF"), mod.cor_do_tema(cores, "lt1", None, "BF"),
                "a conta e' deterministica")
    checa(mod.cor_do_tema(cores, "slot-invalido") is None
          or mod.hex_valido(mod.cor_do_tema(cores, "slot-invalido")),
          "slot invalido nao levanta")
    checa(mod.valor_de_fator("zz") is None and mod.valor_de_fator("BF") is not None,
          "fator ilegivel vira None")
    checa(mod.e_escura("000000") and not mod.e_escura("FFFFFF"), "e_escura separa preto de branco")


# -- arquivo ---------------------------------------------------------------------------------------

def testar_tema_padrao() -> None:
    secao("tema padrao: valido, completo, nasce como o Office")
    dados = fx_tema.tema_padrao()
    checa_igual(fx_tema.problemas(dados), [], "o tema padrao passa no validador estrito")
    info = fx_tema.ler(dados)
    checa(info is not None and info.cores == mod.CORES_DO_OFFICE, "as 12 cores sao as do Office")
    checa(info is not None and (info.titulo, info.corpo) == (mod.FONTES_DO_OFFICE.titulo,
                                                              mod.FONTES_DO_OFFICE.corpo),
          "as fontes sao as do Office")
    raiz = etree.fromstring(dados)
    nomes = [etree.QName(f).localname for f in raiz.find(f"{{{A}}}themeElements")]
    checa_igual(nomes[:3], ["clrScheme", "fontScheme", "fmtScheme"], "ordem do esquema: cores, fontes, formatos")
    checa_igual(_c14n(dados), _c14n(fx_tema.tema_padrao()), "e' deterministico (c14n igual)")
    quebrado = dados.replace(b"<a:accent1>", b"<a:acentoX>").replace(b"</a:accent1>", b"</a:acentoX>")
    checa(bool(fx_tema.problemas(quebrado)), "contraprova: tema sem accent1 e' acusado")


def testar_trocar_no_arquivo() -> None:
    secao("com_cores e com_fontes: trocam so' o que foi pedido (c14n)")
    base = fx_tema.tema_padrao()
    verde = mod.esquema_de_cores("verde")
    novo = fx_tema.com_cores(base, verde.nome, verde.cores)
    checa_igual(fx_tema.problemas(novo), [], "o tema novo passa no validador")
    checa_igual(fx_tema.ler(novo).cores, verde.cores, "as cores novas estao la")
    checa_igual(fx_tema.ler(novo).titulo, fx_tema.ler(base).titulo, "as fontes ficaram como estavam")
    raiz_a, raiz_b = etree.fromstring(base), etree.fromstring(novo)
    for nome in ("fontScheme", "fmtScheme"):
        a = etree.tostring(raiz_a.find(f".//{{{A}}}{nome}"), method="c14n")
        b = etree.tostring(raiz_b.find(f".//{{{A}}}{nome}"), method="c14n")
        checa_igual(a, b, f"{nome} nao foi tocado ao trocar as cores")
    checa_igual(_c14n(fx_tema.com_cores(base, "Office", mod.CORES_DO_OFFICE)), _c14n(base),
                "trocar pelas mesmas cores devolve o tema igual (c14n)")
    checa(_c14n(novo) != _c14n(base), "contraprova: cores diferentes dao um tema diferente")
    par = mod.par_de_fontes("georgia")
    fontes = fx_tema.com_fontes(novo, par.nome, par.titulo, par.corpo)
    info = fx_tema.ler(fontes)
    checa((info.titulo, info.corpo) == (par.titulo, par.corpo), "as fontes novas estao la")
    checa_igual(info.cores, verde.cores, "as cores continuam as do passo anterior")
    checa_igual(fx_tema.problemas(fontes), [], "e o tema continua valido")
    # ida e volta: cores do Office de novo; o tema padrao se reconhece
    volta = fx_tema.com_fontes(fx_tema.com_cores(fontes, "Office", mod.CORES_DO_OFFICE), "Office",
                               mod.FONTES_DO_OFFICE.titulo, mod.FONTES_DO_OFFICE.corpo)
    checa_igual(fx_tema.ler(volta).cores, mod.CORES_DO_OFFICE, "ida e volta: as cores voltam")


def testar_tema_hostil() -> None:
    secao("tema hostil: nunca levanta, nunca resolve entidade")
    lixo = [b"", b"\x00\x01\x02", b"isto nao e' xml", b"<a:theme", b"<outro/>",
            b'<?xml version="1.0"?><a:theme xmlns:a="' + A.encode() + b'"/>']
    for dados in lixo:
        try:
            ler_ok = fx_tema.ler(dados)
            efetivas = fx_tema.cores_efetivas(dados)
            fx_tema.problemas(dados)
            levantou = False
        except Exception as erro:  # noqa: BLE001
            levantou, ler_ok, efetivas = True, None, {}
            print(f"    levantou {type(erro).__name__} com {dados[:20]!r}")
        checa(not levantou, f"ler/cores_efetivas/problemas nao levantam com {dados[:24]!r}")
        checa(len(efetivas) == 12 or dados in (b"",), f"cores efetivas completam com o Office ({dados[:16]!r})")
    ent = (b'<?xml version="1.0"?><!DOCTYPE a:theme [<!ENTITY x SYSTEM "file:///C:/Windows/win.ini">]>'
           b'<a:theme xmlns:a="' + A.encode() + b'"><a:themeElements><a:clrScheme name="&x;">'
           b'</a:clrScheme></a:themeElements></a:theme>')
    info = fx_tema.ler(ent)
    checa(info is None or "[fonts]" not in (info.nome_cores or ""),
          "entidade externa nao e' resolvida")
    checa_levanta(ValueError, lambda: fx_tema.com_cores(b"nao e' xml", "x", mod.CORES_DO_OFFICE),
                  "com_cores em tema ilegivel levanta ValueError (quem chama trata)")
    checa(bool(fx_tema.problemas(b"nao e' xml")), "o validador acusa tema ilegivel")
    checa_igual(fx_tema.validar({}), [], "pacote sem tema: nada a acusar")
    checa(bool(fx_tema.validar({"word/theme/theme1.xml": b"lixo"})),
          "contraprova: pacote com tema ilegivel e' acusado")
    # um tema esquisito de outro programa (sem fmtScheme) nao pode impedir o salvar
    esquisito = (b'<?xml version="1.0"?><a:theme xmlns:a="' + A.encode() + b'" name="x"><a:themeElements>'
                 b'<a:fontScheme name="f"><a:majorFont><a:latin typeface="A"/></a:majorFont>'
                 b'<a:minorFont><a:latin typeface="B"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>')
    checa_igual(fx_tema.validar({"word/theme/theme1.xml": esquisito}), [],
                "tema esquisito mas legivel nao bloqueia o salvar")


def testar_ordem_e_validador() -> None:
    secao("pacote gravado: ordem.validar limpo; e acusa o tema quebrado")
    docx = _docx()
    checa_igual(ordem.validar(_partes(docx)), [], "o .docx de partida e' valido")
    partes = _partes(docx)
    sem_tipo = dict(partes)
    sem_tipo["[Content_Types].xml"] = re.sub(rb'<Override PartName="/word/theme/theme1.xml"[^>]*/>', b"",
                                             partes["[Content_Types].xml"])
    achados = ordem.validar(sem_tipo)
    checa(any("theme" in a for a in achados) and sem_tipo["[Content_Types].xml"] != partes["[Content_Types].xml"],
          f"contraprova: tema sem tipo de conteudo e' acusado ({achados[:1]})")
    estranho = dict(partes)
    estranho["word/theme/theme1.xml"] = b"<outro/>"
    checa_igual(ordem.validar(estranho), [], "tema de raiz estranha (de outro programa) nao bloqueia o salvar")
    modelo, _ = ler_docx(docx)
    checa(modelo.estilos is not None and modelo.estilos.tema_original is not None,
          "o tema do arquivo chega ao catalogo")
    volta = escrever(modelo)
    checa_igual(ordem.validar(_partes(volta)), [], "ler e gravar sem editar: valido")
    checa_igual(_c14n(_partes(volta)["word/theme/theme1.xml"]),
                _c14n(_partes(docx)["word/theme/theme1.xml"]), "o tema sem edicao volta igual (c14n)")


# -- janela ----------------------------------------------------------------------------------------

def testar_aplicar_cores_e_fontes() -> None:
    secao("aplicar Cores e Fontes: tela, desfazer em um passo, salvar e reabrir")
    j = _janela(_docx())
    p = j.painel
    antes = ed.atual(p)
    checa(antes.tem_tema and antes.esquema == "office" and antes.par == "office",
          f"o documento comeca no tema Office ({antes.esquema}, {antes.par})")
    cor_titulo_antes = _cor_do_bloco(j, 0)
    cor_titulo_esperada = _cor_do_titulo(antes.cores)
    checa(mod.quase_igual(cor_titulo_antes, cor_titulo_esperada),
          f"o Titulo 1 comeca com accent1+BF do tema ({cor_titulo_antes} / {cor_titulo_esperada})")
    cor_literal = _cor_do_bloco(j, 2, 1)
    checa_igual(cor_literal, "FF0000", "o trecho com cor literal esta' vermelho")
    modificado_antes = p.documento_corpo().isModified()

    verde = mod.esquema_de_cores("verde")
    mudou, _msg = ed.aplicar(p, esquema=verde)
    checa(mudou, "aplicar Cores devolve mudou=True")
    cores_novas = ed.atual(p).cores
    checa_igual(cores_novas["accent1"], verde.cores["accent1"], "o documento tem as cores novas")
    cor_titulo_depois = _cor_do_bloco(j, 0)
    checa(mod.quase_igual(cor_titulo_depois, _cor_do_titulo(cores_novas)),
          f"o Titulo 1 mudou na tela para o accent1+BF novo ({cor_titulo_depois})")
    checa(not mod.quase_igual(cor_titulo_depois, cor_titulo_antes), "contraprova: a cor mudou de fato")
    checa_igual(_cor_do_bloco(j, 2, 1), "FF0000", "a cor literal NAO mudou")
    checa(p.documento_corpo().isModified(), "o documento fica alterado")
    ed.aplicar(p, par=mod.par_de_fontes("georgia"))
    checa_igual(_fonte_do_bloco(j, 0), "Georgia", "o Titulo 1 passou a usar a fonte de titulo nova")
    checa(_fonte_do_bloco(j, 1) == "Georgia", "o texto normal passou a usar a fonte de corpo nova")
    checa(ed.atual(p).par == "georgia", "o par novo e' reconhecido")

    # desfazer: um passo por aplicacao
    p.undo()
    checa(ed.atual(p).par == "office" and ed.atual(p).esquema == "verde",
          "um desfazer tira so' as fontes")
    checa(_fonte_do_bloco(j, 0) != "Georgia", "e a fonte da tela volta")
    p.undo()
    checa(ed.atual(p).esquema == "office", "o segundo desfazer tira as cores")
    checa(mod.quase_igual(_cor_do_bloco(j, 0), cor_titulo_antes), "e a cor do titulo volta na tela")
    checa_igual(_cor_do_bloco(j, 2, 1), "FF0000", "cor literal intacta depois do desfazer")
    p.redo()
    p.redo()
    checa(ed.atual(p).esquema == "verde" and ed.atual(p).par == "georgia", "refazer traz tudo de volta")

    # sem mudanca: nada e' gravado
    p.documento_corpo().setModified(False)
    mudou, msg = ed.aplicar(p, esquema=verde)
    checa(not mudou and not p.documento_corpo().isModified(),
          f"aplicar o que ja' vale nao suja o documento ({msg})")
    checa_igual(ed.aplicar(p), (False, "Nada a aplicar."), "sem nada pedido: nada a aplicar")

    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp)
    partes = _partes(gravado)
    checa_igual(ordem.validar(partes), [], "o gravado passa no validador de ordem")
    info = fx_tema.ler(partes["word/theme/theme1.xml"])
    checa_igual(info.cores, verde.cores, "o theme1.xml gravado tem as cores novas")
    checa((info.titulo, info.corpo) == ("Georgia", "Georgia"), "e as fontes novas")
    estilos = partes["word/styles.xml"].decode("utf-8")
    achou = re.search(r'<w:style [^>]*w:styleId="Ttulo1".*?</w:style>', estilos, re.S).group(0)
    cor = re.search(r'<w:color w:val="([0-9A-Fa-f]{6})" w:themeColor="accent1" w:themeShade="BF"', achou)
    checa(cor is not None and mod.quase_igual(cor.group(1), _cor_do_titulo(verde.cores)),
          f"a cor em cache do Titulo 1 no styles.xml acompanha o tema ({cor.group(1) if cor else None})")
    checa('w:asciiTheme="majorHAnsi"' in achou, "o estilo continua apontando para a fonte do tema")
    documento = partes["word/document.xml"].decode("utf-8")
    checa('w:val="FF0000"' in documento, "a cor literal continua no documento gravado")
    # reabrir
    relido, _ = ler_docx(gravado)
    fx_info = fx_tema.ler(relido.estilos.tema_original)
    checa_igual(fx_info.cores, verde.cores, "reabrir: o tema do arquivo e' o novo")
    j2 = _janela(gravado)
    checa(ed.atual(j2.painel).esquema == "verde" and ed.atual(j2.painel).par == "georgia",
          "reabrir na janela: o tema novo e' reconhecido")
    checa(mod.quase_igual(_cor_do_bloco(j2, 0), _cor_do_titulo(verde.cores)),
          "reabrir: o titulo sai na cor nova")
    _fechar(j2)
    # o salvar seguinte sem editar e' estavel
    segundo = escrever(relido)
    checa_igual(_c14n(_partes(segundo)["word/theme/theme1.xml"]), _c14n(partes["word/theme/theme1.xml"]),
                "salvar de novo: o tema nao muda (c14n)")
    _fechar(j)


def testar_tema_completo() -> None:
    secao("Tema: cores e fontes juntas, em um passo")
    j = _janela(_docx())
    p = j.painel
    t = mod.tema_pela_chave("poente")
    mudou, _ = ed.aplicar(p, mod.esquema_de_cores(t.cores), mod.par_de_fontes(t.fontes))
    checa(mudou, "aplicar o tema devolve mudou=True")
    agora = ed.atual(p)
    checa(agora.esquema == t.cores and agora.par == t.fontes, "cores e fontes do tema valem juntas")
    p.undo()
    checa(ed.atual(p).esquema == "office" and ed.atual(p).par == "office",
          "UM desfazer volta cores e fontes juntas")
    p.redo()
    checa(ed.atual(p).esquema == t.cores, "refazer reaplica o tema")
    _fechar(j)


def testar_documento_sem_tema() -> None:
    secao("documento sem theme1.xml: o tema nasce com relacao e tipo, sem perder partes")
    docx = _docx(com_tema=False)
    antes = _partes(docx)
    checa("word/theme/theme1.xml" not in antes, "partida: sem theme1.xml")
    j = _janela(docx)
    p = j.painel
    checa(not ed.atual(p).tem_tema, "a janela sabe que nao ha tema")
    mudou, _ = ed.aplicar(p, esquema=mod.esquema_de_cores("laranja"))
    checa(mudou, "aplicar cores num documento sem tema funciona")
    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp)
    partes = _partes(gravado)
    checa("word/theme/theme1.xml" in partes, "o theme1.xml foi criado")
    checa_igual(fx_tema.ler(partes["word/theme/theme1.xml"]).cores,
                mod.esquema_de_cores("laranja").cores, "com as cores pedidas")
    checa_igual(fx_tema.problemas(partes["word/theme/theme1.xml"]), [], "e valido")
    rels = partes["word/_rels/document.xml.rels"].decode("utf-8")
    checa("relationships/theme" in rels and "theme/theme1.xml" in rels, "a relacao do tema existe")
    ct = partes["[Content_Types].xml"].decode("utf-8")
    checa(fx.CT_TEMA in ct and "/word/theme/theme1.xml" in ct, "o tipo de conteudo do tema existe")
    faltando = [n for n in antes if n not in partes]
    checa_igual(faltando, [], "nenhuma parte do arquivo original se perdeu")
    checa_igual(ordem.validar(partes), [], "o pacote passa no validador de ordem")
    relido, _ = ler_docx(gravado)
    checa(relido.estilos.tema_original is not None, "reabrir: o documento agora tem tema")
    _fechar(j)
    # contraprova: sem a relacao ou o tipo, o validador de pacote acusaria; confere que nao falta nenhum
    sem_rel = dict(partes)
    sem_rel["word/_rels/document.xml.rels"] = re.sub(rb"<Relationship [^>]*theme[^>]*/>", b"",
                                                      partes["word/_rels/document.xml.rels"])
    checa(sem_rel["word/_rels/document.xml.rels"] != partes["word/_rels/document.xml.rels"],
          "contraprova: a relacao do tema estava mesmo no arquivo")


def testar_tema_do_word_sem_cores() -> None:
    secao("tema do Word sem clrScheme (so' fontes): troca sem levantar")
    j = _janela(_docx(tema=fx.TEMA_DO_WORD.encode("utf-8")))
    p = j.painel
    try:
        resultado = ed.aplicar(p, esquema=mod.esquema_de_cores("azul"))
        erro = None
    except Exception as exc:  # noqa: BLE001
        resultado, erro = None, exc
    checa(erro is None, f"aplicar cores num tema sem clrScheme nao levanta ({erro!r})")
    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp)
    checa_igual(ordem.validar(_partes(gravado)), [], "e o gravado e' valido")
    _fechar(j)


def testar_arquivo_hostil() -> None:
    secao("arquivo hostil: tema de lixo, tema com entidade, tema com imagem")
    casos = {
        "lixo": b"isto nao e' xml \x00\x01",
        "entidade": (b'<?xml version="1.0"?><!DOCTYPE a:theme [<!ENTITY x "AAAA">]><a:theme xmlns:a="'
                     + A.encode() + b'"><a:themeElements><a:clrScheme name="&x;"/></a:themeElements></a:theme>'),
        "raiz errada": b'<?xml version="1.0"?><w:document xmlns:w="' + W.encode() + b'"/>',
        "vazio": b"",
    }
    for rotulo, dados in casos.items():
        if rotulo in ("lixo", "entidade", "vazio"):
            # XML que nao abre ou com DOCTYPE: o leitor recusa o arquivo com o erro tipado
            # (ErroDocx), que a janela mostra como "arquivo invalido"; nunca outra excecao.
            checa_levanta(ErroDocx, ler_docx, f"tema '{rotulo}': o leitor recusa com ErroDocx", _docx(tema=dados))
            continue
        try:
            j = _janela(_docx(tema=dados))
            p = j.painel
            for chamada in (lambda: ed.atual(p),
                            lambda: ed.aplicar(p, esquema=mod.esquema_de_cores("roxo")),
                            lambda: ed.aplicar(p, par=mod.par_de_fontes("arial"))):
                chamada()
            with pasta_temporaria() as tmp:
                gravado = _gravar(j, tmp)
            ordem.validar(_partes(gravado))
            _fechar(j)
            levantou = None
        except Exception as erro:  # noqa: BLE001
            levantou = erro
        checa(levantou is None, f"tema '{rotulo}': abrir, aplicar e salvar nao levantam ({levantou!r})")


# -- comandos e faixa ------------------------------------------------------------------------------

def testar_comandos() -> None:
    secao("comandos da aba Design chegam ao controle; nenhum e' somente-leitura")
    ids = [i for i, _t, _d in design_acoes.definicoes()]
    checa(len(ids) >= 20, f"os comandos novos estao no catalogo ({len(ids)})")
    registrados = {d.id for d in comandos.DEFINICOES}
    checa(all(i in registrados for i in ids), "cada comando novo esta' em comandos.DEFINICOES")
    checa(not [i for i in ids if i in protecao.LEITURA],
          "nenhum comando de edicao do Design esta' em protecao.LEITURA")
    contra = [i for i in ("copiar", "localizar") if i in protecao.LEITURA]
    checa(bool(contra), "contraprova: o conjunto LEITURA tem comandos de leitura mesmo")
    j = _janela(_docx())
    c = j.comandos
    for i in ids:
        a = c.acao(i)
        checa(bool(a.text()) and bool(a.toolTip()), f"acao {i}: texto e dica")
    p = j.painel
    recados = []
    j.design._recado = recados.append
    c.acao("cores_verde").trigger()
    checa_igual(ed.atual(p).esquema, "verde", "o comando cores_verde aplica o esquema")
    c.acao("fontes_georgia").trigger()
    checa_igual(ed.atual(p).par, "georgia", "o comando fontes_georgia aplica o par")
    c.acao("tema_office").trigger()
    checa(ed.atual(p).esquema == "office" and ed.atual(p).par == "office", "o comando do tema aplica os dois")
    checa(len(recados) == 3, f"cada comando deixa um recado na barra ({len(recados)})")
    c.acao("tema_office").trigger()
    checa(recados[-1] == "O documento já usa este tema.", "repetir o tema avisa que ja' vale")
    _fechar(j)


def testar_tema_opaco() -> None:
    secao("tema ligado a imagem (opaco): preservado como veio, nunca trocado")
    partes = _partes(_docx())
    partes["word/theme/_rels/theme1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships/image" Target="../media/fundo.png"/></Relationships>').encode("utf-8")
    partes["word/media/fundo.png"] = fx.png(4, 4, (10, 20, 30))
    partes["[Content_Types].xml"] = partes["[Content_Types].xml"].replace(
        b"</Types>", b'<Override PartName="/word/media/fundo.png" ContentType="image/png"/></Types>')
    docx = fx.montar(partes)
    j = _janela(docx)
    avisos = []
    j.design._avisar = lambda titulo, texto: avisos.append(texto)
    j.design._recado = lambda texto: None
    checa(not ed.atual(j.painel).tem_tema, "o EditDoc nao editou este tema (ficou como parte opaca)")
    j.painel.documento_corpo().setModified(False)
    for comando in ("cores_verde", "fontes_georgia", "tema_poente"):
        j.comandos.acao(comando).trigger()
    checa_igual(len(avisos), 3, "cada tentativa de trocar mostra o aviso")
    checa(avisos and "não foi alterado" in avisos[0], "o aviso diz que o documento nao foi alterado")
    checa(not j.painel.documento_corpo().isModified(), "o documento nao ficou alterado")
    with pasta_temporaria() as tmp:
        gravado = _gravar(j, tmp)
    saida = _partes(gravado)
    checa_igual(saida.get("word/theme/theme1.xml"), partes["word/theme/theme1.xml"],
                "o theme1.xml sai byte a byte como entrou")
    checa_igual(saida.get("word/media/fundo.png"), partes["word/media/fundo.png"],
                "a imagem ligada ao tema nao se perdeu")
    checa_igual(ordem.validar(saida), [], "e o pacote sai valido")
    # contraprova: o mesmo documento sem a relacao propria do tema e' editavel
    j2 = _janela(_docx())
    j2.design._avisar = lambda titulo, texto: avisos.append(texto)
    j2.design._recado = lambda texto: None
    j2.comandos.acao("cores_verde").trigger()
    checa_igual(ed.atual(j2.painel).esquema, "verde", "contraprova: o tema comum e' trocado")
    checa_igual(len(avisos), 3, "e nao mostra aviso nenhum")
    _fechar(j2)
    _fechar(j)


def _cortados(j) -> list[str]:
    faixa = j.faixa
    largura = faixa.width()
    saida = []
    for tipo in (QToolButton, QComboBox, QFontComboBox, QLabel):
        for widget in faixa.findChildren(tipo):
            if not widget.isVisibleTo(faixa):
                continue
            inicio = widget.mapTo(faixa, QPoint(0, 0))
            caixa = QRect(inicio, widget.size())
            if caixa.left() < 0 or caixa.right() > largura \
                    or widget.width() < widget.minimumSizeHint().width():
                rotulo = widget.text() if isinstance(widget, (QToolButton, QLabel)) else ""
                saida.append(f"{type(widget).__name__}:{rotulo or widget.objectName()}")
    return saida


def testar_faixa() -> None:
    secao("faixa: aba Design depois de Inserir, recolhimento de 1920 a 820 px, sem corte")
    from editdoc.interface import faixa as mod_faixa
    abas = list(mod_faixa.ABAS)
    checa(abas.index("Design") == abas.index("Inserir") + 1 and abas.index("Design") + 1 == abas.index("Layout"),
          "Design vem depois de Inserir e antes de Layout")
    checa(abas.index("Design") > 0 and "Design" in abas, "contraprova: a lista tem mesmo a aba Design")
    j = _janela(_docx())
    faixa = j.faixa
    checa("Design" in faixa.abas_visiveis(), "a aba aparece na faixa")
    resultados = {}
    for largura in (1920, 1400, 1200, 1000, 820):
        j.resize(largura, 800)
        faixa.mostrar_aba("Design") if hasattr(faixa, "mostrar_aba") else \
            faixa._abas.setCurrentIndex(abas.index("Design"))
        drenar_eventos()
        cortados = _cortados(j)
        checa(not cortados, f"Design em {largura} px: nada cortado ({cortados})")
        resultados[largura] = list(faixa.recolhidos())
    checa(not any(resultados[1920]), "em 1920 px os grupos do Design estao expandidos")
    checa(any(resultados[820]), "em 820 px pelo menos um grupo do Design recolheu")
    # a aba Pagina Inicial: o grupo da fonte nao recolhe
    faixa._abas.setCurrentIndex(0)
    j.resize(820, 800)
    drenar_eventos()
    checa(not faixa.recolhidos()[1], "Pagina Inicial em 820 px: o grupo Fonte continua expandido")
    j.resize(1920, 800)
    faixa._abas.setCurrentIndex(abas.index("Design"))
    drenar_eventos()
    nomes = {b.accessibleName() for b in faixa.findChildren(QToolButton) if b.isVisibleTo(faixa)}
    for esperado in ("Temas", "Cores", "Fontes", "Cor da Página"):
        checa(esperado in nomes, f"botao '{esperado}' com nome acessivel na aba")
    checa("" not in {b.accessibleName() or b.text() for b in faixa.findChildren(QToolButton)
                     if b.isVisibleTo(faixa)}, "nenhum botao visivel sem nome")
    from editdoc.interface.dicas_teclas import LETRAS_DAS_ABAS
    checa_igual(LETRAS_DAS_ABAS.get("Design"), "G", "a aba tem a letra G nas dicas de tecla")
    checa_igual(len(set(LETRAS_DAS_ABAS.values())), len(LETRAS_DAS_ABAS), "letras das abas sem repeticao")
    # contraprova do detector: uma faixa de 420 px tem de ser acusada
    faixa.setFixedWidth(420)
    drenar_eventos()
    checa(bool(_cortados(j)), "contraprova: faixa de 420 px e' acusada como cortada")
    faixa.setMinimumWidth(0)
    faixa.setMaximumWidth(16777215)
    _fechar(j)


def main() -> int:
    testar_galerias()
    testar_tint_e_shade()
    testar_tema_padrao()
    testar_trocar_no_arquivo()
    testar_tema_hostil()
    testar_ordem_e_validador()
    testar_aplicar_cores_e_fontes()
    testar_tema_completo()
    testar_documento_sem_tema()
    testar_tema_do_word_sem_cores()
    testar_arquivo_hostil()
    testar_tema_opaco()
    testar_comandos()
    testar_faixa()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
