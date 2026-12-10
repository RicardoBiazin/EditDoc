"""Verificar acessibilidade do DOCUMENTO (0.1.45) e Texto alternativo.

Nao confundir com `teste_acessibilidade.py`, que cobre a acessibilidade da INTERFACE.

- sem Qt: contraste WCAG, texto de hiperlink, titulos que pulam, catalogo de problemas;
- XML: ler e gravar o texto alternativo de forma e caixa (descr do wp:docPr, alt do VML), a marca
  "decorativa" (adec:decorative), a imagem decorativa que volta do .docx;
- verificacao no painel: cada regra acusa o caso proposital e NAO acusa o caso certo (contraprova);
  teto de achados; fatias que nao travam (um documento grande anda em passos de ~10 ms);
- janela: o painel lateral, os tres grupos, o clique leva ao ponto, o botao Adicionar texto
  alternativo, o dialogo (trocado: nada modal), um passo de desfazer, protecao, atualizar depois da
  correcao, o menu de contexto, o botao da aba Revisao.
"""

from __future__ import annotations

import time

from ajudantes import (checa, checa_igual, drenar_eventos, preparar_qt, pular, resumir, secao,
                       usar_fonte_windows)
import fixtures_docx as fx

if not preparar_qt():
    raise SystemExit(pular("PySide6 nao esta instalado neste venv"))

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QTextCursor  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import acessibilidade_doc as ed_ver  # noqa: E402
from editdoc.edicao import texto_alternativo as ed_alt  # noqa: E402
from editdoc.formato_docx import texto_alternativo as fx_alt  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface import dialogo_texto_alternativo  # noqa: E402
from editdoc.interface.faixa import ABA_REVISAO, ABAS  # noqa: E402
from editdoc.interface.janela_principal import JanelaPrincipal  # noqa: E402
from editdoc.modelo import acessibilidade_doc as mod  # noqa: E402
from editdoc.modelo import protecao  # noqa: E402
from editdoc.modelo.documento import (Celula, Documento, Link, Linha, Paragrafo, Run,  # noqa: E402
                                      Tabela)


def _janela(modelo: Documento | None = None):
    usar_fonte_windows(9)
    janela = JanelaPrincipal(configuracao.padrao())
    janela.resize(1200, 800)
    janela.show()
    if modelo is not None:
        janela.carregar(modelo, [], None)
    janela.painel.setFocus()
    drenar_eventos()
    janela.painel.viewport().grab()
    return janela


def _fechar(janela) -> None:
    janela.painel.sair_da_faixa()
    janela.painel.documento_corpo().setModified(False)
    janela.close()


def _p(texto: str = "", **kw) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)] if texto else [], **kw)


def _verificar(janela, titulo: str = "Documento de teste", idioma: bool | None = True):
    return ed_ver.verificar(janela.painel, titulo, idioma)


def _codigos(resultado) -> list[str]:
    return [p.codigo for p in resultado.problemas]


MARCA = "ZZMARCA"


def _marcar(doc) -> None:
    """Uma edicao comum no fim: o passo de desfazer de antes. Um unico undo depois da gravacao
    tem de tirar so' a gravacao e deixar esta."""
    c = QTextCursor(doc)
    c.movePosition(QTextCursor.MoveOperation.End)
    c.insertText(MARCA)


def _um_desfazer(janela, o_que: str) -> None:
    """Um undo desfaz a gravacao inteira e so' ela (a marca de `_marcar` continua); o redo volta."""
    painel = janela.painel
    painel.undo()
    drenar_eventos()
    checa(MARCA in painel.document().toPlainText(), f"{o_que}: um undo deixa a edicao de antes")
    painel.redo()
    drenar_eventos()


def _cel(texto: str = "", **kw) -> Celula:
    return Celula(blocos=[_p(texto)], **kw)


def _tabela(linhas: int = 2, colunas: int = 2, cabecalho: bool = True, mesclar: bool = False,
            extras: str | None = None) -> Tabela:
    rows = []
    for r in range(linhas):
        celulas = [_cel(f"c{r}{c}") for c in range(colunas)]
        if mesclar and r == 0:
            celulas = [_cel("mesclada", colunas=colunas)]
        rows.append(Linha(celulas=celulas, cabecalho=cabecalho and r == 0))
    t = Tabela(colunas_tw=[3000] * colunas, linhas=rows)
    if extras is not None:
        t.extras = extras
    return t


# -- sem Qt ----------------------------------------------------------------------------------

def testar_modelo() -> None:
    secao("modelo sem Qt: contraste, hiperlink, titulos, catalogo")
    preto, branco = (0, 0, 0), (255, 255, 255)
    checa_igual(round(mod.razao_de_contraste(preto, branco), 2), 21.0, "preto sobre branco: 21 para 1")
    checa_igual(round(mod.razao_de_contraste(branco, branco), 2), 1.0, "cores iguais: 1 para 1")
    checa(mod.contraste_baixo((0xDD, 0xDD, 0xDD), branco), "cinza claro sobre branco e' contraste baixo")
    checa(not mod.contraste_baixo((0x76, 0x76, 0x76), branco), "#767676 sobre branco passa (4,54)")
    checa(not mod.contraste_baixo(None, branco), "sem a cor do texto declarada: nao acusa")
    checa(not mod.contraste_baixo((0xDD, 0xDD, 0xDD), None), "sem o fundo declarado: nao acusa")
    checa(mod.cor_valida("FF00AA") and not mod.cor_valida("XYZ"), "cor_valida")

    for ruim in ("clique aqui", "Clique Aqui.", "  saiba   mais ", "http://exemplo.invalid/x",
                 "www.exemplo.invalid", "https://a.invalid/b?c=d", "leia mais"):
        checa(mod.texto_de_link_ruim(ruim), f"link ruim: {ruim!r}")
    for bom in ("Relatório anual de 2025", "Manual do usuário", "", "aqui vai o resumo do projeto",
                "Veja a página sobre acessibilidade"):
        checa(not mod.texto_de_link_ruim(bom), f"link bom: {bom!r}")

    checa_igual(mod.titulos_que_pulam([0, 1, 2, 1, 0]), [], "sem salto: nada")
    checa_igual(mod.titulos_que_pulam([0, 2]), [1], "Titulo 1 para Titulo 3 pula")
    checa_igual(mod.titulos_que_pulam([1, 3, 3, 0, 2]), [1, 4], "varios saltos")
    checa_igual(mod.titulos_que_pulam([2]), [], "o primeiro titulo nao conta")

    secao("catalogo: todo codigo tem gravidade, titulo e como corrigir, com acentos")
    for codigo, (gravidade, titulo, como) in mod.CATALOGO.items():
        checa(gravidade in mod.GRAVIDADES and titulo and como, f"catalogo completo: {codigo}")
    checa_igual(mod.CATALOGO[mod.IMAGEM_SEM_TEXTO][0], mod.ERRO, "imagem sem texto: Erro")
    checa_igual(mod.CATALOGO[mod.TABELA_SEM_CABECALHO][0], mod.ERRO, "tabela sem cabecalho: Erro")
    checa_igual(mod.CATALOGO[mod.FONTE_PEQUENA][0], mod.DICA, "fonte pequena: Dica")
    checa_igual(mod.CATALOGO[mod.CABECALHO_RODAPE][0], mod.DICA, "texto no cabecalho: Dica")
    checa(any(not c.isascii() for _g, t, _c in mod.CATALOGO.values() for c in t),
          "o texto de tela tem acentos (pt-BR)")
    ordenados = mod.por_gravidade([mod.Problema(mod.FONTE_PEQUENA, 5),
                                   mod.Problema(mod.IMAGEM_SEM_TEXTO, 9),
                                   mod.Problema(mod.IMAGEM_SEM_TEXTO, 2),
                                   mod.Problema(mod.LINK_RUIM, 1)])
    checa_igual([p.codigo for p in ordenados[mod.ERRO]], [mod.IMAGEM_SEM_TEXTO] * 2, "grupo Erro")
    checa_igual([p.pos for p in ordenados[mod.ERRO]], [2, 9], "na ordem do documento")
    checa_igual(len(ordenados[mod.AVISO]), 1, "grupo Aviso")
    checa_igual(len(ordenados[mod.DICA]), 1, "grupo Dica")


# -- XML do texto alternativo ----------------------------------------------------------------

def _objetos_do_docx(corpo: str):
    modelo, _a = ler(fx.docx_com_corpo_de_objetos(corpo))
    return modelo


def testar_xml() -> None:
    secao("XML: texto alternativo da caixa (DrawingML + VML), da forma e a marca decorativa")
    caixa = fx.caixa_de_texto().encode("utf-8")
    forma = fx.forma_sem_texto().encode("utf-8")
    ns = (b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          b'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
          b'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
          b'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
          b'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
          b'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" '
          b'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
          b'xmlns:w10="urn:schemas-microsoft-com:office:word" '
          b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
    # So' o w:r interessa: o leitor guarda o w:r de cada objeto; aqui o teste usa o w:r direto.
    xml_caixa = ns.replace(b"w:document", b"w:r").replace(b">", b">", 1)[:-1]
    xml_caixa = caixa.replace(b"<w:r>", xml_caixa + b">", 1)
    atual = fx_alt.ler(xml_caixa)
    checa(atual is not None and atual.descricao == "" and not atual.decorativa,
          "caixa do Word sem descr: texto vazio e nao decorativa")
    novo = fx_alt.com_texto(xml_caixa, "Caixa com o aviso do rodapé", False)
    lido = fx_alt.ler(novo)
    checa_igual(lido.descricao, "Caixa com o aviso do rodapé", "o descr volta lido")
    checa(b'descr="Caixa com o aviso do rod' in novo, "descr no wp:docPr do DrawingML")
    checa(b'alt="Caixa com o aviso do rod' in novo, "alt na forma VML do mc:Fallback")
    checa(novo.count(b"descr=") == 1, "so' um wp:docPr recebe o descr")
    deco = fx_alt.com_texto(novo, "isto some", True)
    lido = fx_alt.ler(deco)
    checa(lido.decorativa and lido.descricao == "", "decorativa: descr vazio e extensao ligada")
    checa(b'descr=""' in deco and b"C183D7F6-B498-43B3-948B-1728B52AA6E4" in deco
          and b"decorative" in deco, "a extensao adec:decorative do Word 365 no docPr")
    checa(b"alt=" not in deco, "decorativa tira o alt do VML")
    de_volta = fx_alt.com_texto(deco, "voltou a ter texto", False)
    checa(b"decorative" not in de_volta and b"extLst" not in de_volta,
          "tirar a marca decorativa tira a extensao (e o extLst vazio)")
    checa(fx_alt.ler(de_volta).descricao == "voltou a ter texto", "e o texto novo fica")
    vazio = fx_alt.com_texto(novo, "", False)
    checa(b"descr=" not in vazio and b"alt=" not in vazio, "texto vazio nao grava descr nem alt")
    longo = fx_alt.com_texto(xml_caixa, "x" * 5000, False)
    checa_igual(len(fx_alt.ler(longo).descricao), fx_alt.TEXTO_MAXIMO, "limite de 2000 caracteres")
    sujo = fx_alt.com_texto(xml_caixa, "a\x00b\x07c", False)
    checa_igual(fx_alt.ler(sujo).descricao, "abc", "caractere de controle nao vai para o XML")

    xml_forma = ns.replace(b"w:document", b"w:r")[:-1] + b">"
    xml_forma = forma.replace(b"<w:r>", xml_forma, 1)
    checa(fx_alt.ler(xml_forma) is not None and fx_alt.ler(xml_forma).descricao == "",
          "forma sem texto: leitura vazia")
    checa(fx_alt.ler(b"<w:r xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>"
                     b"<w:t>x</w:t></w:r>") is None, "XML sem desenho nem forma: sem alvo")
    checa(fx_alt.ler(b"nao e' xml") is None, "XML ilegivel: None, sem excecao")

    secao("imagem na linha: a marca decorativa vai e volta pelo .docx (leitor e escritor)")
    imagem = fx.imagem(descricao="")
    imagem.decorativa = True
    doc = Documento(paragrafos=[Paragrafo(runs=[Run("a "), fx.run_de_imagem(imagem)])]) \
        if hasattr(fx, "run_de_imagem") else None
    if doc is None:
        from editdoc.modelo.documento import CARACTERE_OBJETO
        doc = Documento(paragrafos=[Paragrafo(runs=[Run("a "), Run(CARACTERE_OBJETO, imagem=imagem)])])
    docx = fx.bytes_de(doc)
    partes = fx.partes_de(docx)
    corpo = partes["word/document.xml"]
    checa(b'descr=""' in corpo and b"decorative" in corpo, "o .docx traz descr vazio e a extensao")
    lido, _avisos = ler(docx)
    runs = [r for p in lido.paragrafos for r in p.runs if r.imagem is not None]
    checa(len(runs) == 1 and runs[0].imagem.decorativa and runs[0].imagem.descricao == "",
          "o leitor traz a imagem decorativa de volta")
    comum = fx.imagem(descricao="Gráfico de barras")
    doc2 = Documento(paragrafos=[Paragrafo(runs=[Run("a "), Run(
        __import__("editdoc.modelo.documento", fromlist=["x"]).CARACTERE_OBJETO, imagem=comum)])])
    corpo2 = fx.partes_de(fx.bytes_de(doc2))["word/document.xml"]
    checa(b"decorative" not in corpo2 and "Gráfico de barras".encode() in corpo2,
          "imagem comum: texto alternativo sim, extensao nao")


# -- verificacao no painel ---------------------------------------------------------------------

def _modelo_cheio() -> Documento:
    """Um documento com um caso de cada regra e, ao lado, o caso certo da mesma regra."""
    from editdoc.modelo.documento import CARACTERE_OBJETO
    sem_alt = fx.imagem(descricao="")
    com_alt = fx.imagem(descricao="Logotipo da empresa")
    deco = fx.imagem(descricao="")
    deco.decorativa = True
    return Documento(titulo="Relatório", paragrafos=[
        _p("Introdução", estilo="Heading1"),
        Paragrafo(runs=[Run("Sem texto: "), Run(CARACTERE_OBJETO, imagem=sem_alt)]),
        Paragrafo(runs=[Run("Com texto: "), Run(CARACTERE_OBJETO, imagem=com_alt)]),
        Paragrafo(runs=[Run("Decorativa: "), Run(CARACTERE_OBJETO, imagem=deco)]),
        _p("Detalhes", estilo="Heading3"),          # Titulo 1 -> Titulo 3: pula
        _p("Seção correta", estilo="Heading2"),      # 3 -> 2: sobe, nao pula
        _p(""), _p(""), _p(""), _p("Depois de três vazios"),
        _p(""), _p(""), _p("Só dois vazios"),
        Paragrafo(runs=[Run("Texto de 8 pt", tamanho_meio_pt=16),
                        Run(" e de 11 pt", tamanho_meio_pt=22)]),
        Paragrafo(runs=[Run("cinza claro", cor_hex="DDDDDD")], extras=None),
        Paragrafo(runs=[Run("Veja "), Run("clique aqui", link=Link(url="https://exemplo.invalid/a")),
                        Run(" e "), Run("https://exemplo.invalid/b",
                                        link=Link(url="https://exemplo.invalid/b")),
                        Run(" e "), Run("o relatório anual",
                                        link=Link(url="https://exemplo.invalid/c"))]),
        _tabela(2, 2, cabecalho=False),
        _tabela(2, 2, cabecalho=True),
        _tabela(2, 3, cabecalho=True, mesclar=True),
        _p("Fim"),
    ])


def testar_verificacao() -> None:
    secao("verificacao no painel: um caso de cada regra e a contraprova do caso certo")
    janela = _janela(_modelo_cheio())
    try:
        res = _verificar(janela)
        c = _codigos(res)
        checa_igual(c.count(mod.IMAGEM_SEM_TEXTO), 1,
                    "so' a imagem SEM texto e SEM marca decorativa e' acusada (3 imagens no documento)")
        checa_igual(c.count(mod.TITULO_PULA_NIVEL), 1, "Titulo 1 -> Titulo 3 acusa; 3 -> 2 nao")
        pulo = next(p for p in res.problemas if p.codigo == mod.TITULO_PULA_NIVEL)
        checa("Detalhes" in pulo.detalhe and "Título 1" in pulo.detalhe and "Título 3" in pulo.detalhe,
              "o detalhe do titulo diz o texto e os niveis")
        checa_igual(c.count(mod.LINHAS_VAZIAS), 1,
                    "3 vazios seguidos acusam; 2 vazios seguidos nao")
        vazios = next(p for p in res.problemas if p.codigo == mod.LINHAS_VAZIAS)
        checa("3 parágrafos" in vazios.detalhe, "o detalhe conta os vazios")
        checa_igual(c.count(mod.FONTE_PEQUENA), 1, "8 pt acusa; 11 pt no mesmo paragrafo nao")
        checa_igual(c.count(mod.LINK_RUIM), 2, "clique aqui e URL crua acusam; texto claro nao")
        checa_igual(c.count(mod.TABELA_SEM_CABECALHO), 1, "so' a tabela sem linha de cabecalho")
        checa_igual(c.count(mod.TABELA_SEM_TEXTO), 3, "as tres tabelas estao sem texto alternativo")
        checa_igual(c.count(mod.TABELA_MESCLADA), 1, "so' a tabela com celula mesclada")
        checa(mod.SEM_TITULO not in c, "com titulo no documento: sem acusacao")
        checa(mod.SEM_IDIOMA not in c, "idioma declarado: sem acusacao")
        checa(mod.BAIXO_CONTRASTE not in c,
              "cor do texto sem fundo declarado: NAO acusa (so' com as duas cores explicitas)")
        checa(not res.truncada, "poucos achados: nada cortado")
        for p in res.problemas:
            if p.codigo != mod.SEM_TITULO and p.codigo != mod.SEM_IDIOMA:
                checa(p.pos is not None and 0 <= p.pos < janela.painel.documento_corpo().characterCount(),
                      f"{p.codigo}: tem um ponto valido no documento")
        sem_texto = next(p for p in res.problemas if p.codigo == mod.IMAGEM_SEM_TEXTO)
        checa(sem_texto.alvo == "imagem" and sem_texto.aceita_texto_alternativo,
              "o problema da imagem aceita o botao Adicionar texto alternativo")
        checa(ed_alt.alvo_em(janela.painel.document(), sem_texto.pos) is not None,
              "e o ponto e' mesmo o caractere da imagem")
        tabelas = [p for p in res.problemas if p.codigo == mod.TABELA_SEM_TEXTO]
        checa(all(p.alvo == "tabela" for p in tabelas), "o problema da tabela aponta a tabela")

        secao("titulo e idioma do documento")
        res2 = ed_ver.verificar(janela.painel, "", False)
        c2 = _codigos(res2)
        checa(mod.SEM_TITULO in c2, "titulo vazio acusa")
        checa(mod.SEM_IDIOMA in c2, "idioma nao definido acusa")
        checa(mod.SEM_TITULO in _codigos(ed_ver.verificar(janela.painel, "   ", True)),
              "titulo so' de espacos tambem acusa")
        for codigo in (mod.SEM_TITULO, mod.SEM_IDIOMA):
            checa(next(p for p in res2.problemas if p.codigo == codigo).pos is None,
                  f"{codigo}: problema do documento, sem ponto no texto")
        res3 = ed_ver.verificar(janela.painel, "Com título")
        checa(mod.SEM_IDIOMA in _codigos(res3),
              "sem a informacao de idioma de fora, olha o styles.xml: o modelo montado em codigo nao "
              "declara idioma")
    finally:
        _fechar(janela)


def testar_contraste_e_cabecalho() -> None:
    secao("contraste: so' com as duas cores explicitas (texto e fundo do trecho, do paragrafo ou da celula)")
    cinza_na_celula = Tabela(colunas_tw=[4000, 4000], linhas=[Linha(celulas=[
        Celula(blocos=[Paragrafo(runs=[Run("cinza em fundo claro", cor_hex="E0E0E0")])],
               sombreamento_hex="FFFFFF"),
        Celula(blocos=[Paragrafo(runs=[Run("preto em fundo claro", cor_hex="000000")])],
               sombreamento_hex="FFFFFF")], cabecalho=True)])
    modelo = Documento(titulo="T", paragrafos=[
        _p("Texto comum sem cor"),
        Paragrafo(runs=[Run("ok", cor_hex="000000")]),
        cinza_na_celula,
        _p("Fim"),
    ], cabecalhos={"padrao": [Paragrafo(runs=[Run("Relatório confidencial")])]})
    janela = _janela(modelo)
    try:
        res = _verificar(janela)
        baixo = [p for p in res.problemas if p.codigo == mod.BAIXO_CONTRASTE]
        checa_igual(len(baixo), 1, "so' o cinza claro sobre o fundo da celula e' acusado")
        checa("cinza em fundo claro" in baixo[0].detalhe and "para 1" in baixo[0].detalhe,
              "o detalhe cita o trecho e a relacao de contraste")
        checa(any(p.codigo == mod.CABECALHO_RODAPE for p in res.problemas),
              "texto no cabecalho vira dica informativa")
        dica = next(p for p in res.problemas if p.codigo == mod.CABECALHO_RODAPE)
        checa(dica.gravidade == mod.DICA and "cabeçalho" in dica.detalhe, "a dica diz que e' o cabecalho")
        checa_igual(sum(1 for p in res.problemas if p.codigo == mod.CABECALHO_RODAPE), 1,
                    "uma dica por cabecalho ou rodape com texto, nao uma por variante")
    finally:
        _fechar(janela)

    secao("contraste vindo do .docx: sombreamento do paragrafo e do trecho (w:shd) contra w:color")
    corpo = (
        '<w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/></w:pPr><w:r><w:rPr>'
        '<w:color w:val="FFFF99"/></w:rPr><w:t>amarelo no branco</w:t></w:r></w:p>'
        '<w:p><w:r><w:rPr><w:color w:val="333333"/><w:shd w:val="clear" w:color="auto" '
        'w:fill="444444"/></w:rPr><w:t>cinza escuro no cinza</w:t></w:r></w:p>'
        '<w:p><w:r><w:rPr><w:color w:val="000000"/><w:shd w:val="clear" w:color="auto" '
        'w:fill="FFFF00"/></w:rPr><w:t>preto no amarelo</w:t></w:r></w:p>'
        '<w:p><w:r><w:rPr><w:color w:val="FFFF99"/></w:rPr><w:t>amarelo sem fundo</w:t></w:r></w:p>')
    modelo2, _a = ler(fx.docx_com_estilos_do_word(corpo))
    janela = _janela(modelo2)
    try:
        res = ed_ver.verificar(janela.painel, "T")
        baixo = [p for p in res.problemas if p.codigo == mod.BAIXO_CONTRASTE]
        textos = " | ".join(p.detalhe for p in baixo)
        checa_igual(len(baixo), 2, f"dois trechos de baixo contraste: {textos}")
        checa("amarelo no branco" in textos, "paragrafo sombreado de branco com texto amarelo claro")
        checa("cinza escuro no cinza" in textos, "trecho sombreado com texto parecido")
        checa("preto no amarelo" not in textos, "contraprova: preto sobre amarelo passa")
        checa("amarelo sem fundo" not in textos, "contraprova: sem fundo declarado nao acusa")
        checa(mod.SEM_IDIOMA not in _codigos(res),
              "idioma lido do styles.xml (docDefaults w:lang pt-BR): sem acusacao")
    finally:
        _fechar(janela)


def testar_objetos() -> None:
    secao("objetos preservados: caixa e forma flutuantes sem texto alternativo; grafico e imagem")
    docx = fx.docx_com_objetos()
    modelo, _a = ler(docx)
    janela = _janela(modelo)
    try:
        res = _verificar(janela)
        objetos = [p for p in res.problemas if p.codigo == mod.OBJETO_SEM_TEXTO]
        imagens = [p for p in res.problemas if p.codigo == mod.IMAGEM_SEM_TEXTO]
        checa(len(objetos) >= 3, f"caixa, forma e grafico sem texto: {len(objetos)} achados")
        rotulos = " ".join(p.detalhe for p in objetos)
        checa("Caixa de texto" in rotulos and "Forma" in rotulos,
              "o detalhe diz que objeto e' (Caixa de texto, Forma...)")
        checa(all(p.alvo == "objeto" and p.aceita_texto_alternativo for p in objetos),
              "o botao Adicionar texto alternativo vale para objeto")
        checa(len(imagens) >= 1, "a imagem do EditDoc sem descricao tambem")
        pos = objetos[0].pos
        antes = ed_alt.alvo_em(janela.painel.document(), pos)
        checa(antes is not None and not antes.tem_texto, "o alvo do primeiro objeto nao tem texto")

        secao("gravar o texto alternativo no objeto: um passo de desfazer, e a verificacao melhora")
        doc = janela.painel.document()
        _marcar(doc)
        ok = janela.painel.aplicar_texto_alternativo(antes, "Aviso do rodapé em caixa", False)
        checa(ok, "gravou")
        _um_desfazer(janela, "objeto")
        depois = ed_alt.alvo_em(doc, pos)
        checa(depois is not None and depois.descricao == "Aviso do rodapé em caixa",
              "o objeto passa a ter o texto")
        res2 = _verificar(janela)
        checa_igual(sum(1 for p in res2.problemas if p.codigo == mod.OBJETO_SEM_TEXTO),
                    len(objetos) - 1, "um achado a menos depois de gravar")
        janela.painel.undo()
        drenar_eventos()
        voltou = ed_alt.alvo_em(janela.painel.document(), pos)
        checa(voltou is not None and not voltou.tem_texto, "desfazer volta ao objeto sem texto")
        janela.painel.redo()
        drenar_eventos()

        secao("decorativa no objeto: descr vazio + extensao, e deixa de ser acusado")
        alvo = ed_alt.alvo_em(janela.painel.document(), pos)
        janela.painel.aplicar_texto_alternativo(alvo, "descartado", True)
        d = ed_alt.alvo_em(janela.painel.document(), pos)
        checa(d.decorativa and d.descricao == "" and d.tem_texto, "decorativo: marcado e sem texto")
        res3 = _verificar(janela)
        checa_igual(sum(1 for p in res3.problemas if p.codigo == mod.OBJETO_SEM_TEXTO),
                    len(objetos) - 1, "o decorativo nao e' acusado")

        secao("gravar no .docx: o descr e a extensao saem no arquivo e voltam ao reabrir")
        from editdoc.formato_docx.escritor import escrever
        dados = escrever(janela._modelo_atual())
        dados = dados[0] if isinstance(dados, tuple) else dados
        relido, _av = ler(dados)
        janela2 = _janela(relido)
        try:
            alvos = [ed_alt.alvo_em(janela2.painel.document(), p)
                     for p in __import__("editdoc.ponte_qt.opacos", fromlist=["x"]).posicoes_de_opacos(
                         janela2.painel.document())]
            alvos = [a for a in alvos if a is not None]
            checa(any(a.decorativa for a in alvos),
                  "o objeto marcado como decorativo continua decorativo depois de gravar e reabrir")
            checa_igual(sum(1 for a in alvos if a.tem_texto), 1,
                        "so' o objeto que recebeu a marca tem texto: nada vazou para os outros")
        finally:
            _fechar(janela2)
    finally:
        _fechar(janela)


def testar_imagem() -> None:
    secao("imagem na linha: texto alternativo e decorativa pelo painel, um passo de desfazer")
    from editdoc.modelo.documento import CARACTERE_OBJETO
    modelo = Documento(titulo="T", paragrafos=[
        Paragrafo(runs=[Run("Foto: "), Run(CARACTERE_OBJETO, imagem=fx.imagem(descricao=""))]),
        _p("Fim")])
    janela = _janela(modelo)
    try:
        doc = janela.painel.document()
        res = _verificar(janela)
        checa_igual(_codigos(res).count(mod.IMAGEM_SEM_TEXTO), 1, "imagem sem texto: acusada")
        pos = next(p.pos for p in res.problemas if p.codigo == mod.IMAGEM_SEM_TEXTO)
        alvo = ed_alt.alvo_em(doc, pos)
        checa(alvo.tipo == "imagem" and alvo.aceita_decorativa, "alvo: imagem, aceita decorativa")
        _marcar(doc)
        checa(janela.painel.aplicar_texto_alternativo(alvo, "Foto da fachada do prédio"),
              "gravou o texto")
        _um_desfazer(janela, "imagem")
        checa_igual(ed_alt.alvo_em(doc, pos).descricao, "Foto da fachada do prédio", "texto na imagem")
        checa(mod.IMAGEM_SEM_TEXTO not in _codigos(_verificar(janela)), "deixou de ser acusada")
        janela.painel.undo()
        drenar_eventos()
        checa(not ed_alt.alvo_em(janela.painel.document(), pos).tem_texto, "desfazer tira o texto")
        janela.painel.redo()
        drenar_eventos()
        # Decorativa.
        alvo = ed_alt.alvo_em(janela.painel.document(), pos)
        janela.painel.aplicar_texto_alternativo(alvo, "x", True)
        d = ed_alt.alvo_em(janela.painel.document(), pos)
        checa(d.decorativa and d.descricao == "", "decorativa: sem texto e marcada")
        checa(mod.IMAGEM_SEM_TEXTO not in _codigos(_verificar(janela)), "decorativa nao e' acusada")
        # Do painel ao arquivo: o escritor grava descr="" e a extensao, e o leitor devolve.
        from editdoc.formato_docx.escritor import escrever
        dados = escrever(janela._modelo_atual())
        dados = dados[0] if isinstance(dados, tuple) else dados
        corpo = fx.partes_de(dados)["word/document.xml"]
        checa(b'descr=""' in corpo and b"decorative" in corpo, "o arquivo traz descr vazio e a extensao")
        relido, _av = ler(dados)
        imagens = [r.imagem for p in relido.paragrafos for r in p.runs if r.imagem is not None]
        checa(len(imagens) == 1 and imagens[0].decorativa, "reaberto: a imagem continua decorativa")
        # Texto digitado depois de uma imagem decorativa nao herda a marca.
        c = QTextCursor(janela.painel.document())
        c.setPosition(pos + 1)
        janela.painel.setTextCursor(c)
        QTest.keyClicks(janela.painel, "z")
        drenar_eventos()
        c2 = QTextCursor(janela.painel.document())
        c2.setPosition(pos + 1)
        c2.setPosition(pos + 2, QTextCursor.MoveMode.KeepAnchor)
        from editdoc.ponte_qt import imagens as pq_imagens
        checa(not pq_imagens.decorativa(c2.charFormat()), "o texto digitado depois nao e' decorativo")
        # Voltar a ter texto limpa a marca.
        janela.painel.undo()
        drenar_eventos()
        alvo = ed_alt.alvo_em(janela.painel.document(), pos)
        janela.painel.aplicar_texto_alternativo(alvo, "Texto de novo", False)
        e = ed_alt.alvo_em(janela.painel.document(), pos)
        checa(not e.decorativa and e.descricao == "Texto de novo", "sair de decorativa limpa a marca")
    finally:
        _fechar(janela)


def testar_tabela() -> None:
    secao("tabela: texto alternativo (titulo e descricao) pelo mesmo caminho das Propriedades")
    modelo = Documento(titulo="T", paragrafos=[_p("Antes"), _tabela(3, 2, cabecalho=False), _p("Depois")])
    janela = _janela(modelo)
    try:
        doc = janela.painel.document()
        res = _verificar(janela)
        pt = next(p for p in res.problemas if p.codigo == mod.TABELA_SEM_TEXTO)
        tabela = ed_alt.tabela_em(doc, pt.pos)
        checa(tabela is not None, "o ponto do achado esta' dentro da tabela")
        alvo = ed_alt.alvo_da_tabela(tabela)
        checa(alvo.tipo == "tabela" and not alvo.aceita_decorativa and not alvo.tem_texto,
              "alvo da tabela: sem decorativa e sem texto")
        _marcar(doc)
        ok = janela.painel.aplicar_texto_alternativo(alvo, "Notas dos alunos por disciplina", False,
                                                     "Notas")
        checa(ok, "gravou")
        _um_desfazer(janela, "tabela")
        novo = ed_alt.alvo_da_tabela(ed_alt.tabela_em(doc, pt.pos))
        checa_igual((novo.titulo, novo.descricao), ("Notas", "Notas dos alunos por disciplina"),
                    "titulo e descricao lidos de volta")
        c2 = _codigos(_verificar(janela))
        checa(mod.TABELA_SEM_TEXTO not in c2, "a tabela deixou de ser acusada")
        checa(mod.TABELA_SEM_CABECALHO in c2, "mas a falta de cabecalho continua (outra regra)")
        janela.painel.undo()
        drenar_eventos()
        checa(mod.TABELA_SEM_TEXTO in _codigos(_verificar(janela)), "desfazer volta a acusar")
    finally:
        _fechar(janela)


# -- tetos e fatias ----------------------------------------------------------------------------

def testar_tetos_e_fatias() -> None:
    secao("tetos: documento enorme nao enche a lista; fatias nao travam")
    from editdoc.modelo.documento import CARACTERE_OBJETO
    imgs = [Paragrafo(runs=[Run(CARACTERE_OBJETO, imagem=fx.imagem(descricao=""))])
            for _ in range(mod.MAXIMO_POR_CODIGO + 40)]
    texto = [_p(f"Parágrafo {i} do relatório com texto comum.") for i in range(4000)]
    modelo = Documento(titulo="T", paragrafos=[*imgs, *texto])
    janela = _janela(modelo)
    try:
        v = ed_ver.Verificacao(janela.painel, "T", True)
        passos = 0
        maior = 0.0
        while True:
            t0 = time.perf_counter()
            terminou = v.passo(0.002)
            maior = max(maior, time.perf_counter() - t0)
            passos += 1
            if terminou:
                break
        res = v.resultado
        checa(res.truncada, "mais achados que o teto: a lista foi cortada e avisa")
        checa_igual(sum(1 for p in res.problemas if p.codigo == mod.IMAGEM_SEM_TEXTO),
                    mod.MAXIMO_POR_CODIGO, "teto por codigo")
        checa_igual(res.omitidos.get(mod.IMAGEM_SEM_TEXTO), 40, "e conta o que ficou de fora")
        checa(passos > 3, f"anda em varias fatias ({passos})")
        checa(maior < 0.5, f"nenhuma fatia trava a tela (maior: {maior * 1000:.0f} ms)")
        checa(v.feito and v.progresso == 1.0, "terminou: progresso 1")
        # Prazo: rodar com prazo curto devolve o que tem, sem travar.
        v2 = ed_ver.Verificacao(janela.painel, "T", True)
        t0 = time.perf_counter()
        v2.rodar(prazo_s=0.0005)
        checa(time.perf_counter() - t0 < 1.0, "rodar com prazo curto volta logo")
    finally:
        _fechar(janela)


def testar_so_le() -> None:
    secao("a verificacao so' le: o documento nao muda e o desfazer fica como estava")
    janela = _janela(_modelo_cheio())
    try:
        doc = janela.painel.documento_corpo()
        texto = doc.toPlainText()
        passos = doc.availableUndoSteps()
        modificado = doc.isModified()
        _verificar(janela)
        checa_igual(doc.toPlainText(), texto, "texto igual")
        checa_igual(doc.availableUndoSteps(), passos, "nenhum passo de desfazer novo")
        checa_igual(doc.isModified(), modificado, "estado de modificado igual")
    finally:
        _fechar(janela)


# -- janela ------------------------------------------------------------------------------------

def testar_janela() -> None:
    secao("janela: o botao da aba Revisao abre o painel; tres grupos; o clique leva ao ponto")
    janela = _janela(_modelo_cheio())
    try:
        c = janela.comandos
        checa(c.acao("verificar_acessibilidade") is not None, "comando verificar_acessibilidade")
        checa(c.acao("texto_alternativo") is not None, "comando texto_alternativo")
        checa("verificar_acessibilidade" in protecao.LEITURA, "verificar so' le: na lista LEITURA")
        checa("texto_alternativo" not in protecao.LEITURA, "texto alternativo edita: fora da LEITURA")
        janela.faixa._abas.setCurrentIndex(ABAS.index(ABA_REVISAO))
        drenar_eventos()
        acessivel = [w for w in janela.faixa.findChildren(object)
                     if hasattr(w, "accessibleName") and "acessibilidade" in w.accessibleName().lower()]
        checa(len(acessivel) >= 1, "ha' um botao com 'acessibilidade' no nome na faixa")
        ver = janela.acessibilidade_doc
        checa(not ver.dock.isVisible(), "o painel comeca escondido")
        c.acao("verificar_acessibilidade").trigger()
        for _ in range(400):
            if not ver.andando():
                break
            drenar_eventos(1)
            QTest.qWait(5)
        checa(ver.dock.isVisible(), "o comando mostra o painel")
        checa(not ver.andando(), "a varredura terminou")
        lista = ver.painel_lista
        problemas = lista.problemas()
        checa(len(problemas) >= 10, f"a lista tem os problemas ({len(problemas)})")
        gravidades = [p.gravidade for p in problemas]
        ordem = [mod.GRAVIDADES.index(g) for g in gravidades]
        checa_igual(ordem, sorted(ordem), "agrupados: Erros, depois Avisos, depois Dicas")
        topo = [lista.arvore.topLevelItem(i).text(0) for i in range(lista.arvore.topLevelItemCount())]
        checa(topo[0].startswith("Erros (") and any(t.startswith("Avisos (") for t in topo)
              and any(t.startswith("Dicas (") for t in topo), f"tres grupos com contagem: {topo}")
        checa("Encontrados" in lista.resumo(), "o resumo conta os itens")

        secao("clicar num problema leva ao ponto; imagem e tabela ficam no foco")
        i = next(k for k, p in enumerate(problemas) if p.codigo == mod.IMAGEM_SEM_TEXTO)
        lista.clicar(i)
        drenar_eventos()
        cursor = janela.painel.textCursor()
        checa(cursor.hasSelection() and cursor.selectionStart() == problemas[i].pos,
              "a imagem sem texto fica selecionada")
        checa(janela.painel.alvo_de_texto_alternativo() is not None, "e e' o alvo do comando")
        j = next(k for k, p in enumerate(problemas) if p.codigo == mod.TABELA_SEM_CABECALHO)
        lista.clicar(j)
        drenar_eventos()
        checa(janela.painel.textCursor().currentTable() is not None, "o clique na tabela poe o cursor nela")
        k = next(n for n, p in enumerate(problemas) if p.codigo == mod.TITULO_PULA_NIVEL)
        lista.clicar(k)
        drenar_eventos()
        bloco = janela.painel.document().findBlock(janela.painel.textCursor().position())
        checa(bloco.text() == "Detalhes", "o clique no titulo leva ao paragrafo do titulo")
        s = next(n for n, p in enumerate(problemas) if p.codigo == mod.LINK_RUIM)
        lista.clicar(s)
        drenar_eventos()
        checa("clique aqui" in janela.painel.document().findBlock(
            janela.painel.textCursor().position()).text(), "o clique no link leva ao paragrafo do link")

        secao("escolher mostra como corrigir; o botao so' vale para imagem, objeto e tabela")
        lista.escolher(i)
        checa("Como corrigir" in lista.como_corrigir() and "Texto alternativo" in lista.como_corrigir(),
              "mostra como corrigir")
        checa(lista.botao_texto.isEnabled(), "imagem: o botao esta' habilitado")
        lista.escolher(k)
        checa(not lista.botao_texto.isEnabled(), "titulo: o botao esta' desabilitado")
        checa(lista.botao_texto.text().startswith("Adicionar texto alternativo"), "texto do botao")
    finally:
        _fechar(janela)


def testar_adicionar_pela_lista() -> None:
    secao("Adicionar texto alternativo na lista: dialogo trocado, grava, verifica de novo")
    janela = _janela(_modelo_cheio())
    original = dialogo_texto_alternativo.pedir
    pedidos: list = []
    resposta = {"v": {"descricao": "Logotipo da empresa em azul", "decorativa": False, "titulo": ""}}
    dialogo_texto_alternativo.pedir = lambda _pai, alvo: (pedidos.append(alvo) or resposta["v"])
    try:
        ver = janela.acessibilidade_doc
        ver.verificar_agora()
        lista = ver.painel_lista
        antes = [p for p in lista.problemas() if p.codigo == mod.IMAGEM_SEM_TEXTO]
        checa_igual(len(antes), 1, "uma imagem sem texto na lista")
        i = lista.problemas().index(antes[0])
        lista.escolher(i)
        doc = janela.painel.document()
        _marcar(doc)
        lista.botao_texto.click()
        drenar_eventos()
        checa_igual(len(pedidos), 1, "o dialogo foi pedido uma vez")
        checa(pedidos[0].tipo == "imagem", "para a imagem")
        _um_desfazer(janela, "botao da lista")
        for _ in range(400):
            if not ver.andando():
                break
            drenar_eventos(1)
            QTest.qWait(5)
        depois = [p for p in lista.problemas() if p.codigo == mod.IMAGEM_SEM_TEXTO]
        checa_igual(len(depois), 0, "a lista foi refeita sem a imagem corrigida")
        # Cancelar nao muda nada.
        resposta["v"] = None
        tabelas = [p for p in lista.problemas() if p.codigo == mod.TABELA_SEM_TEXTO]
        lista.escolher(lista.problemas().index(tabelas[0]))
        passos = doc.availableUndoSteps()
        lista.botao_texto.click()
        drenar_eventos()
        checa_igual(doc.availableUndoSteps(), passos, "cancelar o dialogo nao grava nada")
        checa_igual(len(pedidos), 2, "o dialogo da tabela foi pedido")
        checa(pedidos[1].tipo == "tabela", "e era o da tabela")
        # Documento mudou entre a verificacao e o clique: avisa e verifica de novo, sem quebrar.
        resposta["v"] = {"descricao": "x", "decorativa": False, "titulo": ""}
        c = QTextCursor(doc)
        c.setPosition(0)
        c.insertText("Linha nova no comeco. " * 20)
        lista.escolher(lista.problemas().index(
            next(p for p in lista.problemas() if p.codigo == mod.TABELA_SEM_TEXTO)))
        lista.botao_texto.click()
        drenar_eventos()
        checa(True, "ponto velho (documento mudou): sem excecao")
    finally:
        dialogo_texto_alternativo.pedir = original
        _fechar(janela)


def testar_comando_e_menu() -> None:
    secao("comando Texto alternativo: habilitado so' com alvo; menu de contexto; protecao")
    from editdoc.modelo.documento import CARACTERE_OBJETO
    modelo = Documento(titulo="T", paragrafos=[
        Paragrafo(runs=[Run("Foto: "), Run(CARACTERE_OBJETO, imagem=fx.imagem(descricao=""))]),
        _p("Texto comum"), _tabela(2, 2, cabecalho=True)])
    janela = _janela(modelo)
    original = dialogo_texto_alternativo.pedir
    pedidos: list = []
    dialogo_texto_alternativo.pedir = lambda _pai, alvo: (
        pedidos.append(alvo) or {"descricao": "Foto pelo comando", "decorativa": False, "titulo": ""})
    try:
        c = janela.comandos
        acao = c.acao("texto_alternativo")
        painel = janela.painel
        doc = painel.document()
        cur = QTextCursor(doc)
        cur.setPosition(doc.findBlockByNumber(1).position())
        painel.setTextCursor(cur)
        janela.atualizador.atualizar()
        checa(not acao.isEnabled(), "texto comum: desabilitado")
        pos_img = 6
        cur = QTextCursor(doc)
        cur.setPosition(pos_img)
        cur.setPosition(pos_img + 1, QTextCursor.MoveMode.KeepAnchor)
        painel.setTextCursor(cur)
        janela.atualizador.atualizar()
        checa(acao.isEnabled(), "imagem selecionada: habilitado")
        # menu de contexto
        menus = []
        painel.exibir_menu = staticmethod(lambda m, p: menus.append([a.text() for a in m.actions()]))
        from PySide6.QtGui import QContextMenuEvent
        from PySide6.QtCore import QPoint
        painel.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Reason.Mouse, QPoint(5, 5)))
        checa(any("Texto alternativo..." in t for t in menus[-1]),
              "o menu de contexto da imagem traz Texto alternativo...")
        acao.trigger()
        drenar_eventos()
        checa_igual(len(pedidos), 1, "o comando abriu o dialogo")
        checa_igual(ed_alt.alvo_em(doc, pos_img).descricao, "Foto pelo comando", "e gravou")
        # cursor na tabela
        tabela = doc.rootFrame().childFrames()[0]
        cur = QTextCursor(doc)
        cur.setPosition(tabela.firstPosition())
        painel.setTextCursor(cur)
        janela.atualizador.atualizar()
        checa(acao.isEnabled(), "cursor na tabela: habilitado")
        # protecao: documento so' para leitura trava o comando
        janela.protecao.modo_para_teste = None
        painel.somente_leitura = True
        passos = doc.availableUndoSteps()
        checa(not painel.aplicar_texto_alternativo(ed_alt.alvo_em(doc, pos_img), "nao deve gravar"),
              "painel em somente leitura recusa gravar")
        checa_igual(doc.availableUndoSteps(), passos, "e nao muda nada")
        painel.somente_leitura = False
    finally:
        dialogo_texto_alternativo.pedir = original
        _fechar(janela)


def testar_dialogo() -> None:
    secao("dialogo: campos, decorativa trava a descricao, tabela com titulo e sem decorativa")
    alvo_img = ed_alt.Alvo("imagem", 3, "Imagem", "Descrição de partida", "", False)
    d = dialogo_texto_alternativo.DialogoTextoAlternativo(None, alvo_img)
    checa_igual(d.descricao.toPlainText(), "Descrição de partida", "mostra o texto de agora")
    checa(d.descricao.isEnabled(), "descricao editavel")
    checa(d.decorativa.accessibleDescription(), "a caixa decorativa tem descricao para o leitor de tela")
    d.decorativa.setChecked(True)
    checa(not d.descricao.isEnabled(), "marcar decorativa trava a descricao")
    checa_igual(d.escolha(), {"descricao": "", "decorativa": True, "titulo": ""},
                "decorativa: descricao vazia")
    d.decorativa.setChecked(False)
    d.descricao.setPlainText("  Novo texto  ")
    checa_igual(d.escolha()["descricao"], "Novo texto", "o texto sai sem espacos nas pontas")
    d.descricao.setPlainText("y" * 3000)
    checa(len(d.descricao.toPlainText()) <= 2000, "o campo respeita o limite de 2000")
    alvo_tab = ed_alt.Alvo("tabela", 3, "Tabela", "d", "t", False)
    d2 = dialogo_texto_alternativo.DialogoTextoAlternativo(None, alvo_tab)
    checa_igual(d2.escolha(), {"descricao": "d", "decorativa": False, "titulo": "t"},
                "tabela: titulo e descricao, sem decorativa")
    checa(d2.decorativa.isHidden() or not d2.decorativa.isVisibleTo(d2),
          "a tabela nao mostra a caixa decorativa")


def main() -> int:
    testar_modelo()
    testar_xml()
    testar_verificacao()
    testar_contraste_e_cabecalho()
    testar_objetos()
    testar_imagem()
    testar_tabela()
    testar_tetos_e_fatias()
    testar_so_le()
    testar_janela()
    testar_adicionar_pela_lista()
    testar_comando_e_menu()
    testar_dialogo()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
