"""Citacoes: fontes, o campo CITATION, os tres estilos, F9 e o desfazer.

- modelo: ler e escrever a instrucao `CITATION Tag \\m \\l \\p \\f \\s \\n \\y \\t \\v` (opcao desconhecida
  e etiqueta hostil nao viram citacao), o texto em ABNT, APA e numerico (um, dois, tres e quatro
  autores, instituicao, sem autor, sem ano, paginas, prefixo e sufixo, varias fontes, letra do ano,
  ordem da primeira citacao, etiqueta que nao existe);
- janela: inserir pelo comando (dialogo trocado), um Ctrl+Z desfaz e um Ctrl+Y refaz, recusas (dentro
  de citacao, sem fonte, fora do corpo), editar, menu de estilo, F9 desfaz adulteracao e nao cria
  passo de desfazer quando ja' esta certo, renumerar o numerico;
- salvar e reabrir: begin/instrText/separate/end, validador, conferencia, mesmos bytes, catalogo igual;
- protecao e faixa: nenhum comando novo e' de leitura; nomes acessiveis; dialogos.

Cada familia de verificacao tem uma sabotagem de proposito que precisa ser acusada.
"""

from __future__ import annotations

import re

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.formato_docx import citacoes as fxc  # noqa: E402
from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import citacoes as mod  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run  # noqa: E402
from editdoc.modelo.estilos import catalogo_padrao  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
A = mod.Autor
F = mod.Fonte

#: As fontes dos testes (as mesmas de teste_bibliografia).
FONTES = {
    "livro": F("Silva2020", "livro", (A("Silva", "João Carlos"),), "Teoria geral: uma introdução",
               "2020", "2", "Atlas", "São Paulo"),
    "livro3": F("Silva2018", "livro", (A("Silva", "João"), A("Souza", "Maria"), A("Lima", "Pedro")),
                "Obra coletiva", "2018", "", "Saraiva", "Rio"),
    "livro4": F("Silva2018b", "livro", (A("Silva", "João"), A("Souza", "Maria"), A("Lima", "Pedro"),
                                        A("Rocha", "Ana")), "Obra grande", "2018"),
    "semdata": F("Alves", "livro", (A("Alves", "Rui"),), "Sem dados"),
    "entidade": F("IBGE2019", "livro", (A(entidade="Instituto Brasileiro de Geografia e Estatística"),),
                  "Anuário estatístico", "2019", "", "IBGE", "Rio de Janeiro"),
    "semautor": F("Estado2015", "livro", (), "O estado da arte em estudos", "2015", "", "Edusp",
                  "São Paulo"),
    "artigo": F("Souza2019", "artigo", (A("Souza", "Maria"),), "Um estudo de caso", "2019",
                periodico="Revista Brasileira de X", volume="10", numero="2", paginas="10-20",
                cidade="Rio de Janeiro"),
}


# -- modelo ---------------------------------------------------------------------------------------

def testar_instrucao() -> None:
    secao("instrucao: ler e escrever CITATION; o que nao e' entendido nao vira citacao")
    c = mod.ler_citacao(" CITATION Silva2020 \\l 1046 ")
    checa_igual((c.tags, c.pagina, c.sem_autor, c.sem_ano, c.lcid), (("Silva2020",), "", False, False,
                                                                     "1046"), "etiqueta e idioma")
    c = mod.ler_citacao(' CITATION Silva2020 \\m Souza2019 \\l 1046 \\p "10-12" \\f "ver" \\s "passim" '
                        "\\n \\y \\v 3 ")
    checa_igual((c.tags, c.pagina, c.prefixo, c.sufixo, c.sem_autor, c.sem_ano, c.volume),
                (("Silva2020", "Souza2019"), "10-12", "ver", "passim", True, True, "3"),
                "\\m, \\p, \\f, \\s, \\n, \\y e \\v")
    checa(mod.ler_citacao(" citation Silva2020 ") is not None, "o nome do campo sem diferenca de caixa")
    for instr in (" CITATION Silva2020 \\l 1046 ", ' CITATION A \\m B \\l 1046 \\p "10 a 12" \\n \\y ',
                  ' CITATION A \\l 1046 \\f "ver \\"bem\\"" \\s x '):
        c = mod.ler_citacao(instr)
        checa_igual(mod.ler_citacao(mod.instrucao_da_citacao(c)), c, f"escreve e le' de volta: {instr.strip()}")
    checa_igual(mod.instrucao_da_citacao(mod.Citacao(("Silva2020",), "10")),
                " CITATION Silva2020 \\l 1046 \\p 10 ", "a instrucao simples, com \\l 1046 como o Word")
    for ruim in (" CITATION ", " PAGE ", " CITATION A \\z ", " CITATION A \\p ", " CITATION A B ",
                 ' CITATION "a b" ', " CITATION A<b ", " CITATION A\\\\b ", " CITATION A \\m ",
                 " CITATION A \\p \\n ", ""):
        checa(mod.ler_citacao(ruim) is None, f"nao e' citacao entendida: {ruim.strip()!r}")
    checa_igual(mod.instrucao_da_citacao(mod.Citacao(("A",), lcid="9<>")), " CITATION A \\l 1046 ",
                "idioma estranho nao entra na instrucao")
    longa = mod.ler_citacao(" CITATION A \\p " + "9" * 500 + " ")
    checa(longa is not None and len(longa.pagina) <= 200, "pagina enorme e' cortada")
    # Sabotagem: o leitor acusa a instrucao adulterada.
    original = mod.ler_citacao(" CITATION Silva2020 \\p 10 ")
    checa(mod.ler_citacao(" CITATION Silva2021 \\p 10 ") != original
          and mod.ler_citacao(" CITATION Silva2020 \\p 11 ") != original,
          "sabotagem: outra etiqueta ou outra pagina e' acusada como diferente")


def _t(chave: str, estilo: str, **kw) -> str | None:
    f = FONTES[chave]
    mapa = {x.tag: x for x in FONTES.values()}
    return mod.texto_da_citacao(mod.Citacao((f.tag,), **kw), mapa, estilo, {f.tag: 1})


def testar_textos() -> None:
    secao("texto da citacao: ABNT, APA e numerico")
    casos_abnt = [
        ("livro", {}, "(SILVA, 2020)"), ("livro", {"pagina": "10"}, "(SILVA, 2020, p. 10)"),
        ("livro", {"pagina": "10-12"}, "(SILVA, 2020, p. 10-12)"),
        ("livro3", {}, "(SILVA; SOUZA; LIMA, 2018)"), ("livro4", {}, "(SILVA et al., 2018)"),
        ("semdata", {}, "(ALVES, [s.d.])"),
        ("entidade", {}, "(INSTITUTO BRASILEIRO DE GEOGRAFIA E ESTATÍSTICA, 2019)"),
        ("semautor", {}, "(O ESTADO..., 2015)"), ("livro", {"sem_autor": True}, "(2020)"),
        ("livro", {"sem_ano": True}, "(SILVA)"),
        ("livro", {"prefixo": "ver", "sufixo": "passim"}, "(ver SILVA, 2020 passim)"),
    ]
    for chave, kw, esperado in casos_abnt:
        checa_igual(_t(chave, "abnt", **kw), esperado, f"ABNT {chave} {kw or ''}")
    casos_apa = [
        ("livro", {}, "(Silva, 2020)"), ("livro", {"pagina": "10"}, "(Silva, 2020, p. 10)"),
        ("livro3", {}, "(Silva et al., 2018)"), ("livro4", {}, "(Silva et al., 2018)"),
        ("semdata", {}, "(Alves, s.d.)"), ("semautor", {}, "(\"O estado da arte\", 2015)"),
        ("livro", {"sem_autor": True}, "(2020)"), ("livro", {"sem_ano": True}, "(Silva)"),
    ]
    for chave, kw, esperado in casos_apa:
        checa_igual(_t(chave, "apa", **kw), esperado, f"APA {chave} {kw or ''}")
    checa_igual(_t("livro", "numerico"), "[1]", "numerico: [1]")
    checa_igual(_t("livro", "numerico", pagina="10"), "[1, p. 10]", "numerico com pagina")
    checa_igual(_t("livro", "numerico", prefixo="ver"), "[ver 1]", "numerico com prefixo")
    # Varias fontes numa citacao, tag que nao existe, estilo que nao e' formatado.
    mapa = {x.tag: x for x in FONTES.values()}
    dupla = mod.Citacao(("Silva2020", "Souza2019"), pagina="10")
    checa_igual(mod.texto_da_citacao(dupla, mapa, "abnt"), "(SILVA, 2020; SOUZA, 2019)",
                "duas fontes: separadas por ponto e virgula; a pagina so' vale para uma")
    checa_igual(mod.texto_da_citacao(dupla, mapa, "numerico", {"Silva2020": 2, "Souza2019": 1}), "[1, 2]",
                "numerico: varias fontes em ordem crescente")
    checa(mod.texto_da_citacao(mod.Citacao(("Nao_existe",)), mapa, "abnt") is None,
          "etiqueta sem fonte: None (o campo fica como veio)")
    checa(mod.texto_da_citacao(mod.Citacao(("Silva2020",)), mapa, None) is None
          and mod.texto_da_citacao(mod.Citacao(("Silva2020",)), mapa, "chicago") is None,
          "estilo que o EditDoc nao formata: None")
    checa(mod.texto_da_citacao(mod.Citacao(("silva2020",)), mapa, "abnt") == "(SILVA, 2020)",
          "etiqueta sem diferenca de caixa")
    checa(mod.texto_da_citacao(mod.Citacao(("Silva2020",)), mapa, "numerico", {}) is None,
          "numerico sem numero para a fonte: None")
    # Mesmo autor e mesmo ano: letra do ano.
    a, b = (FONTES["livro"], FONTES["livro"].com(tag="Silva2020b", titulo="Alfa antes"))
    anos = mod.anos_unicos([a, b])
    checa_igual(anos, {"Silva2020b": "2020a", "Silva2020": "2020b"}, "letra do ano pela ordem do titulo")
    mp = {a.tag: a, b.tag: b}
    checa_igual(mod.texto_da_citacao(mod.Citacao((a.tag,)), mp, "abnt", anos=anos), "(SILVA, 2020b)",
                "ABNT: (SILVA, 2020b)")
    checa_igual(mod.numeros_de_citacao(["B", "A", "B", "C"]), {"B": 1, "A": 2, "C": 3},
                "numerico: ordem da primeira citacao")
    # Sabotagem: mudar o ano, o autor ou o estilo muda o texto (o teste nao e' cego).
    base = _t("livro", "abnt")
    f = FONTES["livro"]
    mapa2 = {f.tag: f.com(ano="2021")}
    checa(mod.texto_da_citacao(mod.Citacao((f.tag,)), mapa2, "abnt") != base
          and _t("livro", "apa") != base and _t("livro3", "abnt") != base,
          "sabotagem: ano, estilo e autores diferentes mudam o texto")


# -- janela ---------------------------------------------------------------------------------------

def documento() -> Documento:
    ps = [Paragrafo(runs=[Run("Introdução")], estilo="Heading1"),
          Paragrafo(runs=[Run("Primeiro parágrafo com texto para citar.")]),
          Paragrafo(runs=[Run("Segundo parágrafo, também com texto.")]),
          Paragrafo(runs=[Run("Terceiro parágrafo e fim.")])]
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def _abrir_janela(gerente, modelo: Documento, tmp, nome: str = "citacoes.docx"):
    import teste_indice as ti
    return ti._abrir_janela(gerente, modelo, tmp, nome)


def _fechar(gerente) -> None:
    import teste_indice as ti
    ti._fechar(gerente)


def _selecionar(painel, trecho: str, ocorrencia: int = 0) -> None:
    import teste_indice as ti
    ti._selecionar(painel, trecho, ocorrencia)


def _cursor_depois(painel, trecho: str) -> None:
    """O cursor logo depois de `trecho` (sem selecao)."""
    _selecionar(painel, trecho)
    c = painel.textCursor()
    c.setPosition(c.selectionEnd())
    painel.setTextCursor(c)


def _fim(painel) -> None:
    import teste_indice as ti
    ti._fim_do_documento(painel)


def _tecla(painel, tecla, mod_=None) -> None:
    import teste_indice as ti
    ti._tecla(painel, tecla, mod_)


def _cadastrar(j, *chaves: str, estilo: str | None = None) -> None:
    """Cadastra as fontes pelo comando "Gerenciar fontes", com o dialogo trocado."""
    def dialogo() -> None:
        for chave in chaves:
            j.citacoes.catalogo.adicionar(FONTES[chave])
        if estilo:
            j.citacoes.catalogo.definir_estilo(estilo)

    original = j.citacoes._pedir_fontes
    j.citacoes._pedir_fontes = dialogo
    try:
        j.comandos.acao("gerenciar_fontes").trigger()
    finally:
        j.citacoes._pedir_fontes = original
    drenar_eventos(2)


def _citar(j, tags, **kw) -> None:
    escolha = {"tags": list(tags), "pagina": "", "sem_autor": False, "sem_ano": False, "prefixo": "",
               "sufixo": "", **kw}
    original = j.citacoes._pedir_citacao
    j.citacoes._pedir_citacao = lambda inicial: escolha
    try:
        j.comandos.acao("inserir_citacao").trigger()
    finally:
        j.citacoes._pedir_citacao = original
    drenar_eventos(2)


def _editar(j, **kw) -> None:
    escolha = {"tags": ["Silva2020"], "pagina": "", "sem_autor": False, "sem_ano": False, "prefixo": "",
               "sufixo": "", **kw}
    iniciais: list = []
    original = j.citacoes._pedir_citacao
    j.citacoes._pedir_citacao = lambda inicial: iniciais.append(inicial) or escolha
    try:
        j.comandos.acao("editar_citacao").trigger()
    finally:
        j.citacoes._pedir_citacao = original
    drenar_eventos(2)
    return iniciais


def _citacoes(doc) -> list[tuple]:
    """(etiquetas, texto do resultado) de cada citacao, na ordem do documento."""
    from editdoc.edicao import citacoes as ed
    plano = doc.toPlainText()
    return [(c.tags if c else None, plano[i + 1:f]) for i, f, _campo, c in ed.citacoes(doc)]


def _textos(doc) -> list[str]:
    return [t for _tags, t in _citacoes(doc)]


def _erros_de_citacao(j) -> list[str]:
    """O que esta' errado nas citacoes do documento em relacao ao catalogo (outro caminho que o do F9:
    refaz o texto pelo modelo a partir das etiquetas do documento)."""
    from editdoc.edicao import citacoes as ed
    doc = j.painel.documento_corpo()
    cat = j.citacoes.catalogo
    plano = doc.toPlainText()
    achadas = [(c, plano[i + 1:f]) for i, f, _campo, c in ed.citacoes(doc) if c is not None]
    ordem_ = [t for c, _x in achadas for t in c.tags]
    numeros = mod.numeros_de_citacao(ordem_)
    usadas = [cat.por_tag(t) for t in dict.fromkeys(ordem_) if cat.por_tag(t)]
    anos = mod.anos_unicos(usadas)
    erros = []
    for c, texto in achadas:
        esperado = mod.texto_da_citacao(c, cat.mapa(), cat.estilo, numeros, anos)
        if esperado != texto and esperado is not None:
            erros.append(f"{c.tags}: {texto!r} em vez de {esperado!r}")
    return erros


def testar_janela() -> None:
    secao("janela: inserir, desfazer, recusas, editar, estilo e F9")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import citacoes as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        # Sem fonte nenhuma: nada a citar.
        _fim(p)
        _citar(j, ["Silva2020"])
        checa_igual(_citacoes(doc), [], "sem fonte cadastrada: a citacao e' recusada")
        checa(mensagens and "fonte" in mensagens[-1].lower(), f"a barra de status diz por que: {mensagens[-1:]}")
        _cadastrar(j, "livro", "artigo", "livro3")
        checa(doc.isModified(), "cadastrar fonte deixa o documento alterado")
        for acao in ("estilo_citacao_abnt", "estilo_citacao_apa", "estilo_citacao_numerico"):
            checa_igual(j.comandos.acao(acao).isChecked(), acao.endswith("abnt"),
                        f"menu de estilo: {acao} marcado so' no ABNT")
        # Inserir.
        passos = doc.availableUndoSteps()
        texto_antes = doc.toPlainText()
        _cursor_depois(p, "Segundo parágrafo")
        _citar(j, ["Silva2020"], pagina="10")
        checa_igual(_citacoes(doc), [(("Silva2020",), "(SILVA, 2020, p. 10)")], "ABNT: (SILVA, 2020, p. 10)")
        checa(mensagens and "(SILVA, 2020, p. 10)" in mensagens[-1], "a barra de status mostra a citacao")
        ini, fim, campo, cit = ed.citacoes(doc)[0]
        checa_igual(campo.instrucao(), " CITATION Silva2020 \\l 1046 \\p 10 ", "o codigo do campo")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), texto_antes, "um Ctrl+Z desfaz a citacao inteira")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(_textos(doc), ["(SILVA, 2020, p. 10)"], "um Ctrl+Y refaz")
        # Recusa dentro da citacao.
        ini, fim, _c, _x = ed.citacoes(doc)[0]
        c = p.textCursor()
        c.setPosition(ini + 3)
        p.setTextCursor(c)
        passos = doc.availableUndoSteps()
        _citar(j, ["Souza2019"])
        checa_igual((len(_citacoes(doc)), doc.availableUndoSteps()), (1, passos),
                    "inserir com o cursor dentro de uma citacao: recusado, nada muda")
        checa("dentro de uma citação" in mensagens[-1], f"... e a barra diz por que ({mensagens[-1]!r})")
        # Fonte que nao existe e lista vazia: recusados.
        _fim(p)
        _citar(j, ["Nao_existe"])
        _citar(j, [])
        checa_igual(len(_citacoes(doc)), 1, "etiqueta que nao existe ou lista vazia: recusado")
        # Segunda citacao, no fim, com duas fontes.
        _citar(j, ["Souza2019", "Silva2018"], pagina="5")
        checa_igual(_textos(doc)[1], "(SOUZA, 2019; SILVA; SOUZA; LIMA, 2018)",
                    "duas fontes numa citacao; a pagina nao vale para varias")
        # Editar.
        _cursor_depois(p, "(SILVA, 2020")
        c = p.textCursor()
        c.setPosition(c.position() - 3)
        p.setTextCursor(c)
        passos = doc.availableUndoSteps()
        iniciais = _editar(j, tags=["Souza2019"], pagina="7", sem_autor=True)
        checa(iniciais and iniciais[0].tags == ("Silva2020",) and iniciais[0].pagina == "10",
              "editar: o dialogo recebe a citacao atual")
        checa_igual(_textos(doc)[0], "(2019, p. 7)", "editar: outra fonte, outra pagina, sem autor")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(_textos(doc)[0], "(SILVA, 2020, p. 10)", "editar: Ctrl+Z volta a citacao")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        # Editar fora de citacao: recado, nada muda.
        _cursor_depois(p, "Introdução")
        passos = doc.availableUndoSteps()
        j.comandos.acao("editar_citacao").trigger()
        checa(doc.availableUndoSteps() == passos and "não está numa citação" in j.statusBar().currentMessage(),
              "editar fora de citacao: recado na barra, nada muda")
        # Estilo pelo menu: as citacoes mudam e o menu acompanha.
        _cursor_depois(p, "Terceiro")
        passos = doc.availableUndoSteps()
        j.comandos.acao("estilo_citacao_apa").trigger()
        drenar_eventos(2)
        checa_igual(_textos(doc), ["(2019, p. 7)", "(Souza, 2019; Silva et al., 2018)"],
                    "estilo APA: as duas citacoes refeitas")
        checa_igual([j.comandos.acao(a).isChecked() for a in ("estilo_citacao_abnt", "estilo_citacao_apa",
                                                              "estilo_citacao_numerico")],
                    [False, True, False], "o menu marca so' o APA")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(_textos(doc), ["(2019, p. 7)", "(SOUZA, 2019; SILVA; SOUZA; LIMA, 2018)"],
                    "mudar o estilo: um Ctrl+Z volta as duas citacoes ao texto anterior")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(_textos(doc)[1], "(Souza, 2019; Silva et al., 2018)", "Ctrl+Y refaz o estilo")
        j.comandos.acao("estilo_citacao_numerico").trigger()
        drenar_eventos(2)
        checa_igual(_textos(doc), ["[1, p. 7]", "[1, 2]"], "numerico: [1, p. 7] e [1, 2]")
        checa_igual(_erros_de_citacao(j), [], "o texto de cada citacao confere com o modelo")
        j.comandos.acao("estilo_citacao_abnt").trigger()
        drenar_eventos(2)
        # F9: adulterar o resultado e refazer; F9 de novo nao cria passo de desfazer.
        esperado = _textos(doc)
        ini, fim, _c, _x = ed.citacoes(doc)[0]
        c = p.textCursor()
        c.setPosition(ini + 1)
        c.setPosition(fim, c.MoveMode.KeepAnchor)
        c.insertText("(ADULTERADO, 1999)")
        checa(bool(_erros_de_citacao(j)), "sabotagem: o checador acusa o resultado adulterado")
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(_textos(doc), esperado, "F9 refaz o resultado adulterado")
        checa_igual(_erros_de_citacao(j), [], "depois do F9 nada de errado")
        passos = doc.availableUndoSteps()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(doc.availableUndoSteps(), passos, "F9 com tudo certo: nenhum passo de desfazer novo")
        # Mudar a fonte no catalogo e F9: a citacao acompanha.
        j.citacoes.catalogo.substituir("Souza2019", FONTES["artigo"].com(ano="2021"))
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(_textos(doc), ["(2021, p. 7)", "(SOUZA, 2021; SILVA; SOUZA; LIMA, 2018)"],
                    "fonte editada no catalogo: F9 refaz as citacoes")
        _fechar(gerente)


def testar_numerico() -> None:
    secao("numerico: a ordem do documento manda e F9 renumera")
    from editdoc import configuracao
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        _cadastrar(j, "livro", "artigo", "livro3", estilo="numerico")
        _fim(p)
        _citar(j, ["Souza2019"])
        _cursor_depois(p, "Primeiro")
        _citar(j, ["Silva2020"])
        _fim(p)
        _citar(j, ["Silva2018"])
        _citar(j, ["Souza2019"])
        checa_igual(_citacoes(doc), [(("Silva2020",), "[1]"), (("Souza2019",), "[2]"),
                                     (("Silva2018",), "[3]"), (("Souza2019",), "[2]")],
                    "a citacao inserida antes passa a [1] e as outras renumeram; a repetida mantem o numero")
        checa_igual(_erros_de_citacao(j), [], "confere com o modelo")
        _fechar(gerente)


def testar_recusas_de_lugar() -> None:
    secao("recusas: citacao so' no corpo; sem selecao em campo de outra natureza")
    from editdoc import configuracao
    from editdoc.edicao import citacoes as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        _cadastrar(j, "livro")
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        original = ed.ed_sumario._no_corpo
        ed.ed_sumario._no_corpo = lambda _e: False
        try:
            _citar(j, ["Silva2020"])
        finally:
            ed.ed_sumario._no_corpo = original
        checa_igual(_citacoes(doc), [], "fora do corpo (cabecalho, rodape, nota): recusado")
        checa("só pode ser inserida no texto" in mensagens[-1], "... com o motivo na barra")
        # Selecao: a citacao entra depois dela, sem apagar nada.
        _selecionar(p, "Primeiro")
        texto = doc.toPlainText()
        _citar(j, ["Silva2020"])
        checa(texto in doc.toPlainText().replace("(SILVA, 2020)", "").replace("￼", "")
              or "Primeiro" in doc.toPlainText(), "com texto selecionado nada e' apagado")
        checa_igual(_textos(doc), ["(SILVA, 2020)"], "a citacao entrou")
        _fechar(gerente)


# -- salvar e reabrir -----------------------------------------------------------------------------

def _gravar_e_ler(j, arquivo):
    from editdoc.interface import dialogos_modais  # noqa: F401
    import teste_sumario as ts
    perdas: list = []
    with ts.dialogos(pedir_perda=lambda _p, _n, linhas: perdas.append(linhas) or "salvar"):
        ok = j.salvar()
    return ok, perdas, fx.partes_de(arquivo.read_bytes())


def testar_salvar_e_reabrir() -> None:
    secao("salvar e reabrir: campo completo, partes do pacote, validador, mesmos bytes")
    from editdoc import configuracao
    from editdoc.formato_docx import conferencia
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        _cadastrar(j, "livro", "artigo", "semdata", "semautor", estilo="abnt")
        _cursor_depois(p, "Segundo parágrafo")
        _citar(j, ["Silva2020"], pagina="10", prefixo="ver")
        _fim(p)
        _citar(j, ["Estado2015"])
        esperado = _citacoes(doc)
        ok, perdas, partes = _gravar_e_ler(j, arquivo)
        checa(ok is True and perdas == [], "salvar grava sem aviso de perda")
        checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
        raiz = etree.fromstring(partes["word/document.xml"])
        instrucoes = raiz.xpath("//w:instrText/text()", namespaces=NS)
        checa_igual([i for i in instrucoes if "CITATION" in i],
                    [" CITATION Silva2020 \\l 1046 \\p 10 \\f ver ", " CITATION Estado2015 \\l 1046 "],
                    "o instrText das duas citacoes")
        xml = partes["word/document.xml"].decode("utf-8")
        checa(re.search(r'<w:instrText xml:space="preserve"> CITATION Silva2020 ', xml) is not None,
              "instrText com xml:space=preserve")
        tipos = re.findall(r'w:fldCharType="(\w+)"', xml)
        checa_igual((tipos.count("begin"), tipos.count("separate"), tipos.count("end")), (2, 2, 2),
                    "begin, separate e end de cada citacao")
        for r in raiz.xpath("//w:r[w:instrText[contains(., 'CITATION')]]", namespaces=NS):
            ant = r.getprevious().find("w:fldChar", NS).get(f"{{{W}}}fldCharType")
            depois = r.getnext().find("w:fldChar", NS).get(f"{{{W}}}fldCharType")
            checa((ant, depois) == ("begin", "separate"), "begin, instrText, separate nesta ordem")
        resultados = ["".join(t.text or "" for t in r.iter(f"{{{W}}}t"))
                      for r in raiz.xpath("//w:r[w:t][preceding-sibling::w:r[w:fldChar][1]/w:fldChar"
                                          "[@w:fldCharType='separate']]", namespaces=NS)]
        checa(any(t.startswith("(ver SILVA, 2020, p. 10)") for t in resultados),
              f"o resultado em cache vai para o arquivo ({resultados[:3]})")
        # As partes do pacote.
        nomes = sorted(partes)
        itens = [n for n in nomes if re.fullmatch(r"customXml/item\d+\.xml", n)]
        props = [n for n in nomes if re.fullmatch(r"customXml/itemProps\d+\.xml", n)]
        checa_igual((len(itens), len(props)), (1, 1), "um item de fontes e um itemProps")
        item = etree.fromstring(partes[itens[0]])
        checa_igual(etree.QName(item).namespace, fxc.NS_B, "o namespace da bibliografia")
        checa_igual(item.get("SelectedStyle"), "\\ABNT.XSL", "SelectedStyle do ABNT")
        guid = etree.fromstring(partes[props[0]]).get("{%s}itemID" % fxc.NS_DS)
        checa(mod.guid_valido(guid), f"o itemID e' um GUID valido ({guid})")
        checa(f'PartName="/{itens[0]}"' in partes["[Content_Types].xml"].decode("utf-8")
              and f'PartName="/{props[0]}"' in partes["[Content_Types].xml"].decode("utf-8"),
              "as duas partes tem Override no [Content_Types].xml")
        rels = partes["word/_rels/document.xml.rels"].decode("utf-8")
        checa(rels.count(fxc.RT_CUSTOM_XML + '"') == 1 and f'Target="../{itens[0]}"' in rels,
              "uma relacao customXml no document.xml.rels")
        # Reabrir.
        _fechar(gerente)
        gerente = GerenteDeJanelas(configuracao.padrao())
        j2 = gerente.abrir(str(arquivo))
        drenar_eventos()
        j2.painel.setFocus()
        doc2 = j2.painel.documento_corpo()
        checa_igual(_citacoes(doc2), esperado, "reaberto: as mesmas citacoes (campos, com o texto)")
        checa_igual([f.tag for f in j2.citacoes.catalogo.fontes], ["Silva2020", "Souza2019", "Alves", "Estado2015"],
                    "reaberto: as fontes na ordem em que foram cadastradas")
        checa_igual(j2.citacoes.catalogo.estilo, "abnt", "reaberto: o estilo")
        checa_igual([f.com(guid="") for f in j2.citacoes.catalogo.fontes], [FONTES[k] for k in
                                                                         ("livro", "artigo", "semdata", "semautor")],
                    "reaberto: as fontes iguais as cadastradas")
        dados1 = escrever(j2._modelo_atual())
        checa(dados1 == escrever(ler(dados1)[0]), "reaberto e salvo de novo: os mesmos bytes")
        conferencia.conferir(dados1, j2._modelo_atual())
        checa(True, "a conferencia aceita o documento reaberto")
        checa(j2._modelo_atual().pacote is j2._pacote or j2._modelo_atual().pacote == j2._pacote,
              "sem mudanca nas fontes o pacote volta como estava")
        passos = doc2.availableUndoSteps()
        j2.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(doc2.availableUndoSteps(), passos, "F9 no reaberto: nada a refazer")
        # Salvar duas vezes seguidas: nada duplica.
        j2.painel.documento_corpo().setModified(True)
        _ok, _perdas, partes2 = _gravar_e_ler(j2, arquivo)
        checa_igual(sorted(n for n in partes2 if n.startswith("customXml/")), sorted(
            n for n in partes if n.startswith("customXml/")), "regravar nao duplica as partes customXml")
        checa_igual(partes2[itens[0]], partes[itens[0]], "regravar: o item de fontes e' o mesmo byte a byte")
        # Sabotagem: um pacote sem a parte e um GUID quebrado sao acusados pelo validador/leitor.
        sem = dict(partes)
        sem.pop(itens[0])
        checa(bool(ordem.validar(sem)), "sabotagem: sem o item de fontes (e com a relacao) o validador acusa")
        ruim = dict(partes)
        ruim[props[0]] = partes[props[0]].replace(guid.encode(), b"{nao-e-guid}")
        _modelo, avisos = ler(fx.montar(ruim))
        cat, av = fxc.ler(_modelo.pacote)
        checa(any(a.codigo == "FONTES_GUID" for a in av), "sabotagem: o GUID quebrado vira aviso, nao excecao")
        _fechar(gerente)


# -- protecao, faixa e dialogos -------------------------------------------------------------------

IDS_NOVOS = ("gerenciar_fontes", "inserir_citacao", "editar_citacao", "estilo_citacao_abnt",
             "estilo_citacao_apa", "estilo_citacao_numerico", "inserir_bibliografia",
             "inserir_referencias", "atualizar_bibliografia")


def testar_protecao_e_faixa() -> None:
    secao("protecao, faixa, nomes acessiveis e dialogos")
    from PySide6.QtWidgets import QToolButton

    import teste_acessibilidade as ta
    from editdoc import configuracao
    from editdoc.interface import dialogo_fontes
    from editdoc.modelo import protecao
    from editdoc.interface.gerente import GerenteDeJanelas

    for id_ in IDS_NOVOS:
        checa(id_ not in protecao.LEITURA, f"'{id_}' edita o documento: nao esta' em protecao.LEITURA")
        checa(not protecao.permitido("leitura", id_), f"'{id_}' e' recusado em documento so' para leitura")
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, documento(), tmp)
        for id_ in IDS_NOVOS:
            checa(j.comandos.acao(id_) is not None, f"a acao '{id_}' existe")
        botoes = [b.text() for b in j.faixa._referencias.findChildren(QToolButton)]
        for esperado in ("Inserir Citação", "Editar Citação", "Gerenciar Fontes"):
            checa(esperado in botoes, f"a aba Referencias tem '{esperado}' ({botoes[:12]})")
        nomes = {b.accessibleName() for b in j.faixa._referencias.findChildren(QToolButton)}
        for inicio in ("Inserir no cursor a citação", "Mudar a fonte, a página", "Cadastrar, editar e excluir"):
            checa(any(n.startswith(inicio) for n in nomes), f"nome acessivel do botao: {inicio}...")
        faltam = ta.nomes_faltando(j)
        checa(not faltam, "nenhum controle da janela sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        j.citacoes.catalogo.adicionar(FONTES["livro"])
        with ta.Capturador() as capt:
            dialogo_fontes.pedir_fonte(None, j.citacoes.catalogo, None)
            dialogo_fontes.pedir_gerenciar(None, j.citacoes.catalogo)
            dialogo_fontes.pedir_citacao(None, j.citacoes.catalogo, None)
        checa_igual(len(capt.dialogos), 3, "os tres dialogos foram examinados")
        # O formulario da fonte: campos por tipo, erro, tag gerada.
        d = dialogo_fontes.DialogoFonte(None, j.citacoes.catalogo)
        d.show()
        checa_igual([d.tipo.itemData(i) for i in range(d.tipo.count())], list(mod.TIPOS),
                    "o formulario oferece os seis tipos")
        d.tag.setText("")
        d.accept()
        checa("título" in d.erro.text().lower(), f"formulario vazio: o erro diz o que falta ({d.erro.text()!r})")
        d.tag.setText("Livro Com Espaco")
        d._campos["titulo"].setText("Um título")
        d.accept()
        checa("etiqueta" in d.erro.text().lower(), "tag com espaco: recusada")
        d.deleteLater()
        d = dialogo_fontes.DialogoCitacao(None, j.citacoes.catalogo)
        checa(d.previa.text().startswith("Prévia: (SILVA, 2020)"), f"a previa do dialogo ({d.previa.text()!r})")
        d.deleteLater()
        _fechar(gerente)


def main() -> int:
    testar_instrucao()
    testar_textos()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_janela()
    testar_numerico()
    testar_recusas_de_lugar()
    testar_salvar_e_reabrir()
    testar_protecao_e_faixa()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
