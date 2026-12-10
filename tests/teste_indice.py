"""Indice remissivo (0.1.41): os campos XE (Marcar entrada) e INDEX (Inserir indice), Atualizar e F9.

- modelo: ler e escrever o XE (aspas, barras, dois-pontos, \\b \\i \\t \\r \\f), as opcoes do INDEX, a
  ordem alfabetica (sem acento, sem caixa), grupos e letras, subentradas, paginas sem repetir, a
  referencia cruzada, o intervalo do \\r, o tipo \\f, o texto das linhas;
- marcar entrada: o campo XE oculto no cursor, o texto digitado depois da marca nao fica oculto, um
  Ctrl+Z desfaz;
- inserir: a letra do grupo, as entradas em ordem, subentrada, referencia cruzada, paginas pelo layout
  (outro caminho que o do comando), negrito e italico; um Ctrl+Z desfaz tudo; nada se atualiza sozinho;
- atualizar e F9: o resultado refeito, um desfazer, "ja' estava certo" nao mexe no documento;
- salvar e reabrir: validador, begin/separate/end, instrText com xml:space, w:vanish no XE, o XE sem
  separate, a conferencia pos-gravacao, mesmos bytes ao regravar;
- documento do Word: XE e INDEX voltam como vieram (c14n); com opcao que o EditDoc nao entende (\\s, \\d, \\h
  de outro formato) o indice fica como veio e a barra de status diz por que;
- faixa e dialogos: nomes de todo controle e os comandos da aba Referencias.
"""

from __future__ import annotations

import re

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao)
import fixtures_docx as fx

QT = preparar_qt()

from lxml import etree  # noqa: E402

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import indice as mod  # noqa: E402
from editdoc.modelo.documento import Documento, MarcaCampo, Paragrafo, Run  # noqa: E402
from editdoc.modelo.estilos import catalogo_padrao  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}


# -- modelo ---------------------------------------------------------------------------------------

def _xe(instrucao: str):
    return mod.ler_xe(instrucao)


def testar_modelo() -> None:
    secao("modelo: XE, INDEX, ordem, grupos, paginas, referencia cruzada, trecho e tipo")
    x = _xe(' XE "Gato:Siamês" \\b \\i ')
    checa_igual((x.niveis, x.negrito, x.italico, x.consulte, x.marcador, x.tipo),
                (("Gato", "Siamês"), True, True, "", "", ""), "XE com subentrada, \\b e \\i")
    x = _xe(' XE "Gato" \\t "Consulte Felinos" ')
    checa_igual((x.niveis, x.consulte), (("Gato",), "Consulte Felinos"), "\\t: referencia cruzada")
    x = _xe(' XE "Guerra" \\r Trecho \\f "h" \\y "x" ')
    checa_igual((x.marcador, x.tipo), ("Trecho", "h"), "\\r (marcador) e \\f (tipo); \\y e' lido e ignorado")
    x = _xe(' XE Palavra ')
    checa_igual(x.niveis, ("Palavra",), "texto sem aspas: a primeira palavra")
    x = _xe(' XE "a\\:b\\"c:d" ')
    checa_igual(x.niveis, ('a:b"c', "d"), "barra: dois-pontos e aspas do texto; dois-pontos solto separa")
    x = _xe(' XE "a:b:c:d:e:f:g:h:i:j:k" ')
    checa_igual(len(x.niveis), 9, "no maximo 9 niveis")
    for ruim in (' XE ', ' XE "" ', ' XE ":" ', ' PAGE ', ' INDEX '):
        checa(_xe(ruim) is None, f"nao e' entrada: {ruim.strip()!r}")
    longa = _xe(' XE "' + "x" * 400 + '" ')
    checa_igual(len(longa.niveis[0]), 255, "o texto e' cortado em 255, como o Word")

    for principal, sub, neg, ita, cons in (
            ("Gato", "", False, False, ""), ('Com "aspas": e dois-pontos', "", False, False, ""),
            ("Gato", "Siamês:Filhote", True, True, "Consulte \"Felinos\""),
            ("Barra \\ aqui", "x", False, True, "")):
        i = mod.instrucao_xe(principal, sub, neg, ita, cons)
        lido = _xe(i)
        esperado = (principal,) + tuple(sub.split(":") if sub else ())
        checa_igual((lido.niveis, lido.negrito, lido.italico, lido.consulte),
                    (esperado, neg, ita, cons), f"escreve e le' de volta: {i.strip()}")
    checa_igual(mod.instrucao_xe("Gato"), ' XE "Gato" ', "a instrucao simples, como o Word")
    checa_igual(mod.instrucao_xe(" a\tb \n c ", "", False, False, ""), ' XE "a b c" ',
                "espacos e quebras viram um espaco")
    checa_igual(mod.instrucao_xe("Gato", "Siamês", True, False, "Veja"),
                ' XE "Gato:Siamês" \\b \\t "Veja" ', "\\b e \\t na ordem")

    o = mod.opcoes_da_instrucao(' INDEX \\h "A" \\c "2" \\z "1046" ')
    checa_igual((o.cabecalho, o.colunas), (True, 2), "INDEX \\h \"A\" \\c \"2\"")
    o = mod.opcoes_da_instrucao(' INDEX \\c "2" \\z "1046" ')
    checa_igual((o.cabecalho, o.colunas), (False, 2), "sem \\h: sem letra")
    o = mod.opcoes_da_instrucao(' INDEX \\h "" ')
    checa_igual(o.cabecalho, False, "\\h vazio: sem letra")
    for boa in (mod.INSTRUCAO_PADRAO, ' INDEX \\z "1046" ', ' INDEX \\h "A" \\c "3" \\z "1046" ',
                ' INDEX \\h "" '):
        checa_igual(mod.reconstruivel(boa), "", f"o EditDoc refaz: {boa.strip()}")
    for opcao in "dsy":  # campos2: \b \e \f \g \k \l \p \r passaram a ser refeitos
        motivo = mod.reconstruivel(f' INDEX \\{opcao} "x" \\h "A" ')
        checa(f"\\{opcao}" in motivo and "não reconstrói" in motivo, f"nao refaz \\{opcao}")
    checa("\\h" in mod.reconstruivel(' INDEX \\h "—A—" '), "nao refaz \\h de outro formato")
    checa(mod.eh_xe(mod.campo_xe(' XE "a" ')) and mod.campo_xe(' XE "a" ').sem_resultado,
          "o campo XE nao tem resultado")
    checa(mod.eh_indice(mod.campo_indice()) and not mod.eh_indice(mod.campo_xe(' XE "a" ')),
          "tipos de campo")

    def marca(inst: str, pagina: str, fim: str = ""):
        return mod.Marca(_xe(inst), pagina, fim)

    marcas = [marca(' XE "Banana" ', "2"), marca(' XE "ágata" \\b ', "1"),
              marca(' XE "banana:prata" ', "3"), marca(' XE "BANANA" \\i ', "4"),
              marca(' XE "Banana" ', "2"), marca(' XE "3d" ', "5"), marca(' XE "Éter" ', "6"),
              marca(' XE "Cacau" \\t "Consulte Chocolate" ', "7"),
              marca(' XE "Zebra" \\f "t" ', "8"), marca(' XE "abacaxi" ', "9", "11"),
              marca(' XE "abacaxi" ', "9"), marca(' XE "Cacau:Pó" ', "7")]
    linhas = mod.montar_linhas(marcas, mod.Opcoes(cabecalho=True))
    resumo = [(x.nivel, x.texto, tuple(p.texto for p in x.paginas), x.consulte) for x in linhas]
    checa_igual(resumo, [
        (0, "Símbolos", (), ""), (1, "3d", ("5",), ""),
        (0, "A", (), ""), (1, "abacaxi", ("9–11", "9"), ""), (1, "ágata", ("1",), ""),
        (0, "B", (), ""), (1, "Banana", ("2", "4"), ""), (2, "prata", ("3",), ""),
        (0, "C", (), ""), (1, "Cacau", (), "Consulte Chocolate"), (2, "Pó", ("7",), ""),
        (0, "E", (), ""), (1, "Éter", ("6",), "")],
        "ordem sem acento e sem caixa; Simbolos antes; grupos; \\f fora; \\t sem pagina; \\r "
        "em trecho; pagina repetida so' uma vez")
    banana = next(x for x in linhas if x.texto == "Banana")
    checa_igual([(p.texto, p.negrito, p.italico) for p in banana.paginas],
                [("2", False, False), ("4", False, True)],
                "o italico do XE vai para a pagina dele; a caixa diferente e' a mesma entrada")
    agata = next(x for x in linhas if x.texto == "ágata")
    checa(agata.paginas[0].negrito, "\\b: pagina em negrito")
    checa_igual(mod.quantas_entradas(linhas), 8, "oito entradas (os cabecalhos nao contam)")
    sem = mod.montar_linhas(marcas, mod.Opcoes(cabecalho=False))
    checa(all(x.nivel > 0 for x in sem), "sem \\h: sem cabecalho")
    checa_igual(mod.letra_do_grupo("Ágata"), "A", "a letra do grupo sem acento")
    checa_igual(mod.letra_do_grupo("42"), "Símbolos", "numero: grupo dos simbolos")

    ps = mod.paragrafos_do_indice(linhas, {1: "Index1", 2: "Index2"}, "IndexHeading")
    textos = ["".join(r.texto for r in p.runs) for p in ps]
    checa_igual(textos[:4], ["Símbolos", "3d, 5", "A", "abacaxi, 9–11, 9"], "texto das linhas")
    checa_igual([p.estilo for p in ps[:5]], ["IndexHeading", "Index1", "IndexHeading", "Index1",
                                             "Index1"], "estilos: grupo, nivel 1")
    checa_igual(textos[9], "Cacau, Consulte Chocolate", "so' referencia cruzada")
    checa_igual(ps[10].estilo, "Index2", "subentrada no estilo do nivel 2")
    pg = [r for r in ps[4].runs if r.negrito]
    checa_igual([r.texto for r in pg], ["1"], "o numero em negrito e' um run so' dele")
    vazio = mod.paragrafos_do_indice([], {}, None, "Normal")
    checa_igual("".join(r.texto for r in vazio[0].runs), mod.SEM_ENTRADAS, "sem entradas: o aviso")


# -- documento de teste ---------------------------------------------------------------------------

def _filler(prefixo: str, n: int) -> list:
    return [Paragrafo(runs=[Run(f"{prefixo} {i} " + "palavra " * 14)]) for i in range(n)]


def documento(marcadores: bool = False) -> Documento:
    """Cerca de seis paginas de texto com os termos que os testes marcam: Banana (inicio, meio e
    fim), ágata (inicio), abacaxi (meio), Cítrico (fim). Com `marcadores`, um marcador "Trecho"
    cobre do primeiro ao ultimo termo."""
    ps = [Paragrafo(runs=[Run("Introdução")], estilo="Heading1")]
    ps += _filler("abertura", 4)
    ps.append(Paragrafo(runs=[Run("A Banana aparece cedo e a ágata tambem. " + "palavra " * 10)]))
    ps += _filler("miolo", 40)
    ps.append(Paragrafo(runs=[Run("No meio o abacaxi e outra Banana. " + "palavra " * 10)]))
    ps += _filler("fim", 50)
    ps.append(Paragrafo(runs=[Run("Perto do fim, o Cítrico e a Banana. " + "palavra " * 10)]))
    ps += _filler("rodape", 6)
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def _selecionar(painel, trecho: str, ocorrencia: int = 0) -> None:
    doc = painel.documento_corpo()
    plano = doc.toPlainText()
    pos = -1
    for _ in range(ocorrencia + 1):
        pos = plano.index(trecho, pos + 1)
    c = painel.textCursor()
    c.setPosition(pos)
    c.setPosition(pos + len(trecho), c.MoveMode.KeepAnchor)
    painel.setTextCursor(c)


def _abrir_janela(gerente, modelo: Documento, tmp, nome: str = "indice.docx"):
    arquivo = tmp / nome
    arquivo.write_bytes(escrever(modelo))
    return _abrir(gerente, arquivo), arquivo


def _abrir(gerente, arquivo):
    j = gerente.abrir(str(arquivo))
    drenar_eventos()
    j.painel.setFocus()
    return j


def _fechar(gerente) -> None:
    import teste_sumario as ts
    ts._fechar(gerente)


def _dialogos(**kw):
    import teste_sumario as ts
    return ts.dialogos(**kw)


def _tecla(painel, tecla, mod_=None) -> None:
    import teste_sumario as ts
    ts._tecla(painel, tecla, mod_)


def _marcar(j, trecho: str, sub: str = "", negrito: bool = False, italico: bool = False,
            consulte: str = "", principal: str | None = None, ocorrencia: int = 0) -> str:
    """Seleciona `trecho` e usa o comando pela janela, com o dialogo trocado. Devolve a entrada
    que o dialogo recebeu como sugestao."""
    _selecionar(j.painel, trecho, ocorrencia)
    visto: list[str] = []

    def dialogo(sugerida: str):
        visto.append(sugerida)
        return {"principal": principal if principal is not None else sugerida, "sub": sub,
                "negrito": negrito, "italico": italico, "consulte": consulte}

    original = j._pedir_entrada_indice
    j._pedir_entrada_indice = dialogo
    try:
        j.comandos.acao("marcar_entrada_indice").trigger()
    finally:
        j._pedir_entrada_indice = original
    drenar_eventos(2)
    return visto[0] if visto else ""


def _inserir_indice(j, cabecalho: bool = True) -> None:
    original = j._pedir_indice
    j._pedir_indice = lambda: {"cabecalho": cabecalho}
    try:
        j.comandos.acao("inserir_indice").trigger()
    finally:
        j._pedir_indice = original
    drenar_eventos(2)


def _fim_do_documento(painel) -> None:
    c = painel.textCursor()
    c.movePosition(c.MoveOperation.End)
    painel.setTextCursor(c)


def _resultado(doc, k: int = 0) -> list[str]:
    """O texto de cada paragrafo do resultado do INDEX (sem as marcas)."""
    from editdoc.edicao import indice as ed
    ini, fim, _campo = ed.indices(doc)[k]
    texto = doc.toPlainText()[ini:fim + 1]
    return [t.replace("￼", "") for t in texto.split("\n") if t.replace("￼", "")]


def _pagina_do_xe(painel, k: int) -> str:
    """A folha do k-esimo XE (na ordem do documento) pela origem da primeira linha do paragrafo
    dele (outro caminho que o do comando)."""
    import teste_sumario as ts
    from editdoc.edicao import indice as ed
    doc = painel.documento_corpo()
    ini, _fim, _xe = ed.entradas(doc)[k]
    return ts._pagina_esperada(painel, doc.findBlock(ini))


def _pagina_da_entrada(painel, *niveis: str, italico: bool | None = None) -> str:
    """A folha do primeiro XE com esses niveis (e, se dado, com o italico)."""
    from editdoc.edicao import indice as ed
    doc = painel.documento_corpo()
    k = next(i for i, (_a, _b, x) in enumerate(ed.entradas(doc))
             if x.niveis == niveis and (italico is None or x.italico == italico))
    return _pagina_do_xe(painel, k)


def _xes(doc) -> list[tuple]:
    from editdoc.edicao import indice as ed
    return [(x.niveis, x.negrito, x.italico, x.consulte) for _i, _f, x in ed.entradas(doc)]


# -- marcar ---------------------------------------------------------------------------------------

def testar_marcar_entrada() -> None:
    secao("marcar entrada: campo XE oculto no cursor, texto depois nao oculto, um desfazer")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.ponte_qt import marcas as pq_marcas
    from editdoc.ponte_qt import propriedades as pq_props

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        antes = doc.toPlainText()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        sugerida = _marcar(j, "Banana")
        checa_igual(sugerida, "Banana", "o dialogo recebe o texto selecionado")
        checa_igual(_xes(doc), [(("Banana",), False, False, "")], "um XE: Banana")
        checa(mensagens and "Banana" in mensagens[-1], "a barra de status diz a entrada")
        ini, fim, campo = ed.entradas(doc)[0]
        checa_igual(campo.niveis, ("Banana",), "lido de volta")
        plano = doc.toPlainText()
        checa_igual(plano.replace("￼", ""), antes.replace("￼", ""),
                    "o texto do documento nao muda (as marcas nao tem texto)")
        c = p.textCursor()
        checa_igual(c.position(), fim + 1, "o cursor fica depois do campo")
        # As marcas estao em texto oculto (w:vanish nos extras) e nao tem resultado.
        achou = []
        for pos in (ini, fim):
            cursor = p.textCursor()
            cursor.setPosition(pos + 1)
            achou.append(pq_props.extras_de_rpr(cursor.charFormat()))
        checa(all(e and "vanish" in e for e in achou), "as duas marcas tem w:vanish nos extras")
        checa(pq_marcas.marca_de(_formato_em(doc, ini)).campo.sem_resultado,
              "o campo nao tem resultado (sem separate)")
        # Digitar logo depois da marca: o texto nao herda o w:vanish.
        import teste_sumario as ts
        ts._digitar(p, "XYZ")
        pos_xyz = doc.toPlainText().index("XYZ")
        cursor = p.textCursor()
        cursor.setPosition(pos_xyz + 1)
        extras = pq_props.extras_de_rpr(cursor.charFormat())
        checa(not extras or "vanish" not in extras, "o texto digitado depois do XE nao fica oculto")
        # Um desfazer por marcacao (a digitacao antes dele).
        for _ in range(3):
            _tecla(p, Qt.Key.Key_Z, ctrl)
            if not ed.entradas(doc):
                break
        checa_igual(ed.entradas(doc), [], "Ctrl+Z desfaz a marca")
        checa_igual(doc.toPlainText(), antes, "e o texto volta ao de antes")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(len(ed.entradas(doc)), 1, "Ctrl+Y refaz a marca")
        # Subentrada, negrito, italico e referencia cruzada.
        _marcar(j, "Banana", sub="prata:nanica", negrito=True, italico=True,
                consulte="Consulte Frutas", ocorrencia=1)
        checa_igual(_xes(doc)[-1], (("Banana", "prata", "nanica"), True, True, "Consulte Frutas"),
                    "subentrada com tres niveis, \\b, \\i e \\t")
        # Sem texto: recusa, nada entra.
        n = len(ed.entradas(doc))
        _marcar(j, "ágata", principal="  ")
        checa_igual(len(ed.entradas(doc)), n, "entrada vazia: nada entra")
        checa("Escreva" in mensagens[-1], "e a barra de status diz por que")
        # Sem selecao, no cursor: a sugestao vem vazia.
        c = p.textCursor()
        c.setPosition(doc.toPlainText().index("meio") + 4)
        p.setTextCursor(c)
        visto = []
        j._pedir_entrada_indice = lambda s: visto.append(s)  # cancela
        j.comandos.acao("marcar_entrada_indice").trigger()
        drenar_eventos(2)
        checa_igual(visto, [""], "sem selecao: sugestao vazia; cancelar nao marca")
        _fechar(gerente)


def _formato_em(doc, pos: int):
    from editdoc.ponte_qt import links as pq_links
    return pq_links.formato_em(doc, pos)


# -- inserir e atualizar --------------------------------------------------------------------------

def _marcar_os_termos(j) -> None:
    _marcar(j, "Banana")                                  # 0: pagina do inicio
    _marcar(j, "ágata")                                   # 1
    _marcar(j, "abacaxi", negrito=True)                   # 2
    _marcar(j, "Banana", sub="prata", ocorrencia=1)       # 3 (a Banana do meio, como subentrada)
    _marcar(j, "Banana", italico=True, ocorrencia=2)      # 4 (a do fim)
    _marcar(j, "Cítrico", consulte="Consulte Limão")      # 5


def _esperado_do_indice(painel) -> list[str]:
    """As linhas que o indice deve ter, com as paginas pelo layout (a origem do paragrafo)."""
    pag = lambda *n, **kw: _pagina_da_entrada(painel, *n, **kw)  # noqa: E731
    # Banana: a do inicio e a do fim (a do meio e' a subentrada prata).
    banana = ", ".join(dict.fromkeys([pag("Banana"), pag("Banana", italico=True)]))
    return ["A", f"abacaxi, {pag('abacaxi')}", f"ágata, {pag('ágata')}",
            "B", f"Banana, {banana}", f"prata, {pag('Banana', 'prata')}",
            "C", "Cítrico, Consulte Limão"]


def testar_inserir_e_atualizar() -> None:
    secao("inserir o indice, paginas pelo layout, um desfazer, atualizar e F9")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.ponte_qt import estilos as pq_estilos

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arquivo = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        _marcar_os_termos(j)
        checa_igual(len(ed.entradas(doc)), 6, "seis XE marcados")
        paginas = {_pagina_do_xe(p, k) for k in range(6)}
        checa(len(paginas) >= 3, f"os termos estao em varias paginas ({sorted(paginas)})")
        # Sem nada para inserir antes: a barra diz que nao ha' indice.
        j.comandos.acao("atualizar_indice").trigger()
        checa("não tem índice" in mensagens[-1], "atualizar sem indice: a barra de status avisa")
        antes = doc.toPlainText()
        passos_antes = doc.availableUndoSteps()
        _fim_do_documento(p)
        _inserir_indice(j)
        checa_igual(len(ed.indices(doc)), 1, "um campo INDEX")
        esperado = _esperado_do_indice(p)
        checa_igual(_resultado(doc), esperado, "as linhas: grupo, entrada, subentrada, referencia "
                                              "cruzada, paginas do layout")
        checa(mensagens and "Índice inserido com 5 entradas" in mensagens[-1],
              "a barra de status diz as entradas")
        cat = pq_estilos.catalogo(doc)
        checa(cat.por_nome("index 1") is not None and cat.por_nome("index 2") is not None
              and cat.por_nome("index heading") is not None, "os estilos index 1, 2 e heading criados")
        ini, fim, campo = ed.indices(doc)[0]
        checa_igual(campo.instrucao(), mod.INSTRUCAO_PADRAO, "o codigo: INDEX \\h \"A\" \\z \"1046\"")
        estilos_dos_blocos = []
        b = doc.findBlock(ini)
        while b.isValid() and b.position() <= fim:
            if b.text().replace("￼", ""):
                estilos_dos_blocos.append(cat.itens[pq_estilos.estilo_do_bloco(b.blockFormat())].nome)
            b = b.next()
        checa_igual(estilos_dos_blocos, ["index heading", "index 1", "index 1", "index heading",
                                         "index 1", "index 2", "index heading", "index 1"],
                    "o estilo de cada linha")
        # O fim do campo fica num paragrafo proprio, depois da ultima linha.
        checa(doc.findBlock(fim).text().replace("￼", "") == "", "o fim do campo num paragrafo so' dele")
        depois = doc.toPlainText()
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), antes, "um Ctrl+Z desfaz o indice inteiro")
        checa_igual(len(ed.indices(doc)), 0, "e o campo some")
        checa_igual(len(ed.entradas(doc)), 6, "os XE continuam")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(doc.toPlainText(), depois, "Ctrl+Y refaz")
        checa_igual(_resultado(doc), esperado, "o indice refeito e' o mesmo")
        # Nada se atualiza sozinho: marcar outra entrada nao muda o indice.
        _marcar(j, "outra Banana", principal="Mamão")
        checa_igual(_resultado(doc), esperado, "marcar nao atualiza o indice")
        # Atualizar (cursor dentro do indice): entra o M novo, no grupo dele.
        c = p.textCursor()
        c.setPosition(ed.indices(doc)[0][0] + 2)
        p.setTextCursor(c)
        antes_atualizar = doc.toPlainText()
        j.comandos.acao("atualizar_indice").trigger()
        drenar_eventos(2)
        novo = _resultado(doc)
        pag_mamao = _pagina_da_entrada(p, "Mamão")
        checa_igual(novo, esperado + ["M", f"Mamão, {pag_mamao}"],
                    "atualizar: o grupo M com a pagina do XE novo")
        checa("Índice atualizado: 6 entradas" in mensagens[-1], "a barra de status diz as entradas")
        checa_igual(len(ed.indices(doc)), 1, "continua um campo so'")
        atualizado = doc.toPlainText()
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), antes_atualizar, "um Ctrl+Z volta ao indice de antes")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(doc.toPlainText(), atualizado, "Ctrl+Y refaz a atualizacao")
        # Texto que empurra o termo para outra pagina: o indice so' muda ao atualizar.
        c = p.textCursor()
        c.setPosition(doc.toPlainText().index("miolo 5 "))
        c.beginEditBlock()
        for i in range(30):
            c.insertText(f"linha extra {i} " + "palavra " * 10)
            c.insertBlock(c.blockFormat(), c.charFormat())
        c.endEditBlock()
        drenar_eventos(2)
        checa_igual(_resultado(doc), novo, "empurrar o texto nao atualiza o indice sozinho")
        checa(_resultado(doc) != _esperado_com_mamao(p), "contraprova: o indice ficou velho")
        # F9 refaz o indice (e o texto dele muda: so' entao).
        passos = doc.availableUndoSteps()
        mensagens.clear()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(_resultado(doc), _esperado_com_mamao(p), "F9: o indice com as paginas de agora")
        checa(mensagens and "índice remissivo" in mensagens[-1], "a barra de status cita o indice")
        corrigido = doc.toPlainText()
        # F9 de novo: nada mudou, nada e' tocado (nem um passo de desfazer novo).
        passos = doc.availableUndoSteps()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(doc.toPlainText(), corrigido, "F9 de novo: o mesmo texto")
        checa_igual(doc.availableUndoSteps(), passos, "e nenhum passo de desfazer novo")
        checa("já estavam atualizados" in mensagens[-1], "a barra de status diz que estava certo")
        # Cursor fora do indice: atualizar refaz o unico.
        c = p.textCursor()
        c.setPosition(5)
        p.setTextCursor(c)
        j.comandos.acao("atualizar_indice").trigger()
        drenar_eventos(2)
        checa_igual(_resultado(doc), _esperado_com_mamao(p), "atualizar de fora: o mesmo indice")
        _fechar(gerente)


def _esperado_com_mamao(painel) -> list[str]:
    from editdoc.edicao import indice as ed
    esperado = _esperado_do_indice(painel)
    return esperado + ["M", f"Mamão, {_pagina_da_entrada(painel, 'Mamão')}"]


def testar_sem_letra_e_sem_entradas() -> None:
    secao("indice sem \\h, e documento sem nenhum XE: o aviso do Word")
    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arquivo = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        _fim_do_documento(p)
        _inserir_indice(j, cabecalho=False)
        checa_igual(_resultado(doc), [mod.SEM_ENTRADAS], "sem XE: Nenhuma entrada de indice...")
        checa_igual(ed.indices(doc)[0][2].instrucao(), ' INDEX \\z "1046" ', "sem \\h no codigo")
        _marcar(j, "ágata")
        _marcar(j, "Cítrico")
        c = p.textCursor()
        c.setPosition(ed.indices(doc)[0][0] + 2)
        p.setTextCursor(c)
        j.comandos.acao("atualizar_indice").trigger()
        drenar_eventos(2)
        pag = [_pagina_da_entrada(p, "ágata"), _pagina_da_entrada(p, "Cítrico")]
        checa_igual(_resultado(doc), [f"ágata, {pag[0]}", f"Cítrico, {pag[1]}"],
                    "sem \\h: so' as entradas, sem a letra do grupo")
        # Dentro do indice nao insere outro.
        c = p.textCursor()
        c.setPosition(ed.indices(doc)[0][0] + 2)
        p.setTextCursor(c)
        n = len(ed.indices(doc))
        _inserir_indice(j)
        checa_igual(len(ed.indices(doc)), n, "dentro do indice: nao insere outro")
        # No meio de um paragrafo: o texto de antes e de depois fica fora do campo.
        c = p.textCursor()
        c.setPosition(doc.toPlainText().index("abertura 2 ") + len("abertura "))
        p.setTextCursor(c)
        _inserir_indice(j)
        checa_igual(len(ed.indices(doc)), 2, "dois indices")
        ini, fim, _campo = ed.indices(doc)[0]
        antes_do_campo = doc.toPlainText()[:ini].replace("￼", "")
        checa(antes_do_campo.rstrip("\n").endswith("abertura "),
              "o texto de antes do cursor ficou fora do campo")
        checa("2 palavra" in doc.toPlainText()[fim + 1:].replace("￼", "")[:30],
              "e o de depois, tambem")
        _fechar(gerente)


def testar_trecho_e_tipo() -> None:
    secao("XE com \\r (trecho de um marcador) e \\f (outro tipo); XE dentro do trecho")
    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas
    from editdoc.modelo.documento import Marcador

    modelo = documento()
    # O marcador "Trecho" do primeiro ao ultimo paragrafo com termo.
    modelo.paragrafos[5].runs.insert(0, Run(marca=Marcador("inicio", "Trecho")))
    modelo.paragrafos[-7].runs.append(Run(marca=Marcador("fim", "Trecho")))
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arquivo = _abrir_janela(gerente, modelo, tmp)
        p = j.painel
        doc = p.documento_corpo()
        _selecionar(p, "ágata")
        c = p.textCursor()
        c.setPosition(c.selectionEnd())
        p.setTextCursor(c)
        # O XE com \r e o com \f entram pelo modelo do campo (o dialogo nao os faz).
        from editdoc.edicao import indice as ed_i
        from editdoc.ponte_qt import marcas as pq_marcas
        from editdoc.ponte_qt import propriedades as pq_props
        cursor = p.textCursor()
        cf = ed_i._formato_da_marca(cursor)
        cursor.beginEditBlock()
        for instrucao in (' XE "Guerra" \\r Trecho ', ' XE "Escondida" \\f "t" ', ' XE "Longe" '):
            pq_marcas.inserir(cursor, MarcaCampo("inicio", mod.campo_xe(instrucao)), cf)
            pq_marcas.inserir(cursor, MarcaCampo("fim"), cf)
        cursor.endEditBlock()
        checa_igual(len(ed.entradas(doc)), 3, "tres XE")
        _fim_do_documento(p)
        _inserir_indice(j, cabecalho=False)
        pag_ini = _pagina_do_marcador(p, "Trecho", 0)
        pag_fim = _pagina_do_marcador(p, "Trecho", 1)
        checa(pag_ini != pag_fim, f"o trecho cobre mais de uma pagina ({pag_ini} a {pag_fim})")
        resultado = _resultado(doc)
        checa(f"Guerra, {pag_ini}–{pag_fim}" in resultado, f"\\r: o trecho do marcador ({resultado})")
        checa(not any(x.startswith("Escondida") for x in resultado), "\\f: outro tipo fica de fora")
        checa(any(x.startswith("Longe, ") for x in resultado), "o XE comum entra")
        _fechar(gerente)


def _documento_com_muitos_xe(n: int = 70) -> Documento:
    """`n` paragrafos de texto, cada um com um XE "Termo NN" (como o Word grava: runs ocultas)."""
    from editdoc.formato_docx import propriedades as fx_props
    oculto = fx_props.rpr_com_oculto(None, True)
    ps = [Paragrafo(runs=[Run("Introdução")], estilo="Heading1")]
    for i in range(n):
        instr = mod.instrucao_xe(f"Termo {i:02d}")
        ps.append(Paragrafo(runs=[
            Run(f"item {i:02d} " + "palavra " * 14),
            Run(marca=MarcaCampo("inicio", mod.campo_xe(instr)), extras=oculto),
            Run(marca=MarcaCampo("fim"), extras=oculto)]))
    return Documento(paragrafos=ps, estilos=catalogo_padrao())


def testar_indice_empurra_o_texto() -> None:
    secao("indice grande no alto: as paginas dos XE sao corrigidas depois do layout, um desfazer")
    from PySide6.QtCore import Qt

    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    ctrl = Qt.KeyboardModifier.ControlModifier
    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, _documento_com_muitos_xe(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        checa_igual(len(ed.entradas(doc)), 70, "setenta XE vindos do arquivo")
        antes = doc.toPlainText()
        paginas_antes = [_pagina_do_xe(p, k) for k in range(70)]
        c = p.textCursor()
        c.setPosition(0)
        c.movePosition(c.MoveOperation.EndOfBlock)
        p.setTextCursor(c)
        _inserir_indice(j, cabecalho=False)
        resultado = _resultado(doc)
        checa_igual(len(resultado), 70, "setenta linhas no indice")
        paginas = [_pagina_do_xe(p, k) for k in range(70)]
        checa(paginas != paginas_antes, "o indice empurrou os termos para outras folhas")
        checa_igual(resultado, [f"Termo {k:02d}, {paginas[k]}" for k in range(70)],
                    "cada linha com a pagina de agora (conferida pela origem do paragrafo)")
        mensagens: list[str] = []
        p.mensagem.connect(mensagens.append)
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa("já estavam atualizados" in mensagens[-1], "F9 logo depois: nada a atualizar")
        _tecla(p, Qt.Key.Key_Z, ctrl)
        checa_igual(doc.toPlainText(), antes, "um Ctrl+Z desfaz o indice e as correcoes de pagina")
        _tecla(p, Qt.Key.Key_Y, ctrl)
        checa_igual(_resultado(doc), resultado, "Ctrl+Y devolve o indice")
        _fechar(gerente)


def _pagina_do_marcador(painel, nome: str, fim: int) -> str:
    import teste_sumario as ts
    from editdoc.edicao import sumario as ed_s
    doc = painel.documento_corpo()
    ini, f = ed_s.intervalos_de_marcadores(doc)[nome]
    return ts._pagina_esperada(painel, doc.findBlock(f if fim else ini))


# -- salvar e reabrir -----------------------------------------------------------------------------

def testar_salvar_e_reabrir() -> None:
    secao("salvar e reabrir: validador, XE oculto sem separate, INDEX completo, mesmos bytes")
    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.formato_docx import conferencia
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, arquivo = _abrir_janela(gerente, documento(), tmp)
        p = j.painel
        doc = p.documento_corpo()
        _marcar_os_termos(j)
        import teste_sumario as ts
        _marcar(j, "ágata", principal="a:b \"q\"")
        ts._digitar(p, "XYZ")
        _fim_do_documento(p)
        _inserir_indice(j)
        resultado = _resultado(doc)
        perdas: list = []
        with _dialogos(pedir_perda=lambda _p, _n, linhas: perdas.append(linhas) or "salvar"):
            checa(j.salvar() is True, "salvar grava (a conferencia aceita o indice)")
        checa_igual(perdas, [], "sem aviso de perda")
        partes = fx.partes_de(arquivo.read_bytes())
        checa_igual(ordem.validar(partes), [], "o pacote salvo passa no validador")
        xml = partes["word/document.xml"].decode("utf-8")
        raiz = etree.fromstring(partes["word/document.xml"])
        instrucoes = raiz.xpath("//w:instrText/text()", namespaces=NS)
        xes = [t for t in instrucoes if t.strip().startswith("XE")]
        checa_igual(len(xes), 7, "sete instrText de XE")
        checa(' XE "Banana" ' in xes and ' XE "abacaxi" \\b ' in xes
              and ' XE "Cítrico" \\t "Consulte Limão" ' in xes
              and ' XE "Banana:prata" ' in xes and ' XE "Banana" \\i ' in xes,
              "as instrucoes como o Word grava")
        checa(' XE "a\\:b \\"q\\"" ' in xes, "dois-pontos e aspas do texto com barra")
        # Cada XE: begin, instrText e end, todos com w:vanish, sem separate.
        for instr in raiz.xpath("//w:r[w:instrText[starts-with(normalize-space(.), 'XE')]]",
                                namespaces=NS):
            ant, prox = instr.getprevious(), instr.getnext()
            checa(ant.find("w:fldChar", NS).get(f"{{{W}}}fldCharType") == "begin"
                  and prox.find("w:fldChar", NS).get(f"{{{W}}}fldCharType") == "end",
                  "o XE: begin, instrText e end, sem separate")
            checa(all(r.find("w:rPr/w:vanish", NS) is not None for r in (ant, instr, prox)),
                  "as tres runs do XE em w:vanish")
            break
        sem_oculto = raiz.xpath("//w:r[w:t[contains(., 'XYZ')]]", namespaces=NS)
        checa(sem_oculto and sem_oculto[0].find("w:rPr/w:vanish", NS) is None,
              "o texto digitado depois do XE nao esta' em w:vanish no arquivo")
        n_xe = len(xes)
        tipos = re.findall(r'w:fldCharType="(\w+)"', xml)
        checa_igual((tipos.count("begin"), tipos.count("separate"), tipos.count("end")),
                    (n_xe + 1, 1, n_xe + 1), "begin e end de cada XE mais o INDEX; um separate so' (o INDEX)")
        checa(re.search(r'<w:instrText xml:space="preserve"> INDEX \\h "A" \\z "1046" </w:instrText>',
                        xml) is not None, "o codigo do INDEX com xml:space")
        estilos = etree.fromstring(partes["word/styles.xml"])
        nomes = estilos.xpath("//w:style/w:name/@w:val", namespaces=NS)
        checa("index 1" in nomes and "index 2" in nomes and "index heading" in nomes,
              "styles.xml com index 1, index 2 e index heading")
        paragrafos = raiz.xpath("//w:p[w:pPr/w:pStyle[starts-with(@w:val,'Index')]]", namespaces=NS)
        textos = ["".join(t.text or "" for t in x.iter(f"{{{W}}}t")) for x in paragrafos]
        checa_igual(textos, resultado, "os paragrafos do INDEX no arquivo (sem o XE oculto)")
        negritos = raiz.xpath("//w:r[w:rPr/w:b][w:t='%s']" % _pagina_da_entrada(p, "abacaxi"), namespaces=NS)
        checa(negritos, "a pagina do XE com \\b esta' em negrito no arquivo")
        _modelo, avisos = ler(arquivo.read_bytes())
        checa_igual(avisos, [], "o arquivo salvo abre sem aviso")
        _fechar(gerente)
        # Reabrir.
        gerente = GerenteDeJanelas(configuracao.padrao())
        j = _abrir(gerente, arquivo)
        doc = j.painel.documento_corpo()
        checa_igual(_resultado(doc), resultado, "reaberto: o mesmo indice")
        checa_igual(len(ed.indices(doc)), 1, "reaberto: o INDEX continua campo")
        checa_igual(len(ed.entradas(doc)), n_xe, "reaberto: os XE continuam campos")
        dados1 = escrever(j._modelo_atual())
        checa(dados1 == escrever(ler(dados1)[0]), "reaberto e salvo de novo: os mesmos bytes")
        conferencia.conferir(dados1, j._modelo_atual())
        checa(True, "a conferencia aceita o documento reaberto")
        # F9 no documento reaberto: o indice ja' esta' certo, nada muda.
        passos = doc.availableUndoSteps()
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        checa_igual(doc.availableUndoSteps(), passos, "F9 no documento reaberto: nada a refazer")
        _fechar(gerente)


# -- documento do Word ----------------------------------------------------------------------------

def _run_oculto(corpo: str) -> str:
    return f"<w:r><w:rPr><w:vanish/></w:rPr>{corpo}</w:r>"


def _xe_do_word(texto: str) -> str:
    return (_run_oculto('<w:fldChar w:fldCharType="begin"/>')
            + _run_oculto(f'<w:instrText xml:space="preserve"> XE "{texto}" </w:instrText>')
            + _run_oculto('<w:fldChar w:fldCharType="end"/>'))


def _corpo_do_word(instrucao: str, entradas: str = "ágata, 1") -> str:
    def t(texto: str) -> str:
        return f'<w:r><w:t>{texto}</w:t></w:r>'

    partes = entradas.split("|")
    primeiro = (fx._fld("begin") + fx._instr(instrucao) + fx._fld("separate") + t(partes[0]))
    linhas = f"<w:p>{primeiro}</w:p>" + "".join(f"<w:p>{t(x)}</w:p>" for x in partes[1:])
    return ('<w:p><w:r><w:t>Texto da ágata e da Banana</w:t></w:r>'
            + _xe_do_word("ágata") + _xe_do_word("Banana:prata") + "</w:p>"
            + linhas + "<w:p>" + fx._fld("end") + "</w:p>")


def _paragrafos_c14n(xml: bytes, quantos: int) -> list[bytes]:
    corpo = etree.fromstring(xml).find(f"{{{W}}}body")
    return [etree.tostring(p, method="c14n") for p in list(corpo)[:quantos]]


def testar_documento_do_word() -> None:
    secao("INDEX e XE do Word: preservados sem atualizar; atualizar refaz; opcao desconhecida fica")
    from editdoc import configuracao
    from editdoc.edicao import indice as ed
    from editdoc.interface.gerente import GerenteDeJanelas

    instrucao = ' INDEX \\c "2" \\h "A" \\z "1046" '
    origem = fx.docx_com_xml(_corpo_do_word(instrucao, "A|ágata, 9|B|Banana|prata, 9"))
    direto = escrever(ler(origem)[0])
    with pasta_temporaria() as tmp:
        arquivo = tmp / "word.docx"
        arquivo.write_bytes(origem)
        gerente = GerenteDeJanelas(configuracao.padrao())
        j = _abrir(gerente, arquivo)
        p = j.painel
        doc = p.documento_corpo()
        checa_igual(len(ed.indices(doc)), 1, "o INDEX do Word e' reconhecido")
        checa_igual(_xes(doc), [(("ágata",), False, False, ""), (("Banana", "prata"), False, False, "")],
                    "e os dois XE")
        salvo = escrever(j._modelo_atual())
        a = fx.partes_de(salvo)["word/document.xml"]
        b = fx.partes_de(direto)["word/document.xml"]
        checa_igual(etree.tostring(etree.fromstring(a), method="c14n"),
                    etree.tostring(etree.fromstring(b), method="c14n"),
                    "abrir e salvar sem atualizar: o document.xml do escritor, em c14n")
        o = _paragrafos_c14n(fx.partes_de(origem)["word/document.xml"], 7)
        s = _paragrafos_c14n(a, 7)
        checa_igual(s, o, "os paragrafos (XE oculto, INDEX e fim) voltam como o Word gravou (c14n)")
        checa(b"<w:vanish/>" in etree.tostring(etree.fromstring(a)) or b"<w:vanish" in a,
              "os XE continuam ocultos")
        # F9: o texto do indice do Word difere do que o EditDoc faz: refaz, com as paginas do layout.
        j.comandos.acao("atualizar_campos").trigger()
        drenar_eventos(2)
        resultado = _resultado(doc)
        checa(resultado[0] == "A" and resultado[1].startswith("ágata, ") and "prata, " in resultado[-1],
              f"o indice refeito: letra, entrada e subentrada ({resultado})")
        checa("Banana" in resultado[3] and not resultado[3].startswith("Banana, "),
              "Banana so' tem a subentrada: a linha dela sem numero")
        dados = escrever(j._modelo_atual())
        partes = fx.partes_de(dados)
        checa_igual(ordem.validar(partes), [], "o pacote atualizado passa no validador")
        xml = partes["word/document.xml"].decode("utf-8")
        checa(' INDEX \\c "2" \\h "A" \\z "1046" ' in xml, "o codigo do INDEX (com \\c) continua")
        _modelo, avisos = ler(dados)
        checa_igual(avisos, [], "o arquivo atualizado abre sem aviso")
        _fechar(gerente)

    # Opcao que o EditDoc nao entende: o indice fica como veio e a barra de status diz por que.
    for instr in (' INDEX \\s "Cap" \\h "A" ', ' INDEX \\h "—A—" ', ' INDEX \\d "-" \\h "A" '):
        origem = fx.docx_com_xml(_corpo_do_word(instr, "A|ágata, 9"))
        with pasta_temporaria() as tmp:
            arquivo = tmp / "estranho.docx"
            arquivo.write_bytes(origem)
            gerente = GerenteDeJanelas(configuracao.padrao())
            j = _abrir(gerente, arquivo)
            p = j.painel
            doc = p.documento_corpo()
            mensagens: list[str] = []
            p.mensagem.connect(mensagens.append)
            antes = doc.toPlainText()
            passos = doc.availableUndoSteps()
            j.comandos.acao("atualizar_indice").trigger()
            drenar_eventos(2)
            checa("não reconstrói" in (mensagens[-1] if mensagens else ""),
                  f"{instr.strip()}: a barra de status diz que nao refaz")
            j.comandos.acao("atualizar_campos").trigger()
            drenar_eventos(2)
            checa_igual((doc.toPlainText(), doc.availableUndoSteps()), (antes, passos),
                        "e nem o atualizar campos (F9) mexe nele")
            salvo = fx.partes_de(escrever(j._modelo_atual()))["word/document.xml"]
            o = _paragrafos_c14n(fx.partes_de(origem)["word/document.xml"], 6)
            checa_igual(_paragrafos_c14n(salvo, 6), o, "o arquivo salvo: o indice como veio (c14n)")
            _fechar(gerente)


# -- faixa e dialogos -----------------------------------------------------------------------------

def testar_faixa_e_dialogos() -> None:
    secao("faixa e dialogos: nomes de todo controle e os comandos da aba Referencias")
    from PySide6.QtWidgets import QToolButton

    import teste_acessibilidade as ta
    from editdoc import configuracao
    from editdoc.interface import dialogo_indice
    from editdoc.interface.gerente import GerenteDeJanelas

    with pasta_temporaria() as tmp:
        gerente = GerenteDeJanelas(configuracao.padrao())
        j, _arq = _abrir_janela(gerente, documento(), tmp)
        botoes = [b.text() for b in j.faixa._referencias.findChildren(QToolButton)]
        for esperado in ("Marcar Entrada", "Inserir Índice", "Atualizar Índice", "Índice ▾"):
            checa(esperado in botoes, f"a aba Referencias tem '{esperado}'")
        nomes = {b.accessibleName() for b in j.faixa._referencias.findChildren(QToolButton)}
        for inicio in ("Marcar a entrada do índice", "Inserir o índice remissivo",
                       "Atualizar o índice remissivo"):
            checa(any(n.startswith(inicio) for n in nomes), f"nome acessivel do botao: {inicio}...")
        checa_igual(j.comandos.acao("marcar_entrada_indice").shortcut().toString(), "Alt+Shift+X",
                    "Alt+Shift+X marca a entrada, como no Word")
        faltam = ta.nomes_faltando(j)
        checa(not faltam, "nenhum controle da janela sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        with ta.Capturador() as capt:
            dialogo_indice.pedir_entrada(None, "Banana")
            dialogo_indice.pedir_indice(None)
        checa_igual(len(capt.dialogos), 2, "os dois dialogos foram examinados")
        d = dialogo_indice.DialogoEntrada(None, "Banana")
        checa_igual(d.principal.text(), "Banana", "a entrada sugerida")
        checa(d.exemplo.text().strip() == 'XE "Banana"', f"o exemplo mostra o campo ({d.exemplo.text()})")
        d.sub.setText("prata")
        d.negrito.setChecked(True)
        d.consulte.setText("Consulte Frutas")
        checa_igual(d.escolha(), {"principal": "Banana", "sub": "prata", "negrito": True,
                                  "italico": False, "consulte": "Consulte Frutas"},
                    "a escolha do dialogo")
        d.principal.setText("   ")
        checa(not d._ok.isEnabled(), "sem entrada, o botao Marcar fica desligado")
        d.deleteLater()
        i = dialogo_indice.DialogoIndice(None)
        checa_igual(i.escolha(), {"cabecalho": True}, "Inserir Indice: letra de cabecalho por padrao")
        i.deleteLater()
        # Os comandos nao dependem do foco: sem entrada marcada o indice sai com o aviso.
        _fechar(gerente)


def main() -> int:
    testar_modelo()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_marcar_entrada()
    testar_inserir_e_atualizar()
    testar_sem_letra_e_sem_entradas()
    testar_trecho_e_tipo()
    testar_indice_empurra_o_texto()
    testar_salvar_e_reabrir()
    testar_documento_do_word()
    testar_faixa_e_dialogos()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
