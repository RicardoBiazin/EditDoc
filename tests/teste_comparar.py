"""Comparar documentos (0.1.43): as diferencas viram alteracoes controladas num documento novo.

Todos os documentos sao gerados aqui (nenhum documento real).

- modelo (sem Qt): palavra a palavra, paragrafo inserido, excluido e alterado, no comeco, no meio
  e no fim; as opcoes (maiusculas, espacos); tabela de mesma grade (celula a celula) e de grade
  diferente (inteira); tabela inserida e excluida; imagem e objeto por hash; a formatacao de cada
  lado; alteracoes que o documento ja' tinha (tratadas como aceitas); limites (paragrafos, prazo,
  cancelar); as entradas nao mudam; o relatorio;
- oraculo: aceitar todas reproduz o revisado e rejeitar todas reproduz o original, no texto (sem Qt,
  e depois na tela, com o aceitar e rejeitar de verdade);
- fuzz: documentos sorteados (paragrafos, palavras, tabelas) e edicoes sorteadas;
- arquivo: o resultado grava (validador, conferencia), reabre e tem as mesmas revisoes;
- janela: Revisao > Comparar abre o resultado numa janela nova sem arquivo e alterada, o resumo, o
  progresso e o cancelar, os erros em aviso, o documento aberto e o outro arquivo nao mudam;
- faixa e dialogos: o grupo Comparar, os nomes acessiveis.
"""

from __future__ import annotations

import copy
import random

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, pular,
                       resumir, secao)
import fixtures_docx as fx

QT = preparar_qt()

from editdoc.formato_docx import ordem  # noqa: E402
from editdoc.formato_docx.comparar import linha_excluida  # noqa: E402
from editdoc.formato_docx.escritor import escrever, escrever_com_avisos  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.modelo import comparar as mod  # noqa: E402
from editdoc.modelo import revisoes as mr  # noqa: E402
from editdoc.modelo.documento import (Celula, Documento, Imagem, Linha, Paragrafo, Revisao,  # noqa: E402
                                      Run, Tabela, normalizar, paragrafos_de, run_de_imagem)
from editdoc.modelo.estilos import catalogo_padrao  # noqa: E402

DATA = "2026-12-08T10:00:00Z"
OPCOES = mod.Opcoes(data=DATA)


# -- construcao e oraculo -------------------------------------------------------------------------

def P(texto: str = "", **kw) -> Paragrafo:
    return Paragrafo(runs=[Run(texto, **kw)] if texto else [])


def T(linhas: list[list[str]]) -> Tabela:
    colunas = max(len(ln) for ln in linhas)
    return Tabela(linhas=[Linha(celulas=[Celula(blocos=[P(t)]) for t in ln]) for ln in linhas],
                  colunas_tw=[2000] * colunas)


def D(*blocos) -> Documento:
    return Documento(paragrafos=list(blocos), estilos=catalogo_padrao())


def _linha_inserida(linha: Linha) -> bool:
    extras = linha.extras or ""
    return "<w:ins " in extras or "<w:ins>" in extras or "<w:ins/>" in extras


def fluxo(blocos, modo: str) -> list:
    """O que o documento mostra no modo ("final": alteracoes aceitas; "original": rejeitadas), um
    item por paragrafo (o texto) e por tabela (("T", [[fluxo da celula...]...])). O paragrafo cuja
    marca foi excluida (final) ou inserida (original) junta com o de baixo."""
    saida: list = []
    pendente: str | None = None
    for b in blocos:
        if isinstance(b, Tabela):
            linhas = [[fluxo(c.blocos, modo) for c in ln.celulas] for ln in b.linhas
                      if not (linha_excluida(ln) if modo == "final" else _linha_inserida(ln))]
            if not linhas:
                continue  # a tabela inteira saiu: o paragrafo de cima junta com o de baixo
            if pendente is not None:
                saida.append(pendente)  # nao junta com tabela: sobra o paragrafo (vazio)
                pendente = None
            saida.append(("T", linhas))
            continue
        pendente = (pendente or "") + mr.texto_no_modo(b, modo)
        marca = b.marca_exclusao if modo == "final" else b.marca_insercao
        if marca is None:
            saida.append(pendente)
            pendente = None
    if pendente is not None:
        saida.append(pendente)
    return saida


def plano(doc: Documento) -> list:
    return fluxo(normalizar(doc).paragrafos, "final")


def confere_oraculo(original: Documento, revisado: Documento, resultado: Documento,
                    nome: str) -> bool:
    final = fluxo(resultado.paragrafos, "final")
    antes = fluxo(resultado.paragrafos, "original")
    ok = checa_igual(final, plano(revisado), f"{nome}: aceitar todas reproduz o revisado")
    ok &= checa_igual(antes, plano(original), f"{nome}: rejeitar todas reproduz o original")
    return ok


def comparar(a: Documento, b: Documento, **kw) -> tuple[Documento, mod.Relatorio]:
    return mod.comparar(a, b, mod.Opcoes(data=DATA, **kw))


def revisoes(doc: Documento) -> list[tuple]:
    return [(t, texto) for t, _autor, _data, texto in mr.revisoes_de(doc)]


def texto(p: Paragrafo, modo: str = "todas") -> str:
    return mr.texto_no_modo(p, modo)


# -- modelo ---------------------------------------------------------------------------------------

def testar_palavras() -> None:
    secao("modelo: palavra a palavra, paragrafo inserido, excluido e alterado")
    a = D(P("Titulo"), P("O gato subiu no telhado ontem."), P("Apagado inteiro aqui"), P("Final"))
    b = D(P("Titulo"), P("O cachorro subiu no telhado hoje."), P("Final"), P("Novo paragrafo no fim"))
    r, rel = comparar(a, b)
    rv = revisoes(r)
    checa(("del", "gato") in rv and ("ins", "cachorro") in rv and ("del", "ontem") in rv
          and ("ins", "hoje") in rv, f"troca de palavra: excluida e inserida ({rv})")
    checa(("del", "Apagado inteiro aqui") in rv and ("marca_del", "") in rv,
          "paragrafo excluido: texto e marca excluidos")
    checa(("ins", "Novo paragrafo no fim") in rv and ("marca_ins", "") in rv,
          "paragrafo inserido no fim: texto e marca inseridos")
    checa_igual(texto(r.paragrafos[0]), "Titulo", "paragrafo igual fica sem marca")
    checa_igual(texto(r.paragrafos[1], "final"), "O cachorro subiu no telhado hoje.",
                "o paragrafo alterado, no modo final")
    checa_igual(texto(r.paragrafos[1], "original"), "O gato subiu no telhado ontem.",
                "o paragrafo alterado, no modo original")
    checa_igual(texto(r.paragrafos[1]).count("gato"), 1, "o texto igual aparece uma vez so'")
    checa(all(x[1] == mod.AUTOR_PADRAO and x[2] == DATA for x in mr.revisoes_de(r)),
          "autor 'Comparação' e a data em todas as alteracoes")
    checa_igual((rel.insercoes, rel.exclusoes, rel.paragrafos_inseridos, rel.paragrafos_excluidos),
                (3, 3, 1, 1), f"relatorio: insercoes, exclusoes e paragrafos ({rel})")
    checa_igual(rel.paragrafos_alterados, 3, "relatorio: 1 alterado + 1 inserido + 1 excluido")
    confere_oraculo(a, b, r, "palavras")
    checa(not rel.iguais() and len(rel.linhas()) >= 3, f"o resumo tem as linhas ({rel.linhas()})")

    # So' uma palavra a mais no meio: a mudanca e' so' ela.
    r, rel = comparar(D(P("um dois tres")), D(P("um dois novo tres")))
    checa_igual(revisoes(r), [("ins", "novo ")], f"palavra inserida no meio: so' ela ({revisoes(r)})")
    r, rel = comparar(D(P("um dois novo tres")), D(P("um dois tres")))
    checa_igual(revisoes(r), [("del", "novo ")], "palavra excluida no meio")
    checa_igual((rel.insercoes, rel.exclusoes, rel.paragrafos_alterados), (0, 1, 1), "relatorio da exclusao")

    # Iguais: nada.
    r, rel = comparar(D(P("igual"), P("tambem")), D(P("igual"), P("tambem")))
    checa(rel.iguais() and not mr.tem_revisoes(r), "documentos iguais: nenhuma alteracao")
    checa("não há diferenças" in rel.linhas()[0], "e o resumo diz isso")
    # Documento so' com paragrafo vazio.
    r, rel = comparar(D(P()), D(P()))
    checa(rel.iguais(), "dois vazios: sem diferenca")
    r, rel = comparar(D(P()), D(P("novo")))
    confere_oraculo(D(P()), D(P("novo")), r, "vazio para texto")
    r, rel = comparar(D(P("velho")), D(P()))
    confere_oraculo(D(P("velho")), D(P()), r, "texto para vazio")


def testar_posicoes() -> None:
    secao("modelo: paragrafos inseridos e excluidos no comeco, no meio e no fim; marca no fim")
    casos = {
        "inserir no comeco": (D(P("b"), P("c")), D(P("a"), P("b"), P("c"))),
        "inserir no meio": (D(P("a"), P("c")), D(P("a"), P("b"), P("c"))),
        "inserir no fim": (D(P("a"), P("b")), D(P("a"), P("b"), P("c"))),
        "inserir dois no fim": (D(P("a")), D(P("a"), P("b um"), P("c dois"))),
        "excluir no comeco": (D(P("a"), P("b"), P("c")), D(P("b"), P("c"))),
        "excluir no meio": (D(P("a"), P("b"), P("c")), D(P("a"), P("c"))),
        "excluir no fim": (D(P("a"), P("b"), P("c")), D(P("a"), P("b"))),
        "excluir dois no fim": (D(P("a"), P("b um"), P("c dois")), D(P("a"))),
        "trocar o ultimo": (D(P("a"), P("xx yy zz")), D(P("a"), P("pp qq rr"))),
        "trocar os dois ultimos": (D(P("a"), P("xx yy"), P("zz ww")), D(P("a"), P("pp qq"), P("rr ss"))),
        "ultimo vira varios": (D(P("a"), P("xx")), D(P("a"), P("pp qq"), P("rr ss"), P("tt"))),
        "varios viram um": (D(P("a"), P("pp qq"), P("rr ss"), P("tt")), D(P("a"), P("xx"))),
        "tudo diferente": (D(P("aa bb"), P("cc dd")), D(P("ee ff"), P("gg hh"), P("ii jj"))),
        "mover paragrafo": (D(P("um"), P("dois"), P("tres"), P("quatro")),
                            D(P("dois"), P("tres"), P("quatro"), P("um"))),
        "paragrafo vazio no meio": (D(P("a"), P("b")), D(P("a"), P(), P("b"))),
    }
    for nome, (a, b) in casos.items():
        r, _rel = comparar(a, b)
        confere_oraculo(a, b, r, nome)
    # O ultimo paragrafo excluido: a marca vai para o de cima (nao ha' paragrafo de baixo).
    r, _ = comparar(D(P("a"), P("b")), D(P("a")))
    checa(r.paragrafos[0].marca_exclusao is not None and r.paragrafos[-1].marca_exclusao is None,
          "excluir o ultimo: a marca excluida fica no paragrafo de cima")
    r, _ = comparar(D(P("a")), D(P("a"), P("b")))
    checa(r.paragrafos[0].marca_insercao is not None and r.paragrafos[-1].marca_insercao is None,
          "inserir no fim: a marca inserida fica no paragrafo de cima")
    r, _ = comparar(D(P("a"), P("b")), D(P("a"), P("c"), P("b")))
    checa(r.paragrafos[1].marca_insercao is not None, "inserir no meio: a marca fica no proprio paragrafo")


def testar_opcoes() -> None:
    secao("modelo: ignorar maiusculas e minusculas, ignorar espacos")
    a, b = D(P("Casa GRANDE na Rua")), D(P("casa grande na rua"))
    r, rel = comparar(a, b)
    checa(not rel.iguais() and "Casa" in "".join(x[1] for x in revisoes(r) if x[0] == "del"),
          f"sem a opcao, a caixa conta ({revisoes(r)})")
    r, rel = comparar(a, b, ignorar_caixa=True)
    checa(rel.iguais() and not mr.tem_revisoes(r), "ignorar maiusculas: nada a mostrar")
    checa_igual(texto(r.paragrafos[0]), "casa grande na rua", "e o texto sai como o do revisado")
    r, rel = comparar(D(P("Casa velha")), D(P("casa nova")), ignorar_caixa=True)
    checa_igual(revisoes(r), [("del", "velha"), ("ins", "nova")], "so' a palavra que mudou de verdade")

    a, b = D(P("um  dois   tres ")), D(P("um dois tres"))
    r, rel = comparar(a, b)
    checa(not rel.iguais(), "sem a opcao, o espaco a mais conta")
    r, rel = comparar(a, b, ignorar_espacos=True)
    checa(rel.iguais() and not mr.tem_revisoes(r), "ignorar espacos: espaco repetido e no fim nao contam")
    r, rel = comparar(D(P("  um dois")), D(P("um dois novo")), ignorar_espacos=True)
    checa_igual(revisoes(r), [("ins", "novo")], f"espaco no comeco ignorado, a palavra nova nao ({revisoes(r)})")
    r, rel = comparar(D(P("a b")), D(P("ab")), ignorar_espacos=True)
    checa(not rel.iguais(), "ignorar espacos nao junta palavras: 'a b' e 'ab' diferem")
    # Paragrafo so' de espaco.
    r, rel = comparar(D(P("a"), P("   "), P("b")), D(P("a"), P(" "), P("b")), ignorar_espacos=True)
    checa(rel.iguais(), "paragrafo so' de espaco com espaco diferente: igual")
    # Opcoes de autor e data.
    r, _ = mod.comparar(D(P("a")), D(P("b")), mod.Opcoes(autor="Revisor X", data="2026-01-01T00:00:00Z"))
    checa(all(x[1] == "Revisor X" and x[2] == "2026-01-01T00:00:00Z" for x in mr.revisoes_de(r)),
          "autor e data pedidos")
    r, _ = mod.comparar(D(P("a")), D(P("b")), mod.Opcoes(autor="   "))
    checa(all(x[1] == mod.AUTOR_PADRAO for x in mr.revisoes_de(r)), "autor vazio volta ao padrao")
    r, _ = mod.comparar(D(P("a")), D(P("b")), mod.Opcoes())
    checa(all(x[2] and x[2].endswith("Z") for x in mr.revisoes_de(r)), "sem data pedida: agora (UTC)")


def testar_formatacao() -> None:
    secao("modelo: cada texto mantem a formatacao do lado de onde vem; formatacao nao e' comparada")
    a = D(Paragrafo(runs=[Run("era ", negrito=True), Run("velho", italico=True)], alinhamento="centro"))
    b = D(Paragrafo(runs=[Run("era "), Run("novo", sublinhado=True, cor_hex="FF0000")],
                    alinhamento="direita"))
    r, _ = comparar(a, b)
    p = r.paragrafos[0]
    velho = next(x for x in p.runs if x.exclusao is not None)
    novo = next(x for x in p.runs if x.insercao is not None)
    checa(velho.texto == "velho" and velho.italico, "o excluido leva a formatacao do original (italico)")
    checa(novo.texto == "novo" and novo.sublinhado and novo.cor_hex == "FF0000",
          "o inserido leva a formatacao do revisado")
    checa_igual(p.alinhamento, "direita", "as propriedades do paragrafo casado sao as do revisado")
    igual = next(x for x in p.runs if x.insercao is None and x.exclusao is None)
    checa(not igual.negrito, "o texto igual sai com a formatacao do revisado (sem negrito)")
    # Formatacao diferente, texto igual: nenhuma alteracao (documentado).
    r, rel = comparar(D(Paragrafo(runs=[Run("texto", negrito=True)])), D(P("texto")))
    checa(rel.iguais(), "so' a formatacao mudou: nao ha' alteracao (a formatacao nao e' comparada)")
    # Paragrafo excluido inteiro: formatacao do original, estilo que o revisado nao tem some.
    a = D(Paragrafo(runs=[Run("titulo velho", negrito=True)], estilo="EstiloQueNaoExiste",
                    lista=77, lista_nivel=0), P("resto"))
    r, _ = comparar(a, D(P("resto")))
    p = r.paragrafos[0]
    checa(p.runs[0].negrito and p.estilo is None and not p.lista,
          "paragrafo excluido: negrito do original; estilo e lista que o revisado nao tem saem")
    confere_oraculo(a, D(P("resto")), r, "paragrafo com estilo desconhecido")
    # Estilo que existe nos dois fica.
    a = D(Paragrafo(runs=[Run("antes")], estilo="Heading1"), P("resto"))
    r, _ = comparar(a, D(P("resto")))
    checa_igual(r.paragrafos[0].estilo, "Heading1", "estilo que o revisado tem: fica no paragrafo excluido")


def testar_tabelas() -> None:
    secao("modelo: tabela de mesma grade celula a celula; senao inteira inserida ou excluida")
    a = D(P("antes"), T([["a1", "a2"], ["b1", "b2"]]), P("depois"))
    b = D(P("antes"), T([["a1", "A2 novo"], ["b1", "b2"]]), P("depois"))
    r, rel = comparar(a, b)
    tabela = next(x for x in r.paragrafos if isinstance(x, Tabela))
    celula = tabela.linhas[0].celulas[1].blocos[0]
    checa(("del", "a2") in [(t, x) for t, _a, _d, x in mr.revisoes_de(r)]
          or any(x.exclusao is not None for x in celula.runs), "a celula mudada tem exclusao")
    checa(any(x.insercao is not None for x in celula.runs), "e insercao")
    checa(not any(x.insercao or x.exclusao for ln in tabela.linhas for k, c in enumerate(ln.celulas)
                  for p in c.blocos for x in p.runs if (ln is tabela.linhas[1]) or k == 0),
          "as celulas iguais ficam sem marca")
    checa(not any(linha_excluida(ln) or _linha_inserida(ln) for ln in tabela.linhas),
          "mesma grade: nenhuma linha e' marcada inteira")
    checa_igual(rel.tabelas_inseridas + rel.tabelas_excluidas, 0, "relatorio: nenhuma tabela inteira")
    confere_oraculo(a, b, r, "celula alterada")

    # Celula com varios paragrafos: um acrescentado e um tirado.
    ca = Tabela(linhas=[Linha(celulas=[Celula(blocos=[P("um"), P("dois"), P("tres")])])], colunas_tw=[4000])
    cb = Tabela(linhas=[Linha(celulas=[Celula(blocos=[P("um"), P("tres"), P("quatro")])])], colunas_tw=[4000])
    a, b = D(P("x"), ca, P("y")), D(P("x"), cb, P("y"))
    r, _ = comparar(a, b)
    confere_oraculo(a, b, r, "paragrafos dentro da celula")
    ca2 = Tabela(linhas=[Linha(celulas=[Celula(blocos=[P("um"), P("dois")])])], colunas_tw=[4000])
    cb2 = Tabela(linhas=[Linha(celulas=[Celula(blocos=[P("um")])])], colunas_tw=[4000])
    a, b = D(P("x"), ca2, P("y")), D(P("x"), cb2, P("y"))
    r, _ = comparar(a, b)
    confere_oraculo(a, b, r, "paragrafo a menos no fim da celula")
    r, _ = comparar(D(P("x"), cb2, P("y")), D(P("x"), ca2, P("y")))
    confere_oraculo(D(P("x"), cb2, P("y")), D(P("x"), ca2, P("y")), r, "paragrafo a mais no fim da celula")

    # Grade diferente: tabela inteira excluida e inserida.
    a = D(P("antes"), T([["a1", "a2"], ["b1", "b2"]]), P("depois"))
    b = D(P("antes"), T([["a1", "a2", "a3"]]), P("depois"))
    r, rel = comparar(a, b)
    tabelas = [x for x in r.paragrafos if isinstance(x, Tabela)]
    checa_igual(len(tabelas), 2, "grade diferente: as duas tabelas ficam, uma excluida e outra inserida")
    checa(all(linha_excluida(ln) for ln in tabelas[0].linhas) and all(_linha_inserida(ln) for ln in tabelas[1].linhas),
          "cada linha leva a marca de linha excluida ou inserida")
    checa_igual((rel.tabelas_excluidas, rel.tabelas_inseridas), (1, 1), "relatorio: uma tabela de cada")
    confere_oraculo(a, b, r, "grade diferente")

    # Tabela inserida e excluida.
    a, b = D(P("antes"), P("depois")), D(P("antes"), T([["n1", "n2"]]), P("depois"))
    r, rel = comparar(a, b)
    checa_igual((rel.tabelas_inseridas, rel.tabelas_excluidas), (1, 0), "tabela inserida")
    confere_oraculo(a, b, r, "tabela inserida")
    r, rel = comparar(b, a)
    checa_igual((rel.tabelas_inseridas, rel.tabelas_excluidas), (0, 1), "tabela excluida")
    confere_oraculo(b, a, r, "tabela excluida")
    # Tabela no fim do corpo (o documento termina em paragrafo vazio).
    a, b = D(P("antes")), D(P("antes"), T([["so'", "tabela"]]))
    r, _ = comparar(a, b)
    confere_oraculo(a, b, r, "tabela no fim")
    r, _ = comparar(b, a)
    confere_oraculo(b, a, r, "tabela no fim, no sentido contrario")
    # Mesma forma, mescla diferente: grade diferente.
    mesclada = fx.tabela_mesclada()
    a, b = D(P("t"), mesclada, P("u")), D(P("t"), T([["a", "b", "c"]]), P("u"))
    r, _ = comparar(a, b)
    confere_oraculo(a, b, r, "mescla diferente")
    # Tabelas aninhadas na celula.
    interna_a = T([["i1", "i2"]])
    interna_b = T([["i1", "i2 mudou"]])
    ext_a = Tabela(linhas=[Linha(celulas=[Celula(blocos=[P("fora"), interna_a, P()])])], colunas_tw=[6000])
    ext_b = Tabela(linhas=[Linha(celulas=[Celula(blocos=[P("fora"), interna_b, P()])])], colunas_tw=[6000])
    a, b = D(P("x"), ext_a, P("y")), D(P("x"), ext_b, P("y"))
    r, _ = comparar(a, b)
    confere_oraculo(a, b, r, "tabela dentro da celula")


def testar_objetos() -> None:
    secao("modelo: imagem e objeto por hash do conteudo")
    img1, img2 = fx.png(10, 10, (255, 0, 0)), fx.png(10, 10, (0, 0, 255))

    def com_imagem(dados, antes="Veja: ", depois=" fim"):
        return D(Paragrafo(runs=[Run(antes), run_de_imagem(fx.imagem(dados)), Run(depois)]))
    a, b = com_imagem(img1), com_imagem(img1)
    # Imagem igual, so' com outro tamanho: igual (o hash e' do conteudo).
    b.paragrafos[0].runs[1].imagem = Imagem(dados=img1, formato="png", largura_emu=999999,
                                            altura_emu=999999)
    r, rel = comparar(a, b)
    checa(rel.iguais(), "mesma imagem (mesmos bytes), tamanho diferente: igual")
    r, rel = comparar(com_imagem(img1), com_imagem(img2))
    rv = revisoes(r)
    checa(("del", "￼") in rv and ("ins", "￼") in rv, f"imagem diferente: excluida e inserida ({rv})")
    imagens = [x for x in r.paragrafos[0].runs if x.imagem is not None]
    checa(len(imagens) == 2 and imagens[0].exclusao is not None and imagens[1].insercao is not None,
          "a excluida e' a do original, a inserida e' a do revisado")
    checa(imagens[0].imagem.dados == img1 and imagens[1].imagem.dados == img2, "cada uma com os seus bytes")
    confere_oraculo(com_imagem(img1), com_imagem(img2), r, "imagem trocada")
    # Imagem nova e imagem tirada.
    sem = D(Paragrafo(runs=[Run("Veja:  fim")]))
    r, rel = comparar(sem, com_imagem(img1))
    checa(any(x.imagem is not None and x.insercao is not None for x in r.paragrafos[0].runs), "imagem inserida")
    r, rel = comparar(com_imagem(img1), sem)
    checa(any(x.imagem is not None and x.exclusao is not None for x in r.paragrafos[0].runs), "imagem excluida")
    # Objeto opaco: o hash ignora ids e relacoes.
    from editdoc.modelo.documento import ObjetoOpaco, run_de_objeto
    xml1 = b'<w:r xmlns:w="w"><w:drawing id="1" r:embed="rId5"><x>forma</x></w:drawing></w:r>'
    xml2 = b'<w:r xmlns:w="w"><w:drawing id="9" r:embed="rId8"><x>forma</x></w:drawing></w:r>'
    xml3 = b'<w:r xmlns:w="w"><w:drawing id="1" r:embed="rId5"><x>outra</x></w:drawing></w:r>'

    def com_objeto(xml):
        return D(Paragrafo(runs=[Run("ver "), run_de_objeto(ObjetoOpaco(xml=xml, tipo="forma"))]))
    r, rel = comparar(com_objeto(xml1), com_objeto(xml2))
    checa(rel.iguais(), "objeto igual com outros ids e relacoes: igual")
    r, rel = comparar(com_objeto(xml1), com_objeto(xml3))
    checa(not rel.iguais() and any(x.objeto is not None and x.exclusao is not None for x in r.paragrafos[0].runs)
          and any(x.objeto is not None and x.insercao is not None for x in r.paragrafos[0].runs),
          "objeto diferente: excluido e inserido")


def testar_alteracoes_de_entrada() -> None:
    secao("modelo: alteracoes que os documentos ja' tinham sao tratadas como aceitas")
    rev = Revisao("ins", "Ana", "2025-01-01T00:00:00Z")
    exc = Revisao("del", "Beto", "2025-01-01T00:00:00Z")
    a = D(Paragrafo(runs=[Run("um "), Run("dois", insercao=rev), Run(" tres", exclusao=exc)]),
          Paragrafo(runs=[Run("junto")], marca_exclusao=exc), P("seguinte"))
    b = D(P("um dois"), P("juntoseguinte"))
    r, rel = comparar(a, b)
    checa(rel.iguais(), f"o texto final de cada um e' o que se compara ({revisoes(r)})")
    checa(not any(x[1] == "Ana" for x in mr.revisoes_de(r)), "as revisoes de antes nao aparecem")
    ca = como_aceito_de(a)
    checa_igual(plano(ca), ["um dois", "juntoseguinte"], "como_aceito: excluido sai, marca excluida junta")
    checa(not mr.tem_revisoes(ca), "como_aceito: nenhuma revisao fica")
    # Revisao no revisado tambem.
    r, rel = comparar(D(P("x y")), D(Paragrafo(runs=[Run("x "), Run("z", insercao=rev), Run("w", exclusao=exc)])))
    checa_igual(revisoes(r), [("del", "y"), ("ins", "z")], f"revisado com alteracoes: compara o final ({revisoes(r)})")


def como_aceito_de(doc: Documento) -> Documento:
    return mod.como_aceito(doc)


def testar_limites() -> None:
    secao("modelo: limites de tamanho, prazo e cancelar; as entradas nao mudam")
    grande = D(*[P(f"p {i}") for i in range(mod.LIMITE_PARAGRAFOS + 1)])
    pequeno = D(P("a"))
    for a, b, quem in ((grande, pequeno, "original"), (pequeno, grande, "revisado")):
        try:
            mod.comparar(a, b, OPCOES)
            checa(False, f"{quem} grande demais: recusa")
        except mod.ErroComparar as e:
            checa(quem in e.mensagem and str(mod.LIMITE_PARAGRAFOS) in e.mensagem
                  and "parágrafos" in e.mensagem, f"{quem} grande demais: a mensagem diz qual e o limite")
    nolimite = D(*[P(f"p {i}") for i in range(mod.LIMITE_PARAGRAFOS)])
    checa(mod.comparar(nolimite, nolimite, OPCOES)[1].iguais(), "no limite exato: compara")
    # Paragrafos dentro de tabela contam.
    cheia = D(Tabela(linhas=[Linha(celulas=[Celula(blocos=[P(f"c{i}") for i in range(mod.LIMITE_PARAGRAFOS + 1)])])],
                     colunas_tw=[4000]))
    try:
        mod.comparar(cheia, pequeno, OPCOES)
        checa(False, "paragrafos de celula contam no limite")
    except mod.ErroComparar:
        checa(True, "paragrafos de celula contam no limite")

    # Cancelar pelo progresso.
    a = D(*[P(f"linha numero {i} do texto original") for i in range(300)])
    b = D(*[P(f"linha numero {i} do texto revisado") for i in range(300)])
    chamadas: list[float] = []

    def cancelar(fracao, _texto):
        chamadas.append(fracao)
        return False
    try:
        mod.comparar(a, b, OPCOES, cancelar)
        checa(False, "cancelar interrompe")
    except mod.ComparacaoCancelada as e:
        checa("cancelada" in e.mensagem and isinstance(e, mod.ErroComparar), "cancelar interrompe, com mensagem")
    checa(len(chamadas) >= 1 and all(0 <= f <= 1 for f in chamadas), "o progresso informa fracoes de 0 a 1")
    vistas: list[float] = []
    mod.comparar(a, b, OPCOES, lambda f, t: vistas.append(f) or True)
    checa(vistas[-1] == 1.0 and vistas == sorted(vistas), "sem cancelar: o progresso so' cresce e termina em 1")
    # Prazo.
    try:
        mod.comparar(a, b, mod.Opcoes(data=DATA, prazo_s=0.0))
        checa(False, "prazo estourado interrompe")
    except mod.ErroComparar as e:
        checa("demorou" in e.mensagem, "prazo estourado: a mensagem explica")

    # Paragrafo longo demais: vira excluido e inserido inteiros, com aviso.
    longo_a = D(P(" ".join(f"a{i}" for i in range(mod.LIMITE_ATOMOS))))
    longo_b = D(P(" ".join(f"b{i}" for i in range(mod.LIMITE_ATOMOS))))
    r, rel = mod.comparar(longo_a, longo_b, OPCOES)
    checa(len(rel.avisos) == 1 and "longo" in rel.avisos[0], f"paragrafo longo demais: aviso ({rel.avisos})")
    confere_oraculo(longo_a, longo_b, r, "paragrafo longo demais")

    # As entradas nao mudam.
    a = D(P("um dois"), T([["x", "y"]]), P("fim"))
    b = D(P("um tres"), T([["x", "z"]]), P("fim"), P("mais"))
    a0, b0 = copy.deepcopy(a), copy.deepcopy(b)
    mod.comparar(a, b, OPCOES)
    checa(a == a0 and b == b0, "o original e o revisado ficam como estavam")
    r1, _ = mod.comparar(a, b, OPCOES)
    r2, _ = mod.comparar(a, b, OPCOES)
    checa(r1.paragrafos == r2.paragrafos, "a comparacao e' deterministica")


# -- fuzz -----------------------------------------------------------------------------------------

VOCABULARIO = ("casa gato rio mar sol lua pedra fogo vento chuva campo flor livro mesa porta Casa "
               "RIO água são ação , . ; fim").split()


def _frase(rng: random.Random) -> str:
    n = rng.randint(0, 9)
    return " ".join(rng.choice(VOCABULARIO) for _ in range(n))


def _tabela_aleatoria(rng: random.Random, linhas: int | None = None, colunas: int | None = None) -> Tabela:
    linhas = linhas or rng.randint(1, 3)
    colunas = colunas or rng.randint(1, 3)
    return T([[_frase(rng) or "x" for _ in range(colunas)] for _ in range(linhas)])


def _documento_aleatorio(rng: random.Random, com_tabelas: bool = True) -> Documento:
    blocos: list = []
    for _ in range(rng.randint(1, 9)):
        if com_tabelas and rng.random() < 0.15 and blocos and isinstance(blocos[-1], Paragrafo) and blocos[-1].runs:
            blocos.append(_tabela_aleatoria(rng))
        else:
            blocos.append(P(_frase(rng)))
    return D(*blocos)


def _editar_frase(rng: random.Random, frase: str) -> str:
    palavras = frase.split()
    for _ in range(rng.randint(1, 3)):
        o = rng.random()
        if o < 0.35 and palavras:
            del palavras[rng.randrange(len(palavras))]
        elif o < 0.7:
            palavras.insert(rng.randint(0, len(palavras)), rng.choice(VOCABULARIO))
        elif palavras:
            palavras[rng.randrange(len(palavras))] = rng.choice(VOCABULARIO)
    return " ".join(palavras)


def _derivado(rng: random.Random, doc: Documento) -> Documento:
    blocos: list = []
    for b in doc.paragrafos:
        o = rng.random()
        if isinstance(b, Tabela):
            if o < 0.45:
                blocos.append(copy.deepcopy(b))
            elif o < 0.75:
                nova = copy.deepcopy(b)
                celula = rng.choice(rng.choice(nova.linhas).celulas)
                celula.blocos = [P(_editar_frase(rng, mr.texto_no_modo(celula.blocos[0], "final")))]
                blocos.append(nova)
            elif o < 0.9:
                blocos.append(_tabela_aleatoria(rng))
            continue
        if o < 0.35:
            blocos.append(copy.deepcopy(b))
        elif o < 0.65:
            blocos.append(P(_editar_frase(rng, mr.texto_no_modo(b, "final"))))
        elif o < 0.75:
            continue
        elif o < 0.85:
            blocos.append(P(_frase(rng)))
        else:
            blocos.append(copy.deepcopy(b))
            blocos.append(copy.deepcopy(b))
        if rng.random() < 0.15:
            blocos.append(P(_frase(rng)))
    if not blocos:
        blocos.append(P(_frase(rng)))
    return D(*blocos)


def _sem_vazio_antes_de_tabela(fl):
    """O fluxo sem o paragrafo vazio que fica antes de uma tabela ou no fim da lista: a marca de
    paragrafo excluido ou inserido nao junta com uma tabela (o Word tambem deixa o paragrafo), entao
    esse vazio e' o unico que a comparacao pode acrescentar ou deixar quando mexe em tabela."""
    saida = []
    for k, x in enumerate(fl):
        if isinstance(x, tuple):
            x = ("T", [[_sem_vazio_antes_de_tabela(c) for c in linha] for linha in x[1]])
        seguinte = fl[k + 1] if k + 1 < len(fl) else None
        if x == "" and (seguinte is None or isinstance(seguinte, tuple)):
            continue
        saida.append(x)
    return saida


def testar_fuzz() -> None:
    secao("fuzz: documentos e edicoes sorteados (aceitar todas = revisado, rejeitar todas = original)")
    rng = random.Random(20261208)

    def sorteio(com_tabelas: bool):
        a = _documento_aleatorio(rng, com_tabelas)
        b = _derivado(rng, a) if rng.random() < 0.8 else _documento_aleatorio(rng, com_tabelas)
        return a, b

    # So' paragrafos: exato.
    falhas = vazios = 0
    for i in range(400):
        a, b = sorteio(False)
        r, rel = comparar(a, b)
        final, antes = fluxo(r.paragrafos, "final"), fluxo(r.paragrafos, "original")
        if final != plano(b) or antes != plano(a):
            falhas += 1
            if falhas <= 3:
                print(f"  caso {i}: final={final!r}\n    esperado={plano(b)!r}\n    antes={antes!r}\n    original={plano(a)!r}")
        if mr.tem_revisoes(r) != (plano(a) != plano(b)) or rel.iguais() != (plano(a) == plano(b)):
            vazios += 1
    checa_igual(falhas, 0, "400 pares so' de paragrafos: aceitar = revisado e rejeitar = original, exato")
    checa_igual(vazios, 0, "e ha' alteracao se e so' se o texto mudou (o relatorio concorda)")

    # Com tabelas: ate' o paragrafo vazio que nao junta com a tabela.
    falhas = 0
    for i in range(400):
        a, b = sorteio(True)
        r, rel = comparar(a, b)
        final, antes = fluxo(r.paragrafos, "final"), fluxo(r.paragrafos, "original")
        if _sem_vazio_antes_de_tabela(final) != _sem_vazio_antes_de_tabela(plano(b))                 or _sem_vazio_antes_de_tabela(antes) != _sem_vazio_antes_de_tabela(plano(a)):
            falhas += 1
            if falhas <= 3:
                print(f"  caso {i}: final={final!r}\n    esperado={plano(b)!r}\n    antes={antes!r}\n    original={plano(a)!r}")
    checa_igual(falhas, 0, "400 pares com tabelas: aceitar = revisado e rejeitar = original")

    # Com as opcoes ligadas: o aceito e' o revisado e o rejeitado, o original, sem a caixa e o espaco.
    falhas = 0
    for i in range(200):
        a, b = sorteio(False)
        r, rel = comparar(a, b, ignorar_caixa=True, ignorar_espacos=True)
        if _achatar(fluxo(r.paragrafos, "final")) != _achatar(plano(b)):
            falhas += 1
        if _achatar(fluxo(r.paragrafos, "original")).lower() != _achatar(plano(a)).lower():
            falhas += 1
    checa_igual(falhas, 0, "200 pares com as duas opcoes: aceitar = revisado, rejeitar = original (sem caixa)")


def _achatar(fl) -> str:
    """Texto de um fluxo sem as diferencas de espaco, para a comparacao com as opcoes ligadas."""
    partes: list[str] = []

    def andar(x):
        if isinstance(x, str):
            partes.append(" ".join(x.split()) + "|")
        elif isinstance(x, tuple):
            for linha in x[1]:
                for celula in linha:
                    andar(celula)
        else:
            for y in x:
                andar(y)
    andar(fl)
    return "".join(partes)


# -- arquivo --------------------------------------------------------------------------------------

def testar_arquivo() -> None:
    secao("arquivo: o resultado grava, passa no validador, reabre com as mesmas revisoes")
    a = D(P("Titulo"), P("O gato subiu no telhado."), P("Apagado inteiro"), T([["a1", "a2"], ["b1", "b2"]]),
          P("Final"))
    b = D(P("Titulo"), P("O cachorro subiu no telhado."), T([["a1", "A2"], ["b1", "b2"]]), P("Final"),
          P("Novo"))
    r, rel = comparar(a, b)
    dados, avisos = escrever_com_avisos(r)
    checa_igual(ordem.validar(fx.partes_de(dados)), [], "o resultado gravado passa no validador de ordem")
    lido, avisos_leitura = ler(dados)
    checa_igual([x.codigo for x in avisos_leitura], [], "e abre sem aviso")
    checa_igual(sorted(revisoes(lido)), sorted(revisoes(r)), "as mesmas revisoes depois de reler")
    confere_oraculo(a, b, lido, "depois de gravar e reler")
    # Tabela inteira e imagem.
    img = fx.png(8, 8, (10, 200, 10))
    a = D(P("x"), T([["a", "b"], ["c", "d"]]), P("y"),
          Paragrafo(runs=[Run("img "), run_de_imagem(fx.imagem(img))]))
    b = D(P("x"), T([["a", "b", "c"]]), P("y"),
          Paragrafo(runs=[Run("img "), run_de_imagem(fx.imagem(fx.png(8, 8, (200, 10, 10))))]))
    r, _ = comparar(a, b)
    dados, _av = escrever_com_avisos(r)
    checa_igual(ordem.validar(fx.partes_de(dados)), [], "tabela inteira e imagem trocada: validador")
    lido, _ = ler(dados)
    confere_oraculo(a, b, lido, "tabela inteira e imagem, depois de reler")

    # Campo inserido e excluido (o campo excluido vira texto, o inserido continua campo).
    com_campo = D(Paragrafo(runs=[Run("Pagina "), Run("3", campo="PAGE"), Run(" de x")]))
    sem_campo = D(P("Pagina  de x"))
    for a2, b2, nome in ((sem_campo, com_campo, "campo inserido"), (com_campo, sem_campo, "campo excluido")):
        r, rel = comparar(a2, b2)
        dados, _av = escrever_com_avisos(r)
        checa_igual(ordem.validar(fx.partes_de(dados)), [], f"{nome}: validador")
        lido, avisos_leitura = ler(dados)
        checa(not rel.iguais() and mr.tem_revisoes(lido), f"{nome}: reabre com a alteracao")
        confere_oraculo(a2, b2, lido, nome)

    # Os objetos do documento de teste (caixa, forma, grafico, SmartArt, imagem...): excluidos e
    # inseridos gravam e reabrem como alteracao; a equacao nao tem alteracao controlada (aviso).
    objetos, _ = ler(fx.docx_com_objetos())
    vazio = D(P("x"))
    vazio.estilos = objetos.estilos
    for a2, b2, nome, esperado in ((objetos, vazio, "objetos excluidos", "del"),
                                   (vazio, objetos, "objetos inseridos", "ins")):
        r, rel = comparar(a2, b2)
        dados, _av = escrever_com_avisos(r)
        checa_igual(ordem.validar(fx.partes_de(dados)), [], f"{nome}: validador")
        lido, _ = ler(dados)
        marcados = [x for pp in paragrafos_de(lido.paragrafos) for x in pp.runs
                    if x.objeto is not None and x.objeto.tipo != "equacao"
                    and (x.exclusao if esperado == "del" else x.insercao) is not None]
        todos = [x for pp in paragrafos_de(lido.paragrafos) for x in pp.runs
                 if x.objeto is not None and x.objeto.tipo != "equacao"]
        checa(len(todos) >= 8 and len(marcados) == len(todos),
              f"{nome}: todos os objetos reabrem como {'excluidos' if esperado == 'del' else 'inseridos'} ({len(marcados)}/{len(todos)})")
        checa(any("equações" in x for x in rel.avisos), f"{nome}: o aviso das equacoes")
    r, rel = comparar(objetos, objetos)
    checa(rel.iguais() and not rel.avisos, "o mesmo documento de objetos: sem diferenca e sem aviso")

    # Resultados sorteados gravam e reabrem (validador, conferencia pos-gravacao e o oraculo).
    rng = random.Random(4242)
    for i in range(80):
        a2 = _documento_aleatorio(rng)
        b2 = _derivado(rng, a2)
        r, _rel = comparar(a2, b2)
        dados, _av = escrever_com_avisos(r)
        erros = ordem.validar(fx.partes_de(dados))
        lido, _ = ler(dados)
        f = _sem_vazio_antes_de_tabela
        if erros or f(fluxo(lido.paragrafos, "final")) != f(plano(b2))                 or f(fluxo(lido.paragrafos, "original")) != f(plano(a2)):
            checa(False, f"sorteio {i}: gravar e reler ({erros[:2]})")
            break
    else:
        checa(True, "80 resultados sorteados gravam, passam no validador e reabrem iguais")


# -- janela ---------------------------------------------------------------------------------------

def _gerente():
    from editdoc import configuracao
    from editdoc.interface.gerente import GerenteDeJanelas
    return GerenteDeJanelas(configuracao.padrao())


def _abrir(gerente, modelo: Documento, tmp, nome: str):
    arquivo = tmp / nome
    arquivo.write_bytes(escrever(modelo))
    janela = gerente.abrir(str(arquivo))
    drenar_eventos()
    janela.painel.setFocus()
    return janela, arquivo


class _Trocas:
    """Troca os dialogos do Comparador por funcoes de teste (um modal travaria a suite)."""

    def __init__(self, janela, pedido=None) -> None:
        self.janela = janela
        self.avisos: list[tuple] = []
        self.resumos: list[tuple] = []
        self.progresso_cancela = False
        self.pedido = pedido
        c = janela.comparador
        c._pedir = lambda: self.pedido
        c._avisar = lambda titulo, texto: self.avisos.append((titulo, texto))
        c._confirmar = lambda titulo, texto: True
        c._mostrar_resumo = lambda rel, original, revisado: self.resumos.append((rel, original, revisado))
        c._progresso = self._progresso

    def _progresso(self):
        return (lambda fracao, texto: not self.progresso_cancela), (lambda: None)


def _fechar(gerente) -> None:
    import teste_sumario as ts
    ts._fechar(gerente)


def testar_janela() -> None:
    secao("janela: Revisao > Comparar abre o resultado numa janela nova, com resumo, erros e cancelar")
    from editdoc.edicao import revisoes as ed
    from editdoc.interface.dialogo_comparar import Pedido

    a = D(P("Titulo"), P("O gato subiu no telhado ontem."), P("Apagado inteiro aqui"),
          T([["a1", "a2"], ["b1", "b2"]]), P("Final"))
    b = D(P("Titulo"), P("O cachorro subiu no telhado hoje."), T([["a1", "A2 novo"], ["b1", "b2"]]),
          P("Final"), P("Novo paragrafo no fim"))
    with pasta_temporaria() as tmp:
        gerente = _gerente()
        aberto, arq_aberto = _abrir(gerente, b, tmp, "revisado.docx")
        _, arq_original = _abrir(gerente, a, tmp, "original.docx")
        antes_aberto = aberto.painel.documento_corpo().toPlainText()
        bytes_original = arq_original.read_bytes()
        bytes_aberto = arq_aberto.read_bytes()
        n = len(gerente.janelas())
        trocas = _Trocas(aberto, Pedido(str(arq_original)))
        nova = aberto.comparador.comparar()
        drenar_eventos(3)
        checa(nova is not None and len(gerente.janelas()) == n + 1, "uma janela nova com o resultado")
        checa(nova.caminho is None and nova.painel.documento_corpo().isModified(),
              "o resultado nao tem arquivo e esta' alterado (fechar pergunta se salva)")
        checa("Comparação" in nova.windowTitle(), f"o titulo diz que e' uma comparacao ({nova.windowTitle()})")
        itens = ed.listar(nova.painel.documento_corpo())
        checa(len(itens) >= 6, f"o painel de revisoes tem as alteracoes ({len(itens)})")
        checa(not nova.dock_comentarios.isHidden() or nova.dock_comentarios.isVisibleTo(nova),
              "o painel de revisoes aparece sozinho")
        checa(len(trocas.resumos) == 1 and trocas.resumos[0][0].insercoes >= 3, "o resumo foi mostrado")
        checa_igual((trocas.resumos[0][1], trocas.resumos[0][2]), ("original.docx", "revisado.docx"),
                    "o resumo diz quem e' o original e quem e' o revisado")
        checa(not trocas.avisos, f"comparacao limpa nao mostra aviso ({trocas.avisos})")
        checa("Comparação pronta" in aberto.statusBar().currentMessage(), "a barra de status avisa")
        checa(aberto.painel.documento_corpo().toPlainText() == antes_aberto
              and not aberto.painel.documento_corpo().isModified(), "o documento aberto nao mudou")
        checa(arq_original.read_bytes() == bytes_original and arq_aberto.read_bytes() == bytes_aberto,
              "os arquivos nao mudaram")

        # Aceitar todas e rejeitar todas, de verdade, na tela.
        res = ed.resolver(nova.painel, True)
        checa(res.resolvidas >= 6, f"aceitar todas resolve as alteracoes ({res.resolvidas})")
        checa_igual(fluxo(nova._modelo_atual().paragrafos, "final"), plano(b),
                    "na tela: aceitar todas reproduz o revisado")
        checa(not mr.tem_revisoes(nova._modelo_atual()), "e nao sobra alteracao")
        nova.comandos.acao("desfazer").trigger()
        drenar_eventos(2)
        checa(len(ed.listar(nova.painel.documento_corpo())) == len(itens), "um desfazer devolve as alteracoes")
        res = ed.resolver(nova.painel, False)
        modelo_rej = nova._modelo_atual()
        checa_igual(fluxo(modelo_rej.paragrafos, "final"), plano(a), "na tela: rejeitar todas reproduz o original")
        # Gravar o resultado com as alteracoes (conferencia pos-gravacao).
        nova.comandos.acao("desfazer").trigger()
        drenar_eventos(2)
        destino = tmp / "comparacao.docx"
        checa(nova._gravar(destino, trocar=False), "o resultado grava (validador e conferencia)")
        lido, _av = ler(destino.read_bytes())
        confere_oraculo(a, b, lido, "janela: arquivo salvo e relido")

        # Inverter: o aberto e' o original.
        trocas.pedido = Pedido(str(arq_original), aberto_e_original=True, ignorar_caixa=True,
                               ignorar_espacos=True, autor="Revisor Y")
        inv = aberto.comparador.comparar()
        drenar_eventos(2)
        checa(inv is not None and trocas.resumos[-1][1:] == ("revisado.docx", "original.docx"),
              "inverter: o documento aberto vira o original")
        autores = mr.autores(inv._modelo_atual())
        checa_igual(autores, ["Revisor Y"], "o autor escolhido no dialogo")
        checa_igual(_achatar(fluxo(inv._modelo_atual().paragrafos, "original")).lower(),
                    _achatar(plano(b)).lower(),
                    "invertido: rejeitar todas reproduz o documento aberto (sem a caixa, que a opcao ignora)")

        # Sem diferencas: nenhuma janela nova.
        n = len(gerente.janelas())
        trocas.pedido = Pedido(str(arq_aberto))
        trocas.avisos.clear()
        checa(aberto.comparador.comparar() is None and len(gerente.janelas()) == n,
              "documentos iguais: nada abre")
        checa(trocas.avisos and "mesmo texto" in trocas.avisos[0][1], f"e o aviso explica ({trocas.avisos})")

        # Cancelar.
        trocas.pedido = Pedido(str(arq_original))
        trocas.progresso_cancela = True
        trocas.avisos.clear()
        checa(aberto.comparador.comparar() is None and len(gerente.janelas()) == n,
              "cancelar: nenhuma janela nova")
        checa("cancelada" in aberto.statusBar().currentMessage() and not trocas.avisos,
              "cancelar: so' o recado, sem aviso")
        trocas.progresso_cancela = False

        # Erros em aviso.
        for caminho, trecho in ((str(tmp / "nao_existe.docx"), "não foi encontrado"),
                                (str(tmp / "texto.txt"), ".docx e .odt"),
                                ("", "caminho"), ("a\x00b.docx", "caminho")):
            trocas.pedido = Pedido(caminho)
            trocas.avisos.clear()
            (tmp / "texto.txt").write_bytes(b"oi")
            checa(aberto.comparador.comparar() is None and trocas.avisos and trecho in trocas.avisos[0][1],
                  f"erro em aviso: {trecho}")
        (tmp / "quebrado.docx").write_bytes(b"isto nao e' um zip")
        trocas.pedido = Pedido(str(tmp / "quebrado.docx"))
        trocas.avisos.clear()
        checa(aberto.comparador.comparar() is None and trocas.avisos, "arquivo ilegivel: aviso, sem derrubar")
        # Documento grande demais.
        grande = D(*[P(f"p {i}") for i in range(mod.LIMITE_PARAGRAFOS + 5)])
        (tmp / "grande.docx").write_bytes(escrever(grande))
        trocas.pedido = Pedido(str(tmp / "grande.docx"))
        trocas.avisos.clear()
        n = len(gerente.janelas())
        checa(aberto.comparador.comparar() is None and trocas.avisos
              and "parágrafos" in trocas.avisos[0][1] and len(gerente.janelas()) == n,
              "documento grande demais: aviso com o limite, sem janela")
        # Contra si mesmo com edicao nao salva: o que mudou desde a ultima gravacao.
        from PySide6.QtGui import QTextCursor
        doc = aberto.painel.documento_corpo()
        c = QTextCursor(doc)
        c.setPosition(0)
        c.insertText("Editado ")
        trocas.pedido = Pedido(str(arq_aberto))
        trocas.avisos.clear()
        mudou = aberto.comparador.comparar()
        drenar_eventos(2)
        checa(mudou is not None and any("Editado" in x[3] for x in mr.revisoes_de(mudou._modelo_atual())),
              "o documento aberto com edicao nao salva e' comparado com o arquivo dele")
        doc.setModified(False)
        _fechar(gerente)


def testar_na_tela_sorteado() -> None:
    secao("tela: aceitar todas e rejeitar todas de verdade (nao so' o oraculo) em resultados sorteados")
    from editdoc import configuracao
    from editdoc.edicao import revisoes as ed
    from editdoc.interface.janela_principal import JanelaPrincipal
    rng = random.Random(77)
    ruins = []
    for i in range(24):
        a = _documento_aleatorio(rng, i % 2 == 0)
        b = _derivado(rng, a)
        r, _rel = comparar(a, b)
        for aceitar, esperado in ((True, b), (False, a)):
            janela = JanelaPrincipal({**configuracao.padrao()})
            janela.carregar(copy.deepcopy(r), [], None)
            drenar_eventos(1)
            ed.resolver(janela.painel, aceitar)
            modelo = janela._modelo_atual()
            f = _sem_vazio_antes_de_tabela
            if f(fluxo(modelo.paragrafos, "final")) != f(plano(esperado)) or mr.tem_revisoes(modelo):
                ruins.append((i, aceitar))
            janela.painel.documento_corpo().setModified(False)
            janela.close()
    checa_igual(ruins, [], "24 resultados sorteados: na tela, aceitar = revisado e rejeitar = original")
    # Tabela inteira excluida (inserida) entre dois paragrafos: ao aceitar (rejeitar) os paragrafos
    # de cima e de baixo continuam separados (o Qt os fundia ao apagar o quadro).
    for a, b, nome in ((D(P("cima"), T([["a", "b"], ["c", "d"]]), P("baixo")), D(P("cima"), P("baixo")), "excluida"),
                       (D(P("cima"), P("baixo")), D(P("cima"), T([["a", "b"], ["c", "d"]]), P("baixo")), "inserida")):
        r, _rel = comparar(a, b)
        for aceitar, esperado in ((True, b), (False, a)):
            janela = JanelaPrincipal({**configuracao.padrao()})
            janela.carregar(copy.deepcopy(r), [], None)
            drenar_eventos(1)
            ed.resolver(janela.painel, aceitar)
            checa_igual(fluxo(janela._modelo_atual().paragrafos, "final"), plano(esperado),
                        f"tabela {nome}, {'aceitar' if aceitar else 'rejeitar'}: os paragrafos de cima e de baixo ficam separados")
            janela.painel.documento_corpo().setModified(False)
            janela.close()


# -- faixa e dialogos -----------------------------------------------------------------------------

def testar_faixa_e_dialogos() -> None:
    secao("faixa e dialogos: grupo Comparar, nomes acessiveis, dialogo e resumo")
    from PySide6.QtWidgets import QToolButton

    import teste_acessibilidade as ta
    from editdoc.interface import dialogo_comparar
    from editdoc.interface.faixa import ABA_REVISAO
    with pasta_temporaria() as tmp:
        gerente = _gerente()
        j, _arq = _abrir(gerente, D(P("texto")), tmp, "x.docx")
        j.faixa.abrir_aba(ABA_REVISAO)
        drenar_eventos(2)
        botoes = [b.text() for b in j.faixa._revisao.findChildren(QToolButton)]
        checa("Comparar" in botoes, f"a aba Revisao tem o botao Comparar ({botoes})")
        acao = j.comandos.acao("comparar_documentos")
        checa(acao.text().startswith("Comparar") and "alterações controladas" in acao.toolTip(),
              "a acao tem texto e dica em portugues")
        chamadas: list[int] = []
        j.comparador.comparar = lambda *a, **k: chamadas.append(1)
        acao.trigger()
        checa_igual(chamadas, [1], "a acao chama o Comparador")
        faltam = ta.nomes_faltando(j)
        checa(not faltam, "nenhum controle da janela sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        with ta.Capturador() as capt:
            dialogo_comparar.pedir_comparar(None, "meu.docx")
            dialogo_comparar.mostrar_resumo(None, ["Inserções: 1"], "a.docx", "b.docx", ["aviso"])
        checa_igual(len(capt.dialogos), 2, "os dois dialogos modais foram examinados")
        d = dialogo_comparar.DialogoComparar(None, "aberto.docx")
        checa(not d._ok.isEnabled() and d.pedido() is None, "sem arquivo escolhido: o botao Comparar desliga")
        checa("Original: “(escolha um arquivo)”" in d.explicacao.text()
              and "Revisado: “aberto.docx” (o documento aberto)" in d.explicacao.text(),
              f"o texto diz que o aberto e' o revisado ({d.explicacao.text()!r})")
        d.caminho.setText("outro.docx")
        d.inverter.setChecked(True)
        checa("Original: “aberto.docx” (o documento aberto)" in d.explicacao.text()
              and "Revisado: “outro.docx”" in d.explicacao.text() and "revisado" in d.rotulo_outro.text(),
              "inverter troca os papeis no texto")
        d.ignorar_caixa.setChecked(True)
        d.autor.setText("  Fulano ")
        pedido = d.pedido()
        checa(pedido is not None and pedido.aberto_e_original and pedido.ignorar_caixa and not pedido.ignorar_espacos
              and pedido.autor == "Fulano" and d._ok.isEnabled(), "o pedido reflete o dialogo")
        d.autor.setText("")
        checa_igual(d.pedido().autor, mod.AUTOR_PADRAO, "autor vazio: o padrao")
        faltam = ta.nomes_faltando(d)
        checa(not faltam, "o dialogo: nenhum controle sem nome" + (f" ({faltam[:5]})" if faltam else ""))
        d.deleteLater()
        r = dialogo_comparar.DialogoResumo(None, ["Inserções: 3"], "a", "b")
        checa(r.resumo.count() == 1 and r.resumo.item(0).text() == "Inserções: 3", "o resumo mostra as linhas")
        r.deleteLater()
        j.painel.documento_corpo().setModified(False)
        _fechar(gerente)


def main() -> int:
    testar_palavras()
    testar_posicoes()
    testar_opcoes()
    testar_formatacao()
    testar_tabelas()
    testar_objetos()
    testar_alteracoes_de_entrada()
    testar_limites()
    testar_fuzz()
    testar_arquivo()
    if not QT:
        return pular("PySide6 nao esta instalado neste venv")
    testar_janela()
    testar_na_tela_sorteado()
    testar_faixa_e_dialogos()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
