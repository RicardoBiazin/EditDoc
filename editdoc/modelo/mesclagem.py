"""Concluir e mesclar: o corpo do documento, uma copia por registro. Sem Qt e sem lxml.

`mesclar(modelo, fonte, registros)` devolve um documento NOVO (o modelo nao e' tocado): para cada
registro, uma copia do corpo com cada campo MERGEFIELD trocado pelo valor, como texto simples com a
formatacao do campo (a do primeiro texto do resultado, ou a da marca de inicio), mais o texto
antes e depois (`\\b`, `\\f`) e a caixa (`\\* Upper`...) que a instrucao pedir. As copias ficam uma
depois da outra, separadas por quebra de pagina (`Paragrafo.quebra_antes`); com varias secoes, a
ultima secao do documento fecha cada copia (secao proxima pagina) e as outras viram secoes do corpo.

O valor e' dado: entra como `Run.texto` sem passar por nada que o interprete (nunca vira campo,
marca nem instrucao). Quem grava ainda tira os controles de XML (`sanear_valor` ja' tirou).

O que NAO e' levado, e o `Relatorio` conta para a tela avisar:
- comentarios e notas de rodape e de fim do modelo (cada copia repetiria o mesmo id);
- campo MERGEFIELD de cabecalho, rodape ou caixa de texto (fica como esta');
- NEXT, NEXTIF, SKIPIF, IF, SET, ASK e FILLIN: ficam como campos, com o ultimo resultado, nao sao
  avaliados (o EditDoc nao calcula campos de logica);
- marcador repetido: a partir da segunda copia ganha o sufixo `_N` (o nome do marcador e' unico).
"""

from __future__ import annotations

import copy
from dataclasses import dataclass, field, replace

from editdoc.modelo.documento import (Documento, MarcaCampo, MarcaComentario, Marcador, MarcaNota,
                                      Paragrafo, Run, Tabela, normalizar, paragrafos_de)
from editdoc.modelo.mala_direta import (LIMITE_MESCLAGEM, ErroDeDados, Fonte, chave_do_campo,
                                        eh_mergefield, ler_mergefield, valor_do_campo)
from editdoc.modelo.secoes import Secao

#: Paragrafos que o resultado pode ter (o mesmo limite que o leitor aplica ao abrir o arquivo).
PARAGRAFOS_MAXIMOS = 50_000
#: Campos de logica de mala direta que o EditDoc preserva e nao avalia.
CAMPOS_DE_LOGICA = ("NEXT", "NEXTIF", "SKIPIF", "IF", "SET", "ASK", "FILLIN", "MERGEREC", "MERGESEQ")
_TAMANHO_DO_MARCADOR = 34


@dataclass
class Relatorio:
    copias: int = 0
    campos: int = 0
    sem_fechar: int = 0
    comentarios_removidos: int = 0
    notas_removidas: int = 0
    avisos: list = field(default_factory=list)


# -- o que o modelo tem ----------------------------------------------------------------------------

def _marcas_de_campo(runs):
    for r in runs:
        if isinstance(r.marca, MarcaCampo) and r.marca.tipo == "inicio" and r.marca.campo is not None:
            yield r.marca.campo


def nomes_de_campos(blocos: list) -> list[str]:
    """Os nomes dos MERGEFIELD do corpo, na ordem e sem repetir (como o documento escreve)."""
    saida: list[str] = []
    vistos: set[str] = set()
    for p in paragrafos_de(blocos):
        for campo in _marcas_de_campo(p.runs):
            m = ler_mergefield(campo.instrucao()) if eh_mergefield(campo.instrucao()) else None
            if m is not None and chave_do_campo(m.nome) not in vistos:
                vistos.add(chave_do_campo(m.nome))
                saida.append(m.nome)
    return saida


def campos_de_logica(blocos: list) -> list[str]:
    """Os tipos de campo de logica (IF, NEXT...) que o corpo tem, sem repetir."""
    saida: list[str] = []
    for p in paragrafos_de(blocos):
        for campo in _marcas_de_campo(p.runs):
            tipo = campo.tipo()
            if tipo in CAMPOS_DE_LOGICA and tipo not in saida:
                saida.append(tipo)
    return saida


def _campos_nas_faixas(doc: Documento) -> int:
    from editdoc.modelo.documento import historias_de_faixa
    n = 0
    for blocos in historias_de_faixa(doc):
        for p in paragrafos_de(blocos):
            n += sum(1 for c in _marcas_de_campo(p.runs) if eh_mergefield(c.instrucao()))
            n += sum(1 for r in p.runs if r.campo is not None and eh_mergefield(r.campo))
    return n


def _marcadores(blocos: list) -> set[str]:
    return {r.marca.nome for p in paragrafos_de(blocos) for r in p.runs
            if isinstance(r.marca, Marcador)}


# -- uma copia -------------------------------------------------------------------------------------

def _fim_do_campo(runs: list, i: int) -> int | None:
    """O indice da marca de fim do campo que comeca em `i`, no mesmo paragrafo; None sem fim."""
    nivel = 0
    for j in range(i, len(runs)):
        m = runs[j].marca
        if isinstance(m, MarcaCampo):
            nivel += 1 if m.tipo == "inicio" else -1
            if nivel == 0:
                return j
    return None


def _trocar_nome(nome: str, copia: int) -> str:
    return f"{nome[:_TAMANHO_DO_MARCADOR]}_{copia + 1}"


def _runs_da_copia(runs: list, valores: dict, copia: int, locais: set, rel: Relatorio) -> list:
    saida: list[Run] = []
    i = 0
    while i < len(runs):
        r = runs[i]
        m = r.marca
        if isinstance(m, MarcaCampo) and m.tipo == "inicio" and m.campo is not None \
                and eh_mergefield(m.campo.instrucao()):
            j = _fim_do_campo(runs, i)
            pedido = ler_mergefield(m.campo.instrucao())
            if j is None or pedido is None:
                rel.sem_fechar += 1
                saida.append(r)
                i += 1
                continue
            texto = valor_do_campo(pedido, valores.get(chave_do_campo(pedido.nome), ""))
            base = next((x for x in runs[i + 1:j]
                         if x.marca is None and not x.eh_objeto() and x.campo is None), r)
            if texto:
                saida.append(replace(base, texto=texto, marca=None, campo=None, imagem=None,
                                     objeto=None))
            rel.campos += 1
            i = j + 1
            continue
        if isinstance(m, MarcaComentario):
            rel.comentarios_removidos += 1 if m.tipo == "inicio" else 0
            i += 1
            continue
        if isinstance(m, MarcaNota) and not m.propria:
            rel.notas_removidas += 1
            i += 1
            continue
        if copia > 0 and isinstance(m, Marcador):
            r = replace(r, marca=Marcador(m.tipo, _trocar_nome(m.nome, copia)))
        elif copia > 0 and r.link is not None and r.link.ancora in locais:
            r = replace(r, link=replace(r.link, ancora=_trocar_nome(r.link.ancora, copia)))
        saida.append(r)
        i += 1
    return saida


def _processar(blocos: list, valores: dict, copia: int, locais: set, rel: Relatorio) -> None:
    for bloco in blocos:
        if isinstance(bloco, Tabela):
            for linha in bloco.linhas:
                for celula in linha.celulas:
                    _processar(celula.blocos, valores, copia, locais, rel)
        else:
            bloco.runs = _runs_da_copia(bloco.runs, valores, copia, locais, rel)


def _primeiro_tipo_de_secao(blocos: list) -> str | None:
    for p in paragrafos_de(blocos):
        if p.secao is not None:
            return p.secao.tipo
    return None


def _secao_do_fim(doc: Documento) -> Secao:
    """A ultima secao do documento como secao de corpo (a que fecha cada copia)."""
    s = doc.secao
    return Secao(pagina=copy.deepcopy(doc.pagina), tipo=s.tipo,
                 cabecalhos=copy.deepcopy(doc.cabecalhos), rodapes=copy.deepcopy(doc.rodapes),
                 extras=s.extras, original=s.original, chaves=dict(s.chaves),
                 colunas=s.colunas, desiguais=s.desiguais, geometria=s.geometria)


def _quebrar_antes(blocos: list) -> None:
    if blocos and isinstance(blocos[0], Paragrafo):
        blocos[0].quebra_antes = True
    else:
        blocos.insert(0, Paragrafo(quebra_antes=True))


# -- a mesclagem -----------------------------------------------------------------------------------

def mesclar(modelo: Documento, fonte: Fonte, registros: list[int]) -> tuple[Documento, Relatorio]:
    """O documento novo com uma copia do corpo por registro (os indices a partir de 0, na ordem
    dada). `ErroDeDados` (mensagem em portugues) se nao pode: sem registro, registro demais, campo
    que a fonte nao tem, resultado grande demais."""
    if not registros:
        raise ErroDeDados("Escolha ao menos um registro para mesclar.")
    if len(registros) > LIMITE_MESCLAGEM:
        raise ErroDeDados(f"A mesclagem tem {len(registros)} registros; o limite é "
                          f"{LIMITE_MESCLAGEM}. Escolha um intervalo menor e mescle em partes.")
    if any(not 0 <= i < len(fonte) for i in registros):
        raise ErroDeDados("Um dos registros escolhidos não existe na fonte de dados.")
    base = normalizar(modelo)
    nomes = nomes_de_campos(base.paragrafos)
    if not nomes:
        raise ErroDeDados("O documento não tem campos de mesclagem. Use \"Inserir campo de "
                          "mesclagem\" antes de mesclar.")
    faltam = [n for n in nomes if not fonte.tem_campo(n)]
    if faltam:
        lista = ", ".join(f"\"{n}\"" for n in faltam[:5]) + (" e outros" if len(faltam) > 5 else "")
        raise ErroDeDados(f"A fonte de dados não tem o campo {lista}, que o documento usa. "
                          "Escolha outra fonte ou corrija o nome do campo.")
    por_copia = sum(1 for _ in paragrafos_de(base.paragrafos))
    if por_copia * len(registros) > PARAGRAFOS_MAXIMOS:
        raise ErroDeDados(f"O resultado teria {por_copia * len(registros):,} parágrafos; o limite "
                          f"é {PARAGRAFOS_MAXIMOS:,}. Escolha menos registros.".replace(",", "."))
    rel = Relatorio(copias=len(registros))
    locais = _marcadores(base.paragrafos)
    com_secoes = any(p.secao is not None for p in paragrafos_de(base.paragrafos))
    precisa_quebra = not com_secoes or _primeiro_tipo_de_secao(base.paragrafos) in (
        "continuous", "nextColumn")
    saida = copy.copy(base)
    saida.paragrafos = []
    for k, indice in enumerate(registros):
        blocos = copy.deepcopy(base.paragrafos)
        # Os numeros do relatorio sao os de uma copia (a primeira); as outras so' repetem.
        _processar(blocos, fonte.valores(indice), k, locais, rel if k == 0 else Relatorio())
        if k > 0 and precisa_quebra:
            _quebrar_antes(blocos)
        if com_secoes and k < len(registros) - 1:
            if isinstance(blocos[-1], Paragrafo) and blocos[-1].secao is None:
                blocos[-1].secao = _secao_do_fim(base)
            else:
                blocos.append(Paragrafo(secao=_secao_do_fim(base)))
        saida.paragrafos.extend(blocos)
    if rel.comentarios_removidos or rel.notas_removidas:
        saida.comentarios = None
        saida.notas = None
        rel.avisos.append("Os comentários e as notas de rodapé e de fim do modelo não foram "
                          "levados para os documentos mesclados.")
    fora = _campos_nas_faixas(base)
    if fora:
        rel.avisos.append("Campos de mesclagem em cabeçalho ou rodapé não são trocados: ficam "
                          "como estão.")
    if rel.sem_fechar:
        rel.avisos.append(f"{rel.sem_fechar} campo(s) de mesclagem sem marca de fim no mesmo "
                          "parágrafo ficaram como estão.")
    logica = campos_de_logica(base.paragrafos)
    if logica:
        rel.avisos.append("Os campos " + ", ".join(logica) + " foram mantidos como estão: o "
                          "EditDoc não avalia campos de lógica da mala direta.")
    saida.criado_em = None
    saida.modificado_em = None
    return saida, rel


def previa(modelo: Documento, fonte: Fonte, registro: int) -> str:
    """O texto do registro `registro` (a partir de 0), um paragrafo por linha: o que "Visualizar
    resultados" mostra. Nao mexe no modelo. `ErroDeDados` como em `mesclar`."""
    from editdoc.modelo.texto_plano import texto_do_documento
    resultado, _rel = mesclar(modelo, fonte, [registro])
    return texto_do_documento(resultado)
