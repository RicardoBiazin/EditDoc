"""Comparar documentos (0.1.43): as diferencas entre dois documentos viram alteracoes controladas.

Sem Qt. `comparar(original, revisado)` devolve um documento NOVO (a copia do revisado, com os
estilos, a pagina, os cabecalhos e as notas dele) cujo corpo traz as diferencas como as revisoes
que o EditDoc ja' tem (`Run.insercao`, `Run.exclusao`, `Paragrafo.marca_insercao`,
`marca_exclusao` e `w:ins`/`w:del` na linha da tabela): aceitar todas reproduz o revisado e
rejeitar todas reproduz o original (no texto).

O que e' comparado
------------------
- Corpo do documento, em tres niveis: bloco (paragrafo ou tabela), parte do paragrafo e palavra.
  Os blocos sao casados por `difflib` (chave = o texto do bloco); dentro de cada trecho que mudou,
  os paragrafos parecidos (similaridade de palavras, `LIMIAR_PAR`) sao casados por programacao
  dinamica e comparados palavra por palavra (palavra, espaco e sinal sao "atomos"); os outros
  viram paragrafo excluido e paragrafo inserido.
- Tabela: se a grade tem a mesma forma (mesmas linhas, colunas e mesclas) compara celula a celula,
  com o mesmo algoritmo dentro de cada celula; senao a tabela inteira e' excluida (a do original)
  e inserida (a do revisado), cada linha com a marca de linha excluida ou inserida.
- Imagem e objeto (caixa de texto, grafico...): iguais se o conteudo tem o mesmo hash (o XML sem ids
  e relacoes, mais os bytes das partes); diferentes = excluido + inserido. A EQUACAO (m:oMath) fica
  de fora: o EditDoc nao grava alteracao controlada nela, entao so' a do revisado entra, sem marca,
  e a diferenca vira um aviso do relatorio.
- Opcoes: ignorar maiusculas e minusculas, e ignorar espacos (espaco repetido, no comeco e no fim
  e diferenca so' de espaco nao contam). Com elas ligadas, o texto igual sai como o do revisado.

O que NAO e' comparado (limites)
--------------------------------
- Formatacao (negrito, fonte, estilo, alinhamento, recuo, lista...): o texto de cada paragrafo
  mantem a formatacao do lado de onde vem (o inserido e o igual, do revisado; o excluido, do
  original). Paragrafo so' com formatacao diferente sai sem marca.
- Cabecalhos, rodapes, notas, comentarios, secoes e propriedades da pagina: ficam como no revisado.
- As alteracoes controladas que os dois documentos ja' tinham sao tratadas como aceitas (o texto
  final de cada um e' o que se compara): `como_aceito`.
- Estilo e lista do paragrafo EXCLUIDO que nao existem no revisado saem sem estilo e sem lista.

Limites de tamanho e tempo (o diff e' quadratico)
-------------------------------------------------
`LIMITE_PARAGRAFOS` por documento (a comparacao e' recusada com mensagem), `LIMITE_ATOMOS` por
paragrafo (acima disso o paragrafo casado vira excluido inteiro + inserido inteiro, com aviso),
`CELULAS_DA_GRADE` no casamento de paragrafos (acima, casamento guloso numa janela) e `prazo_s`
(interrompe com `ErroComparar`). `progresso(fracao, texto)` devolve False para cancelar
(`ComparacaoCancelada`).

Marcas de paragrafo: a de um paragrafo excluido ou inserido fica no proprio paragrafo (como o Word
grava), menos quando ele e' o ultimo antes do fim da lista de blocos ou de uma tabela (nao ha'
paragrafo de baixo para juntar): ali a marca vai para o paragrafo de cima (pulando as tabelas
inteiras inseridas ou excluidas), como o Word faz com o ultimo paragrafo (`_deslocar`). Sem
paragrafo de cima (a lista comeca ali, ou uma tabela comparada vem antes), o ultimo excluido e o
ultimo inserido se fundem num paragrafo so'; se so' ha' um dos dois, sobra um paragrafo vazio.
"""

from __future__ import annotations

import copy
import hashlib
import re
import time
from collections import Counter
from dataclasses import dataclass, field, replace
from datetime import datetime, timezone
from difflib import SequenceMatcher

from editdoc.modelo.documento import (Documento, MarcaMovimento, Paragrafo, Revisao, Run, Tabela,
                                      normalizar, paragrafos_de)
from editdoc.modelo.estilos import catalogo_padrao

#: Autor das alteracoes do resultado.
AUTOR_PADRAO = "Comparação"
#: Acima disso o documento nao e' comparado (paragrafos, contando os das celulas).
LIMITE_PARAGRAFOS = 5000
#: Acima disso (palavras, espacos e sinais) o paragrafo casado nao e' comparado palavra a palavra.
LIMITE_ATOMOS = 2000
#: Prazo da comparacao, em segundos.
PRAZO_PADRAO_S = 120.0
#: Similaridade minima (0 a 1, coeficiente de Dice das palavras) para dois paragrafos serem casados.
LIMIAR_PAR = 0.4
#: Maior grade (A x B) do casamento exato de paragrafos; acima, casamento guloso.
CELULAS_DA_GRADE = 40000
#: Quantos blocos a frente o casamento guloso olha.
JANELA_GULOSA = 40


class ErroComparar(Exception):
    """A comparacao nao pode ser feita; `mensagem` e' para o usuario (pt-BR)."""

    def __init__(self, mensagem: str) -> None:
        super().__init__(mensagem)
        self.mensagem = mensagem


class ComparacaoCancelada(ErroComparar):
    """O usuario cancelou pelo `progresso`."""


@dataclass(frozen=True)
class Opcoes:
    ignorar_caixa: bool = False
    ignorar_espacos: bool = False
    autor: str = AUTOR_PADRAO
    #: w:date das alteracoes; None = agora (UTC).
    data: str | None = None
    prazo_s: float = PRAZO_PADRAO_S


@dataclass
class Relatorio:
    """O que a comparacao achou."""
    insercoes: int = 0            # trechos inseridos (palavras, paragrafos e tabelas)
    exclusoes: int = 0            # trechos excluidos
    paragrafos_alterados: int = 0  # paragrafos casados que mudaram + inseridos + excluidos
    paragrafos_inseridos: int = 0
    paragrafos_excluidos: int = 0
    tabelas_inseridas: int = 0
    tabelas_excluidas: int = 0
    avisos: list = field(default_factory=list)

    def iguais(self) -> bool:
        return self.insercoes == 0 and self.exclusoes == 0

    def linhas(self) -> list[str]:
        """O resumo em texto, uma linha por item (o dialogo de resumo e os testes)."""
        if self.iguais():
            return ["Os dois documentos têm o mesmo texto: não há diferenças."]
        saida = [f"Inserções: {self.insercoes}", f"Exclusões: {self.exclusoes}",
                 f"Parágrafos alterados: {self.paragrafos_alterados}"]
        if self.paragrafos_inseridos or self.paragrafos_excluidos:
            saida.append(f"  parágrafos inseridos: {self.paragrafos_inseridos}; "
                         f"excluídos: {self.paragrafos_excluidos}")
        if self.tabelas_inseridas or self.tabelas_excluidas:
            saida.append(f"  tabelas inseridas: {self.tabelas_inseridas}; "
                         f"excluídas: {self.tabelas_excluidas}")
        return saida


# -- documento "como aceito" ----------------------------------------------------------------

def como_aceito(doc: Documento) -> Documento:
    """Copia do documento com as alteracoes controladas do corpo aceitas: o excluido sai, o
    inserido fica, o paragrafo de marca excluida junta com o de baixo, a linha excluida sai."""
    copia = copy.deepcopy(doc)
    _aceitar_blocos(copia.paragrafos)
    return copia


def _aceitar_blocos(blocos: list) -> None:
    from editdoc.formato_docx import comparar as fx_comparar
    saida: list = []
    pendente: list[Run] = []
    for bloco in blocos:
        if isinstance(bloco, Tabela):
            if pendente:
                saida.append(Paragrafo(runs=pendente))
                pendente = []
            bloco.linhas = [ln for ln in bloco.linhas if not fx_comparar.linha_excluida(ln)]
            bloco.mudanca_grade = None
            for linha in bloco.linhas:
                fx_comparar.limpar_linha(linha)
                for celula in linha.celulas:
                    _aceitar_blocos(celula.blocos)
            saida.append(bloco)
            continue
        runs = []
        for r in bloco.runs:
            if r.exclusao is not None or isinstance(r.marca, MarcaMovimento):
                continue
            if r.insercao is not None or r.mudanca_formato is not None:
                r = replace(r, insercao=None, mudanca_formato=None)
            runs.append(r)
        bloco.mudanca_formato = bloco.mudanca_numeracao = bloco.marca_insercao = None
        if bloco.marca_exclusao is not None:
            bloco.marca_exclusao = None
            pendente += runs
            if bloco is blocos[-1]:
                bloco.runs = pendente
                saida.append(bloco)
                pendente = []
            continue
        bloco.runs = pendente + runs
        pendente = []
        saida.append(bloco)
    blocos[:] = saida


# -- atomos ----------------------------------------------------------------------------------

_PEDACO = re.compile(r"\s+|\w+|[^\w\s]")
_VOLATEIS = re.compile(rb'\s(?:r:[A-Za-z]+|id|[A-Za-z0-9]+:(?:paraId|textId|anchorId|editId)'
                       rb'|anchorId|editId)="[^"]*"')


@dataclass
class _Atomo:
    chave: object
    pedacos: list
    espaco: bool = False
    marca: bool = False


def _hash_do_objeto(r: Run) -> tuple:
    h = hashlib.sha256()
    if r.imagem is not None:
        h.update(b"imagem")
        h.update(r.imagem.dados)
    elif r.objeto is not None:
        o = r.objeto
        h.update(b"objeto" + o.tipo.encode("utf-8", "replace"))
        h.update(_VOLATEIS.sub(b"", o.xml))
        for resumo in sorted(hashlib.sha256(p.dados).hexdigest() for p in o.partes):
            h.update(resumo.encode("ascii"))
    return ("o", h.hexdigest())


def _eh_equacao(r: Run) -> bool:
    return r.objeto is not None and r.objeto.tipo == "equacao"


def _soma(c: Counter, outro: Counter) -> Counter:
    c.update(outro)
    return c


def _dice(a: Counter, b: Counter, na: int, nb: int) -> float:
    if na == 0 and nb == 0:
        return 1.0
    if na == 0 or nb == 0:
        return 0.0
    if 2 * min(na, nb) / (na + nb) < LIMIAR_PAR:
        return 0.0
    comum = sum((a & b).values())
    return 2 * comum / (na + nb)


class _Comparador:

    def __init__(self, original: Documento, revisado: Documento, opcoes: Opcoes,
                 progresso) -> None:
        self.opcoes = opcoes
        self.progresso = progresso
        self.rel = Relatorio()
        data = opcoes.data or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        autor = (opcoes.autor or AUTOR_PADRAO).strip()[:255] or AUTOR_PADRAO
        self.rev_ins = Revisao("ins", autor, data)
        self.rev_del = Revisao("del", autor, data)
        self.estilos_b = set((revisado.estilos or catalogo_padrao()).itens)
        self.listas_b = set(revisado.numeracao.instancias) if revisado.numeracao is not None \
            else set()
        self._equacoes: dict[str, list] = {"a": [], "b": []}
        self._atomos_de: dict[int, list] = {}
        self._contas: dict[int, tuple] = {}
        self._puras: dict[int, str] = {}
        self._mantidos: list = []  # referencia viva: id() de objeto morto volta para outro
        self.inicio = time.monotonic()
        self._ultimo_aviso = 0.0
        self.total = max(1, sum(1 for _ in paragrafos_de(original.paragrafos))
                         + sum(1 for _ in paragrafos_de(revisado.paragrafos)))
        self.feito = 0
        self._longos = 0

    # -- progresso, prazo e cancelamento -----------------------------------------------------
    def passo(self, n: int = 1) -> None:
        self.feito += n
        agora = time.monotonic()
        if agora - self.inicio > self.opcoes.prazo_s:
            raise ErroComparar(
                f"A comparação demorou mais de {self.opcoes.prazo_s:.0f} s e foi interrompida. "
                "Os documentos são grandes ou muito diferentes; compare partes menores.")
        if self.progresso is not None and agora - self._ultimo_aviso >= 0.05:
            self._ultimo_aviso = agora
            fracao = min(0.99, self.feito / self.total)
            if self.progresso(fracao, "Comparando os documentos...") is False:
                raise ComparacaoCancelada("A comparação foi cancelada.")

    # -- chaves ------------------------------------------------------------------------------
    def _chave_do_pedaco(self, texto: str):
        if texto.isspace():
            return " " if self.opcoes.ignorar_espacos else texto
        return texto.casefold() if self.opcoes.ignorar_caixa else texto

    def _atomos(self, p: Paragrafo, lado: str) -> list[_Atomo]:
        achado = self._atomos_de.get(id(p))
        if achado is not None:
            return achado
        self._mantidos.append(p)
        atomos: list[_Atomo] = []
        texto_pend: list[tuple[Run, str]] = []

        def fechar() -> None:
            if not texto_pend:
                return
            texto = "".join(t for _r, t in texto_pend)
            limites, pos = [], 0
            for r, t in texto_pend:
                limites.append((pos, pos + len(t), r))
                pos += len(t)
            k = 0
            for m in _PEDACO.finditer(texto):
                a, b = m.span()
                while k < len(limites) and limites[k][1] <= a:
                    k += 1
                pedacos, kk = [], k
                while kk < len(limites) and limites[kk][0] < b:
                    ra, rb, r = limites[kk]
                    s, e = max(a, ra), min(b, rb)
                    if s < e:
                        pedacos.append(replace(r, texto=texto[s:e]))
                    kk += 1
                atomos.append(_Atomo(self._chave_do_pedaco(m.group()), pedacos,
                                     espaco=m.group().isspace()))
            texto_pend.clear()

        for r in p.runs:
            if r.marca is not None:
                if lado == "b":
                    fechar()
                    atomos.append(_Atomo(object(), [r], marca=True))
                continue
            if _eh_equacao(r):
                # A equacao (m:oMath) nao tem alteracao controlada: so' a do revisado entra,
                # sem marca, e a diferenca vai para os avisos.
                fechar()
                self._equacoes[lado].append(_hash_do_objeto(r))
                if lado == "b":
                    atomos.append(_Atomo(object(), [r], marca=True))
            elif r.eh_objeto():
                fechar()
                atomos.append(_Atomo(_hash_do_objeto(r), [r]))
            elif r.campo is not None:
                fechar()
                atomos.append(_Atomo(("c", r.campo), [r]))
            elif r.texto:
                texto_pend.append((r, r.texto))
        fechar()
        self._atomos_de[id(p)] = atomos
        return atomos

    def _chave_do_paragrafo(self, p: Paragrafo, lado: str) -> tuple:
        chaves = [a.chave for a in self._atomos(p, lado) if not a.marca]
        if self.opcoes.ignorar_espacos:
            while chaves and chaves[0] == " ":
                chaves.pop(0)
            while chaves and chaves[-1] == " ":
                chaves.pop()
        return tuple(chaves)

    def _forma(self, t: Tabela) -> tuple:
        return tuple(tuple((max(1, c.colunas), c.mescla_vertical) for c in ln.celulas)
                     for ln in t.linhas)

    def _chave(self, bloco, lado: str):
        if isinstance(bloco, Tabela):
            return ("T", self._forma(bloco),
                    tuple(self._chave_do_paragrafo(p, lado) for p in paragrafos_de([bloco])))
        return self._chave_do_paragrafo(bloco, lado)

    def _conta(self, bloco, lado: str) -> tuple:
        """(Counter das palavras, quantas) do bloco, para a similaridade."""
        achado = self._contas.get(id(bloco))
        if achado is not None:
            return achado
        self._mantidos.append(bloco)
        c: Counter = Counter()
        if isinstance(bloco, Tabela):
            for p in paragrafos_de([bloco]):
                _soma(c, self._conta(p, lado)[0])
        else:
            c.update(a.chave for a in self._atomos(bloco, lado) if not a.espaco and not a.marca)
        achado = (c, sum(c.values()))
        self._contas[id(bloco)] = achado
        return achado

    # -- adaptar o que vem do original para o catalogo do revisado ----------------------------
    def _run_do_original(self, r: Run) -> Run:
        estilo = r.estilo if r.estilo in self.estilos_b else None
        return replace(r, campo=None, estilo=estilo, exclusao=self.rev_del, insercao=None,
                       mudanca_formato=None)

    def _run_do_revisado(self, r: Run) -> Run:
        return replace(r, insercao=self.rev_ins, exclusao=None, mudanca_formato=None)

    def _excluido(self, a: Paragrafo) -> Paragrafo:
        runs = [self._run_do_original(r) for r in a.runs
                if r.marca is None and not _eh_equacao(r)
                and (r.texto or r.eh_objeto() or r.campo is not None)]
        lista_ok = a.lista in self.listas_b if a.lista else True
        p = replace(a, runs=runs, marca_exclusao=self.rev_del, marca_insercao=None,
                    mudanca_formato=None, mudanca_numeracao=None, secao=None,
                    estilo=a.estilo if a.estilo in self.estilos_b else None,
                    lista=a.lista if lista_ok else None,
                    lista_nivel=a.lista_nivel if lista_ok else None)
        self._puras[id(p)] = "del"
        self._mantidos.append(p)
        return p

    def _inserido(self, b: Paragrafo) -> Paragrafo:
        runs = [r if r.marca is not None or _eh_equacao(r) else self._run_do_revisado(r)
                for r in b.runs
                if r.marca is not None or r.texto or r.eh_objeto() or r.campo is not None]
        p = replace(b, runs=runs, marca_insercao=self.rev_ins, marca_exclusao=None,
                    mudanca_formato=None, mudanca_numeracao=None)
        self._puras[id(p)] = "ins"
        self._mantidos.append(p)
        return p

    def _tabela_marcada(self, t: Tabela, lado: str) -> Tabela:
        """A tabela inteira como excluida (`lado` "del", do original) ou inserida ("ins")."""
        from editdoc.formato_docx import comparar as fx_comparar
        copia = copy.deepcopy(t)
        if lado == "del" and copia.estilo is not None and copia.estilo not in self.estilos_b:
            copia.estilo = None
        copia.mudanca_grade = None
        rev = self.rev_del if lado == "del" else self.rev_ins
        for linha in copia.linhas:
            fx_comparar.marcar_linha(linha, rev)
            for celula in linha.celulas:
                celula.blocos = [self._tabela_marcada(b, lado) if isinstance(b, Tabela)
                                 else (self._excluido(b) if lado == "del" else self._inserido(b))
                                 for b in celula.blocos]
        return copia

    # -- blocos ------------------------------------------------------------------------------
    def _chave_de_alinhamento(self, bloco, lado: str):
        """A chave do bloco para o `difflib`. O paragrafo vazio nunca serve de ancora (um vazio
        casado com outro, la' longe, empurraria os textos de verdade para fora do alinhamento):
        ele ganha chave propria e e' casado depois, na regiao que mudou."""
        chave = self._chave(bloco, lado)
        return object() if chave == () else chave

    def blocos(self, A: list, B: list) -> list:
        ka = [self._chave_de_alinhamento(b, "a") for b in A]
        kb = [self._chave_de_alinhamento(b, "b") for b in B]
        self.passo(0)
        saida: list = []
        for tag, i1, i2, j1, j2 in SequenceMatcher(None, ka, kb).get_opcodes():
            if tag == "equal":
                for b in B[j1:j2]:
                    saida.append(copy.deepcopy(b))
                    self.passo(2)
            elif tag == "delete":
                for a in A[i1:i2]:
                    saida.append(self._so_excluido(a))
            elif tag == "insert":
                for b in B[j1:j2]:
                    saida.append(self._so_inserido(b))
            else:
                saida.extend(self._regiao(A[i1:i2], B[j1:j2]))
        self._ajustar(saida)
        return saida

    def _so_excluido(self, a):
        self.passo()
        self.rel.exclusoes += 1
        if isinstance(a, Tabela):
            self.rel.tabelas_excluidas += 1
            t = self._tabela_marcada(a, "del")
            self._puras[id(t)] = "del"
            self._mantidos.append(t)
            return t
        self.rel.paragrafos_excluidos += 1
        self.rel.paragrafos_alterados += 1
        return self._excluido(a)

    def _so_inserido(self, b):
        self.passo()
        self.rel.insercoes += 1
        if isinstance(b, Tabela):
            self.rel.tabelas_inseridas += 1
            t = self._tabela_marcada(b, "ins")
            self._puras[id(t)] = "ins"
            self._mantidos.append(t)
            return t
        self.rel.paragrafos_inseridos += 1
        self.rel.paragrafos_alterados += 1
        return self._inserido(b)

    def _regiao(self, A: list, B: list) -> list:
        """Um trecho que mudou: casa os blocos parecidos e compara cada par."""
        saida: list = []
        ia = ib = 0
        for i, j in self._casar(A, B):
            for a in A[ia:i]:
                saida.append(self._so_excluido(a))
            for b in B[ib:j]:
                saida.append(self._so_inserido(b))
            saida.append(self._par(A[i], B[j]))
            ia, ib = i + 1, j + 1
        for a in A[ia:]:
            saida.append(self._so_excluido(a))
        for b in B[ib:]:
            saida.append(self._so_inserido(b))
        return saida

    def _pontos(self, a, b) -> float | None:
        """A nota do par (None = nao podem ser casados)."""
        if isinstance(a, Tabela) != isinstance(b, Tabela):
            return None
        ca, na = self._conta(a, "a")
        cb, nb = self._conta(b, "b")
        if isinstance(a, Tabela):
            if self._forma(a) != self._forma(b):
                return None
            return max(_dice(ca, cb, na, nb), LIMIAR_PAR)
        s = _dice(ca, cb, na, nb)
        return s if s >= LIMIAR_PAR else None

    def _casar(self, A: list, B: list) -> list[tuple[int, int]]:
        """Pares (i, j), crescentes nos dois lados, de blocos casados."""
        m, n = len(A), len(B)
        if m == 1 and n == 1:
            tipo_igual = isinstance(A[0], Tabela) == isinstance(B[0], Tabela)
            if tipo_igual and (not isinstance(A[0], Tabela)
                               or self._forma(A[0]) == self._forma(B[0])):
                return [(0, 0)]
            return []
        if m * n > CELULAS_DA_GRADE:
            return self._casar_guloso(A, B)
        nota = [[self._pontos(A[i], B[j]) for j in range(n)] for i in range(m)]
        melhor = [[0.0] * (n + 1) for _ in range(m + 1)]
        for i in range(1, m + 1):
            self.passo()
            linha, acima = melhor[i], melhor[i - 1]
            for j in range(1, n + 1):
                v = max(acima[j], linha[j - 1])
                s = nota[i - 1][j - 1]
                if s is not None and acima[j - 1] + s > v:
                    v = acima[j - 1] + s
                linha[j] = v
        pares: list[tuple[int, int]] = []
        i, j = m, n
        while i > 0 and j > 0:
            s = nota[i - 1][j - 1]
            if s is not None and abs(melhor[i][j] - (melhor[i - 1][j - 1] + s)) < 1e-9 \
                    and melhor[i][j] > melhor[i - 1][j] + 1e-9:
                pares.append((i - 1, j - 1))
                i -= 1
                j -= 1
            elif melhor[i][j] <= melhor[i - 1][j] + 1e-9:
                i -= 1
            else:
                j -= 1
        pares.reverse()
        return pares

    def _casar_guloso(self, A: list, B: list) -> list[tuple[int, int]]:
        pares, j0 = [], 0
        for i, a in enumerate(A):
            if i % 16 == 0:
                self.passo()
            melhor, achado = 0.0, None
            for j in range(j0, min(len(B), j0 + JANELA_GULOSA)):
                s = self._pontos(a, B[j])
                if s is not None and s > melhor:
                    melhor, achado = s, j
            if achado is not None:
                pares.append((i, achado))
                j0 = achado + 1
        return pares

    # -- um par ------------------------------------------------------------------------------
    def _par(self, a, b):
        self.passo(2)
        if isinstance(a, Tabela):
            return self._par_de_tabelas(a, b)
        return self._par_de_paragrafos(a, b)

    def _par_de_tabelas(self, ta: Tabela, tb: Tabela) -> Tabela:
        res = copy.deepcopy(tb)
        for linha_a, linha_b, linha_r in zip(ta.linhas, tb.linhas, res.linhas):
            for ca, cb, cr in zip(linha_a.celulas, linha_b.celulas, linha_r.celulas):
                cr.blocos = self.blocos(ca.blocos, cb.blocos)
        return res

    def _par_de_paragrafos(self, a: Paragrafo, b: Paragrafo) -> Paragrafo:
        atomos_a = [x for x in self._atomos(a, "a") if not x.marca]
        atomos_b = self._atomos(b, "b")
        if len(atomos_a) > LIMITE_ATOMOS or len(atomos_b) > LIMITE_ATOMOS:
            self._longos += 1
            ops = [("ch", atomos_a, atomos_b)]
        else:
            ops = self._operacoes(atomos_a, atomos_b)
        runs: list[Run] = []
        mudou = False
        for op in ops:
            if op[0] == "eq":
                for x in op[2]:
                    runs.extend(x.pedacos)
                continue
            _tag, del_, ins = op
            marcas_so = not del_ and all(x.marca for x in ins)
            if del_:
                self.rel.exclusoes += 1
                mudou = True
                for x in del_:
                    runs.extend(self._run_do_original(r) for r in x.pedacos)
            if not marcas_so and any(not x.marca for x in ins):
                self.rel.insercoes += 1
                mudou = True
            for x in ins:
                runs.extend(x.pedacos if x.marca else (self._run_do_revisado(r)
                                                       for r in x.pedacos))
        if mudou:
            self.rel.paragrafos_alterados += 1
        return replace(b, runs=runs, marca_insercao=None, marca_exclusao=None,
                       mudanca_formato=None, mudanca_numeracao=None)

    def _so_espaco(self, atomos: list) -> bool:
        return all(x.espaco or x.marca for x in atomos)

    def _sem_espaco_nas_pontas(self, ops: list[tuple]) -> list[tuple]:
        """Ignorar espacos: a mudanca so' de espaco some (o espaco do revisado fica como texto
        igual) e o espaco do revisado no comeco e no fim de cada mudanca sai dela. O espaco do
        original nunca sai de uma mudanca com palavras: rejeitar nao pode juntar palavras."""
        saida: list[tuple] = []
        for op in ops:
            if op[0] != "ch":
                saida.append(op)
                continue
            _tag, del_, ins = op
            if self._so_espaco(del_) and self._so_espaco(ins):
                saida.append(("eq", [], list(ins)))
                continue
            ins = list(ins)
            antes: list = []
            depois: list = []
            while ins and ins[0].espaco:
                antes.append(ins.pop(0))
            while ins and ins[-1].espaco:
                depois.insert(0, ins.pop())
            if antes:
                saida.append(("eq", [], antes))
            saida.append(("ch", del_, ins))
            if depois:
                saida.append(("eq", [], depois))
        return saida

    def _operacoes(self, fa: list, fb: list) -> list[tuple]:
        """Operacoes ("eq", atomos de A, atomos de B) e ("ch", excluidos, inseridos)."""
        ops: list[tuple] = []
        sm = SequenceMatcher(None, [x.chave for x in fa], [x.chave for x in fb], autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                ops.append(("eq", fa[i1:i2], fb[j1:j2]))
            else:
                ops.append(("ch", fa[i1:i2], fb[j1:j2]))
        if self.opcoes.ignorar_espacos:
            ops = self._sem_espaco_nas_pontas(ops)
        # Espaco igual no meio de duas mudancas vira parte da mudanca (menos ruido).
        for k in range(1, len(ops) - 1):
            if ops[k][0] == "eq" and ops[k - 1][0] == "ch" and ops[k + 1][0] == "ch" \
                    and ops[k][1] and self._so_espaco(ops[k][1]) and self._so_espaco(ops[k][2]):
                ops[k] = ("ch", ops[k][1], ops[k][2])
        juntas: list[tuple] = []
        for op in ops:
            if op[0] == "ch" and juntas and juntas[-1][0] == "ch":
                ant = juntas[-1]
                juntas[-1] = ("ch", ant[1] + op[1], ant[2] + op[2])
            elif op[0] == "ch" and not op[1] and not op[2]:
                continue
            else:
                juntas.append(op)
        return juntas

    # -- marcas de paragrafo no fim ----------------------------------------------------------
    def _tipo_puro(self, bloco) -> str | None:
        """"ins" ou "del" se o bloco (paragrafo ou tabela) e' so' inserido ou so' excluido."""
        return self._puras.get(id(bloco))

    def _ajustar(self, blocos: list) -> None:
        """A marca de um paragrafo excluido (inserido) junta o texto dele com o do paragrafo de
        baixo quando se aceita (rejeita) tudo. Sem paragrafo de baixo (fim da lista ou uma tabela
        que continua), a marca vai para o paragrafo de cima. Uma tabela excluida (inserida) some
        ao aceitar (rejeitar) e nao atrapalha: o paragrafo junta com o que vem depois dela."""
        for tipo in ("del", "ins"):
            i = 0
            while i < len(blocos):
                if self._tipo_puro(blocos[i]) != tipo:
                    i += 1
                    continue
                j = i
                while j < len(blocos) and self._tipo_puro(blocos[j]) == tipo:
                    j += 1
                tem_paragrafo = any(isinstance(b, Paragrafo) for b in blocos[i:j])
                if tem_paragrafo and (j >= len(blocos) or isinstance(blocos[j], Tabela)):
                    j -= self._deslocar(blocos, i, j, tipo)
                i = j

    def _deslocar(self, blocos: list, i: int, j: int, tipo: str) -> int:
        """Trata a corrida `blocos[i:j]` de blocos so' `tipo` que nao tem paragrafo de baixo.
        Devolve quantos blocos sairam da lista."""
        rev = self.rev_del if tipo == "del" else self.rev_ins
        corrida = [b for b in blocos[i:j] if isinstance(b, Paragrafo)]
        anterior = blocos[i - 1] if i > 0 else None
        if isinstance(anterior, Paragrafo) and anterior.secao is None                 and self._tipo_puro(anterior) is None                 and anterior.marca_insercao is None and anterior.marca_exclusao is None:
            for p in [anterior] + corrida[:-1]:
                p.marca_insercao = rev if tipo == "ins" else None
                p.marca_exclusao = rev if tipo == "del" else None
            corrida[-1].marca_insercao = corrida[-1].marca_exclusao = None
            for p in corrida:
                self._puras.pop(id(p), None)
            return 0
        if isinstance(anterior, Paragrafo) and self._tipo_puro(anterior) not in (None, tipo):
            # O de cima e' do outro tipo (excluido, e este inserido): um paragrafo so', com o
            # texto excluido e o inserido, guarda a marca de verdade do fim.
            ultimo = corrida[-1]
            d, ins = (ultimo, anterior) if tipo == "del" else (anterior, ultimo)
            fundido = replace(ins, runs=list(d.runs) + list(ins.runs), marca_insercao=None,
                              marca_exclusao=None)
            blocos[next(k for k in range(i, j) if blocos[k] is ultimo)] = fundido
            del blocos[i - 1]
            for p in (d, ins):
                self._puras.pop(id(p), None)
            return 1
        return 0


def _contar(doc: Documento) -> int:
    return sum(1 for _ in paragrafos_de(doc.paragrafos))


def comparar(original: Documento, revisado: Documento, opcoes: Opcoes | None = None,
             progresso=None) -> tuple[Documento, Relatorio]:
    """O documento da comparacao e o relatorio. `original` e `revisado` nao mudam.

    Levanta `ErroComparar` (documento grande demais, prazo) ou `ComparacaoCancelada`.
    `progresso(fracao 0-1, texto)` pode devolver False para cancelar.
    """
    opcoes = opcoes or Opcoes()
    for nome, doc in (("original", original), ("revisado", revisado)):
        n = _contar(doc)
        if n > LIMITE_PARAGRAFOS:
            raise ErroComparar(
                f"O documento {nome} tem {n} parágrafos, e a comparação aceita até "
                f"{LIMITE_PARAGRAFOS}. Compare partes menores dos documentos.")
    a = normalizar(como_aceito(original))
    b = normalizar(como_aceito(revisado))
    comp = _Comparador(a, b, opcoes, progresso)
    corpo = comp.blocos(a.paragrafos, b.paragrafos)
    b.paragrafos = corpo
    resultado = normalizar(b)
    if comp._longos:
        comp.rel.avisos.append(
            f"{comp._longos} parágrafo(s) longo(s) demais foram comparados por inteiro, sem "
            "separar as palavras.")
    if Counter(comp._equacoes["a"]) != Counter(comp._equacoes["b"]):
        comp.rel.avisos.append(
            "As equações não aparecem como alteração controlada: o resultado traz as do "
            "documento revisado.")
    if progresso is not None:
        progresso(1.0, "Comparação pronta.")
    return resultado, comp.rel
