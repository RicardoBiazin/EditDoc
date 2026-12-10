"""Verificar acessibilidade do documento (0.1.45), como o Word: varre o documento e lista o que
atrapalha a leitura por leitor de tela. So' le: nada aqui muda o documento.

`Verificacao` anda em fatias: `passo(orcamento_s)` trabalha ate' o orcamento de tempo acabar e
devolve True quando terminou, para a janela intercalar os passos com o laco de eventos (a tela
nao trava num documento grande). `verificar(...)` roda tudo de uma vez (testes e scripts).

O que se verifica (regras e textos em `modelo/acessibilidade_doc.py`):
- imagem e objeto preservado (forma, caixa, grafico...) sem texto alternativo; tabela sem texto
  alternativo, sem linha de cabecalho e com celulas mescladas ou divididas;
- 3 ou mais paragrafos vazios seguidos; titulo que pula nivel; documento sem titulo e sem idioma;
- texto com cor de baixo contraste contra o fundo (do trecho, do paragrafo ou da celula), so'
  quando as duas cores estao declaradas; hiperlink "clique aqui" ou com a URL crua; fonte menor
  que 9 pt; texto no cabecalho ou no rodape.

Limites: no maximo `MAXIMO_POR_CODIGO` achados de cada tipo e `MAXIMO_TOTAL` no todo (`truncada`
avisa); um achado por paragrafo para fonte e contraste. A varredura cobre o corpo; objetos dentro
de cabecalho, rodape, nota e caixa de texto nao entram.
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field

from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor, QTextFormat, QTextTable

from editdoc import log_interno
from editdoc.edicao import texto_alternativo as ed_alt
from editdoc.formato_docx.idioma_texto import idiomas_de_estilos
from editdoc.modelo import acessibilidade_doc as mod
from editdoc.modelo.acessibilidade_doc import Problema
from editdoc.modelo.documento import CARACTERE_OBJETO
from editdoc.ponte_qt import estilos as pq_estilos
from editdoc.ponte_qt import links as pq_links
from editdoc.ponte_qt import opacos as pq_opacos
from editdoc.ponte_qt.para_qt import PROP_ESTRUTURAL

log = log_interno.obter(__name__)

#: Quantos paragrafos ou celulas entre duas conferencias do relogio.
_LOTE = 64
_LOTE_CELULAS = 2000
#: Teto de celulas olhadas por tabela, atras de celula mesclada.
CELULAS_MAXIMAS = 40000
#: Maior trecho de texto que um achado cita.
_TRECHO = 48
_ESPACOS = " \t  ​﻿"
P = QTextFormat.Property


@dataclass
class Resultado:
    problemas: list[Problema] = field(default_factory=list)
    #: A lista foi cortada nos tetos (por tipo ou no total).
    truncada: bool = False
    #: Quantos achados de cada codigo ficaram de fora.
    omitidos: dict[str, int] = field(default_factory=dict)
    blocos: int = 0

    def contagem(self) -> dict[str, int]:
        saida = {g: 0 for g in mod.GRAVIDADES}
        for p in self.problemas:
            saida[p.gravidade] += 1
        return saida


def _trecho(texto: str) -> str:
    texto = " ".join(texto.replace(CARACTERE_OBJETO, " ").split())
    return texto if len(texto) <= _TRECHO else texto[:_TRECHO - 1].rstrip() + "…"


def _cor_rgb(brush):
    """(r, g, b) do pincel, ou None se ele nao pinta (sem pincel ou transparente)."""
    if brush is None or brush.style() == Qt.BrushStyle.NoBrush:
        return None
    cor = brush.color()
    if not cor.isValid() or cor.alpha() == 0:
        return None
    return cor.red(), cor.green(), cor.blue()


class Verificacao:
    """A varredura de um documento do corpo, em fatias."""

    def __init__(self, painel, titulo: str = "", idioma_definido: bool | None = None) -> None:
        self._painel = painel
        self._doc = painel.documento_corpo()
        self._titulo = titulo
        self._idioma_definido = idioma_definido
        self.resultado = Resultado()
        self.resultado.blocos = self._doc.blockCount()
        self._contagem: dict[str, int] = {}
        self._feito = False
        self._andamento = 0.0
        self._passos = self._rodar()
        self._objetos: dict = {}

    # -- controle ------------------------------------------------------------------------
    @property
    def feito(self) -> bool:
        return self._feito

    @property
    def progresso(self) -> float:
        """De 0 a 1."""
        return 1.0 if self._feito else min(self._andamento, 0.99)

    def passo(self, orcamento_s: float = 0.012) -> bool:
        """Trabalha ate' o orcamento acabar. True quando a varredura terminou."""
        if self._feito:
            return True
        fim = time.perf_counter() + orcamento_s
        try:
            while time.perf_counter() < fim:
                next(self._passos)
        except StopIteration:
            self._feito = True
        except RuntimeError:  # o documento foi destruido no meio (janela fechada)
            self._feito = True
        return self._feito

    def rodar(self, prazo_s: float | None = None) -> Resultado:
        """Termina a varredura de uma vez (ate' `prazo_s`, se dado). Para testes e scripts."""
        limite = None if prazo_s is None else time.perf_counter() + prazo_s
        while not self.passo(0.05):
            if limite is not None and time.perf_counter() > limite:
                break
        return self.resultado

    # -- registro --------------------------------------------------------------------------
    def _achado(self, codigo: str, pos: int | None = None, alvo: str = "",
                detalhe: str = "") -> None:
        r = self.resultado
        n = self._contagem.get(codigo, 0)
        if n >= mod.MAXIMO_POR_CODIGO or len(r.problemas) >= mod.MAXIMO_TOTAL:
            r.truncada = True
            r.omitidos[codigo] = r.omitidos.get(codigo, 0) + 1
            return
        self._contagem[codigo] = n + 1
        r.problemas.append(Problema(codigo, pos, alvo, detalhe))

    # -- varredura -------------------------------------------------------------------------
    def _rodar(self):
        yield from self._documento()
        yield from self._corpo()
        yield from self._tabelas()
        yield from self._faixas()

    def _documento(self):
        if not (self._titulo or "").strip():
            self._achado(mod.SEM_TITULO)
        definido = self._idioma_definido
        if definido is None:
            xml = getattr(pq_estilos.catalogo(self._doc), "xml_original", None)
            idiomas = idiomas_de_estilos(xml)
            definido = bool(idiomas.padrao) or any(e.idioma for e in idiomas.estilos.values())
        if not definido:
            self._achado(mod.SEM_IDIOMA)
        yield

    def _em_tabela(self, bloco) -> QTextTable | None:
        return QTextCursor(bloco).currentTable()

    def _corpo(self):
        doc = self._doc
        bloco = doc.begin()
        total = max(1, doc.blockCount())
        vazios = 0
        primeiro_vazio = 0
        nivel_anterior: int | None = None
        n = 0
        while bloco.isValid():
            texto = bloco.text()
            visivel = texto.strip(_ESPACOS)
            estrutural = bool(bloco.blockFormat().property(PROP_ESTRUTURAL))
            if not visivel and not estrutural and self._em_tabela(bloco) is None:
                if vazios == 0:
                    primeiro_vazio = bloco.position()
                vazios += 1
            elif visivel or not estrutural:
                self._fechar_vazios(vazios, primeiro_vazio)
                vazios = 0
            nivel = pq_estilos.nivel_do_bloco(bloco)
            if nivel is not None and visivel.replace(CARACTERE_OBJETO, "").strip():
                if nivel_anterior is not None and nivel > nivel_anterior + 1:
                    self._achado(mod.TITULO_PULA_NIVEL, bloco.position(), "",
                                 f"“{_trecho(texto)}” (de Título {nivel_anterior + 1} "
                                 f"para Título {nivel + 1})")
                nivel_anterior = nivel
            if visivel:
                self._fragmentos(bloco)
            bloco = bloco.next()
            n += 1
            if n % _LOTE == 0:
                self._andamento = 0.7 * n / total
                yield
        self._fechar_vazios(vazios, primeiro_vazio)
        self._andamento = 0.7
        yield

    def _fechar_vazios(self, quantos: int, pos: int) -> None:
        if quantos >= mod.VAZIOS_SEGUIDOS:
            self._achado(mod.LINHAS_VAZIAS, pos, "", f"{quantos} parágrafos vazios seguidos")

    def _fundo_do_bloco(self, bloco, em_tabela: QTextTable | None):
        """O fundo declarado do paragrafo (sombreamento) ou, se nao ha, o da celula."""
        rgb = _cor_rgb(bloco.blockFormat().background()) \
            if bloco.blockFormat().hasProperty(P.BackgroundBrush) else None
        if rgb is not None or em_tabela is None:
            return rgb
        celula = em_tabela.cellAt(QTextCursor(bloco))
        fmt = celula.format()
        return _cor_rgb(fmt.background()) if fmt.hasProperty(P.BackgroundBrush) else None

    def _fragmentos(self, bloco) -> None:
        """Os achados dos trechos de um paragrafo: objetos, hiperlinks, fonte e contraste."""
        pequena = contraste = False
        em_tabela = False  # None = nao olhado ainda
        tabela = None
        fundo_bloco = None
        link_chave = link_texto = None
        link_pos = 0
        it = bloco.begin()
        while not it.atEnd():
            frag = it.fragment()
            it += 1
            if not frag.isValid():
                continue
            cf = frag.charFormat()
            texto = frag.text()
            if CARACTERE_OBJETO in texto and (cf.isImageFormat() or pq_opacos.eh_opaco(cf)):
                for i, c in enumerate(texto):
                    if c == CARACTERE_OBJETO:
                        self._objeto(cf, frag.position() + i)
                continue
            link = pq_links.link_de(cf)
            chave = link.href() if link is not None else None
            if chave != link_chave:
                self._fechar_link(link_chave, link_texto, link_pos)
                link_chave, link_texto, link_pos = chave, "", frag.position()
            if chave is not None:
                link_texto += texto
            util = texto.strip(_ESPACOS)
            if not util:
                continue
            if not pequena and cf.hasProperty(P.FontPointSize):
                tamanho = cf.fontPointSize()
                if 0 < tamanho < mod.FONTE_MINIMA_PT:
                    pequena = True
                    self._achado(mod.FONTE_PEQUENA, frag.position(), "",
                                 f"{tamanho:g} pt em “{_trecho(util)}”")
            if not contraste and cf.hasProperty(P.ForegroundBrush):
                letra = _cor_rgb(cf.foreground())
                if letra is None:
                    continue
                fundo = _cor_rgb(cf.background()) if cf.hasProperty(P.BackgroundBrush) else None
                if fundo is None:
                    if em_tabela is False:
                        tabela = self._em_tabela(bloco)
                        fundo_bloco = self._fundo_do_bloco(bloco, tabela)
                        em_tabela = True
                    fundo = fundo_bloco
                if fundo is not None and mod.contraste_baixo(letra, fundo):
                    contraste = True
                    razao = mod.razao_de_contraste(letra, fundo)
                    self._achado(mod.BAIXO_CONTRASTE, frag.position(), "",
                                 f"“{_trecho(util)}” ({razao:.1f} para 1)".replace(".", ","))
        self._fechar_link(link_chave, link_texto, link_pos)

    def _fechar_link(self, chave, texto, pos: int) -> None:
        if chave is not None and texto and mod.texto_de_link_ruim(texto):
            self._achado(mod.LINK_RUIM, pos, "", f"“{_trecho(texto)}”")

    def _objeto(self, cf, pos: int) -> None:
        if cf.isImageFormat():
            alvo = ed_alt.alvo_do_formato(cf, pos)
        else:
            chave = cf.property(pq_opacos.PROP_OPACO)
            if chave in self._objetos:
                modelo = self._objetos[chave]
                alvo = None if modelo is None else ed_alt.Alvo(
                    modelo.tipo, pos, modelo.rotulo, modelo.descricao, "", modelo.decorativa)
            else:
                alvo = ed_alt.alvo_do_formato(cf, pos)
                self._objetos[chave] = alvo
        if alvo is None or alvo.tem_texto:
            return
        if alvo.tipo == "imagem":
            self._achado(mod.IMAGEM_SEM_TEXTO, pos, "imagem", "")
        else:
            self._achado(mod.OBJETO_SEM_TEXTO, pos, "objeto", alvo.rotulo)

    def _tabelas(self):
        pilha = [self._doc.rootFrame()]
        vistas = 0
        while pilha:
            frame = pilha.pop()
            filhos = list(frame.childFrames())
            pilha.extend(reversed(filhos))
            if isinstance(frame, QTextTable):
                yield from self._tabela(frame)
            vistas += 1
            if vistas % _LOTE == 0:
                yield
        self._andamento = 0.9
        yield

    def _tabela(self, tabela: QTextTable):
        pos = tabela.firstPosition()
        linhas, colunas = tabela.rows(), tabela.columns()
        forma = f"{linhas} linhas por {colunas} colunas"
        if not ed_alt.alvo_da_tabela(tabela).tem_texto:
            self._achado(mod.TABELA_SEM_TEXTO, pos, "tabela", forma)
        if linhas >= 2 and tabela.format().headerRowCount() == 0:
            self._achado(mod.TABELA_SEM_CABECALHO, pos, "tabela", forma)
        olhadas = 0
        for r in range(linhas):
            for c in range(colunas):
                cel = tabela.cellAt(r, c)
                if cel.rowSpan() > 1 or cel.columnSpan() > 1:
                    self._achado(mod.TABELA_MESCLADA, pos, "tabela", forma)
                    return
                olhadas += 1
                if olhadas % _LOTE_CELULAS == 0:
                    if olhadas >= CELULAS_MAXIMAS:
                        return
                    yield
        yield

    def _faixas(self):
        layout = getattr(self._painel, "layout_pag", None)
        faixas = getattr(getattr(layout, "faixas", None), "todas", None)
        vistos: set[str] = set()
        for faixa in (faixas() if faixas is not None else []):
            onde = str(getattr(faixa, "onde", ""))
            if onde in vistos:
                continue
            texto = faixa.doc.toPlainText().replace(CARACTERE_OBJETO, "").strip(_ESPACOS + "\n ")
            if texto:
                vistos.add(onde)
                lugar = "cabeçalho" if "cabec" in onde.lower() else "rodapé"
                self._achado(mod.CABECALHO_RODAPE, 0, "", f"no {lugar}: “{_trecho(texto)}”")
        yield


def verificar(painel, titulo: str = "", idioma_definido: bool | None = None,
              prazo_s: float | None = None) -> Resultado:
    """Varre o documento do painel de uma vez e devolve o `Resultado`."""
    return Verificacao(painel, titulo, idioma_definido).rodar(prazo_s)
