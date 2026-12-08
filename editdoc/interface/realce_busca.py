"""Realce das ocorrencias da busca na tela (0.1.42): "Destacar todas" e o contador "n de N".

O realce e' so' pintura por cima do texto (como o sublinhado do corretor, `interface/ortografia.py`):
nao entra no documento, no arquivo, no PDF nem na impressao (a funcao unica da folha so' chama
`desenhar` com `tela=True`). Cada documento onde se achou algo guarda `doc._realce_busca`
(`DadosDoRealce`); `desenhar` le' de la'.

A varredura e' em fatias: um `QTimer` roda uma janela de blocos por vez ate' `FATIA_MS` e devolve o
controle ao laco de eventos; digitar no documento (ou no campo de busca) recomeca a varredura, que
nunca trava a janela. Passou de `ACHADOS_MAXIMOS` ocorrencias: a contagem para e o realce fica com
as primeiras ("mais de N").
"""

from __future__ import annotations

import bisect
import time
import weakref
from dataclasses import dataclass, field

from PySide6.QtCore import QObject, QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor

from editdoc import log_interno
from editdoc.edicao import busca
from editdoc.edicao.busca import Opcoes
from editdoc.modelo import busca_texto as bt

log = log_interno.obter(__name__)

#: Ocorrencias contadas e realcadas, no maximo.
ACHADOS_MAXIMOS = 50_000
#: Tempo de uma fatia da varredura (ms) e pausa depois da ultima tecla antes de recomecar.
FATIA_MS = 10
ATRASO_MS = 250
#: Realce amarelo, translucido: o texto continua legivel por baixo.
COR_REALCE = QColor(255, 214, 0, 105)
#: Margem (twips) em volta do recorte ao escolher quais ocorrencias pintar.
_FOLGA = 600


@dataclass(eq=False)
class DadosDoRealce:
    """As ocorrencias de um documento, em ordem: `inis[i]`, `fins[i]` (posicoes do documento)."""
    inis: list[int] = field(default_factory=list)
    fins: list[int] = field(default_factory=list)
    #: Pintar na tela ("Destacar todas" ligado); desligado, so' conta.
    visivel: bool = True


class RealceDeBusca(QObject):
    """O realce de UM painel: varre o corpo e (opcao) as partes, conta e deixa pintar."""

    #: A contagem (ou o erro) mudou: a barra de busca atualiza o rotulo.
    alterado = Signal()

    def __init__(self, painel) -> None:
        super().__init__(painel)
        self.painel = painel
        self.ligado = False
        self.texto = ""
        self.opcoes = Opcoes()
        #: Pintar as ocorrencias ("Destacar todas"); desligado, so' conta (o contador).
        self.pintar = True
        #: Mensagem do padrao que nao serve (vazia se serve).
        self.erro = ""
        self.total = 0
        #: A varredura chegou ao fim (False enquanto roda).
        self.completo = True
        #: Passou de `ACHADOS_MAXIMOS`.
        self.excedeu = False
        #: (documento, dados) na ordem das partes.
        self._ordem: list[tuple[object, DadosDoRealce]] = []
        self._trabalho = None
        self._padrao: bt.Padrao | None = None
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self._passo)
        #: Espera depois de uma edicao do texto, para recomecar uma vez so'.
        self._espera = QTimer(self)
        self._espera.setSingleShot(True)
        self._espera.timeout.connect(lambda: self.recomecar(0))
        painel.cursorPositionChanged.connect(self._caret_mudou)

    # -- controle ---------------------------------------------------------------------------
    def definir(self, texto: str, opcoes: Opcoes, ligado: bool = True,
                pintar: bool = True) -> None:
        """Passa a procurar `texto` para contar e realcar (vazio ou `ligado` False: tira tudo) e
        recomeca. `pintar` False so' conta."""
        self.texto, self.opcoes, self.ligado = texto, opcoes, bool(ligado)
        self.pintar = bool(pintar)
        self.recomecar(0)

    def desligar(self) -> None:
        self.definir("", self.opcoes, False)

    def recomecar(self, atraso: int = 0) -> None:
        self._limpar()
        self._trabalho = None
        self._timer.stop()
        self._espera.stop()
        self.erro = ""
        self.total, self.excedeu = 0, False
        if not self.ligado or not self.texto:
            self.completo = True
            self._padrao = None
            self._atualizar_tela()
            self.alterado.emit()
            return
        try:
            self._padrao = bt.compilar(self.texto, self.opcoes.regex, self.opcoes.maiusculas,
                                       self.opcoes.palavra_inteira)
        except bt.ErroDeBusca as erro:
            self.erro = str(erro)
            self._padrao = None
            self.completo = True
            self._atualizar_tela()
            self.alterado.emit()
            return
        self.completo = False
        self._trabalho = self._varrer()
        self.alterado.emit()
        self._timer.start(atraso)

    def _texto_mudou(self) -> None:
        """Editou o texto de alguma parte: tira o realce (ficou errado) e recomeca depois de uma
        pausa. Uma substituicao com milhares de trocas passa aqui milhares de vezes, e so' a
        primeira limpa."""
        if not self._espera.isActive():
            self._limpar()
            self._trabalho = None
            self._timer.stop()
            self.completo = False
            self._atualizar_tela()
            self.alterado.emit()
        self._espera.start(ATRASO_MS)

    def _limpar(self) -> None:
        for doc, _dados in self._ordem:
            try:
                doc._realce_busca = None
            except (RuntimeError, AttributeError):
                pass
        self._ordem = []

    def _atualizar_tela(self) -> None:
        v = self.painel
        v._limpar_cache()
        v.viewport().update()

    # -- varredura em fatias -----------------------------------------------------------------
    def _ligar(self, doc) -> None:
        """O texto do documento mudou: a varredura recomeca (uma vez por documento)."""
        if getattr(doc, "_realce_ligado", None) is self:
            return
        doc._realce_ligado = self
        ref = weakref.ref(doc)
        eu = weakref.ref(self)

        def mudou(*_args) -> None:
            r, d = eu(), ref()
            if r is not None and d is not None and r.ligado and r.texto:
                r._texto_mudou()
        doc.contentsChange.connect(mudou)

    def _varrer(self):
        """Gerador: uma janela de blocos por vez; cada `yield` devolve o controle."""
        total = 0
        for parte in busca.partes_da_busca(self.painel, self.opcoes):
            doc = parte.doc
            self._ligar(doc)
            blocos = busca.blocos_de(doc)
            filtro = busca.filtro_de(doc)
            dados = DadosDoRealce(visivel=self.pintar)
            a = 0
            while a < len(blocos):
                b = min(bt.comeco_da_proxima_janela(blocos, a), len(blocos))
                for c in bt.todos(self._padrao, blocos, a, b, filtro):
                    dados.inis.append(c.ini)
                    dados.fins.append(c.fim)
                    total += 1
                    if total >= ACHADOS_MAXIMOS:
                        self.excedeu = True
                        break
                if self.excedeu:
                    break
                a = b
                yield
            if dados.inis:
                doc._realce_busca = dados
                self._ordem.append((doc, dados))
            if self.excedeu:
                break
            yield
        self.total = total

    def _passo(self) -> None:
        trabalho = self._trabalho
        if trabalho is None:
            return
        limite = time.monotonic() + FATIA_MS / 1000.0
        try:
            while time.monotonic() < limite:
                next(trabalho)
        except StopIteration:
            self._trabalho = None
            self.completo = True
            self.total = sum(len(d.inis) for _doc, d in self._ordem)
            self._atualizar_tela()
            self.alterado.emit()
            return
        except Exception:  # noqa: BLE001 - o realce nunca derruba a janela
            log.exception("realce da busca")
            self._trabalho = None
            self.completo = True
            self.erro = "Não foi possível destacar as ocorrências."
            self._limpar()
            self._atualizar_tela()
            self.alterado.emit()
            return
        self._timer.start(0)

    # -- contador ---------------------------------------------------------------------------
    def indice_atual(self) -> int:
        """Quantas ocorrencias vem ate' a selecao (1 = a primeira); 0 se a selecao nao e' uma."""
        doc = self.painel.document()
        cursor = self.painel.textCursor()
        if not cursor.hasSelection():
            return 0
        antes = 0
        for d, dados in self._ordem:
            if d is doc:
                i = bisect.bisect_left(dados.inis, cursor.selectionStart())
                if i < len(dados.inis) and dados.inis[i] == cursor.selectionStart() \
                        and dados.fins[i] == cursor.selectionEnd():
                    return antes + i + 1
                return 0
            antes += len(dados.inis)
        return 0

    def rotulo(self) -> str:
        """O texto do contador: "3 de 12", "12 ocorrências", "Contando...", o erro."""
        if self.erro:
            return self.erro
        if not self.ligado or not self.texto:
            return ""
        if not self.completo:
            return "Contando…"
        total = self.total
        mais = "mais de " if self.excedeu else ""
        if total == 0:
            return "Não encontrado"
        atual = self.indice_atual()
        total_txt = f"{total:,}".replace(",", ".")
        if atual:
            return f"{atual} de {mais}{total_txt}"
        return f"{mais}{total_txt} ocorrência" + ("" if total == 1 and not mais else "s")

    def _caret_mudou(self) -> None:
        if self.ligado and self.texto:
            self.alterado.emit()


# -- pintura ---------------------------------------------------------------------------------

def _x(linha, pos: int) -> float:
    r = linha.cursorToX(pos)
    return float(r[0] if isinstance(r, tuple) else r)


def desenhar(painter, doc, recorte) -> None:
    """O realce das ocorrencias dos blocos que cruzam o recorte. Coordenadas do documento, painter
    ja' transformado; so' a tela chama (a impressao e o PDF nao)."""
    dados = getattr(doc, "_realce_busca", None)
    if dados is None or not dados.inis or not dados.visivel:
        return
    dl = doc.documentLayout()
    try:
        if recorte is None:
            primeiro, ultimo = 0, len(dados.inis)
        else:
            a = dl.hitTest(QPointF(0, recorte.top() - _FOLGA), Qt.HitTestAccuracy.FuzzyHit)
            b = dl.hitTest(QPointF(1.0e6, recorte.bottom() + _FOLGA),
                           Qt.HitTestAccuracy.FuzzyHit)
            primeiro = bisect.bisect_left(dados.fins, min(a, b))
            ultimo = bisect.bisect_right(dados.inis, max(a, b))
        if primeiro >= ultimo:
            return
        painter.save()
        try:
            for i in range(primeiro, min(ultimo, primeiro + 4000)):
                _pintar(painter, doc, dl, dados.inis[i], dados.fins[i], recorte)
        finally:
            painter.restore()
    except RuntimeError as erro:  # pintura nunca derruba a janela
        log.warning("realce da busca nao pintado: %s", erro)


def _pintar(painter, doc, dl, ini: int, fim: int, recorte) -> None:
    bloco = doc.findBlock(ini)
    while bloco.isValid() and bloco.position() < fim:
        lay = bloco.layout()
        if lay is not None and lay.lineCount() > 0:
            r = dl.blockBoundingRect(bloco)
            base = bloco.position()
            a, b = max(ini, base) - base, min(fim, base + bloco.length() - 1) - base
            for k in range(lay.lineCount()):
                linha = lay.lineAt(k)
                la, lb = linha.textStart(), linha.textStart() + linha.textLength()
                if b <= la or a >= lb:
                    continue
                topo = r.top() + linha.y()
                if recorte is not None and (topo > recorte.bottom()
                                            or topo + linha.height() < recorte.top()):
                    continue
                x0, x1 = _x(linha, max(a, la)), _x(linha, min(b, lb))
                if x1 < x0:
                    x0, x1 = x1, x0
                if x1 > x0:
                    painter.fillRect(QRectF(r.left() + x0, topo, x1 - x0, linha.height()),
                                     COR_REALCE)
        bloco = bloco.next()
