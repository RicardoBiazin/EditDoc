"""AutoCorrecao ao digitar (0.1.48): o gancho do `PainelDocumento`.

O painel chama `depois_de_digitar(texto)` logo depois de inserir o caractere digitado, e
`antes_do_enter()` antes de partir o paragrafo. As regras sao de `modelo/autocorrecao.py` (sem Qt);
aqui so' se decide SE pode agir e se aplica a troca.

- A troca e' UM passo de desfazer proprio, depois do passo da digitacao: o Ctrl+Z devolve o texto
  como foi digitado (e o espaco), como no Word.
- Nunca age com selecao, em documento protegido, com o controle de alteracoes ligado (a troca
  teria de ser uma revisao; fica de fora), dentro de campo, dentro de hiperlink, nem em palavra
  com objeto no meio.
- Custo por tecla: uma consulta a um conjunto de teclas de gatilho. So' o gatilho (espaco,
  pontuacao, Enter) le o texto do paragrafo, e so' os ultimos `JANELA` caracteres.

`EDITDOC_AUTOCORRECAO=0` desliga tudo, como `EDITDOC_CORRETOR=nenhum` faz com o corretor: a suite
de testes o usa (tests/ajudantes.py) para o texto de teste em minusculas nao virar maiuscula; as
suites da propria AutoCorrecao pedem `auto`.
"""

from __future__ import annotations

import os

from PySide6.QtGui import QTextCursor

from editdoc.edicao import revisoes as ed_revisoes
from editdoc.modelo import autocorrecao as regras
from editdoc.modelo.documento import MarcaCampo
from editdoc.ponte_qt import links as pq_links
from editdoc.ponte_qt import marcas as pq_marcas

Selecionar = QTextCursor.MoveMode.KeepAnchor


def desligada_pelo_ambiente() -> bool:
    return os.environ.get("EDITDOC_AUTOCORRECAO", "").strip() == "0"


def dentro_de_campo(doc, pos: int) -> bool:
    """`pos` esta' entre o inicio e o fim de um campo do mesmo paragrafo (o resultado do campo e'
    do campo: nao se corrige). Campo que atravessa paragrafos (sumario) nao e' visto daqui."""
    bloco = doc.findBlock(pos)
    profundidade = 0
    it = bloco.begin()
    while not it.atEnd():
        frag = it.fragment()
        if frag.isValid() and frag.position() < pos:
            cf = frag.charFormat()
            if pq_marcas.eh_marca(cf):
                marca = pq_marcas.marca_de(cf)
                if isinstance(marca, MarcaCampo):
                    antes = frag.text()[:pos - frag.position()].count(regras.OBJETO)
                    profundidade += antes if marca.tipo == "inicio" else -antes
        it += 1
    return profundidade > 0


def _em_link(doc, inicio: int, fim: int) -> bool:
    return any(pq_links.link_em(doc, p) is not None for p in range(max(0, inicio), fim))


class AutoCorrecao:
    """Uma por `PainelDocumento` (`painel.autocorrecao`)."""

    def __init__(self, painel) -> None:
        self._painel = painel
        self.opcoes = regras.Opcoes(ligada=False)

    def aplicar_preferencias(self, cfg: dict) -> None:
        opcoes = regras.Opcoes.de_config(cfg)
        if desligada_pelo_ambiente():
            opcoes.ligada = False
        self.opcoes = opcoes

    @property
    def ligada(self) -> bool:
        return self.opcoes.faz_algo()

    # -- ganchos do painel -----------------------------------------------------------------
    def depois_de_digitar(self, texto: str) -> bool:
        """Chamado depois de inserir `texto`. True se corrigiu."""
        if len(texto) != 1 or texto not in regras.GATILHOS or not self.opcoes.ligada:
            return False
        return self._corrigir(texto)

    def antes_do_enter(self) -> bool:
        """Chamado antes de o Enter partir o paragrafo. True se corrigiu."""
        if not self.opcoes.ligada:
            return False
        return self._corrigir("")

    # -- o trabalho ------------------------------------------------------------------------
    def _corrigir(self, gatilho: str) -> bool:
        p = self._painel
        if p.somente_leitura or not self.opcoes.faz_algo():
            return False
        cursor = p._cursor
        if cursor.hasSelection() or ed_revisoes.controle_ligado(p):
            return False
        bloco = cursor.block()
        posicao = cursor.position()
        no_bloco = posicao - bloco.position()
        fim_do_antes = no_bloco - len(gatilho)
        if fim_do_antes < 0:
            return False
        comeco = max(0, fim_do_antes - regras.JANELA)
        texto = bloco.text()
        antes = texto[comeco:fim_do_antes]
        if gatilho and texto[fim_do_antes:no_bloco] != gatilho:
            return False  # o que esta' antes do cursor nao e' o gatilho digitado
        achada = regras.corrigir(antes, gatilho, self.opcoes, inicio_de_paragrafo=(comeco == 0))
        if achada is None:
            return False
        doc = p.document()
        origem = bloco.position() + comeco
        ini, fim = origem + achada.inicio, origem + achada.fim
        if fim > posicao or ini < bloco.position() or dentro_de_campo(doc, ini) \
                or _em_link(doc, ini - 1, fim):
            return False
        if doc.characterAt(ini) == regras.OBJETO and achada.motivo != "aspas":
            return False
        self._trocar(cursor, ini, fim, achada.novo, posicao)
        return True

    def _trocar(self, cursor: QTextCursor, ini: int, fim: int, novo: str, posicao: int) -> None:
        """Troca `[ini, fim)` por `novo` num passo de desfazer so' e devolve o cursor ao lugar certo
        (o mesmo caractere de antes, deslocado pelo que a troca encurtou ou alongou)."""
        p = self._painel
        cursor.beginEditBlock()
        cursor.setPosition(ini)
        cursor.setPosition(fim, Selecionar)
        formato = cursor.charFormat()  # o do ultimo caractere trocado: e' o que se estava digitando
        cursor.removeSelectedText()
        cursor.insertText(novo, formato)
        cursor.endEditBlock()
        cursor.setPosition(posicao + len(novo) - (fim - ini))
        p._depois_de_mover()
