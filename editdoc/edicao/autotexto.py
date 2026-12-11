"""Partes Rapidas (0.1.48): guardar a selecao, inserir e expandir pelo nome (F3).

`capturar` le a selecao e monta uma `modelo.autotexto.Parte` com o que a Parte guarda: runs com
negrito, italico, sublinhado, tachado, tamanho, fonte e cor, o estilo do paragrafo (pelo nome) e o
alinhamento. Imagem, tabela, campo, nota e objeto ficam de fora (so' texto). A formatacao e' a
DIRETA (a que o texto tem alem do estilo: a mesma leitura que grava o .docx), entao uma Parte tirada
de um titulo nao leva a fonte do titulo, so' o estilo dele.

`inserir` escreve a Parte no cursor num bloco de edicao so': um passo de desfazer (a selecao, se
houver, e' trocada). O primeiro paragrafo da Parte entra no paragrafo do cursor, como o colar; os
outros viram paragrafos novos. O estilo e o alinhamento valem para os paragrafos novos e para o
primeiro, se o cursor esta' num paragrafo vazio.
"""

from __future__ import annotations

from PySide6.QtGui import QBrush, QColor, QFont, QTextBlockFormat, QTextCharFormat, QTextCursor, \
    QTextFormat

from editdoc.armazenamento import partes_rapidas as galeria
from editdoc.edicao import estilos as ed_estilos
from editdoc.edicao import links as ed_links
from editdoc.edicao import revisoes as ed_revisoes
from editdoc.modelo import autotexto as mod
from editdoc.ponte_qt import estilos as pq_estilos
from editdoc.ponte_qt import links as pq_links
from editdoc.ponte_qt import notas as pq_notas
from editdoc.ponte_qt import paginacao as pq_paginacao
from editdoc.ponte_qt import listas as pq_listas
from editdoc.ponte_qt import secoes as pq_secoes
from editdoc.ponte_qt.de_qt import _run_direto, paragrafo_do_formato
from editdoc.ponte_qt.para_qt import LINHA_SEPARADORA, PROP_ESTRUTURAL

Selecionar = QTextCursor.MoveMode.KeepAnchor
OBJETO = "￼"
#: As letras do nome (o que vem antes do nome nao pode ser letra ou digito: "casa" nao expande em
#: "encasa").
_PROFUNDIDADE_DO_NOME = mod.NOME_MAXIMO + 1


class ParteRecusada(Exception):
    """A selecao nao vira Parte (sem texto, ou grande demais). A mensagem e' para o usuario."""


# -- guardar ---------------------------------------------------------------------------------

def _trecho_do_run(run) -> mod.Trecho | None:
    texto = run.texto.replace(OBJETO, "")
    if not texto or run.exclusao is not None:
        return None
    return mod.Trecho(texto, run.negrito, run.italico, run.sublinhado, run.tachado,
                      run.tamanho_meio_pt, run.fonte, run.cor_hex)


def _juntar(trechos: list[mod.Trecho]) -> tuple[mod.Trecho, ...]:
    """Trechos vizinhos com a mesma formatacao viram um so' (o Qt parte o fragmento em
    qualquer mudanca de formato, mesmo a que nao se ve)."""
    saida: list[mod.Trecho] = []
    for t in trechos:
        if saida and com_texto(saida[-1], "") == com_texto(t, ""):
            saida[-1] = com_texto(t, saida[-1].texto + t.texto)
        else:
            saida.append(t)
    return tuple(saida)


def com_texto(t: mod.Trecho, texto: str) -> mod.Trecho:
    """O mesmo trecho com outro texto (a formatacao vem junto)."""
    return mod.Trecho(texto, t.negrito, t.italico, t.sublinhado, t.tachado, t.tamanho_meio_pt,
                      t.fonte, t.cor_hex)


def capturar(painel, nome: str) -> mod.Parte:
    """A Parte da selecao do painel. `ParteRecusada` se nao der."""
    limpo = mod.nome_valido(nome)
    if limpo is None:
        raise ParteRecusada(f"O nome da Parte Rápida precisa ter de 1 a {mod.NOME_MAXIMO} "
                            "caracteres, sem caracteres de controle.")
    cursor = painel.textCursor()
    if not cursor.hasSelection():
        raise ParteRecusada("Selecione o texto que será a Parte Rápida.")
    doc = painel.document()
    res = pq_estilos.Resolvedor(pq_estilos.catalogo(doc))
    inicio, fim = cursor.selectionStart(), cursor.selectionEnd()
    paragrafos: list[mod.ParagrafoDaParte] = []
    bloco = doc.findBlock(inicio)
    caracteres = 0
    while bloco.isValid() and (bloco.position() < fim or not paragrafos):
        bf = bloco.blockFormat()
        if bf.property(PROP_ESTRUTURAL) and not bloco.text():
            bloco = bloco.next()
            continue
        modelo = paragrafo_do_formato(bf, res)
        trechos: list[mod.Trecho] = []
        it = bloco.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                a = max(frag.position(), inicio)
                b = min(frag.position() + frag.length(), fim)
                cf = frag.charFormat()
                if b > a and cf.objectType() == 0:
                    texto = frag.text()[a - frag.position():b - frag.position()]
                    trecho = _trecho_do_run(_run_direto(texto, cf, modelo.estilo, res))
                    if trecho is not None:
                        trechos.append(trecho)
            it += 1
        estilo = res.estilos.obter(modelo.estilo)
        paragrafos.append(mod.ParagrafoDaParte(
            _juntar(trechos), estilo.nome if estilo is not None else None,
            modelo.alinhamento if modelo.alinhamento in mod.ALINHAMENTOS else None))
        caracteres += sum(len(t.texto) for t in paragrafos[-1].trechos)
        if len(paragrafos) > mod.LIMITE_PARAGRAFOS or caracteres > mod.LIMITE_CARACTERES:
            raise ParteRecusada("A seleção é grande demais para uma Parte Rápida "
                                f"(no máximo {mod.LIMITE_PARAGRAFOS} parágrafos e "
                                f"{mod.LIMITE_CARACTERES} caracteres).")
        bloco = bloco.next()
    if caracteres == 0:
        raise ParteRecusada("A seleção não tem texto: imagens, tabelas e campos não entram numa "
                            "Parte Rápida.")
    parte = mod.Parte(limpo, tuple(paragrafos))
    if mod.parte_de_dict(mod.dict_da_parte(parte)) is None:
        raise ParteRecusada("A seleção tem caracteres que uma Parte Rápida não guarda.")
    return parte


def guardar(parte: mod.Parte) -> list[mod.Parte]:
    """Poe a Parte na galeria (troca a de mesmo nome) e grava. Devolve a galeria nova.
    `ParteRecusada` se a galeria esta' cheia; `OSError` se o arquivo nao grava."""
    nova = mod.com_parte(galeria.carregar(), parte)
    if nova is None:
        raise ParteRecusada(f"A galeria já tem {mod.LIMITE_PARTES} Partes Rápidas: exclua alguma.")
    galeria.gravar(nova)
    return nova


def excluir(nome: str) -> bool:
    atuais = galeria.carregar()
    if mod.achar(atuais, nome) is None:
        return False
    galeria.gravar(mod.sem_parte(atuais, nome))
    return True


# -- inserir ---------------------------------------------------------------------------------

def _formato_de_trecho(base: QTextCharFormat, t: mod.Trecho) -> QTextCharFormat:
    fmt = QTextCharFormat(base)
    if t.negrito is not None:
        fmt.setFontWeight(QFont.Weight.Bold if t.negrito else QFont.Weight.Normal)
    if t.italico is not None:
        fmt.setFontItalic(t.italico)
    if t.sublinhado is not None:
        fmt.setUnderlineStyle(QTextCharFormat.UnderlineStyle.SingleUnderline if t.sublinhado
                              else QTextCharFormat.UnderlineStyle.NoUnderline)
    if t.tachado is not None:
        fmt.setFontStrikeOut(t.tachado)
    if t.tamanho_meio_pt is not None:
        fmt.setFontPointSize(t.tamanho_meio_pt / 2)
    if t.fonte is not None:
        fmt.setFontFamilies([t.fonte])
    if t.cor_hex is not None:
        fmt.setForeground(QBrush(QColor("#" + t.cor_hex)))
    return fmt


def _formato_base(painel, cursor: QTextCursor) -> QTextCharFormat:
    """O formato do texto que se digitaria agora: o do caractere antes do cursor, sem o link e,
    depois de um objeto, o do paragrafo."""
    formato = cursor.charFormat()
    base = ed_links.formato_para_digitar(painel.document(), cursor.position(), formato)
    if formato.objectType() != 0:
        base = QTextCharFormat(cursor.blockCharFormat())
    rev = ed_revisoes.formato_para_digitar(painel, base)
    return rev if rev is not None else base


def _novo_bloco(cursor: QTextCursor) -> None:
    """Parte o paragrafo no cursor como o Enter: a quebra de pagina e as marcas derivadas nao
    passam para o paragrafo novo."""
    bf = QTextBlockFormat(cursor.blockFormat())
    bf.clearProperty(pq_notas.PROP_QUEBRA_NOTA)
    bf.clearProperty(pq_secoes.PROP_QUEBRA_SECAO)
    bf.clearProperty(pq_paginacao.PROP_QUEBRA_REGRA)
    bf.clearProperty(pq_listas.PROP_SAIU_DA_LISTA)
    bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_Auto)
    cursor.insertBlock(bf)


def _alinhar(cursor: QTextCursor, alinhamento: str) -> None:
    from PySide6.QtCore import Qt
    bf = QTextBlockFormat(cursor.blockFormat())
    bf.setAlignment({"esquerda": Qt.AlignmentFlag.AlignLeft, "centro": Qt.AlignmentFlag.AlignHCenter,
                     "direita": Qt.AlignmentFlag.AlignRight,
                     "justificado": Qt.AlignmentFlag.AlignJustify}[alinhamento])
    cursor.setBlockFormat(bf)


def inserir(painel, parte: mod.Parte, substituir: tuple[int, int] | None = None) -> bool:
    """Escreve a Parte no cursor (ou no lugar de `substituir`, um trecho do texto). Um passo de
    desfazer. False, com o motivo na barra de status, em documento protegido."""
    if painel.somente_leitura:
        painel.mensagem.emit(painel.motivo_somente_leitura)
        return False
    cursor = painel._cursor
    cursor.beginEditBlock()
    try:
        if substituir is not None:
            cursor.setPosition(substituir[0])
            cursor.setPosition(substituir[1], Selecionar)
        if cursor.hasSelection():
            painel._remover_selecao()
        painel._limpar_estrutural()
        vazio = cursor.block().length() <= 1
        base = _formato_base(painel, cursor)
        # (inicio, fim, parte) de cada paragrafo, para o estilo no fim (o estilo mexe no bloco).
        marcas: list[tuple[int, int, mod.ParagrafoDaParte, bool]] = []
        for i, paragrafo in enumerate(parte.paragrafos):
            if i:
                _novo_bloco(cursor)
            inicio = cursor.position()
            for trecho in paragrafo.trechos:
                cursor.insertText(trecho.texto.replace("\n", LINHA_SEPARADORA),
                                  _formato_de_trecho(base, trecho))
            novo = i > 0 or vazio
            if novo and paragrafo.alinhamento:
                _alinhar(cursor, paragrafo.alinhamento)
            marcas.append((inicio, cursor.position(), paragrafo, novo))
        fim = cursor.position()
        for inicio, termino, paragrafo, novo in marcas:
            if novo and paragrafo.estilo:
                cursor.setPosition(inicio)
                cursor.setPosition(termino, Selecionar)
                ed_estilos.aplicar_estilo_paragrafo(painel, paragrafo.estilo)
        cursor.setPosition(fim)
    finally:
        cursor.endEditBlock()
    painel._depois_de_mover()
    return True


# -- expandir (F3) ---------------------------------------------------------------------------

def nome_antes_do_cursor(texto: str, partes: list[mod.Parte]) -> tuple[mod.Parte, int] | None:
    """(parte, tamanho do nome) para a Parte cujo nome termina `texto` (o texto do paragrafo antes
    do cursor). O nome mais longo ganha; sem diferenca de caixa; o nome comeca no inicio do
    paragrafo ou depois de algo que nao e' letra nem digito."""
    baixo = texto.casefold()
    for parte in sorted(partes, key=lambda p: -len(p.nome)):
        nome = parte.nome.casefold()
        if not baixo.endswith(nome) or len(texto) < len(parte.nome):
            continue
        ini = len(texto) - len(parte.nome)
        if ini > 0 and texto[ini - 1].isalnum() and parte.nome[:1].isalnum():
            continue
        return parte, len(parte.nome)
    return None


def expandir(painel) -> bool:
    """F3: troca o nome da Parte Rapida antes do cursor pelo conteudo dela. False, com recado na
    barra de status, se nao ha' nome ali."""
    if painel.somente_leitura:
        painel.mensagem.emit(painel.motivo_somente_leitura)
        return False
    cursor = painel._cursor
    if cursor.hasSelection():
        painel.mensagem.emit("Tire a seleção e coloque o cursor depois do nome da Parte Rápida.")
        return False
    bloco = cursor.block()
    no_bloco = cursor.position() - bloco.position()
    texto = bloco.text()[max(0, no_bloco - _PROFUNDIDADE_DO_NOME):no_bloco]
    achada = nome_antes_do_cursor(texto, galeria.carregar())
    if achada is None:
        painel.mensagem.emit("Nenhuma Parte Rápida tem o nome que está antes do cursor.")
        return False
    parte, tamanho = achada
    fim = cursor.position()
    return inserir(painel, parte, substituir=(fim - tamanho, fim))
