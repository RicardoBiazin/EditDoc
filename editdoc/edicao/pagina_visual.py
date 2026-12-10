"""Layout de pagina visual no editor: bordas, numeros de linha, marca d'agua, data e hora, campos e
simbolos (0.1.44). Os dialogos estao em `interface/dialogo_pagina_visual.py`; aqui so' se aplica.

- Bordas e numeros de linha trocam o `w:sectPr` da secao (`formato_docx/pagina_visual.aplicar`), da
  secao do cursor ou do documento inteiro. Como o papel e as margens, nao entram no desfazer: a
  pagina inteira e' repintada e o documento fica "alterado".
- "Suprimir numeros de linha" liga o `w:suppressLineNumbers` dos paragrafos tocados pela selecao (um
  passo de desfazer).
- A marca d'agua e' um objeto do cabecalho (o desenho `PowerPlusWaterMarkObject` do Word): entra no
  primeiro paragrafo de cada variante de cabecalho de cada secao, como o Word faz, e sai de todas.
  A que o Word gravou e' lida pelo mesmo caminho (`marca_atual`).
- Data e hora e Campo: o campo entra com o ultimo resultado ja' calculado (`MarcaCampo` no fluxo,
  como a mala direta); PAGE e NUMPAGES seguem o objeto de campo que muda por pagina.
- Simbolo: o caractere entra no cursor com o formato do texto vizinho.
"""

from __future__ import annotations

import datetime as _dt
from dataclasses import replace as _replace

from PySide6.QtGui import QImage, QTextCharFormat, QTextCursor

from editdoc.edicao import cabecalhos as ed_cabecalhos
from editdoc.edicao import imagens as ed_imagens
from editdoc.edicao import sumario as ed_sumario
from editdoc.formato_docx import pagina_visual as fx
from editdoc.modelo import data_hora as mod_dh
from editdoc.modelo.documento import CARACTERE_OBJETO, Campo, MarcaCampo
from editdoc.modelo.pagina_visual import BordasPagina, MarcaDagua, NumeroLinhas
from editdoc.ponte_qt import marcas as pq_marcas
from editdoc.ponte_qt import opacos as pq_opacos
from editdoc.ponte_qt import propriedades as pq_props

LIMITE_IMAGEM_BYTES = 16 * 1024 * 1024


def _recado(painel, texto: str) -> None:
    if hasattr(painel, "mensagem"):
        painel.mensagem.emit(texto)


def _depois_de_mudar(painel) -> None:
    painel.documento_corpo().setModified(True)
    painel.viewport().update()
    if hasattr(painel, "paginaAlterada"):
        painel.paginaAlterada.emit()


# -- secoes ----------------------------------------------------------------------------------------

def secoes_alvo(painel, documento_inteiro: bool = False) -> list:
    """A `Secao` do cursor (ou, na edicao do cabecalho, a da folha editada), ou todas."""
    secoes = painel.layout_pag.secoes.secoes_atuais()
    if documento_inteiro:
        return list(secoes)
    return [secoes[min(painel.secao_atual(), len(secoes) - 1)]]


def _texto(secao) -> str | None:
    return secao.original or secao.extras


def bordas_atuais(painel) -> BordasPagina | None:
    return fx.bordas_de(_texto(secoes_alvo(painel)[0]))


def linhas_atuais(painel) -> NumeroLinhas | None:
    return fx.linhas_de(_texto(secoes_alvo(painel)[0]))


def aplicar_bordas(painel, bordas: BordasPagina | None, documento_inteiro: bool = False) -> bool:
    """As bordas de pagina da secao (ou de todas). True se algo mudou."""
    mudou = False
    for secao in secoes_alvo(painel, documento_inteiro):
        mudou = fx.aplicar(secao, bordas=bordas) or mudou
    if mudou:
        _depois_de_mudar(painel)
    return mudou


def aplicar_linhas(painel, linhas: NumeroLinhas | None, documento_inteiro: bool = False) -> bool:
    """A numeracao de linhas da secao (ou de todas); None tira. True se algo mudou."""
    mudou = False
    for secao in secoes_alvo(painel, documento_inteiro):
        mudou = fx.aplicar(secao, linhas=linhas) or mudou
    if mudou:
        _depois_de_mudar(painel)
    return mudou


def alternar_suprimir_linhas(painel) -> bool | None:
    """Liga o "suprimir numeros de linha" nos paragrafos da selecao (ou desliga, se todos ja'
    estao). Devolve o novo estado, ou None se nao pode (fora do corpo). Um passo de desfazer."""
    if not ed_sumario._no_corpo(painel):
        _recado(painel, "Volte ao texto do documento para suprimir os números de linha.")
        return None
    doc = painel.documento_corpo()
    cursor = painel.textCursor()
    inicio, fim = cursor.selectionStart(), cursor.selectionEnd()
    blocos = []
    bloco = doc.findBlock(inicio)
    while bloco.isValid() and bloco.position() <= max(fim, inicio):
        blocos.append(bloco)
        if bloco.position() + bloco.length() > fim:
            break
        bloco = bloco.next()
    estados = [fx.ppr_suprime_linhas(pq_props.extras_de_ppr(b.blockFormat())) for b in blocos]
    ligar = not all(estados)
    edicao = QTextCursor(doc)
    edicao.beginEditBlock()
    for b in blocos:
        c = QTextCursor(b)
        bf = c.blockFormat()
        novo = fx.ppr_com_suprime_linhas(pq_props.extras_de_ppr(bf), ligar)
        pq_props.tirar_ppr(bf)
        pq_props.aplicar_ppr(bf, novo)
        c.setBlockFormat(bf)
    edicao.endEditBlock()
    _depois_de_mudar(painel)
    return ligar


def paragrafo_suprime_linhas(painel) -> bool:
    """O paragrafo do cursor esta' fora da numeracao de linhas."""
    doc = painel.documento_corpo()
    bloco = doc.findBlock(painel.textCursor().position())
    return fx.ppr_suprime_linhas(pq_props.extras_de_ppr(bloco.blockFormat()))


# -- marca d'agua -----------------------------------------------------------------------------------

def _cabecalhos(painel) -> list:
    return [f for f in painel.layout_pag.faixas.todas() if f.onde == "cabecalho"]


def _objetos_da_faixa(faixa) -> list[tuple[int, object]]:
    """(posicao, ObjetoOpaco) de cada marca d'agua da variante de cabecalho."""
    doc = faixa.doc
    saida = []
    bloco = doc.begin()
    while bloco.isValid():
        it = bloco.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid() and pq_opacos.eh_opaco(frag.charFormat()):
                obj = pq_opacos.objeto_de(frag.charFormat())
                if obj is not None and obj.tipo == "marca_dagua":
                    saida.extend((frag.position() + i, obj)
                                 for i, c in enumerate(frag.text()) if c == CARACTERE_OBJETO)
            it += 1
        bloco = bloco.next()
    return saida


def marca_atual(painel) -> MarcaDagua | None:
    """A marca d'agua do documento (a primeira que os cabecalhos tem), ou None."""
    for faixa in _cabecalhos(painel):
        for _pos, obj in _objetos_da_faixa(faixa):
            marca = fx.marca_de(obj.xml)
            if marca is not None:
                return marca
    return None


def remover_marca(painel) -> int:
    """Tira a marca d'agua de todos os cabecalhos. Devolve quantas saíram."""
    total = 0
    for faixa in _cabecalhos(painel):
        achados = _objetos_da_faixa(faixa)
        if not achados:
            continue
        c = QTextCursor(faixa.doc)
        c.beginEditBlock()
        for pos, _obj in reversed(achados):
            c.setPosition(pos)
            c.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
            c.removeSelectedText()
            total += 1
        c.endEditBlock()
    if total:
        painel.viewport().update()
    return total


def _faixas_de_destino(painel) -> list:
    """Uma variante de cabecalho para cada (secao, tipo) que aparece, sem repetir a que duas secoes
    dividem ("Igual ao anterior")."""
    faixas = painel.layout_pag.faixas
    secoes = painel.layout_pag.secoes.secoes_atuais()
    pares = painel.layout_pag.pagina_arquivo.pares_impares
    destinos: dict[str, object] = {}
    for i, secao in enumerate(secoes):
        pagina = secao.pagina
        tipos = ["padrao"]
        if pagina.primeira_diferente:
            tipos.append("primeira")
        if pares or pagina.pares_impares:
            tipos.append("par")
        for tipo in tipos:
            faixa = faixas.obter("cabecalho", tipo, criar=True, secao=i)
            if faixa is not None:
                destinos.setdefault(faixa.ident, faixa)
    return list(destinos.values())


def imagem_para_marca(caminho: str) -> tuple[bytes, float, float, str]:
    """(bytes PNG ou JPEG, largura em pt, altura em pt, nome) do arquivo de imagem.

    Levanta `ed_imagens.ImagemRecusada` (com o motivo, em portugues) se o arquivo nao serve. GIF e
    BMP viram PNG (o desenho do Word aceita, mas o PNG e' o que todo leitor entende)."""
    import pathlib
    arquivo = pathlib.Path(caminho)
    try:
        if arquivo.stat().st_size > LIMITE_IMAGEM_BYTES:
            raise ed_imagens.ImagemRecusada("A imagem tem mais de 16 MB.")
        dados = arquivo.read_bytes()
    except OSError as erro:
        raise ed_imagens.ImagemRecusada(f"Não foi possível ler a imagem: {erro.strerror}.") from erro
    formato, (largura, altura) = ed_imagens.conferir(dados)
    if formato not in ("png", "jpeg"):
        img = QImage.fromData(dados)
        if img.isNull():
            raise ed_imagens.ImagemRecusada("O arquivo de imagem está danificado.")
        from PySide6.QtCore import QBuffer, QIODevice
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        img.save(buf, "PNG")
        dados = bytes(buf.data())
    return dados, largura * 0.75, altura * 0.75, arquivo.stem


def inserir_marca(painel, marca: MarcaDagua, imagem: tuple | None = None) -> int:
    """A marca d'agua em todos os cabecalhos (a anterior sai). Devolve em quantas variantes entrou.

    `imagem`: o que `imagem_para_marca` devolve, para a marca de imagem. O desenho entra no comeco
    do primeiro paragrafo de cada variante, como o Word."""
    marca = marca.limitada()
    if marca.tipo == "texto" and not marca.texto:
        raise ValueError("A marca d'água precisa de um texto.")
    remover_marca(painel)
    pagina = painel.layout_pag.pagina_arquivo
    largura_pt = pagina.corpo_largura_tw() / 20.0
    if marca.tipo == "imagem" and imagem is not None:
        # a imagem maior que o corpo encolhe para caber (a escala do dialogo vale por cima)
        dados, w, h, nome = imagem
        if w * marca.escala > largura_pt:
            marca = _replace(marca, escala=largura_pt / w * 0.9)
    entrou = 0
    usados: set[int] = set()
    for faixa in _faixas_de_destino(painel):
        objeto = fx.criar_objeto(marca, largura_pt, usados, imagem)
        usados |= fx.numeros_usados([objeto.xml])
        c = QTextCursor(faixa.doc)
        c.beginEditBlock()
        c.setPosition(0)
        pq_opacos.inserir(c, objeto, QTextCharFormat())
        c.endEditBlock()
        entrou += 1
    painel.documento_corpo().setModified(True)
    painel.viewport().update()
    return entrou


# -- data e hora, campos e simbolos --------------------------------------------------------------

def _cursor_de_insercao(painel) -> QTextCursor:
    """O cursor do documento que o usuario edita (corpo, cabecalho, rodape ou nota)."""
    return painel.textCursor()


def _formato_vizinho(cursor: QTextCursor) -> QTextCharFormat:
    return ed_sumario.formato_limpo(cursor.charFormat())


def inserir_campo_com_resultado(painel, instrucao: str, resultado: str) -> bool:
    """O campo (`MarcaCampo` de inicio e fim, com o resultado como texto editavel entre elas) no
    cursor, no lugar da selecao. Um passo de desfazer."""
    cursor = _cursor_de_insercao(painel)
    vizinho = _formato_vizinho(cursor)
    cursor.beginEditBlock()
    if cursor.hasSelection():
        cursor.removeSelectedText()
    pq_marcas.inserir(cursor, MarcaCampo("inicio", Campo(codigo=(instrucao,))), vizinho)
    cursor.insertText(resultado, vizinho)
    pq_marcas.inserir(cursor, MarcaCampo("fim"), vizinho)
    cursor.endEditBlock()
    painel.setTextCursor(cursor)
    painel.viewport().update()
    return True


def contexto_de_resultado(painel, arquivo: str = "", autor: str = "", titulo: str = "",
                          agora: _dt.datetime | None = None) -> mod_dh.ContextoDeResultado:
    """O que os campos calculam agora. As palavras sao as do corpo (como o contador da barra)."""
    from editdoc.modelo.estatisticas import contar
    palavras = contar(painel.documento_corpo().toPlainText()).palavras
    return mod_dh.ContextoDeResultado(agora=agora or _dt.datetime.now(), arquivo=arquivo,
                                      autor=autor, titulo=titulo, palavras=palavras)


def inserir_data_hora(painel, imagem: str, atualizar: bool, agora: _dt.datetime | None = None,
                      tipo: str | None = None) -> str:
    """Data e hora no cursor. `atualizar`: um campo `DATE`/`TIME` com a opcao de formato (o Word o
    atualiza ao abrir; o resultado de agora fica como texto); senao, so' o texto. Devolve o texto
    inserido. `tipo`: DATE ou TIME (padrao: TIME se a imagem so' tem horas, senao DATE)."""
    agora = agora or _dt.datetime.now()
    texto = mod_dh.formatar(agora, imagem)
    if atualizar:
        inserir_campo_com_resultado(painel, mod_dh.instrucao(tipo or tipo_da_imagem(imagem), imagem),
                                    texto)
    else:
        cursor = _cursor_de_insercao(painel)
        formato = _formato_vizinho(cursor)
        cursor.beginEditBlock()
        if cursor.hasSelection():
            cursor.removeSelectedText()
        cursor.insertText(texto, formato)
        cursor.endEditBlock()
        painel.setTextCursor(cursor)
    return texto


def tipo_da_imagem(imagem: str) -> str:
    """"TIME" se a imagem so' tem horas, minutos, segundos; senao "DATE"."""
    sem_texto = "".join(p for i, p in enumerate(imagem.split("'")) if i % 2 == 0)
    tem_data = any(c in sem_texto for c in "dMy")
    return "DATE" if tem_data else "TIME"


def resultado_de_pagina(painel, tipo: str) -> str:
    """O valor de PAGE ou NUMPAGES agora (a pagina do cursor, ou o total)."""
    return ed_cabecalhos._resultado(painel, tipo)


def inserir_campo_simples(painel, pedido: mod_dh.PedidoDeCampo,
                          contexto: mod_dh.ContextoDeResultado) -> str:
    """Insere o campo do dialogo. PAGE e NUMPAGES: o objeto de campo que muda por pagina (o formato
    de numero entra na instrucao); os outros: o campo com o resultado de agora. Devolve o
    resultado mostrado."""
    tipo = pedido.tipo
    if tipo in ("PAGE", "NUMPAGES"):
        instrucao = tipo
        ed_cabecalhos.inserir_campo_no_cursor(painel, instrucao)
        return resultado_de_pagina(painel, instrucao)
    instrucao = mod_dh.instrucao(tipo, pedido.imagem, pedido.formato_texto)
    resultado = mod_dh.resultado(pedido, contexto)
    inserir_campo_com_resultado(painel, instrucao, resultado)
    return resultado


def atualizar_campos_simples(painel, contexto: mod_dh.ContextoDeResultado) -> int:
    """Recalcula o resultado dos campos DATE, TIME, NUMWORDS, FILENAME, AUTHOR e TITLE do corpo (o
    F9 de Referencias). Devolve quantos mudaram. Um passo de desfazer."""
    if not ed_sumario._no_corpo(painel):
        return 0
    doc = painel.documento_corpo()
    plano = doc.toPlainText()
    trocas = []
    for ini, fim, campo in ed_sumario.campos(doc):
        pedido = mod_dh.ler_instrucao(campo.instrucao())
        # DATE, TIME, NUMWORDS e NUMCHARS sao do F9 de `campos_calculados` (relogio e contagem
        # proprios, campo travado respeitado); aqui ficam so os que dependem da janela.
        if pedido is None or pedido.tipo not in ("FILENAME", "AUTHOR", "TITLE"):
            continue
        novo = mod_dh.resultado(pedido, contexto)
        if plano[ini + 1:fim] != novo:
            trocas.append((ini, fim, novo))
    if not trocas:
        return 0
    c = QTextCursor(doc)
    c.beginEditBlock()
    ed_sumario.trocar_resultados(doc, trocas)
    c.endEditBlock()
    return len(trocas)


def inserir_simbolo(painel, codigo: int) -> bool:
    """O caractere `codigo` no cursor, com o formato do texto vizinho. Um passo de desfazer."""
    from editdoc.modelo import simbolos
    if not simbolos.escrevivel(codigo):
        return False
    cursor = _cursor_de_insercao(painel)
    formato = _formato_vizinho(cursor)
    cursor.beginEditBlock()
    if cursor.hasSelection():
        cursor.removeSelectedText()
    cursor.insertText(chr(codigo), formato)
    cursor.endEditBlock()
    painel.setTextCursor(cursor)
    return True


__all__ = ["aplicar_bordas", "aplicar_linhas", "alternar_suprimir_linhas", "marca_atual",
           "inserir_marca", "remover_marca", "inserir_data_hora", "inserir_campo_simples",
           "inserir_simbolo", "atualizar_campos_simples"]
