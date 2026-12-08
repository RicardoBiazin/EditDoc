"""Protecao contra edicao e Marcar como final (0.1.43).

- leitura do `w:documentProtection` do settings.xml: os quatro modos, enforcement ligado ou nao,
  senha (so' reconhecida, nunca verificada), XML ilegivel;
- politica por modo (`modelo/protecao.py`): todo comando que nao e' de leitura fica recusado, e a
  lista de leitura so' cita comandos que existem;
- na tela, com teclas e comandos reais: somente leitura nao edita (teclado, colagem, recortar,
  desfazer, formatacao, substituir, comandos, faixa de opcoes), mas navega, copia, procura e
  salva uma COPIA; comentarios so' comenta; alteracoes controladas liga o controle e nao deixa
  desligar nem resolver; formulario vira leitura (e diz isso);
- honestidade: a faixa diz que a senha nao e' verificada; "Editar mesmo assim" pede confirmacao e
  remove a protecao SO' ao salvar; sem liberar, o hash da senha volta ao arquivo intacto;
- Marcar como final: confirma, grava o `_MarkAsFinal` (como o Word), salva e fecha para edicao;
  "Editar mesmo assim" tira a marca ao salvar.

Nenhum documento real: tudo e' montado em memoria.
"""

from __future__ import annotations

import contextlib

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, resumir,
                       secao)
import fixtures_docx as fx

preparar_qt()

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QGuiApplication  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from lxml import etree  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.edicao import revisoes as ed_revisoes  # noqa: E402
from editdoc.edicao.comentarios import conteudo_de_texto  # noqa: E402
from editdoc.formato_docx import metadados, protecao as fx_protecao  # noqa: E402
from editdoc.formato_docx.escritor import escrever  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface import comandos, dialogos_modais  # noqa: E402
from editdoc.interface.gerente import GerenteDeJanelas  # noqa: E402
from editdoc.modelo import protecao as mod  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CTRL = Qt.KeyboardModifier.ControlModifier
SHIFT = Qt.KeyboardModifier.ShiftModifier
HASH = ("w:cryptProviderType=\"rsaAES\" w:cryptAlgorithmClass=\"hash\" w:cryptAlgorithmType=\"typeAny\" "
        "w:cryptAlgorithmSid=\"14\" w:cryptSpinCount=\"100000\" w:hash=\"AbCdEfGhIjKlMnOpQrStUvWxYz0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789==\" "
        "w:salt=\"SaLtDeExemplo0000==\"")
CORPO = ("<w:p><w:r><w:t>Primeiro paragrafo protegido.</w:t></w:r></w:p>"
         "<w:p><w:r><w:t>Segundo paragrafo.</w:t></w:r></w:p>")


def docx_protegido(edit: str | None = "readOnly", enforcement: str = "1", senha: bool = True,
                   final: bool = False, extra: str = "") -> bytes:
    """Um .docx do Word (settings com compat, rsids, docVars...) com `w:documentProtection`."""
    settings = fx.SETTINGS_DO_WORD
    if edit is not None:
        elemento = (f'<w:documentProtection w:edit="{edit}" w:enforcement="{enforcement}" '
                    + (HASH.replace("w:", "w:") if senha else "") + extra + "/>")
        settings = settings.replace("<w:defaultTabStop", elemento + "<w:defaultTabStop", 1)
        assert elemento in settings
    partes = {"word/settings.xml": settings.encode("utf-8")}
    if final:
        partes["docProps/custom.xml"] = fx.PROPRIEDADES.replace("</Properties>", (
            '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="_MarkAsFinal">'
            '<vt:bool>true</vt:bool></property></Properties>')).encode("utf-8")
    return fx.docx_com_pacote_do_word(CORPO, extra=partes)


def settings_de(docx: bytes) -> bytes:
    return fx.partes_de(docx)["word/settings.xml"]


def protecao_de(docx: bytes):
    raiz = etree.fromstring(settings_de(docx))
    return raiz.find("{%s}documentProtection" % W)


def sem_o_elemento(settings: bytes) -> bytes:
    raiz = etree.fromstring(settings)
    el = raiz.find("{%s}documentProtection" % W)
    if el is not None:
        raiz.remove(el)
    return etree.tostring(raiz, method="c14n")


@contextlib.contextmanager
def dialogos(**substitutos):
    originais = {nome: getattr(dialogos_modais, nome) for nome in substitutos}
    for nome, funcao in substitutos.items():
        setattr(dialogos_modais, nome, funcao)
    try:
        yield
    finally:
        for nome, funcao in originais.items():
            setattr(dialogos_modais, nome, funcao)


def fechar_tudo(gerente: GerenteDeJanelas) -> None:
    with dialogos(pedir_descartar=lambda *_a: "descartar"):
        for janela in gerente.janelas():
            janela.close()
    drenar_eventos()


def abrir(gerente, pasta, docx: bytes, nome: str = "protegido.docx"):
    arquivo = pasta / nome
    arquivo.write_bytes(docx)
    avisos: list[str] = []
    with dialogos(avisar=lambda _p, _t, texto: avisos.append(texto)):
        janela = gerente.abrir(str(arquivo))
    assert janela is not None, avisos
    drenar_eventos()
    return janela, arquivo


def texto(janela) -> str:
    return janela.painel.toPlainText()


def modelo(janela):
    return janela._modelo_atual()


# -- sem Qt -------------------------------------------------------------------------------------

def testar_leitura_do_settings() -> None:
    secao("w:documentProtection: os quatro modos e o que nao vale")
    casos = {"readOnly": "leitura", "comments": "comentarios", "trackedChanges": "alteracoes",
             "forms": "formulario"}
    for edit, modo in casos.items():
        p = fx_protecao.ler(settings_de(docx_protegido(edit)))
        checa(p is not None and p.modo == modo and p.com_senha, f"{edit} -> {modo}, com senha")
        sem_senha = fx_protecao.ler(settings_de(docx_protegido(edit, senha=False)))
        checa(sem_senha is not None and sem_senha.modo == modo and not sem_senha.com_senha,
              f"{edit} sem hash: sem senha")
    checa(fx_protecao.ler(settings_de(docx_protegido("readOnly", enforcement="0"))) is None,
          "enforcement desligado: sem protecao (e' so' o que o Word lembrou)")
    for valor in ("true", "on", "1", "TRUE"):
        checa(fx_protecao.ler(settings_de(docx_protegido("readOnly", enforcement=valor))) is not None,
              f"enforcement '{valor}' liga")
    checa(fx_protecao.ler(settings_de(docx_protegido("none"))) is None,
          "w:edit='none' (so' formatacao) nao restringe a edicao")
    checa(fx_protecao.ler(settings_de(docx_protegido("qualquerCoisa"))) is None,
          "modo desconhecido: sem protecao (nao inventa)")
    checa(fx_protecao.ler(settings_de(docx_protegido(None))) is None, "sem o elemento: sem protecao")
    checa(fx_protecao.ler(b"<nao fecha") is None and fx_protecao.ler(None) is None
          and fx_protecao.ler(b"") is None, "settings ilegivel ou ausente: sem protecao, sem excecao")
    checa(fx_protecao.ler(b"<x/>") is None, "raiz que nao e' settings: sem protecao")

    secao("sem_protecao: tira so' o elemento")
    bruto = settings_de(docx_protegido("readOnly"))
    novo, tirou = fx_protecao.sem_protecao(bruto)
    checa(tirou and fx_protecao.ler(novo) is None, "o elemento sai")
    checa_igual(etree.tostring(etree.fromstring(novo), method="c14n"), sem_o_elemento(bruto),
                "o resto do settings.xml fica igual")
    igual, tirou = fx_protecao.sem_protecao(settings_de(docx_protegido(None)))
    checa(not tirou, "sem o elemento: nada a tirar")


def testar_politica() -> None:
    secao("politica por modo: tudo que nao e' leitura fica recusado")
    ids = {d.id for d in comandos.DEFINICOES}
    checa(not (mod.LEITURA - ids), f"a lista de leitura so' cita comandos que existem: {sorted(mod.LEITURA - ids)}")
    checa(not (mod.COMENTARIOS - ids) and not (mod.SO_COM_ALTERACOES_RECUSADAS - ids),
          "as outras listas tambem")
    edicao = {"negrito", "colar", "recortar", "desfazer", "refazer", "inserir_tabela", "inserir_imagem",
              "inserir_link", "atualizar_campos", "inserir_sumario", "substituir", "ortografia",
              "limpar_formatacao", "quebra_pagina", "papel_a4", "numero_inicial", "estilo_titulo1",
              "criar_estilo", "mala_campo", "inserir_nota_rodape", "controlar_alteracoes",
              "aceitar_todas", "marcadores", "centralizar", "editar_cabecalho", "excluir_tabela"}
    leitura = {"copiar", "localizar", "imprimir", "exportar_pdf", "ampliar", "zoom_100", "informacoes",
               "salvar", "salvar_como", "novo", "abrir", "contar_palavras", "ir_para", "selecionar_tudo",
               "mostrar_regua", "painel_navegacao", "mostrar_comentarios", "comentario_proximo",
               "novo_de_modelo", "salvar_como_modelo", "marcar_como_final", "mala_mesclar"}
    for modo in ("leitura", "formulario", "final"):
        checa(all(not mod.permitido(modo, i) for i in edicao), f"{modo}: os comandos de edicao ficam recusados")
        checa(all(mod.permitido(modo, i) for i in leitura), f"{modo}: os de leitura ficam")
        checa(not any(mod.permitido(modo, i) for i in mod.COMENTARIOS), f"{modo}: nem comentar")
    checa(all(mod.permitido("comentarios", i) for i in mod.COMENTARIOS), "comentarios: comentar vale")
    checa(not mod.permitido("comentarios", "negrito"), "comentarios: o texto continua fechado")
    nao_leitura = ids - mod.LEITURA
    checa(all(not mod.permitido("leitura", i) for i in nao_leitura),
          "um comando novo (fora da lista de leitura) nasce travado")
    checa(all(mod.permitido("alteracoes", i) for i in ids - mod.SO_COM_ALTERACOES_RECUSADAS),
          "alteracoes: tudo vale, menos desligar o controle e resolver as revisoes")
    checa(not any(mod.permitido("alteracoes", i) for i in mod.SO_COM_ALTERACOES_RECUSADAS),
          "alteracoes: e esses ficam recusados")
    checa(all(mod.permitido(None, i) for i in ids), "sem protecao (None): tudo vale")
    checa(mod.texto_so_leitura("leitura") and not mod.texto_so_leitura("alteracoes"),
          "so' as alteracoes controladas deixam mexer no texto")
    for modo in mod.MODOS:
        checa(mod.aviso(modo).strip().endswith("."), f"aviso de {modo} e' uma frase completa")
    checa(mod.aviso("leitura").startswith("Documento protegido contra edição: somente leitura"),
          "o aviso usa o texto pedido")
    checa("senha" in mod.aviso("leitura", True) and "não verifica" in mod.aviso("leitura", True),
          "o aviso diz que a senha nao e' verificada")
    checa("criptografia" in mod.CONFIRMAR_LIBERAR and "não verifica a senha" in mod.CONFIRMAR_LIBERAR
          and "hash" in mod.CONFIRMAR_LIBERAR, "a confirmacao diz que nao e' criptografia nem verifica senha")

    secao("o escritor: protecao volta inteira, ou sai se o usuario liberou")
    modelo_, _ = ler(docx_protegido("readOnly"))
    original = protecao_de(docx_protegido("readOnly"))
    volta = protecao_de(escrever(modelo_))
    checa(volta is not None and etree.tostring(volta, method="c14n") == etree.tostring(original, method="c14n"),
          "sem liberar, o w:documentProtection (com o hash) volta byte a byte")
    modelo_.sem_protecao = True
    gravado = escrever(modelo_)
    checa(protecao_de(gravado) is None, "liberado: o w:documentProtection sai")
    checa_igual(sem_o_elemento(settings_de(gravado)), sem_o_elemento(settings_de(docx_protegido("readOnly"))),
                "e o resto do settings.xml (compat, rsids, docVars) fica igual")
    sem = Documento(paragrafos=[Paragrafo(runs=[Run("a")])])
    sem.sem_protecao = True
    checa(protecao_de(escrever(sem)) is None, "documento sem settings de origem: nada a tirar, sem excecao")


# -- na tela ------------------------------------------------------------------------------------

def formato_negrito(janela) -> bool:
    return any(r.negrito for p in modelo(janela).paragrafos for r in getattr(p, "runs", []))


def testar_somente_leitura() -> None:
    secao("somente leitura: faixa de aviso e o que ela diz")
    configuracao.caminho().unlink(missing_ok=True)
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, arquivo = abrir(gerente, pasta, docx_protegido("readOnly"))
        painel = janela.painel
        faixa = janela.protecao.barra
        checa(not faixa.isHidden(), "a faixa de aviso aparece")
        checa(faixa.texto().startswith("Documento protegido contra edição: somente leitura"),
              f"texto da faixa: {faixa.texto()}")
        checa("senha" in faixa.texto() and "não verifica" in faixa.texto(),
              "a faixa diz que a senha e' do Word e o EditDoc nao a verifica")
        checa("Editar mesmo assim" in faixa.botao().text(), "e oferece 'Editar mesmo assim'")
        checa(painel.somente_leitura and janela.protecao.modo == "leitura", "o painel esta' em somente leitura")
        checa(not janela.sujo(), "abrir nao suja o documento")
        antes = texto(janela)

        secao("somente leitura: teclado, colagem, desfazer e formatacao nao mudam nada")
        cursor = painel.textCursor()
        cursor.movePosition(cursor.MoveOperation.Start)
        painel.setTextCursor(cursor)
        QTest.keyClicks(painel, "abc")
        for tecla in (Qt.Key.Key_Return, Qt.Key.Key_Backspace, Qt.Key.Key_Delete, Qt.Key.Key_Tab):
            QTest.keyClick(painel, tecla)
        cursor = painel.textCursor()
        cursor.movePosition(cursor.MoveOperation.End)
        painel.setTextCursor(cursor)
        QTest.keyClick(painel, Qt.Key.Key_Backspace)
        QTest.keyClick(painel, Qt.Key.Key_Backspace, CTRL)
        checa_igual(texto(janela), antes, "digitar, Enter, Backspace, Delete e Tab: o texto continua igual")
        checa("protegido" in janela.statusBar().currentMessage().lower()
              or "protegido" in painel.motivo_somente_leitura.lower(), "a barra de status explica")
        QGuiApplication.clipboard().setText("COLADO")
        QTest.keyClick(painel, Qt.Key.Key_V, CTRL)
        painel.paste()
        checa("COLADO" not in texto(janela), "Ctrl+V nao cola")
        QTest.keyClick(painel, Qt.Key.Key_A, CTRL)
        checa(painel.textCursor().hasSelection(), "Ctrl+A seleciona (navegar e' permitido)")
        QTest.keyClick(painel, Qt.Key.Key_X, CTRL)
        painel.cut()
        checa_igual(texto(janela), antes, "Ctrl+X nao recorta")
        QTest.keyClick(painel, Qt.Key.Key_B, CTRL)
        QTest.keyClick(painel, Qt.Key.Key_E, CTRL)
        janela.comandos.acao("negrito").trigger()
        janela.comandos.acao("marcadores").trigger()
        checa(not formato_negrito(janela), "negrito (Ctrl+B e o botao) nao muda o texto")
        QTest.keyClick(painel, Qt.Key.Key_Z, CTRL)
        painel.undo()
        painel.redo()
        painel.insertPlainText("direto")
        checa_igual(texto(janela), antes, "desfazer, refazer e insertPlainText tambem nao mudam o texto")
        janela._substituir_tudo("Primeiro", "XXXX")
        janela._substituir_um("Primeiro", "XXXX")
        checa_igual(texto(janela), antes, "Substituir da barra de busca nao troca nada")
        checa(not janela.sujo(), "depois de tudo isso o documento continua sem alteracao")
        checa(modelo(janela).paragrafos[0].runs[0].texto == "Primeiro paragrafo protegido.",
              "e o modelo gravavel e' o de antes")

        secao("somente leitura: o que continua valendo")
        cursor = painel.textCursor()
        cursor.movePosition(cursor.MoveOperation.Start)
        painel.setTextCursor(cursor)
        QTest.keyClick(painel, Qt.Key.Key_Right)
        QTest.keyClick(painel, Qt.Key.Key_Right)
        checa_igual(painel.textCursor().position(), 2, "as setas movem o cursor")
        QTest.keyClick(painel, Qt.Key.Key_Right, SHIFT)
        checa(painel.textCursor().hasSelection(), "Shift+seta seleciona")
        QTest.keyClick(painel, Qt.Key.Key_End)
        QTest.keyClick(painel, Qt.Key.Key_Home, CTRL)
        checa_igual(painel.textCursor().position(), 0, "Ctrl+Home vai ao inicio")
        QTest.keyClick(painel, Qt.Key.Key_A, CTRL)
        QGuiApplication.clipboard().clear()
        QTest.keyClick(painel, Qt.Key.Key_C, CTRL)
        checa("Primeiro paragrafo" in QGuiApplication.clipboard().text(), "Ctrl+C copia")
        a = janela.comandos.acao
        for id_ in ("copiar", "localizar", "imprimir", "exportar_pdf", "exportar_odt", "ampliar",
                    "reduzir", "salvar_como", "novo", "abrir", "informacoes", "novo_de_modelo",
                    "salvar_como_modelo", "marcar_como_final", "contar_palavras", "ir_para",
                    "mostrar_regua"):
            checa(a(id_).isEnabled(), f"{id_} segue habilitado")
        for id_ in ("negrito", "colar", "recortar", "inserir_tabela", "inserir_imagem", "centralizar",
                    "atualizar_campos", "substituir", "quebra_pagina", "estilo_titulo1", "novo_comentario",
                    "controlar_alteracoes", "ortografia"):
            checa(not a(id_).isEnabled(), f"{id_} aparece desabilitado")
        faixa_ = janela.faixa
        for nome in ("familia", "tamanho", "recuo_esquerdo", "espaco_depois", "galeria"):
            checa(not getattr(faixa_, nome).isEnabled(), f"o controle {nome} da faixa esta' desabilitado")
        checa(not janela.sujo(), "navegar e copiar nao sujam")
        # O atualizador roda de novo a cada movimento do cursor: o comando nao volta sozinho.
        QTest.keyClick(painel, Qt.Key.Key_Right)
        drenar_eventos()
        checa(not a("negrito").isEnabled() and not a("inserir_tabela").isEnabled(),
              "o atualizador nao reabilita o que a protecao travou")

        secao("somente leitura: salvar uma copia nao tira a protecao (nem o hash)")
        copia = pasta / "copia.docx"
        with dialogos(pedir_salvar_arquivo=lambda _p, _s: str(copia), pedir_perda=lambda *_a: "salvar"):
            checa(janela.salvar_como(), "Salvar como grava a copia")
        original = protecao_de(docx_protegido("readOnly"))
        gravada = protecao_de(copia.read_bytes())
        checa(gravada is not None and etree.tostring(gravada, method="c14n") == etree.tostring(original, method="c14n"),
              "a copia leva o w:documentProtection com o hash da senha, igual")
        checa_igual(sem_o_elemento(settings_de(copia.read_bytes())),
                    sem_o_elemento(settings_de(docx_protegido("readOnly"))),
                    "e o resto do settings.xml, igual")
        checa(not janela.protecao.liberado, "e continua protegido")
        fechar_tudo(gerente)


def testar_informacoes_com_protecao() -> None:
    secao("protegido: mudar as propriedades salva sem tirar a protecao")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, arquivo = abrir(gerente, pasta, docx_protegido("readOnly"))
        with dialogos(pedir_informacoes=lambda _p, a: {
                "titulo": a.titulo, "assunto": "Novo assunto", "autor": a.autor,
                "palavras_chave": a.palavras_chave, "comentarios": a.comentarios,
                "categoria": a.categoria, "empresa": a.empresa}):
            checa(janela.informacoes(), "as propriedades mudam mesmo com a protecao (como no Word)")
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            checa(janela.salvar(), "e salva")
        gravado = arquivo.read_bytes()
        checa(protecao_de(gravado) is not None
              and protecao_de(gravado).get("{%s}hash" % W) == protecao_de(docx_protegido("readOnly")).get("{%s}hash" % W),
              "a protecao e o hash continuam no arquivo")
        core = etree.fromstring(fx.partes_de(gravado)["docProps/core.xml"])
        checa_igual(core.findtext("{http://purl.org/dc/elements/1.1/}subject"), "Novo assunto", "assunto gravado")
        fechar_tudo(gerente)


def testar_editar_mesmo_assim() -> None:
    secao("Editar mesmo assim: confirma, libera, e tira a protecao so' ao salvar")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, arquivo = abrir(gerente, pasta, docx_protegido("readOnly"))
        painel = janela.painel
        perguntas: list[str] = []
        with dialogos(confirmar=lambda _p, _t, texto_: perguntas.append(texto_) or False):
            janela.protecao.barra.botao().click()
        checa(len(perguntas) == 1 and "criptografia" in perguntas[0] and "senha" in perguntas[0],
              "o botao pede confirmacao, dizendo que nao e' criptografia nem verifica senha")
        checa(painel.somente_leitura and not janela.protecao.liberado, "dizer Nao mantem tudo travado")
        checa(not janela.sujo(), "e nao suja o documento")
        with dialogos(confirmar=lambda *_a: True):
            janela.protecao.barra.botao().click()
        drenar_eventos()
        checa(janela.protecao.liberado and janela.protecao.barra.isHidden(), "dizer Sim solta e esconde a faixa")
        checa(not painel.somente_leitura and janela.protecao.modo is None, "o painel volta a editar")
        checa(janela.sujo(), "o documento fica alterado: o arquivo vai mudar (fechar pergunta)")
        a = janela.comandos.acao
        checa(a("negrito").isEnabled() and a("inserir_tabela").isEnabled(),
              "os comandos voltam")
        checa(janela.faixa.familia.isEnabled() and janela.faixa.tamanho.isEnabled(), "e os controles da faixa")
        cursor = painel.textCursor()
        cursor.movePosition(cursor.MoveOperation.Start)
        painel.setTextCursor(cursor)
        QTest.keyClicks(painel, "NOVO ")
        checa(texto(janela).startswith("NOVO Primeiro"), "agora digitar funciona")
        painel.selectAll()
        janela.comandos.acao("negrito").trigger()
        checa(formato_negrito(janela), "e formatar tambem")
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            checa(janela.salvar(), "salvar")
        gravado = arquivo.read_bytes()
        checa(protecao_de(gravado) is None, "o w:documentProtection (e o hash) saiu do arquivo")
        checa_igual(sem_o_elemento(settings_de(gravado)), sem_o_elemento(settings_de(docx_protegido("readOnly"))),
                    "o resto do settings.xml (compat, rsids, docVars, modelo anexado) ficou igual")
        checa(fx_protecao.ler(settings_de(gravado)) is None, "ao reabrir, nao ha' protecao")
        janela2 = gerente.abrir(str(arquivo))
        checa(janela2 is janela, "(o mesmo arquivo: a janela e' a mesma)")
        fechar_tudo(gerente)
        janela, _ = abrir(gerente, pasta, gravado, "reaberto.docx")
        checa(not janela.painel.somente_leitura and janela.protecao.barra.isHidden(),
              "um arquivo salvo depois do Editar mesmo assim abre livre")
        fechar_tudo(gerente)

        secao("Editar mesmo assim: salvar uma copia depois de liberar tambem sai sem a protecao")
        janela, arquivo = abrir(gerente, pasta, docx_protegido("comments"), "outro.docx")
        with dialogos(confirmar=lambda *_a: True):
            janela.protecao.liberar()
        copia = pasta / "copia2.docx"
        with dialogos(pedir_salvar_arquivo=lambda _p, _s: str(copia), pedir_perda=lambda *_a: "salvar"):
            janela.salvar_como()
        checa(protecao_de(copia.read_bytes()) is None, "a copia sai sem a protecao")
        fechar_tudo(gerente)


def testar_comentarios() -> None:
    secao("somente comentarios: so' comenta")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, _ = abrir(gerente, pasta, docx_protegido("comments"))
        painel = janela.painel
        checa(janela.protecao.barra.texto().startswith("Documento protegido contra edição: somente comentários"),
              f"faixa: {janela.protecao.barra.texto()}")
        antes = texto(janela)
        QTest.keyClicks(painel, "xyz")
        checa_igual(texto(janela), antes, "o texto continua fechado")
        a = janela.comandos.acao
        checa(a("novo_comentario").isEnabled() and not a("negrito").isEnabled(),
              "comentar habilitado, formatar nao")
        janela._pedir_comentario = lambda *_a, **_k: conteudo_de_texto("Um comentario")
        cursor = painel.textCursor()
        cursor.setPosition(2)
        cursor.setPosition(9, cursor.MoveMode.KeepAnchor)
        painel.setTextCursor(cursor)
        a("novo_comentario").trigger()
        drenar_eventos()
        from editdoc.edicao import comentarios as ed_comentarios
        cat = ed_comentarios.catalogo(painel)
        checa(len(cat.itens) == 1 and cat.itens[0].texto() == "Um comentario", "o comentario entrou")
        checa("￼" in painel.documento_corpo().toPlainText() and
              texto(janela).replace("￼", "") == antes.replace("￼", ""), "e o texto continua o mesmo")
        # Contraprova: no modo leitura o mesmo comando nao comenta.
        fechar_tudo(gerente)
        janela, _ = abrir(gerente, pasta, docx_protegido("readOnly"), "leitura.docx")
        janela._pedir_comentario = lambda *_a, **_k: conteudo_de_texto("Nao pode")
        cursor = janela.painel.textCursor()
        cursor.setPosition(2)
        cursor.setPosition(9, cursor.MoveMode.KeepAnchor)
        janela.painel.setTextCursor(cursor)
        janela.comandos.acao("novo_comentario").trigger()
        janela.novo_comentario()
        checa(len(ed_comentarios.catalogo(janela.painel).itens) == 0, "em somente leitura nao comenta")
        fechar_tudo(gerente)


def testar_alteracoes_controladas() -> None:
    secao("somente alteracoes controladas: liga o controle e nao deixa desligar")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, _ = abrir(gerente, pasta, docx_protegido("trackedChanges"))
        painel = janela.painel
        checa(janela.protecao.barra.texto().startswith(
            "Documento protegido contra edição: somente alterações controladas"), "faixa de aviso")
        checa(ed_revisoes.controle_ligado(painel), "o controle de alteracoes esta' ligado")
        checa(not janela.sujo(), "ligar sozinho nao suja o documento")
        checa(not painel.somente_leitura, "o texto pode ser editado (com marcas)")
        a = janela.comandos.acao
        checa(not a("controlar_alteracoes").isEnabled(), "o botao Controlar alteracoes esta' desabilitado")
        checa(a("controlar_alteracoes").isChecked(), "e marcado")
        a("controlar_alteracoes").trigger()
        janela.revisoes.alternar_controle()
        checa(ed_revisoes.controle_ligado(painel), "nem o comando nem o painel o desligam")
        cursor = painel.textCursor()
        cursor.movePosition(cursor.MoveOperation.Start)
        painel.setTextCursor(cursor)
        QTest.keyClicks(painel, "Inserido ")
        drenar_eventos()
        checa("Inserido" in texto(janela) and janela.sujo(), "digitar funciona")
        itens = ed_revisoes.listar(painel.document())
        checa(len(itens) >= 1 and itens[0].tipo == "ins", "e fica registrado como alteracao controlada")
        antes = len(itens)
        janela.revisoes.todas(True)
        janela.revisoes.atual(False)
        a("aceitar_todas").trigger()
        checa(len(ed_revisoes.listar(painel.document())) == antes,
              "aceitar e rejeitar ficam recusados (e o painel de revisoes tambem)")
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            janela.salvar()
        checa(protecao_de(janela.caminho.read_bytes()) is not None, "a protecao continua no arquivo")
        raiz = etree.fromstring(settings_de(janela.caminho.read_bytes()))
        checa(raiz.find("{%s}trackRevisions" % W) is not None, "com o trackRevisions ligado")
        fechar_tudo(gerente)

        secao("somente alteracoes controladas: liberar desliga a trava")
        janela, _ = abrir(gerente, pasta, docx_protegido("trackedChanges"), "t2.docx")
        with dialogos(confirmar=lambda *_a: True):
            janela.protecao.liberar()
        checa(janela.comandos.acao("controlar_alteracoes").isEnabled(), "depois de liberar, o botao volta")
        janela.revisoes.alternar_controle()
        checa(not ed_revisoes.controle_ligado(janela.painel), "e o controle pode ser desligado")
        fechar_tudo(gerente)


def testar_formulario() -> None:
    secao("preenchimento de formulario: tratado como leitura, e diz isso")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, _ = abrir(gerente, pasta, docx_protegido("forms"))
        faixa = janela.protecao.barra.texto()
        checa(faixa.startswith("Documento protegido contra edição: preenchimento de formulário"),
              f"faixa: {faixa}")
        checa("só para leitura" in faixa, "a faixa diz que abre so' para leitura")
        antes = texto(janela)
        QTest.keyClicks(janela.painel, "x")
        checa(janela.painel.somente_leitura and texto(janela) == antes, "nao edita")
        fechar_tudo(gerente)


def testar_marcar_como_final() -> None:
    secao("Marcar como final: confirma, grava _MarkAsFinal, salva e fecha para edicao")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        origem = pasta / "relatorio.docx"
        origem.write_bytes(fx.docx_com_pacote_do_word(CORPO))
        janela = gerente.abrir(str(origem))
        a = janela.comandos.acao("marcar_como_final")
        checa(a.isEnabled() and not a.isChecked(), "o comando existe e comeca desmarcado")
        perguntas: list[str] = []
        with dialogos(confirmar=lambda _p, _t, texto_: perguntas.append(texto_) or False):
            a.trigger()
        checa(len(perguntas) == 1 and "salvo" in perguntas[0] and "editar mesmo assim" in perguntas[0],
              "pede confirmacao e avisa que salva")
        checa(not a.isChecked() and not janela.painel.somente_leitura and not janela.sujo(),
              "dizer Nao nao muda nada")
        checa(not metadados.marcado_como_final(ler(origem.read_bytes())[0].pacote), "e o arquivo nao foi tocado")
        with dialogos(confirmar=lambda *_a: True, pedir_perda=lambda *_a: "salvar"):
            a.trigger()
        drenar_eventos()
        checa(janela.protecao.final and janela.painel.somente_leitura, "o documento fecha para edicao")
        checa(a.isChecked(), "o comando fica marcado")
        checa(not janela.sujo(), "foi salvo")
        gravado = origem.read_bytes()
        checa(metadados.marcado_como_final(ler(gravado)[0].pacote), "o arquivo tem o _MarkAsFinal")
        custom = etree.fromstring(fx.partes_de(gravado)["docProps/custom.xml"])
        checa_igual([p.get("name") for p in custom], ["Cliente", "_MarkAsFinal"],
                    "no custom.xml, ao lado da propriedade que ja' existia")
        checa("marcado como final" in janela.protecao.barra.texto(), f"faixa: {janela.protecao.barra.texto()}")
        antes = texto(janela)
        QTest.keyClicks(janela.painel, "nao")
        checa_igual(texto(janela), antes, "nao edita")
        checa("Editar mesmo assim" in janela.protecao.barra.botao().text(), "oferece Editar mesmo assim")
        fechar_tudo(gerente)

        secao("Marcar como final: abrir de novo, liberar, e a marca sai ao salvar")
        janela = gerente.abrir(str(origem))
        checa(janela.protecao.final and janela.painel.somente_leitura, "um arquivo final abre so' para leitura")
        checa(janela.comandos.acao("marcar_como_final").isChecked(), "com o comando marcado")
        perguntas.clear()
        with dialogos(confirmar=lambda _p, _t, texto_: perguntas.append(texto_) or True):
            janela.comandos.acao("marcar_como_final").trigger()  # desmarcar = editar mesmo assim
        checa(len(perguntas) == 1 and "final" in perguntas[0], "desmarcar pergunta antes")
        checa(not janela.painel.somente_leitura and not janela.comandos.acao("marcar_como_final").isChecked(),
              "liberou")
        checa(janela.sujo(), "alterado: o arquivo vai perder a marca")
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            janela.salvar()
        checa(not metadados.marcado_como_final(ler(origem.read_bytes())[0].pacote), "a marca saiu do arquivo")
        custom = etree.fromstring(fx.partes_de(origem.read_bytes())["docProps/custom.xml"])
        checa_igual([p.get("name") for p in custom], ["Cliente"], "e so' ela")
        fechar_tudo(gerente)

        secao("Marcar como final: se o salvar nao acontece, nada fica marcado")
        janela = gerente.novo()
        with dialogos(confirmar=lambda *_a: True, pedir_salvar_arquivo=lambda *_a: None):
            checa(not janela.protecao.marcar_como_final(), "documento novo: cancelar o Salvar como desfaz")
        checa(not janela.protecao.final and not janela.painel.somente_leitura
              and not janela.comandos.acao("marcar_como_final").isChecked(), "nada ficou marcado")
        checa(not metadados.marcado_como_final(janela._pacote), "o pacote voltou ao que era")
        destino = pasta / "novo.docx"
        with dialogos(confirmar=lambda *_a: True, pedir_salvar_arquivo=lambda *_a: str(destino)):
            checa(janela.protecao.marcar_como_final(), "documento novo: salva e marca")
        checa(metadados.marcado_como_final(ler(destino.read_bytes())[0].pacote), "o arquivo novo ja' nasce final")
        fechar_tudo(gerente)

        secao("Marcar como final junto com protecao: uma liberacao solta as duas")
        janela, arquivo = abrir(gerente, pasta, docx_protegido("readOnly", final=True), "duas.docx")
        checa(janela.protecao.final and janela.protecao.protecao is not None, "o arquivo tem as duas")
        with dialogos(confirmar=lambda *_a: True):
            janela.protecao.liberar()
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            janela.salvar()
        gravado = arquivo.read_bytes()
        checa(protecao_de(gravado) is None and not metadados.marcado_como_final(ler(gravado)[0].pacote),
              "ao salvar saem a protecao e a marca de final")
        fechar_tudo(gerente)


def testar_documentos_comuns() -> None:
    secao("documentos sem protecao nao mudam de comportamento")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela, arquivo = abrir(gerente, pasta, docx_protegido(None), "livre.docx")
        checa(janela.protecao.barra.isHidden() and not janela.painel.somente_leitura
              and janela.protecao.modo is None, "sem protecao: sem faixa e sem trava")
        checa(janela.comandos.permite is None, "nenhum filtro nos comandos")
        QTest.keyClicks(janela.painel, "digitei")
        checa("digitei" in texto(janela), "digitar funciona")
        a = janela.comandos.acao
        checa(a("negrito").isEnabled() and a("inserir_tabela").isEnabled(), "comandos habilitados")
        checa(not janela.protecao.remover_ao_salvar(), "nada a remover ao salvar")
        janela2 = gerente.novo()
        checa(janela2.protecao.barra.isHidden() and not janela2.painel.somente_leitura,
              "documento novo: livre")
        janela3, _ = abrir(gerente, pasta, docx_protegido("readOnly", enforcement="0"), "desligada.docx")
        checa(not janela3.painel.somente_leitura and janela3.protecao.barra.isHidden(),
              "protecao com enforcement desligado: nao trava")
        checa(protecao_de(escrever(janela3._modelo_atual())) is not None,
              "e o elemento (desligado) continua no arquivo")
        fechar_tudo(gerente)

        secao("trocar de documento na mesma janela solta a trava")
        janela, _ = abrir(gerente, pasta, docx_protegido("readOnly"), "p.docx")
        janela.carregar(Documento(paragrafos=[Paragrafo(runs=[Run("livre")])]), [], None)
        checa(not janela.painel.somente_leitura and janela.comandos.permite is None
              and janela.protecao.barra.isHidden(), "carregar um documento sem protecao solta tudo")
        a = janela.comandos.acao
        checa(a("negrito").isEnabled() and a("inserir_tabela").isEnabled() and a("centralizar").isEnabled(),
              "e os comandos voltam habilitados")
        fechar_tudo(gerente)


def main() -> int:
    testar_leitura_do_settings()
    testar_politica()
    testar_somente_leitura()
    testar_informacoes_com_protecao()
    testar_editar_mesmo_assim()
    testar_comentarios()
    testar_alteracoes_controladas()
    testar_formulario()
    testar_marcar_como_final()
    testar_documentos_comuns()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
