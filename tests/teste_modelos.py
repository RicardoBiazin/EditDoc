"""Modelos de documento e propriedades do documento (0.1.43).

Modelos:
- .dotx abre como documento NOVO baseado no modelo (sem caminho, sem alteracao, criado agora); o
  .dotx nunca e' o alvo de um Salvar e nao entra nos recentes; .dotm segue recusado, e .dotx
  hostil vira mensagem como qualquer arquivo de terceiros (mesmos limites da 0.1.39);
- Salvar como modelo grava o .dotx (tipo de conteudo de modelo) conferido, por copia: o documento
  aberto nao muda de caminho nem de estado; o modelo nao leva protecao nem a marca de final;
- Novo a partir de modelo: os cinco modelos montados por codigo (em branco, carta, relatorio com
  capa e sumario, curriculo, ata) e os .dotx da pasta do usuario (configuravel nas Opcoes);
- a pasta do usuario e' dado: so' .dotx comuns, no maximo N, tamanho limitado.

Propriedades (Arquivo > Informacoes): titulo, assunto, autor, palavras-chave, comentarios,
categoria, empresa e as datas; grava so' o que o usuario mudou e mantem o resto do pacote byte a
byte (custom.xml, as outras propriedades do core e do app).

Nenhum documento real: tudo e' montado em memoria ou em pasta temporaria.
"""

from __future__ import annotations

import contextlib
import io
import os
import zipfile

from ajudantes import (checa, checa_igual, drenar_eventos, pasta_temporaria, preparar_qt, resumir,
                       secao)
import fixtures_docx as fx

preparar_qt()

from PySide6.QtCore import Qt  # noqa: E402

from lxml import etree  # noqa: E402

from editdoc import configuracao  # noqa: E402
from editdoc.armazenamento import modelos as arm_modelos  # noqa: E402
from editdoc.formato_docx import metadados  # noqa: E402
from editdoc.formato_docx.escritor import escrever, escrever_modelo  # noqa: E402
from editdoc.formato_docx.leitor import ler  # noqa: E402
from editdoc.interface import dialogos_modais  # noqa: E402
from editdoc.interface.dialogo_informacoes import DialogoInformacoes, formatar_data  # noqa: E402
from editdoc.interface.dialogo_modelos import DialogoModelos  # noqa: E402
from editdoc.interface.gerente import GerenteDeJanelas  # noqa: E402
from editdoc.modelo import modelos_prontos  # noqa: E402
from editdoc.modelo.documento import Documento, Paragrafo, Run, Tabela, paragrafos_de  # noqa: E402

CT_DOC = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CT_MODELO = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
PKG_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC = "http://purl.org/dc/elements/1.1/"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def como_dotx(docx: bytes) -> bytes:
    """O mesmo pacote com o documento principal declarado como modelo, como o Word grava."""
    partes = fx.partes_de(docx)
    ct = partes["[Content_Types].xml"].decode("utf-8")
    assert CT_DOC in ct
    partes["[Content_Types].xml"] = ct.replace(CT_DOC, CT_MODELO).encode("utf-8")
    return fx.montar(partes)


def tipo_do_documento(pacote: bytes) -> str | None:
    ct = etree.fromstring(fx.partes_de(pacote)["[Content_Types].xml"])
    for o in ct.iter("{%s}Override" % PKG_CT):
        if o.get("PartName") == "/word/document.xml":
            return o.get("ContentType")
    return None


def textos(doc: Documento) -> list[str]:
    return ["".join(r.texto for r in p.runs) for p in paragrafos_de(doc.paragrafos)]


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


def docx_simples(texto: str = "Texto do modelo.") -> bytes:
    return escrever(Documento(titulo="Modelo de teste", autor="Autora", paragrafos=[
        Paragrafo(runs=[Run(texto, negrito=True)]), Paragrafo(runs=[Run("Segundo parágrafo.")])]))


# -- modelos embutidos (sem Qt) -----------------------------------------------------------------

def testar_embutidos() -> None:
    secao("modelos embutidos: gerados por codigo, gravam e reabrem")
    ids = modelos_prontos.ids()
    checa_igual(ids, ("em_branco", "carta", "relatorio", "curriculo", "ata"),
                "os cinco modelos pedidos, nessa ordem")
    checa(all(d.nome and d.texto for d in modelos_prontos.MODELOS), "cada um tem nome e descricao")
    for id_ in ids:
        pronto = modelos_prontos.montar(id_)
        dados, avisos = escrever_modelo(pronto.documento)
        volta, _ = ler(dados)
        checa(tipo_do_documento(dados) == CT_MODELO, f"{id_}: grava com o tipo de conteudo de modelo")
        checa_igual(textos(volta), textos(pronto.documento), f"{id_}: o texto volta igual")
        checa(not [a for a in avisos if a.perde_ao_salvar], f"{id_}: nada se perde ao gravar")
        dados_docx = escrever(pronto.documento)
        checa(tipo_do_documento(dados_docx) == CT_DOC, f"{id_}: como .docx, o tipo e' de documento")
    try:
        modelos_prontos.montar("nao_existe")
        checa(False, "id desconhecido deveria levantar KeyError")
    except KeyError:
        checa(True, "id desconhecido levanta KeyError")

    carta = textos(modelos_prontos.montar("carta").documento)
    checa(any("Prezado(a)" in t for t in carta) and any(t.startswith("Atenciosamente") for t in carta),
          "a carta tem vocativo e despedida")
    rel = modelos_prontos.montar("relatorio")
    estilos = [p.estilo for p in rel.documento.paragrafos if isinstance(p, Paragrafo)]
    checa("Title" in estilos and "Subtitle" in estilos and "Heading1" in estilos
          and "Heading2" in estilos, "o relatorio tem titulo, subtitulo e dois niveis de secao")
    checa(rel.sumario_em is not None and not rel.documento.paragrafos[rel.sumario_em].runs,
          "o relatorio marca um paragrafo vazio para o sumario")
    cur = modelos_prontos.montar("curriculo").documento
    checa(any(p.numeracao == "marcadores" for p in cur.paragrafos if isinstance(p, Paragrafo)),
          "o curriculo tem marcadores")
    ata = modelos_prontos.montar("ata").documento
    tabelas = [b for b in ata.paragrafos if isinstance(b, Tabela)]
    checa(len(tabelas) == 1 and len(tabelas[0].linhas) == 4 and tabelas[0].linhas[0].cabecalho,
          "a ata tem o quadro de encaminhamentos com cabecalho")
    for id_ in ids:
        todo = " ".join(textos(modelos_prontos.montar(id_).documento))
        checa("�" not in todo and "Ã" not in todo, f"{id_}: textos com acentos certos")
    carta_a4 = modelos_prontos.montar("carta").documento.pagina
    carta_us = modelos_prontos.montar("carta", papel="Carta").documento.pagina
    checa(carta_a4.nome_do_papel() == "A4" and carta_us.nome_do_papel() == "Carta",
          "o papel das preferencias vale para o modelo")
    est = modelos_prontos.montar("carta", "Arial", 12).documento.estilos
    checa_igual(est.padrao_caractere.get("fonte"), "Arial", "a fonte das preferencias vale")

    secao("escrever_modelo: so' o tipo de conteudo muda")
    doc = Documento(titulo="T", paragrafos=[Paragrafo(runs=[Run("a")])],
                    criado_em="2026-01-01T00:00:00Z", modificado_em="2026-01-01T00:00:00Z")
    a, b = fx.partes_de(escrever(doc)), fx.partes_de(escrever_modelo(doc)[0])
    diferentes = [n for n in a if a[n] != b.get(n)]
    checa_igual(diferentes, ["[Content_Types].xml"], "so' o [Content_Types].xml difere")
    checa_igual(set(a), set(b), "as mesmas partes")


# -- pasta do usuario ---------------------------------------------------------------------------

def testar_pasta_do_usuario() -> None:
    secao("configuracao: pasta de modelos (padrao e Opcoes)")
    padrao = configuracao.pasta_de_modelos({})
    checa(padrao.name == "Modelos" and padrao.parent == configuracao.log_interno.pasta(),
          f"padrao: Modelos dentro dos dados do aplicativo: {padrao}")
    checa_igual(configuracao.padrao()["pasta_modelos"], "", "o padrao do config e' vazio")
    with pasta_temporaria() as pasta:
        escolhida = configuracao.pasta_de_modelos({"pasta_modelos": str(pasta)})
        checa_igual(escolhida, pasta, "a pasta das Opcoes vale")
        checa_igual(configuracao.pasta_de_modelos({"pasta_modelos": "   "}), padrao,
                    "so' espacos conta como vazio")
        ruins = {"pasta_modelos": "a\x00b"}
        checa_igual(configuracao.validar(ruins)["pasta_modelos"], "", "NUL no caminho volta ao padrao")
        checa_igual(configuracao.validar({"pasta_modelos": "x" * 1001})["pasta_modelos"], "",
                    "caminho longo demais volta ao padrao")
        checa_igual(configuracao.validar({"pasta_modelos": 5})["pasta_modelos"], "",
                    "tipo errado volta ao padrao")
        checa_igual(configuracao.validar({"pasta_modelos": str(pasta)})["pasta_modelos"], str(pasta),
                    "contraprova: caminho valido e' aceito")
        gravado = configuracao.gravar_preferencias({"pasta_modelos": str(pasta)})
        checa_igual(gravado["pasta_modelos"], str(pasta), "gravar_preferencias guarda a pasta")
        checa_igual(configuracao.pasta_de_modelos(), pasta, "e carregar a devolve")
        configuracao.gravar_preferencias({"pasta_modelos": ""})

    secao("armazenamento.modelos: a pasta e' dado")
    checa_igual(arm_modelos.listar("pasta/que/nao/existe"), [], "pasta inexistente: lista vazia")
    with pasta_temporaria() as pasta:
        bom = docx_simples()
        (pasta / "Zeta.dotx").write_bytes(como_dotx(bom))
        (pasta / "alfa.DOTX").write_bytes(como_dotx(bom))
        (pasta / "comum.docx").write_bytes(bom)
        (pasta / "macro.dotm").write_bytes(b"x")
        (pasta / "~$alfa.dotx").write_bytes(b"x")
        (pasta / "vazio.dotx").write_bytes(b"")
        (pasta / "pasta.dotx").mkdir()
        (pasta / "sub").mkdir()
        (pasta / "sub" / "fundo.dotx").write_bytes(como_dotx(bom))
        nomes = [m.nome for m in arm_modelos.listar(pasta)]
        checa_igual(nomes, ["alfa", "Zeta"],
                    "so' .dotx comuns e nao vazios, ordem sem diferenca de caixa, sem subpasta")
        antes = arm_modelos.LIMITE_MODELOS
        try:
            arm_modelos.LIMITE_MODELOS = 3
            for i in range(10):
                (pasta / f"m{i}.dotx").write_bytes(como_dotx(bom))
            checa(len(arm_modelos.listar(pasta)) == 3, "no maximo LIMITE_MODELOS itens")
        finally:
            arm_modelos.LIMITE_MODELOS = antes
        antes = arm_modelos.LIMITE_BYTES
        try:
            arm_modelos.LIMITE_BYTES = 100
            checa_igual(arm_modelos.listar(pasta), [], "arquivo acima do limite de tamanho fica de fora")
        finally:
            arm_modelos.LIMITE_BYTES = antes


# -- abrir .dotx e Novo a partir de modelo ------------------------------------------------------

def testar_abrir_dotx() -> None:
    secao("abrir .dotx: documento novo baseado no modelo")
    configuracao.caminho().unlink(missing_ok=True)
    with pasta_temporaria() as pasta:
        dotx = pasta / "Oficio.dotx"
        dados = como_dotx(docx_simples("Texto do ofício."))
        dotx.write_bytes(dados)
        gerente = GerenteDeJanelas(configuracao.padrao())
        mensagens: list[str] = []
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            janela = gerente.abrir(str(dotx))
        checa(janela is not None and not mensagens, f"abriu sem recusa: {mensagens}")
        checa(janela.caminho is None, "o documento nao tem caminho: nao e' o modelo")
        checa(janela.caminho_chave() is None, "sem chave de caminho (abrir de novo faz outro novo)")
        checa(not janela.sujo(), "recem aberto, sem alteracao: fechar nao pergunta")
        checa("Texto do ofício." in janela.painel.toPlainText(), "o texto do modelo esta' na tela")
        checa("Oficio" in janela.windowTitle() and "*" not in janela.windowTitle(),
              f"o titulo cita o modelo, sem asterisco: {janela.windowTitle()}")
        checa(janela._criado_em is None, "a data de criacao do modelo nao vale para o documento novo")
        checa(configuracao.recentes() == [], "o .dotx nao entra nos arquivos recentes")
        outra = gerente.abrir(str(dotx))
        checa(outra is not None and outra is not janela and len(gerente.janelas()) == 2,
              "abrir o mesmo .dotx de novo cria outro documento novo")

        sugestoes: list[str] = []
        destino = pasta / "contrato.docx"
        with dialogos(pedir_salvar_arquivo=lambda _p, s: sugestoes.append(s) or str(destino)):
            janela.painel.insertPlainText("x")
            checa(janela.salvar(), "Salvar pergunta onde gravar o .docx")
        checa(len(sugestoes) == 1 and sugestoes[0].endswith(".docx") and "Oficio" not in sugestoes[0],
              f"a sugestao nao e' o nome do modelo: {sugestoes}")
        checa(tipo_do_documento(destino.read_bytes()) == CT_DOC,
              "o arquivo gravado e' .docx de verdade (tipo de documento, nao de modelo)")
        checa_igual(dotx.read_bytes(), dados, "o .dotx nao mudou")
        checa_igual(janela.caminho, destino, "depois de salvar o documento tem o caminho novo")
        fechar_tudo(gerente)

        secao("abrir .dotx: .dotm recusado, .dotx hostil vira mensagem")
        dotm = pasta / "Macros.dotm"
        dotm.write_bytes(b"x")
        mensagens.clear()
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            checa(gerente.abrir(str(dotm)) is None and len(mensagens) == 1
                  and ".dotm" in mensagens[0] and "macros" in mensagens[0],
                  ".dotm: recusado, citando as macros")
            for nome, parte in (("zip.dotx", b"nao e' zip"),
                                ("vazio.dotx", b"")):
                arquivo = pasta / nome
                arquivo.write_bytes(parte)
                mensagens.clear()
                checa(gerente.abrir(str(arquivo)) is None and len(mensagens) == 1,
                      f"{nome}: mensagem, sem janela")
        checa_igual(gerente.janelas(), [], "nenhuma janela sobrou das recusas")
        # Documento com macros num .dotx (vbaProject): abre sem as macros, com o aviso de sempre.
        partes = fx.partes_de(como_dotx(docx_simples()))
        partes["word/vbaProject.bin"] = b"macro"
        rels = partes["word/_rels/document.xml.rels"].decode("utf-8")
        partes["word/_rels/document.xml.rels"] = rels.replace(
            "</Relationships>", '<Relationship Id="rId90" Type="http://schemas.microsoft.com/office/'
            '2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>').encode("utf-8")
        com_macro = pasta / "ComMacro.dotx"
        com_macro.write_bytes(fx.montar(partes))
        janela = gerente.abrir(str(com_macro))
        checa(janela is not None and any(a.codigo == "MACROS" for a in janela.barra_aviso.avisos()),
              "macros dentro de um .dotx: o aviso MACROS, e elas nao voltam")
        fechar_tudo(gerente)


def testar_dotx_de_terceiros() -> None:
    secao("abrir .dotx: os limites da 0.1.39 valem (zip hostil, DOCTYPE, tamanho)")
    with pasta_temporaria() as pasta:
        gerente = GerenteDeJanelas(configuracao.padrao())
        mensagens: list[str] = []
        base = fx.partes_de(como_dotx(docx_simples()))
        casos = {}
        doc_xml = base["word/document.xml"].decode("utf-8")
        casos["doctype.dotx"] = fx.montar({**base, "word/document.xml": (
            '<?xml version="1.0"?><!DOCTYPE x [<!ENTITY e "boom">]>' + doc_xml.split("?>", 1)[1]
        ).encode("utf-8")})
        casos["traversal.dotx"] = fx.zip_com([(n, d) for n, d in base.items()]
                                             + [("../fora.txt", b"x")])
        for nome, conteudo in casos.items():
            arquivo = pasta / nome
            arquivo.write_bytes(conteudo)
            mensagens.clear()
            with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
                resultado = gerente.abrir(str(arquivo))
            checa(resultado is None and len(mensagens) == 1, f"{nome}: recusado com mensagem")
        antes = gerente.janelas()
        checa_igual(antes, [], "nenhuma janela vazia ficou para tras")
        # Arquivo grande demais pergunta antes (o mesmo aviso de qualquer arquivo).
        from editdoc.interface import gerente as modulo_gerente
        limite = modulo_gerente.LIMITE_ABRIR_BYTES
        try:
            modulo_gerente.LIMITE_ABRIR_BYTES = 100
            perguntas: list[str] = []
            grande = pasta / "grande.dotx"
            grande.write_bytes(como_dotx(docx_simples()))
            with dialogos(confirmar=lambda _p, _t, texto: perguntas.append(texto) or False):
                checa(gerente.abrir(str(grande)) is None and len(perguntas) == 1,
                      "modelo acima do limite: pergunta antes e respeita o Nao")
        finally:
            modulo_gerente.LIMITE_ABRIR_BYTES = limite
        # Nome de dispositivo e caractere de controle: o mesmo filtro do gerente.
        with dialogos(avisar=lambda _p, _t, texto: mensagens.append(texto)):
            mensagens.clear()
            checa(gerente.abrir("NUL.dotx") is None and len(mensagens) == 1,
                  "dispositivo do Windows com extensao .dotx: recusado")


def testar_novo_a_partir_de_modelo() -> None:
    secao("Novo a partir de modelo: embutidos")
    gerente = GerenteDeJanelas(configuracao.padrao())
    for descricao in modelos_prontos.MODELOS:
        janela = gerente.novo_de_modelo_embutido(descricao.id)
        checa(janela is not None and janela.caminho is None and not janela.sujo(),
              f"{descricao.id}: janela nova, sem caminho e sem alteracao")
        checa(descricao.nome.lower() in janela.windowTitle().lower(),
              f"{descricao.id}: o titulo cita o modelo ({janela.windowTitle()})")
    carta = gerente.janelas()[1]
    checa("Prezado(a)" in carta.painel.toPlainText(), "a carta abriu com o texto de exemplo")
    checa(not carta.painel.documento_corpo().isUndoAvailable(),
          "desfazer nao desmonta o modelo recem aberto")
    relatorio = gerente.janelas()[2]
    from editdoc.edicao import sumario as ed_sumario
    achados = ed_sumario.sumarios(relatorio.painel.documento_corpo())
    checa(len(achados) == 1, "o relatorio tem o sumario como campo")
    texto = relatorio.painel.toPlainText()
    checa("Introdução" in texto and "Sumário" in texto, "o sumario lista os titulos")
    checa(relatorio.painel.total_de_paginas() >= 3, "capa, sumario e corpo em paginas separadas "
          f"({relatorio.painel.total_de_paginas()})")
    perguntas: list[str] = []
    with dialogos(pedir_descartar=lambda *_a: perguntas.append("x") or "descartar"):
        for janela in gerente.janelas():
            janela.close()
    checa(not perguntas, "fechar um modelo recem aberto nao pergunta se salva")
    drenar_eventos()

    avisos: list[str] = []
    with dialogos(avisar=lambda _p, _t, texto: avisos.append(texto)):
        checa(gerente.novo_de_modelo_embutido("inexistente") is None and len(avisos) == 1,
              "modelo embutido que nao existe: aviso, sem janela")

    secao("Novo a partir de modelo: papel e fonte das preferencias")
    cfg = configuracao.padrao()
    cfg.update(papel_padrao="Carta", fonte_padrao="Arial", tamanho_padrao=13)
    gerente = GerenteDeJanelas(cfg)
    janela = gerente.novo_de_modelo_embutido("carta")
    checa_igual(janela.painel.layout_pag.pagina_arquivo.nome_do_papel(), "Carta",
                "o modelo nasce no papel da preferencia")
    fechar_tudo(gerente)

    secao("Novo a partir de modelo: o dialogo (Arquivo > Novo a partir de modelo)")
    with pasta_temporaria() as pasta:
        configuracao.gravar_preferencias({"pasta_modelos": str(pasta)})
        da_proposta = como_dotx(docx_simples("Texto da proposta."))
        (pasta / "Proposta.dotx").write_bytes(da_proposta)
        (pasta / "Ata antiga.dotx").write_bytes(como_dotx(docx_simples("Texto da ata antiga.")))
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela = gerente.novo()
        chamadas: list[tuple] = []

        def escolher(valor):
            def pedir(_p, embutidos, usuario, pasta_):
                chamadas.append((embutidos, usuario, pasta_))
                return valor
            return pedir

        with dialogos(pedir_modelo=escolher(None)):
            checa(not janela.novo_de_modelo() and len(gerente.janelas()) == 1,
                  "cancelar o dialogo nao abre nada")
        embutidos, usuario, pasta_ = chamadas[0]
        checa_igual([m.nome for m in usuario], ["Ata antiga", "Proposta"],
                    "o dialogo recebe os .dotx da pasta do usuario")
        checa_igual(pasta_, pasta, "e a pasta configurada")
        checa_igual([d.id for d in embutidos], list(modelos_prontos.ids()), "e os embutidos")
        with dialogos(pedir_modelo=escolher(("embutido", "ata"))):
            checa(janela.novo_de_modelo(), "escolher um embutido")
        checa(len(gerente.janelas()) == 2 and "Participantes" in gerente.janelas()[1].painel.toPlainText(),
              "abriu a ata numa janela nova")
        with dialogos(pedir_modelo=escolher(("arquivo", usuario[1].caminho))):
            checa(janela.novo_de_modelo(), "escolher um .dotx do usuario")
        checa("Texto da proposta." in gerente.janelas()[2].painel.toPlainText(),
              "abriu o .dotx como documento novo")
        checa_igual((pasta / "Proposta.dotx").read_bytes(), da_proposta, "o .dotx continua igual")
        fechar_tudo(gerente)

        secao("o dialogo de modelos (widget)")
        dialogo = DialogoModelos(modelos_prontos.MODELOS, arm_modelos.listar(pasta), pasta)
        itens = [dialogo.lista.item(i).text() for i in range(dialogo.lista.count())]
        checa("Carta" in itens and "Proposta" in itens and "Modelos do EditDoc" in itens
              and "Seus modelos" in itens, f"lista os dois grupos: {itens}")
        checa_igual(dialogo.escolha(), ("embutido", "em_branco"), "abre com o primeiro modelo escolhido")
        checa(dialogo.botoes.button(dialogo.botoes.StandardButton.Ok).isEnabled(),
              "Criar habilitado num modelo")
        checa(dialogo.lista.item(0).data(Qt.ItemDataRole.UserRole) is None,
              "o cabecalho do grupo nao e' um modelo")
        vazio = DialogoModelos(modelos_prontos.MODELOS, [], pasta)
        itens = [vazio.lista.item(i).text() for i in range(vazio.lista.count())]
        checa("(nenhum modelo na sua pasta)" in itens, "sem .dotx do usuario, o dialogo avisa")
        configuracao.gravar_preferencias({"pasta_modelos": ""})

    secao("menu Arquivo e comandos")
    gerente = GerenteDeJanelas(configuracao.padrao())
    janela = gerente.novo()
    textos_menu = [a.text() for a in janela.botao_arquivo.menu().actions()]
    for esperado in ("Novo a partir de modelo...", "Salvar como modelo (.dotx)...",
                     "Informações do documento...", "Marcar como final"):
        checa(esperado in textos_menu, f"o menu Arquivo tem '{esperado}'")
    from editdoc.interface import comandos
    for id_ in ("novo_de_modelo", "salvar_como_modelo", "informacoes", "marcar_como_final"):
        checa(id_ in comandos.ARQUIVO, f"{id_} e' comando de arquivo")
    checa("*.dotx" in dialogos_modais.FILTRO_DOTX, "filtro do Salvar como modelo")
    fechar_tudo(gerente)

    secao("Opcoes: a pasta de modelos")
    from editdoc.interface.dialogo_opcoes import DialogoOpcoes
    dialogo = DialogoOpcoes({**configuracao.padrao(), "pasta_modelos": "C:\\Meus Modelos"})
    checa_igual(dialogo.valores()["pasta_modelos"], "C:\\Meus Modelos", "o dialogo devolve a pasta")
    with dialogos(escolher_pasta=lambda _p, _atual: "C:\\Outra"):
        dialogo.botao_pasta.click()
    checa_igual(dialogo.valores()["pasta_modelos"], "C:\\Outra", "Procurar... troca a pasta")
    with dialogos(escolher_pasta=lambda _p, _atual: None):
        dialogo.botao_pasta.click()
    checa_igual(dialogo.valores()["pasta_modelos"], "C:\\Outra", "cancelar o Procurar mantem a pasta")


def testar_salvar_como_modelo() -> None:
    secao("Salvar como modelo (.dotx)")
    with pasta_temporaria() as pasta:
        configuracao.gravar_preferencias({"pasta_modelos": str(pasta / "meus modelos")})
        docx = pasta / "origem.docx"
        original = docx_simples("Corpo do contrato.")
        docx.write_bytes(original)
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela = gerente.abrir(str(docx))
        janela.painel.insertPlainText("novo ")
        sugestoes: list[str] = []
        alvo = pasta / "meus modelos" / "Contrato.dotx"
        with dialogos(pedir_salvar_modelo=lambda _p, s: sugestoes.append(s) or str(alvo)):
            checa(janela.salvar_como_modelo(), "salvou o modelo")
        checa((pasta / "meus modelos").is_dir(), "a pasta de modelos foi criada")
        checa(sugestoes and sugestoes[0].startswith(str(pasta / "meus modelos"))
              and sugestoes[0].endswith("origem.dotx"),
              f"o dialogo sugere a pasta de modelos e o nome do documento: {sugestoes}")
        dados = alvo.read_bytes()
        checa(tipo_do_documento(dados) == CT_MODELO, "o arquivo tem o tipo de conteudo de modelo")
        modelo, _ = ler(dados)
        checa(any("novo" in t and "Corpo do contrato." in t for t in textos(modelo)),
              "leva o texto da tela, inclusive o que ainda nao foi salvo")
        checa(janela.caminho == docx.resolve() and janela.sujo(),
              "o documento continua com o mesmo caminho e o mesmo estado (e' uma copia)")
        checa("Salvo" not in janela.statusBar().currentMessage()
              and "Modelo salvo" in janela.statusBar().currentMessage(),
              "mensagem na barra de status")
        checa_igual(docx.read_bytes(), original, "o .docx de origem nao mudou")
        with dialogos(pedir_salvar_modelo=lambda _p, _s: None):
            checa(not janela.salvar_como_modelo(), "cancelar nao grava")
        # Volta: o modelo abre como documento novo.
        nova = gerente.abrir(str(alvo))
        checa(nova is not None and nova.caminho is None and "novo" in nova.painel.toPlainText(),
              "o modelo salvo abre como documento novo")
        # Falhas: destino impossivel e perda de recurso pedem confirmacao, sem excecao.
        avisados: list[str] = []
        with dialogos(pedir_salvar_modelo=lambda _p, _s: str(pasta / "nao" / "existe" / "x.dotx"),
                      avisar=lambda _p, _t, texto: avisados.append(texto)):
            checa(not janela.salvar_como_modelo() and len(avisados) == 1,
                  "pasta inexistente: aviso ao usuario, sem excecao")
        # Por cima de um modelo existente: troca atomica, o antigo so' some no fim.
        alvo.write_bytes(b"antigo")
        with dialogos(pedir_salvar_modelo=lambda _p, _s: str(alvo)):
            checa(janela.salvar_como_modelo(), "salvar por cima de um modelo existente")
        checa(alvo.read_bytes()[:2] == b"PK", "o modelo antigo foi substituido por inteiro")
        fechar_tudo(gerente)
        configuracao.gravar_preferencias({"pasta_modelos": ""})

        secao("Salvar como modelo: documento sem caminho, e a pasta padrao")
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela = gerente.novo_de_modelo_embutido("curriculo")
        sugestoes.clear()
        with dialogos(pedir_salvar_modelo=lambda _p, s: sugestoes.append(s) or str(pasta / "cv.dotx")):
            checa(janela.salvar_como_modelo(), "um documento novo tambem vira modelo")
        checa(sugestoes[0].endswith("Modelo.dotx")
              and os.path.dirname(sugestoes[0]) == str(configuracao.pasta_de_modelos()),
              f"sem caminho: sugere 'Modelo.dotx' na pasta de modelos padrao: {sugestoes}")
        modelo, _ = ler((pasta / "cv.dotx").read_bytes())
        checa(any("Objetivo" in t for t in textos(modelo)), "o modelo tem o conteudo do documento")
        fechar_tudo(gerente)


# -- propriedades do documento ------------------------------------------------------------------

def parte(docx: bytes, nome: str) -> bytes:
    return fx.partes_de(docx)[nome]


def c14n(dados: bytes) -> bytes:
    return etree.tostring(etree.fromstring(dados), method="c14n")


def testar_propriedades_sem_qt() -> None:
    secao("propriedades: ler do pacote do Word")
    docx = fx.docx_com_pacote_do_word()
    modelo, _ = ler(docx)
    p = metadados.ler(modelo.pacote, modelo.titulo, modelo.autor, modelo.criado_em, modelo.modificado_em)
    checa_igual((p.titulo, p.assunto, p.autor, p.palavras_chave, p.categoria, p.empresa,
                 p.modificado_por),
                ("Relatório", "Assunto do relatório", "Fulana", "faturamento; 2026", "Interno",
                 "Empresa Exemplo", "Beltrano"), "campos do core.xml e do app.xml")
    checa_igual((p.criado_em, p.modificado_em), ("2026-01-02T03:04:00Z", "2026-02-03T04:05:00Z"),
                "as datas")
    vazio = metadados.ler(None)
    checa_igual((vazio.titulo, vazio.assunto, vazio.empresa), ("", "", ""), "sem pacote: tudo vazio")

    secao("propriedades: aplicar so' o que mudou, o resto volta como veio")
    novo = metadados.aplicar(modelo.pacote, {"assunto": "Assunto novo", "empresa": "Outra Empresa"})
    modelo.pacote = novo
    volta = fx.partes_de(escrever(modelo))
    core = etree.fromstring(volta["docProps/core.xml"])
    checa_igual(core.findtext("{%s}subject" % DC), "Assunto novo", "assunto novo no core.xml")
    checa_igual(core.findtext("{%s}keywords" % CP), "faturamento; 2026", "palavras-chave intactas")
    checa_igual(core.findtext("{%s}category" % CP), "Interno", "categoria intacta")
    checa_igual(core.findtext("{%s}lastModifiedBy" % CP), "Beltrano", "lastModifiedBy intacto")
    checa_igual(core.findtext("{%s}revision" % CP), "7", "revision intacta")
    app = etree.fromstring(volta["docProps/app.xml"])
    checa_igual(app.findtext("{%s}Company" % EP), "Outra Empresa", "empresa nova no app.xml")
    checa_igual(app.findtext("{%s}Manager" % EP), "Gerente", "Manager intacto")
    checa_igual(app.findtext("{%s}Template" % EP), "Normal.dotm", "Template intacto")
    checa_igual(app.findtext("{%s}Application" % EP), "EditDoc", "o aplicativo continua sendo o EditDoc")
    checa_igual(c14n(volta["docProps/custom.xml"]), c14n(fx.PROPRIEDADES.encode("utf-8")),
                "o custom.xml volta igual")
    checa_igual(c14n(volta["customXml/item1.xml"]), c14n(fx.ITEM_CUSTOM_XML.encode("utf-8")),
                "o customXml volta igual")
    sem_mudar = fx.partes_de(escrever(ler(docx)[0]))
    checa_igual(c14n(sem_mudar["docProps/app.xml"]).count(b"Empresa Exemplo"), 1,
                "contraprova: sem mudar nada, a empresa de origem fica")

    secao("propriedades: campo vazio tira o elemento; texto hostil e' limpo")
    modelo, _ = ler(docx)
    modelo.pacote = metadados.aplicar(modelo.pacote, {"categoria": "", "assunto": "x\x00y\x01z\nw"})
    core = etree.fromstring(fx.partes_de(escrever(modelo))["docProps/core.xml"])
    checa(core.find("{%s}category" % CP) is None, "categoria vazia: o elemento sai")
    checa_igual(core.findtext("{%s}subject" % DC), "xyz w", "caractere de controle e quebra de linha saem")
    checa_igual(metadados.limpar_texto("a" * 5000, "assunto"), "a" * 1000, "teto de 1000 caracteres")
    checa_igual(len(metadados.limpar_texto("a\n" * 5000, "comentarios")), 8000, "comentarios ate' 8000")
    checa_igual(metadados.limpar_texto("a\nb", "comentarios"), "a\nb", "comentarios guardam as quebras")
    checa_igual(metadados.limpar_texto("\ud800x\ufffe"), "x", "substituto solto e U+FFFE saem")
    try:
        metadados.aplicar(modelo.pacote, {"titulo": "x"})
        checa(False, "titulo nao passa por aplicar")
    except KeyError:
        checa(True, "titulo e autor nao passam por aplicar (vem do Documento)")

    secao("propriedades: documento sem core.xml nem app.xml (criado no EditDoc)")
    doc = Documento(titulo="Novo", autor="Eu", paragrafos=[Paragrafo(runs=[Run("a")])])
    doc.pacote = metadados.aplicar(None, {"assunto": "S", "palavras_chave": "a; b", "comentarios": "linha 1\nlinha 2",
                                         "categoria": "C", "empresa": "E"})
    partes = fx.partes_de(escrever(doc))
    core = etree.fromstring(partes["docProps/core.xml"])
    checa_igual((core.findtext("{%s}title" % DC), core.findtext("{%s}creator" % DC),
                 core.findtext("{%s}subject" % DC), core.findtext("{%s}keywords" % CP),
                 core.findtext("{%s}category" % CP)), ("Novo", "Eu", "S", "a; b", "C"),
                "titulo e autor do documento mais as propriedades novas")
    checa_igual(core.findtext("{%s}description" % DC), "linha 1\nlinha 2", "comentarios (description)")
    checa(core.find("{http://purl.org/dc/terms/}created") is not None
          and core.find("{http://purl.org/dc/terms/}modified") is not None, "datas gravadas")
    checa_igual(etree.fromstring(partes["docProps/app.xml"]).findtext("{%s}Company" % EP), "E",
                "empresa no app.xml")
    relido, _ = ler(escrever(doc))
    p = metadados.ler(relido.pacote, relido.titulo, relido.autor)
    checa_igual((p.assunto, p.palavras_chave, p.comentarios, p.categoria, p.empresa),
                ("S", "a; b", "linha 1\nlinha 2", "C", "E"), "tudo volta na releitura")

    secao("propriedades: o .docx gravado e' integro (validador e conferencia)")
    from editdoc.formato_docx import conferencia
    modelo, _ = ler(docx)
    modelo.pacote = metadados.aplicar(modelo.pacote, {"assunto": "Y", "empresa": "Z"})
    dados = escrever(modelo)
    conferencia.conferidor(modelo)(dados)
    checa(True, "a conferencia pos-gravacao passa")
    with zipfile.ZipFile(io.BytesIO(dados)) as z:
        checa(z.testzip() is None, "zip integro")


def testar_final_sem_qt() -> None:
    secao("marcado como final: custom.xml")
    docx = fx.docx_com_pacote_do_word()
    modelo, _ = ler(docx)
    checa(not metadados.marcado_como_final(modelo.pacote), "um documento comum nao e' final")
    marcado = metadados.definir_final(modelo.pacote, True)
    checa(metadados.marcado_como_final(marcado), "definir_final(True) marca")
    modelo.pacote = marcado
    custom = etree.fromstring(fx.partes_de(escrever(modelo))["docProps/custom.xml"])
    props = {p.get("name"): p for p in custom}
    checa("Cliente" in props and "_MarkAsFinal" in props, "a propriedade do Word fica, a marca entra")
    final = props["_MarkAsFinal"]
    checa(final.get("fmtid") == "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" and final.get("pid") == "3"
          and final[0].text == "true" and final[0].tag.endswith("}bool"),
          "como o Word grava: fmtid, pid seguinte e vt:bool true")
    checa_igual(props["Cliente"][0].text, "Hospital Exemplo", "a propriedade de antes intacta")
    relido, _ = ler(escrever(modelo))
    checa(metadados.marcado_como_final(relido.pacote), "a marca volta na releitura")
    desmarcado = metadados.definir_final(relido.pacote, False)
    checa(not metadados.marcado_como_final(desmarcado), "definir_final(False) tira")
    relido.pacote = desmarcado
    custom = etree.fromstring(fx.partes_de(escrever(relido))["docProps/custom.xml"])
    checa_igual([p.get("name") for p in custom], ["Cliente"], "so' a marca sai; o resto fica")

    secao("marcado como final: sem custom.xml o programa cria um")
    doc = Documento(paragrafos=[Paragrafo(runs=[Run("a")])])
    doc.pacote = metadados.definir_final(None, True)
    dados = escrever(doc)
    partes = fx.partes_de(dados)
    checa("docProps/custom.xml" in partes, "custom.xml criado")
    ct = etree.fromstring(partes["[Content_Types].xml"])
    tipos = {o.get("PartName"): o.get("ContentType") for o in ct.iter("{%s}Override" % PKG_CT)}
    checa_igual(tipos.get("/docProps/custom.xml"), metadados.CT_CUSTOM, "com o Override certo")
    rels = etree.fromstring(partes["_rels/.rels"])
    checa(any(r.get("Type") == metadados.RT_CUSTOM and r.get("Target") == "docProps/custom.xml"
              for r in rels), "e a relacao do pacote")
    checa(metadados.marcado_como_final(ler(dados)[0].pacote), "abre de volta como final")
    checa(metadados.definir_final(None, False) is not None
          and not metadados.marcado_como_final(metadados.definir_final(None, False)),
          "desmarcar o que nunca foi marcado nao cria nada")
    # custom.xml ilegivel: o programa grava um novo em vez de perder a marca.
    quebrado = fx.com_parte(docx, "docProps/custom.xml", b"<nao fecha")
    modelo, avisos = ler(quebrado)
    modelo.pacote = metadados.definir_final(modelo.pacote, True)
    checa(metadados.marcado_como_final(ler(escrever(modelo))[0].pacote),
          "custom.xml ilegivel: a marca ainda assim e' gravada")
    # Word grava a marca como bool "false" quando a tira: nao e' final.
    falso = fx.PROPRIEDADES.replace("</Properties>", (
        '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="_MarkAsFinal">'
        '<vt:bool>false</vt:bool></property></Properties>'))
    modelo, _ = ler(fx.com_parte(docx, "docProps/custom.xml", falso.encode("utf-8")))
    checa(not metadados.marcado_como_final(modelo.pacote), "vt:bool false nao e' final")


def testar_informacoes_na_janela() -> None:
    secao("Arquivo > Informacoes na janela: grava so' o que mudou")
    with pasta_temporaria() as pasta:
        origem = pasta / "relatorio.docx"
        origem.write_bytes(fx.docx_com_pacote_do_word())
        gerente = GerenteDeJanelas(configuracao.padrao())
        janela = gerente.abrir(str(origem))
        mostradas = []

        def pedir(_p, atual):
            mostradas.append(atual)
            return None
        with dialogos(pedir_informacoes=pedir):
            checa(not janela.informacoes(), "cancelar nao muda nada")
        checa_igual((mostradas[0].titulo, mostradas[0].assunto, mostradas[0].empresa),
                    ("Relatório", "Assunto do relatório", "Empresa Exemplo"),
                    "o dialogo recebe as propriedades do arquivo")
        checa(not janela.sujo(), "cancelar nao deixa o documento alterado")

        def igual(_p, atual):
            return {"titulo": atual.titulo, "assunto": atual.assunto, "autor": atual.autor,
                    "palavras_chave": atual.palavras_chave, "comentarios": atual.comentarios,
                    "categoria": atual.categoria, "empresa": atual.empresa}
        with dialogos(pedir_informacoes=igual):
            checa(not janela.informacoes() and not janela.sujo(),
                  "OK sem mudar nada: nada muda e o documento nao fica alterado")

        def mudar(_p, atual):
            valores = igual(_p, atual)
            valores.update(titulo="Título novo", assunto="Assunto novo", empresa="  Empresa   Nova ",
                           comentarios="Primeira linha\nSegunda linha")
            return valores
        with dialogos(pedir_informacoes=mudar):
            checa(janela.informacoes(), "mudou")
        checa(janela.sujo(), "o documento fica alterado: Salvar grava")
        checa(janela.windowTitle().startswith("*"), "o titulo da janela mostra o asterisco")
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            janela.salvar()
        partes = fx.partes_de(origem.read_bytes())
        core = etree.fromstring(partes["docProps/core.xml"])
        app = etree.fromstring(partes["docProps/app.xml"])
        checa_igual((core.findtext("{%s}title" % DC), core.findtext("{%s}subject" % DC),
                     core.findtext("{%s}description" % DC)),
                    ("Título novo", "Assunto novo", "Primeira linha\nSegunda linha"),
                    "titulo, assunto e comentarios gravados")
        checa_igual(app.findtext("{%s}Company" % EP), "Empresa Nova", "empresa gravada, com os espacos arrumados")
        checa_igual(core.findtext("{%s}creator" % DC), "Fulana", "autor que nao mudou continua")
        checa_igual(core.findtext("{%s}keywords" % CP), "faturamento; 2026", "palavras-chave que nao mudaram")
        checa_igual(c14n(partes["docProps/custom.xml"]), c14n(fx.PROPRIEDADES.encode("utf-8")),
                    "custom.xml igual")
        checa(janela.propriedades().assunto == "Assunto novo", "a janela ja' mostra o novo")

        def autor(_p, atual):
            valores = igual(_p, atual)
            valores["autor"] = "Outra Pessoa"
            valores["categoria"] = ""
            return valores
        with dialogos(pedir_informacoes=autor):
            checa(janela.informacoes(), "mudar o autor e limpar a categoria")
        with dialogos(pedir_perda=lambda *_a: "salvar"):
            janela.salvar()
        core = etree.fromstring(fx.partes_de(origem.read_bytes())["docProps/core.xml"])
        checa_igual(core.findtext("{%s}creator" % DC), "Outra Pessoa", "autor gravado")
        checa(core.find("{%s}category" % CP) is None, "categoria vazia: o elemento sai")
        checa_igual(core.findtext("{%s}title" % DC), "Título novo", "o titulo anterior fica")
        fechar_tudo(gerente)

        secao("Arquivo > Informacoes: documento novo")
        janela = gerente.novo()
        with dialogos(pedir_informacoes=lambda _p, a: {**igual(_p, a), "titulo": "Meu doc",
                                                         "autor": "Eu", "assunto": "Teste"}):
            checa(janela.informacoes(), "documento novo aceita propriedades")
        destino = pasta / "novo.docx"
        with dialogos(pedir_salvar_arquivo=lambda _p, _s: str(destino)):
            checa(janela.salvar(), "e salva")
        core = etree.fromstring(fx.partes_de(destino.read_bytes())["docProps/core.xml"])
        checa_igual((core.findtext("{%s}title" % DC), core.findtext("{%s}creator" % DC),
                     core.findtext("{%s}subject" % DC)), ("Meu doc", "Eu", "Teste"),
                    "titulo, autor e assunto no arquivo novo")
        fechar_tudo(gerente)

    secao("o dialogo de informacoes (widget)")
    atual = metadados.Propriedades(titulo="T", assunto="A", autor="Au", palavras_chave="k",
                                   comentarios="c1\nc2", categoria="Ca", empresa="Em",
                                   modificado_por="Quem", criado_em="2026-01-02T03:04:00Z",
                                   modificado_em="2026-02-03T04:05:00Z")
    dialogo = DialogoInformacoes(atual)
    valores = dialogo.valores()
    checa_igual(valores, {"titulo": "T", "assunto": "A", "autor": "Au", "palavras_chave": "k",
                          "comentarios": "c1\nc2", "categoria": "Ca", "empresa": "Em"},
                "o dialogo devolve os campos como estao")
    dialogo.campo("assunto").setText("Novo")
    checa_igual(dialogo.valores()["assunto"], "Novo", "editar o campo muda o valor devolvido")
    checa_igual(dialogo.campo("titulo").maxLength(), 1000, "campo com teto de tamanho")
    checa_igual(formatar_data(None), "—", "sem data: travessao")
    checa(formatar_data("2026-01-02T03:04:00Z").count("/") == 2, "data formatada dd/mm/aaaa hh:mm")
    checa_igual(formatar_data("ontem"), "ontem", "texto que nao e' data fica como veio")


def main() -> int:
    testar_embutidos()
    testar_pasta_do_usuario()
    testar_abrir_dotx()
    testar_dotx_de_terceiros()
    testar_novo_a_partir_de_modelo()
    testar_salvar_como_modelo()
    testar_propriedades_sem_qt()
    testar_final_sem_qt()
    testar_informacoes_na_janela()
    return resumir()


if __name__ == "__main__":
    raise SystemExit(main())
