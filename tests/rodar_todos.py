"""Roda todas as suites e resume o resultado.

    .venv\\Scripts\\python.exe tests\\rodar_todos.py

Sem pytest, de proposito: cada suite roda num processo separado, entao um
travamento de Qt numa suite nao leva as outras junto.
"""

from __future__ import annotations

import os
import subprocess
import sys

AQUI = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(AQUI)

#: Teto por suite. Um dialogo modal aberto sem ninguem para clicar bloqueia
#: para sempre; sem o limite a rodada ficaria pendurada em vez de apontar a suite.
LIMITE_POR_SUITE_S = 180
#: Suites que medem tempo de proposito passam do teto comum: com o layout por trechos (0.1.31) a
#: de desempenho leva ~170 s nos nucleos P e o dobro se o Windows a poe nos nucleos E.
LIMITE_ESPECIAL_S = {"teste_desempenho.py": 480,
                     # 0.1.47: fuzz de comparar: ~80 s nos nucleos P, passou de 180 s com a maquina carregada
                     "teste_comparar.py": 420,
                     # 0.1.38: varre a tabela que atravessa a pagina em 14 posicoes, 3 vezes: 270 s
                     # nos nucleos P e o dobro nos E (a maquina compartilhada passou de 420 s)
                     "teste_paginacao_word.py": 900}

SUITES = [
    ("teste_base.py",
     "versao, configuracao, log e icone"),
    ("teste_modelo.py",
     "contagem de palavras e unidades, sem Qt"),
    ("teste_formatacao.py",
     "formatacao, listas e alinhamento: um passo de desfazer por comando"),
    ("teste_busca.py",
     "localizar e substituir: ida, volta, palavra inteira e sem loop"),
    ("teste_busca_avancada.py",
     "0.1.42: regex, ^p ^t ^l, realce com n de N, substituir tudo, cabecalho/rodape/notas e Ir para"),
    ("teste_estatisticas.py",
     "0.1.42: contar palavras (paginas, caracteres, paragrafos, linhas), selecao, barra de status"),
    ("teste_acessibilidade_doc.py",
     "0.1.45: verificar acessibilidade do documento, texto alternativo e decorativa"),
    ("teste_estrutura.py",
     "0.1.45: estrutura de topicos: recolher, promover, rebaixar e mover secoes no painel"),
    ("teste_faixa.py",
     "faixa: recolhimento de 1920 a 820 px e estado que acompanha o cursor"),
    ("teste_atalhos.py",
     "atalhos de teclado com teclas reais, nunca chamando o metodo"),
    ("teste_janela.py",
     "janela principal, contagem de palavras e autoverificacao do programa"),
    ("teste_idioma.py",
     "portugues do Brasil nos dialogos padrao do Qt"),
    ("teste_higiene.py",
     "sem eval/exec/pickle/shell=True; dependencias fixas; licenca"),
    ("teste_empacotamento.py",
     "build em cinco etapas; .spec aponta para o que existe"),
    ("teste_cli.py",
     "linha de comando: dispositivos do Windows recusados"),
    ("teste_instancia_unica.py",
     "instancia unica: a segunda entrega o caminho, a primeira recebe o sinal"),
    ("teste_gravacao.py",
     "gravacao atomica: falha injetada deixa o original intacto"),
    ("teste_associacao.py",
     "associar.ps1: BOM, OpenWithProgids e nenhum UserChoice"),
    ("teste_docx_modelo.py",
     "modelo -> .docx -> modelo: ida e volta, idempotencia e contraprova"),
    ("teste_docx_oraculo.py",
     "python-docx como oraculo de leitura: texto, formato, paragrafo e listas"),
    ("teste_docx_ordem.py",
     "ordem de pPr e rPr e xml:space, com sabotagens"),
    ("teste_docx_pacote.py",
     "integridade OPC: relacoes, tipos de conteudo e partes orfas"),
    ("teste_docx_qt.py",
     "ponte QTextDocument: ida e volta, sublinhado, listas e quebra de linha"),
    ("teste_seguranca.py",
     "arquivos hostis viram ErroDocx com codigo, em menos de 2 s"),
    ("teste_endurecimento.py",
     "0.1.39: zip corrompido, atributos e elementos demais, destino hostil, temporario plantado, abrir sem custo quadratico, mini-fuzz"),
    ("teste_odt.py",
     "0.1.42: exportar e abrir OpenDocument (.odt): pacote ODF 1.3, ida e volta, avisos, .odt hostil, janela"),
    ("teste_rtf.py",
     "exportar e abrir Rich Text Format (.rtf): ida e volta, RTF feito a mao, .rtf hostil, fuzz, janela"),
    ("teste_exportar_web.py",
     "exportar Pagina da web (.html) e Markdown (.md): escape, imagens inline, sem script, tabelas, listas, avisos, janela"),
    ("teste_pincel_colar.py",
     "pincel de formatacao (um e varios usos, desfazer em um passo) e colar especial (manter, mesclar, so' texto, HTML hostil)"),
    ("teste_documento.py",
     "janelas: abrir, editar, salvar, perda, falha de gravacao, recentes"),
    ("teste_paginas.py",
     "pagina, zoom e mapa folha-tela sem Qt; layout com Segoe UI: fronteiras, paginas estaveis, hit-test"),
    ("teste_folhas.py",
     "folhas em pixels: retangulo, margem sem tinta, cache igual ao quadro novo"),
    ("teste_regua.py",
     "regua: margens e recuos; arrastar um marcador e' um passo de desfazer"),
    ("teste_zoom.py",
     "zoom sem relayout, Ctrl+roda, barra de status e selecao por mouse em varias paginas"),
    ("teste_quebras.py",
     "Ctrl+Enter: quebra no .docx e na tela; sem aviso quando a quebra e' representada"),
    ("teste_layout.py",
     "papel, orientacao e margens no sectPr e na janela; mais de uma secao sem aviso (0.1.12)"),
    ("teste_tabelas.py",
     "tabelas: .docx com mesclas, oraculo, limites, Qt, paginas, Tab e comandos com desfazer"),
    ("teste_celulas_dividir.py",
     "0.1.41: dividir celulas em N colunas e M linhas: grade, gridSpan/vMerge, selecao, fuzz, desfazer e arquivo"),
    ("teste_tabela_layout.py",
     "layout da tabela: propriedades, autoajuste, distribuir, bordas, sombreamento, ordenar, aba contextual e dialogos"),
    ("teste_classificar.py",
     "0.1.48: classificar paragrafos e linhas de tabela (3 chaves, texto/numero/data, pt-BR, desfazer, arquivo)"),
    ("teste_formulas_tabela.py",
     "0.1.48: formulas de tabela (campo =): avaliador sem eval, fuzz, F9 pelo campos_calculados, arquivo"),
    ("teste_converter_tabela.py",
     "0.1.48: converter texto em tabela e tabela em texto: separadores, runs, ida e volta, desfazer, arquivo"),
    ("teste_imagens.py",
     "imagens: bytes intactos no .docx, avisos, zoom, alca, colar, dialogo e salvar"),
    ("teste_campos.py",
     "campos PAGE e NUMPAGES: formato, leitura, gravacao, oraculo, Qt e numero por pagina"),
    ("teste_objetos_opacos.py",
     "objetos opacos: caixa de texto, forma, grafico, SmartArt, OLE e equacao voltam iguais; apagar e desfazer"),
    ("teste_partes_pacote.py",
     "partes do pacote: customXml, custom.xml, fontTable, webSettings, notas e settings.xml voltam iguais"),
    ("teste_hiperlinks.py",
     "hiperlinks e marcadores: arquivo, Ctrl+K, Ctrl+clique (sem navegador), teclado e limites"),
    ("teste_campos_gerais.py",
     "campos TOC, REF, DATE, IF, XE e FORMTEXT preservados; apagar meio campo grava XML valido"),
    ("teste_sumario.py",
     "sumario: inserir, atualizar inteiro e numeros, um desfazer, salvar e reabrir, TOC do Word"),
    ("teste_legendas.py",
     "0.1.37: legendas (SEQ), indice de ilustracoes, referencia cruzada, F9, sumario com numero de lista, \\t, \\b"),
    ("teste_indice.py",
     "0.1.41: indice remissivo (XE e INDEX): marcar entrada, inserir, atualizar, F9, ordem, paginas, Word"),
    ("teste_citacoes.py",
     "citacoes: CITATION em ABNT, APA e numerico, fontes, inserir, editar, estilo, F9, desfazer, salvar e reabrir"),
    ("teste_bibliografia.py",
     "bibliografia: referencias ABNT/APA, fontes no customXml, Word, arquivo hostil, BIBLIOGRAPHY, F9"),
    ("teste_pagina_visual.py",
     "0.1.44: bordas de pagina, numeros de linha, marca d'agua, data e hora, campo e simbolo: modelo, .docx, tela, PDF, dialogos"),
    ("teste_temas.py",
     "0.1.48: aba Design, Temas, Cores e Fontes: theme1.xml, estilos que citam o tema, tela, desfazer, salvar, arquivo hostil, faixa"),
    ("teste_cor_pagina.py",
     "0.1.48: Cor da pagina (w:background): arquivo, tela (nunca PDF nem impressao), desfazer, gradiente preservado, tema"),
    ("teste_campos_completos.py",
     "campos2: entrada de sumario (TC \\f \\l), Marcar tudo, INDEX \\r \\p \\f \\e \\l \\g, DATE/TIME/IF/NUMWORDS no F9"),
    ("teste_mala_direta.py",
     "mala direta: fonte CSV e xlsx (limites, hostil), MERGEFIELD, visualizar, mesclar em documento novo, faixa"),
    ("teste_comparar.py",
     "0.1.43: Revisao > Comparar: diferencas como alteracoes controladas, aceitar/rejeitar todas, tabelas, limites, fuzz"),
    ("teste_cabecalho_rodape.py",
     "cabecalho e rodape: .docx, oraculo, limites, tela, edicao no lugar, desfazer e faixa"),
    ("teste_estilos.py",
     "estilos: heranca, styles.xml do Word ida e volta, Qt, aplicar, modificar, next, atalhos"),
    ("teste_listas.py",
     "listas: numbering.xml c14n, numeros do oraculo, validador, limites, tela, PDF, teclado e desfazer"),
    ("teste_listas_edicao.py",
     "0.1.41: editar a definicao da lista (formato, texto, recuos, fonte): abstrata, w:lvl remendado, desfazer, dialogo, janela"),
    ("teste_formatacao_preservada.py",
     "0.1.5: rPr/pPr sem perda (c14n), controles de conteudo, aparencia na tela, colar e Enter"),
    ("teste_formas.py",
     "0.1.45: Inserir formas e caixa de texto, Formatar forma, texto na forma, ordem, c14n, desfazer, PDF"),
    ("teste_equacoes.py",
     "equacoes: texto linear <-> OMML <-> pintura, linha de base, inserir e editar, c14n, revisoes, protecao, exportar"),
    ("teste_formas_galeria.py",
     "Formas 2: galeria de geometrias (136), ajustes hostis, ponta do balao, buracos, tons do cubo, forma desconhecida"),
    ("teste_formas_efeitos.py",
     "Formas 2: gradiente de duas cores, sombra externa, alinhamento vertical e margens do texto: XML, tela, dialogo, hostil"),
    ("teste_formas_grupos.py",
     "Formas 2: agrupar e desagrupar (wpg:wgp), Ctrl/Shift+clique, alinhar e distribuir, desfazer, arquivo, hostil"),
    ("teste_caixas_texto.py",
     "0.1.5: texto da caixa editavel no Choice e no Fallback, forma intacta, desfazer, so' leitura"),
    ("teste_imagens_vetoriais.py",
     "0.1.5: EMF, WMF, TIFF e SVG na tela; arquivo hostil vira quadro; vinculada nunca lida"),
    ("teste_estilos_referencias.py",
     "0.1.6: rStyle/pStyle sem definicao preservados, aparencia do latente, codigo do campo, faixas da tabela"),
    ("teste_comentarios.py",
     "0.1.6: comentarios: 4 partes c14n, respostas, resolvido, painel, Ctrl+Alt+M, apagar como o Word, limites"),
    ("teste_flutuantes.py",
     "0.1.7: objetos flutuantes na posicao da pagina, texto em volta, atras/frente, PDF, c14n, Delete e desfazer"),
    ("teste_cabecalho_por_pagina.py",
     "0.1.8: topo do corpo pelo cabecalho de cada pagina (primeira, par, impar): tela, PDF, clique e objetos"),
    ("teste_desempenho.py",
     "0.1.8: digitacao num manual pesado: conferencia dos floats, tiles por tecla, caches e p95 do gate"),
    ("teste_pintura_parcial.py",
     "0.1.15: a tecla refaz so' a parte da linha nos tiles; igual a' tela refeita, pixel a pixel"),
    ("teste_fidelidade.py",
     "0.1.16: arquivo sem styles.xml reabre com as mesmas paginas; conferencia da formatacao efetiva"),
    ("teste_paginacao_word.py",
     "0.1.17: paginacao do Word (linha da fonte, espaco somado, viuvas, keepNext, tabela); oraculo"),
    ("teste_trechos.py",
     "0.1.31: layout por trechos (padrao com tabela): as linhas e a pintura do layout do Qt"),
    ("teste_formulario.py",
     "0.1.32: formulario do Office: celula com estilo, altura da linha, maiusculas do estilo, controles"),
    ("teste_mover_redimensionar.py",
     "0.1.9: mover e redimensionar objetos (mouse, setas, dialogo), quebra de texto, linha <-> flutuante, cabecalho, VML"),
    ("teste_notas.py",
     "0.1.10: notas de rodape e de fim: c14n, numeracao, nota na pagina da referencia, edicao, PDF"),
    ("teste_secoes.py",
     "0.1.12: varias secoes: sectPr c14n, papel por folha, cabecalho herdado, PAGE, quebras, desfazer, PDF"),
    ("teste_colunas.py",
     "colunas iguais: folha = N paginas do Qt, tela, caret, clique, setas, notas, PDF, impressao"),
    ("teste_revisoes.py",
     "0.1.13: controle de alteracoes: c14n, validador, 4 modos, aceitar/rejeitar, edicao rastreada, PDF"),
    ("teste_galeria.py",
     "galeria e painel de estilos acompanham o cursor; faixa final sem corte em todas as abas"),
    ("teste_exibir.py",
     "Exibir: zoom por modo, folhas lado a lado, regua, marcas, navegacao; Layout do paragrafo"),
    ("teste_pdf.py",
     "exportar PDF: paginas e papel da tela, texto extraivel, rodape por folha, intervalo, cancelar"),
    ("teste_impressao.py",
     "imprimir em PdfFormat: intervalo, copias, papel, sem impressora, Ctrl+P e pre-visualizacao"),
    ("teste_recuperacao.py",
     "recuperacao automatica: copia, trava, queda real (processo morto), dialogo e salvar"),
    ("teste_preferencias.py",
     "Arquivo > Opcoes: validacao, gravacao, recentes, tema e efeito nas janelas"),
    ("teste_limites.py",
     "limites do M8: docDefaults na tela, tabela larga na margem, sem linha vazia antes da tabela"),
    ("teste_acessibilidade.py",
     "acessibilidade: nomes de todo controle, ordem de Tab, Alt/F10 e dicas, documento, contraste"),
    ("teste_ortografia.py",
     "0.1.36: corretor ortografico: w:lang/noProof, varredura incremental, sublinhado so' na tela, menu, F7, API do Windows"),
    ("teste_ortografia_partes.py",
     "corretor ortografico nas partes: cabecalho, rodape, notas, caixa de texto; F7 por todas as partes"),
    ("teste_modelos.py",
     "0.1.43: modelos .dotx: abrir como novo, salvar como modelo, Novo a partir de modelo, pasta do usuario, propriedades"),
    ("teste_protecao.py",
     "0.1.43: protecao de edicao (w:documentProtection) respeitada na tela, Editar mesmo assim, Marcar como final"),
    ("teste_autocorrecao.py",
     "0.1.48: AutoCorrecao ao digitar: lista, aspas, maiusculas, um Ctrl+Z por correcao, nao age em campo/link/protegido, dialogo"),
    ("teste_autotexto.py",
     "0.1.48: Partes Rapidas: salvar a selecao (JSON), inserir, excluir, nome + F3, menu da faixa, arquivo hostil, protegido"),
]


#: Segunda passada (0.1.31) com EDITDOC_TRECHOS=0, o layout do Qt em todo documento (o escape do
#: README): as suites que abrem documento com tabela. Sem a passada, o escape poderia quebrar sem
#: ninguem ver. So' roda quando a variavel nao veio de fora.
SEGUNDA_PASSADA_SEM_TRECHOS = ("teste_tabelas.py", "teste_paginacao_word.py", "teste_listas.py",
                               "teste_revisoes.py", "teste_flutuantes.py", "teste_pdf.py",
                               "teste_impressao.py", "teste_colunas.py", "teste_secoes.py",
                               "teste_notas.py", "teste_desempenho.py", "teste_formulario.py",
                               "teste_sumario.py", "teste_legendas.py", "teste_listas_edicao.py",
                               "teste_celulas_dividir.py", "teste_indice.py", "teste_campos_completos.py",
                               "teste_citacoes.py", "teste_bibliografia.py",
                               "teste_tabela_layout.py", "teste_mala_direta.py", "teste_comparar.py",
                               "teste_temas.py", "teste_cor_pagina.py",
                               "teste_classificar.py", "teste_formulas_tabela.py",
                               "teste_converter_tabela.py", "teste_equacoes.py")


def main() -> int:
    total_ok = total_falhas = 0
    quebradas: list[tuple[str, str]] = []

    ambiente = dict(os.environ)
    ambiente.setdefault("QT_QPA_PLATFORM", "offscreen")
    # Sem isto, print de caractere acentuado quebra no console do Windows.
    ambiente["PYTHONIOENCODING"] = "utf-8"
    ambiente["PYTHONPATH"] = RAIZ + os.pathsep + ambiente.get("PYTHONPATH", "")

    rodadas = [(a, d, ambiente) for a, d in SUITES]
    if "EDITDOC_TRECHOS" not in os.environ:
        sem_trechos = dict(ambiente, EDITDOC_TRECHOS="0")
        descricoes = dict(SUITES)
        rodadas += [(a, "[EDITDOC_TRECHOS=0] " + descricoes[a], sem_trechos)
                    for a in SEGUNDA_PASSADA_SEM_TRECHOS]
    for arquivo, descricao, ambiente in rodadas:
        caminho = os.path.join(AQUI, arquivo)
        if not os.path.isfile(caminho):
            print("%-24s AUSENTE  %s" % (arquivo, descricao))
            quebradas.append((arquivo, "arquivo de teste nao encontrado"))
            continue
        try:
            proc = subprocess.run([sys.executable, "-u", caminho],
                                  capture_output=True, text=True,
                                  errors="replace", env=ambiente, cwd=RAIZ,
                                  timeout=LIMITE_ESPECIAL_S.get(arquivo, LIMITE_POR_SUITE_S))
        except subprocess.TimeoutExpired as expirou:
            parcial = (expirou.stdout or "") + (expirou.stderr or "")
            print("%-24s  TRAVOU apos %ds  [PROBLEMA]  %s"
                  % (arquivo, LIMITE_ESPECIAL_S.get(arquivo, LIMITE_POR_SUITE_S), descricao))
            quebradas.append((arquivo, "A SUITE TRAVOU (dialogo modal?)\n"
                              + parcial))
            continue
        saida = proc.stdout + proc.stderr
        ok = saida.count("\n  OK   ")
        falhas = saida.count("\n  FALHA")
        total_ok += ok
        total_falhas += falhas
        estado = ("pulado" if ("PULADO:" in saida and not ok and not falhas)
                  else ("ok" if proc.returncode == 0 else "PROBLEMA"))
        print("%-24s %3d ok  %d falhas  [%-8s]  %s"
              % (arquivo, ok, falhas, estado, descricao))
        if proc.returncode != 0:
            quebradas.append((arquivo, saida))

    print("-" * 74)
    # Suite com problema tem de aparecer no resumo: um erro de sintaxe num teste
    # faz a suite nao rodar, e um resumo verde sobre zero verificacoes e' mentira.
    # Inclui a suite que falhou (codigo de saida != 0), a que travou e a que
    # nao existe: as tres tem o mesmo efeito no resumo.
    resumo = "TOTAL: %d verificacoes ok, %d falhas" % (total_ok, total_falhas)
    if quebradas:
        resumo += "  +  %d SUITE(S) COM PROBLEMA: %s" % (
            len(quebradas), ", ".join(a for a, _ in quebradas))
    print(resumo)
    for arquivo, saida in quebradas:
        print("\n===== saida de %s =====" % arquivo)
        print(saida[-4000:])
    return 1 if (total_falhas or quebradas) else 0


if __name__ == "__main__":
    sys.exit(main())
