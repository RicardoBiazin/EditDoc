# Notas da frente "formas" (para o orquestrador juntar)

Nada de versao, CHANGELOG, README nem CLAUDE.md foi tocado no branch `formas`. Abaixo, o texto pronto.
Arquivos novos: `editdoc/formato_docx/formas.py`, `editdoc/edicao/formas.py`,
`editdoc/interface/dialogo_forma.py`, `tests/teste_formas.py`. Registrado em `tests/rodar_todos.py`.
Tambem mudaram, de forma localizada: `formato_docx/flutuantes.py`, `formato_docx/avisos.py`,
`ponte_qt/flutuantes.py`, `interface/{atualizador,comandos,dialogo_caixa,faixa,janela_principal,painel_documento}.py`
e os textos esperados em `tests/teste_objetos_opacos.py` e `tests/teste_caixas_texto.py` (aviso das caixas).

## (a) Paragrafo para o CHANGELOG

### Formas e caixa de texto (Inserir > Formas)

- **Inserir**: o grupo Formas da aba Inserir tem o menu Formas (retângulo, retângulo arredondado,
  elipse, triângulo, triângulo retângulo, losango, pentágono, hexágono, setas para os quatro lados,
  estrela de 5 pontas, chaves, linha, seta de linha e seta dupla), o botão Caixa de Texto, Formatar Forma
  e o menu Ordem. A forma entra no cursor como o Word 2010+ grava (`mc:AlternateContent` > `w:drawing` >
  `wp:anchor` > `wps:wsp`, sem o Fallback de VML), flutuante na frente do texto (a caixa de texto, com
  quebra quadrada), selecionada e num passo de desfazer. Preenchimento e contorno vão explícitos no
  `wps:spPr`; a linha e as setas são conectores (`wps:cNvCnPr`) de altura zero.
- **Formatar forma** (botão, menu de contexto da forma selecionada): preenchimento (cor, sem
  preenchimento, transparência), contorno (cor, sem contorno, espessura, estilo e, nas linhas, as pontas
  de seta), rotação (múltiplos de 90° pelos botões ou valor livre) e espelho, texto alternativo
  (`descr` do `wp:docPr`) e ordem (Trazer para a frente, Enviar para trás, pelo `relativeHeight`).
  Posição, tamanho e quebra de texto seguem no diálogo "Posição e tamanho" da 0.1.9 e no arrasto.
  Só o que o usuário muda é regravado: o resto do XML volta igual (c14n), e a cor de tema continua de
  tema ao mexer só na transparência.
- **Texto na forma**: duplo clique ou Enter com a forma selecionada (ou Editar Texto) abre o diálogo de
  texto da caixa (0.1.5); escrever nele põe um `wps:txbx` na forma, que continua forma. Cancelar ou deixar
  vazio não mexe no documento. Linha, seta e chave não aceitam texto.
- **Pintura**: estrela de 5 pontas, chaves e pontas de seta (triângulo, seta, seta aberta, oval,
  losango) na tela, na impressão e no PDF.
- Limites: forma só em VML (Word 2007), grupo de formas e tela de desenho não são formatados (ficam
  preservados); o Fallback de VML de um objeto vindo do Word não é atualizado (o Word 2010+ lê o Choice);
  a chave é só traço; as pontas valem só para linhas; forma girada reserva o texto pelo retângulo que a
  contém (`wp:effectExtent`); sem WordArt, SmartArt, gráficos nem equações. O aviso das caixas de texto
  deixou de dizer que as formas não são editáveis.

## (b) Texto para o README

Em "Inserir", acrescentar:

> - **Formas e caixa de texto (0.1.45)**: Inserir > Formas (retângulo, retângulo arredondado, elipse,
>   triângulo, losango, pentágono, hexágono, setas, estrela de 5 pontas, chaves, linha, seta de linha) e
>   Caixa de Texto. A forma é flutuante, na frente do texto (a caixa, com quebra quadrada), e se move,
>   redimensiona e muda de quebra como qualquer objeto (arrasto, setas, "Posição e tamanho"). Formatar
>   Forma: preenchimento (cor, sem preenchimento, transparência), contorno (cor, espessura, estilo,
>   pontas de seta nas linhas), rotação (90° ou valor livre), espelho, texto alternativo e ordem (frente
>   e trás). Duplo clique ou Enter numa forma escreve texto dentro dela. Tudo é um passo de desfazer e
>   o que o EditDoc não entende do objeto fica como estava no arquivo.

Em "Limites", acrescentar:

> - Formas (0.1.45): forma só em VML (Word 2007), grupo de formas e tela de desenho abrem só para
>   leitura do XML (ficam preservados, sem Formatar forma); o Fallback de VML de um objeto do Word não é
>   atualizado ao formatar; a chave não tem preenchimento; as pontas de seta valem para linhas; forma
>   girada reserva o espaço do texto pelo retângulo que a contém; sem WordArt, SmartArt, gráficos nem
>   equações; a caixa de texto recém-inserida não abre o editor sozinha.

Substituir o item "Fora desta versão" (linhas 579-582) por:

> - Fora desta versão: revisão com controle de alterações, editar equações, gráficos e SmartArt (são
>   preservados, não editados; o texto das caixas de texto se edita desde a 0.1.5, e as formas simples
>   se inserem e se formatam desde a 0.1.45), seção contínua com colunas na tela (preservada no
>   arquivo), `.doc`, RTF e macros (nunca).

## (c) CLAUDE.md

Linha para a lista Estrutura (junto de `formato_docx/posicao.py` e `edicao/objetos.py`):

> - Formas e caixa de texto (0.1.45): `formato_docx/formas.py` (sem Qt: `TIPOS`, `criar` que fabrica o
>   `w:r` com `mc:AlternateContent`/`wp:anchor`/`wps:wsp`, `formato_de`, `aplicar`, `com_texto`),
>   `edicao/formas.py` (inserir e formatar num passo de desfazer, ordem z),
>   `interface/dialogo_forma.py` (só devolve o que mudou), `PainelDocumento.inserir_forma` e
>   `aplicar_formato_da_forma`; comandos `forma_<chave>`, `inserir_caixa_texto`, `formatar_forma`,
>   `editar_texto_forma`, `forma_para_frente`, `forma_para_tras` (nascem travados em documento protegido:
>   nenhum entra em `protecao.LEITURA`).

Linhas para a tabela de armadilhas:

| Assunto | Armadilha |
|---|---|
| Forma nova: XML | `formas.criar` grava só o Choice (`Requires="wps"`), sem `mc:Fallback`: o Word 2010+ e o leitor do EditDoc usam o Choice. Ordem dos filhos do `wp:anchor` (simplePos, positionH, positionV, extent, effectExtent, wrap*, docPr, cNvGraphicFramePr, graphic), do `wps:wsp` (cNvSpPr ou cNvCnPr, spPr, style, txbx, bodyPr) e do `wps:spPr` (xfrm, geometria, preenchimento, ln) é a do esquema: o Word recusa fora dela. A linha tem `cy="0"` e `wps:cNvCnPr`. |
| Formatar forma | `formas.aplicar` mexe só no que está em `escolha`; "só a transparência" mantém o elemento de cor (de tema, com `lumMod`) e acrescenta/troca o `a:alpha`; mudar a espessura de um contorno que vinha do `wps:style` grava o contorno explícito. `a:ln` reordena os filhos (fill, prstDash, headEnd, tailEnd). Rotação gira `a:xfrm rot` (60000 por grau) e refaz o `wp:effectExtent`; não muda o `wp:extent`. O `mc:Fallback` de VML vindo do Word só ganha o `z-index`. |
| Texto na forma | Forma sem `wps:txbx` é `tipo == "forma"` (nada de `caixas.analisar`); `dialogo_caixa.caixa_em` aceita também `formas.aceita_texto` (não conectores nem chaves) e `editar` trabalha sobre `formas.com_texto(original)`: cancelar ou texto vazio devolvem False sem tocar no documento. O objeto com `wps:txbx` passa a `caixa_de_texto` (classificação de `opacos.classificar`) sem mudar de geometria. |
| Seleção depois de desfazer | Ctrl+Z de um formato ou da inserção tira a seleção do objeto (o Qt devolve o cursor ao ponto da troca): o teste reseleciona com `_selecionar_objeto` antes de formatar de novo. |
| Faixa: Inserir | O grupo Formas é o primeiro a recolher na aba Inserir e Tabelas recolhe antes de Páginas: a 1600 px a aba não cabe expandida, e `teste_acessibilidade` espera o botão Quebra (grupo Páginas) com dica. Grupo ou botão novo nessa aba exige rever `LinhaDeGrupos(..., prioridade)`. |
| Aviso das caixas | O texto do aviso `CAIXA_DE_TEXTO` aparece em `teste_objetos_opacos.py` (duas vezes) e `teste_caixas_texto.py` (substrings "pode ser editado" e "não são editáveis"): mudou na 0.1.45. |
| Pintura | `star5`, `leftBrace` e `rightBrace` entram em `_caminho`; `_pintar_linha` desenha a linha e as pontas (`headEnd`/`tailEnd`, lidas em `Figura.seta_ini/seta_fim`). A chave é caminho aberto: sem preenchimento (nasce `noFill`). Nos testes de pixel a âncora fica no 2º parágrafo (o 1º é "Fim do documento." de `doc_do_corpo`): ler a posição por `pf.retangulo_de`, não por constante. |
