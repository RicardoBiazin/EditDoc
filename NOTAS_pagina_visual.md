# Notas da frente `pagina_visual` (para o merge)

Branch `pagina_visual`, escrita sobre a 0.1.42. Esta frente NÃO muda a versão nem o CHANGELOG, o
README e o CLAUDE.md: o texto pronto para colar está abaixo. Os comentários do código dizem "0.1.44"
(a versão que o merge deve ter, já que a main está na 0.1.43); troque se for outra.

Suíte nova: `tests/teste_pagina_visual.py` (registrada em `tests/rodar_todos.py`).

## (a) Parágrafo para o CHANGELOG

### Layout de página visual, Data e hora, Campo e Símbolo

**Bordas de página** (Layout > Plano de Fundo da Página > Bordas da Página): `w:pgBorders` lido,
pintado e gravado. O diálogo oferece Nenhuma, Caixa, Sombra, 3D e Personalizada, com estilo (linha
simples, grossa, dupla, tripla, pontilhada, tracejada, ondulada, relevo etc.), largura (1/4 a 6 pt),
cor, distância (0 a 31 pt), os quatro lados, medir a partir da borda da folha ou do texto, aparecer em
todas as páginas, só na primeira ou em todas menos a primeira, e aplicar à seção ou ao documento
inteiro. A pintura está na função única da folha (`vista_paginas.desenhar_folha` chama
`interface/decoracoes.py`): sai igual na tela, no PDF e na impressão. Estilo de arte do Word e lado
que o usuário não tocou voltam ao arquivo como estavam (`w:themeColor`, `w:display`, `w:zOrder`).
**Números de linha** (Layout > Configurar Página > Números de linha): Nenhum, Contínua, Reiniciar a
cada página ou seção, Suprimir no parágrafo atual (`w:suppressLineNumbers`) e Opções (início,
intervalo, distância, `w:lnNumType`), desenhados na margem esquerda. **Marca d'água** (Layout >
Plano de Fundo da Página): de texto (fonte, tamanho, cor, semitransparente, diagonal ou horizontal) ou
de imagem (PNG, JPEG; GIF e BMP viram PNG; escala e "descolorida"), gravada como o Word grava no
cabeçalho (`PowerPlusWaterMarkObject`, VML) em todas as variantes de cabeçalho; a marca de texto e a
de imagem que o Word gravou são lidas (antes saíam como retângulo prata e um aviso falso de caixa de
texto). **Inserir > Data e hora**: formatos em português (`dd/MM/yyyy`, por extenso, 24 h e am/pm) e
"Atualizar automaticamente", que grava um campo `DATE`/`TIME` com `\@ "formato"` e o resultado de
agora. **Inserir > Campo**: DATE, TIME, PAGE, NUMPAGES, NUMWORDS, FILENAME, AUTHOR e TITLE (com a opção
de caixa `\* Upper|Lower|FirstCap|Caps`), no mecanismo de campos que já existia; F9 (Atualizar campos)
recalcula também data, hora, palavras, arquivo, autor e título. **Inserir > Símbolo**: grade por bloco
do Unicode (só caractere que se escreve), código em hexadecimal, nome oficial, e os 16 últimos usados
(`simbolos_recentes` na configuração). Limites: ver README. Prova: `tests/teste_pagina_visual.py`
(369 verificações).

## (b) Texto para o README

**Layout de página visual**

- Bordas da Página: caixa, sombra, 3D ou por lado; estilo, largura, cor, distância; da borda da folha
  ou do texto; por seção. Sai na tela, no PDF e na impressão.
- Números de linha: contínua, por página ou por seção; início, intervalo e distância; parágrafo
  suprimido; na margem esquerda.
- Marca d'água de texto ou de imagem, gravada como o Word grava (a do Word também é lida).
- Data e hora (com atualização automática), Campo (DATE, TIME, PAGE, NUMPAGES, NUMWORDS, FILENAME,
  AUTHOR, TITLE) e Símbolo (Unicode por bloco, recentes).

Limites desta versão:

- Borda de arte do Word (maçãs, estrelas etc.) é preservada no arquivo, mas aparece na tela como linha
  simples; "Sombra" e "3D" são linhas simples com sombra cinza e relevo claro/escuro, não o desenho
  exato do Word.
- Com a borda medida a partir do texto, a linha cai ao redor do corpo e não inclui o cabeçalho e o
  rodapé (o Word pode incluí-los, conforme `w:pgBorders/@w:offsetFrom` e as margens).
- Bordas e números de linha mudam o `w:sectPr` da seção como o papel e as margens: não entram no
  desfazer (o documento fica "alterado"). Suprimir número de linha entra no desfazer.
- Números de linha: não numeram tabelas, notas, caixas de texto, cabeçalho e rodapé; a numeração vem
  do layout do Qt e pode divergir do Word em uma linha de quebra diferente.
- Marca d'água: entra no começo do primeiro parágrafo de cada variante de cabeçalho que aparece
  (padrão, primeira, pares); variantes criadas depois não a recebem; trocar a marca troca a de todos
  os cabeçalhos. A marca de imagem lida do Word mantém a imagem original, mas o diálogo pede a imagem
  de novo para trocá-la. Tamanho fixo da fonte é gravado em `font-size` (o "automático" é `1pt`, como o
  Word); o desenho é aproximado (o texto se ajusta à largura da forma).
- Data e hora: o idioma é sempre português do Brasil; a hora do campo só se atualiza no F9 ou ao abrir
  no Word (o EditDoc não recalcula sozinho). `NUMWORDS` conta as palavras do corpo (como o contador da
  barra de status). `FILENAME`, `AUTHOR` e `TITLE` usam o nome do arquivo e os metadados da janela.
- Símbolo: não há mudança de fonte por símbolo (o caractere entra com o formato do vizinho); sem
  Alt+código; a grade tem os blocos listados em `modelo/simbolos.py`, não todo o Unicode.

## (c) Para o CLAUDE.md

Linha para a lista de Estrutura:

```
- Layout de página visual (0.1.44): `modelo/pagina_visual.py` (bordas, números de linha, marca d'água:
  valores e geometria, sem Qt), `modelo/data_hora.py` (imagem de data em português, instruções
  `DATE \@`, resultado dos campos), `modelo/simbolos.py`, `formato_docx/pagina_visual.py`
  (`w:pgBorders`, `w:lnNumType`, `w:suppressLineNumbers`, desenho `PowerPlusWaterMarkObject`),
  `ponte_qt/pagina_visual.py` (pintura das bordas e dos números), `interface/decoracoes.py`
  (chamada pela `desenhar_folha` e pelo `paintEvent`), `edicao/pagina_visual.py`,
  `interface/dialogo_pagina_visual.py`, `interface/pagina_visual_janela.py`; testes em
  `tests/teste_pagina_visual.py`.
```

Linhas para a tabela de armadilhas:

| Assunto | Armadilha |
|---|---|
| bordas e números de linha | Vivem no `w:sectPr` da seção. `formato_docx/pagina_visual.aplicar` troca `Secao.original` E `Secao.extras` juntos (o escritor parte do `original`; a comparação do modelo olha os `extras`). Lado de borda que o usuário não tocou volta verbatim (arte, `themeColor`). `w:lnNumType/@w:start` é o número da primeira linha MENOS 1. |
| decorações na tela | O cache de tiles guarda só o corpo. Bordas e números de linha são pintados pelo `paintEvent` por cima dos tiles (`desenhar_decoracoes`) e pela `desenhar_folha` quando `corpo_recorte is None` (PDF, impressão, tela com seleção); nunca entram no cache. O plano de linhas é cacheado por (`doc.revision`, geração das seções, `pageCount`, `hb`, configs). |
| marca d'água | É um `ObjetoOpaco` de tipo `marca_dagua` no cabeçalho (`classificar` olha o id `PowerPlusWaterMarkObject*`). Texto: `v:textpath` pintado como `Figura` "wordart"; imagem: `v:imagedata` com relação e parte (o `GravadorOpacos` renumera rIds e Overrides). Z-index negativo = atrás do texto. O teste de pixel precisa pintar pela `impressao.pintar_pagina` (a `desenhar_folha` sozinha não pinta cabeçalho) e comparar com e sem a marca (o antisserrilhado do texto também é cinza). |
| campos de data e hora | Entram como `MarcaCampo` + resultado (como a mala direta), não como objeto de campo; só PAGE e NUMPAGES são objetos que mudam por página. O resultado é o de agora; só o F9 recalcula (`edicao/pagina_visual.atualizar_campos_simples`, chamado depois do `edicao/referencias.atualizar_campos`). |
| símbolos recentes | `simbolos_recentes` na configuração é lista de inteiros validada por `simbolos.recentes_validos`; `gravar_preferencias` não a toca. |
