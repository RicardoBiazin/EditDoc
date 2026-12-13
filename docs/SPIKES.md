# Spikes de viabilidade (antes do M1)

Feitos em 11/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13.14,
PySide6 6.11.2). O código está em `spikes/`, fora do pacote `editdoc/`: não entra
no `.exe` nem nos testes oficiais. Cada spike tem o seu `RESULTADO.md` com a tabela
completa e o roteiro das pendências manuais.

Reproduzir (a partir da raiz do repositório):

```
.venv\Scripts\python.exe -B spikes\pagina\testes_pagina.py
.venv\Scripts\python.exe -B spikes\docx\testes_docx.py
```

## Spike A: visão em páginas sobre QTextDocument

**Veredito: passa com ressalvas.** A arquitetura serve para paginar, medir fronteiras,
fazer hit-test, exportar, pré-visualizar e desfazer, com números. A pintura de um
quadro não fecha de forma estável.

| Critério | Resultado | Situação |
|---|---|---|
| C1 layout, edição e pintura | layout inicial 0,32 s (95 páginas); edição p95 13 a 26 ms; pintura p95 a 25% de 17 a 19 ms (limite 16) | **falha no limite**, varia entre rodadas |
| C2 fronteiras | 0 linhas cruzando em 100 edições; controle acusa 102 | passa |
| C3 hit-test | 3000 ida-e-volta, maior diferença 0 | passa |
| C4 seleção entre páginas | pixels azuis nas páginas 2 a 7; Ctrl+C igual; tabela colada mantém 3x3 | passa |
| C5 teclas mortas ABNT2, AltGr | não automatizável | **pendente manual** (roteiro em `spikes/pagina/RESULTADO.md`) |
| C6 desfazer | 50 operações; desfazer tudo gera HTML idêntico | passa |
| C7 WYSIWYG | 95 páginas na tela, na prévia e no PDF; 0,00% de pixels diferentes | passa |
| C8 cabeçalho e rodapé | 191 checagens sem erro; 0,21 ms por página | passa |
| C9 zoom | 0,04 ms, sem relayout | passa |
| C10 HiDPI | bordas em pixel inteiro; hit-test idêntico em DPR 1, 1,5 e 2 | passa |
| C11 tabela entre páginas | cabeçalho repete; 12 células divididas; Tab e clique na fronteira corretos | passa |
| C12 imagem grande | 3000 x 3000 px limitada a 605 x 605 px96 | passa |
| C13 ciclo de vida | 100 documentos por modo, sem falha nos modos de produção | passa |

### O que o spike mudou no desenho

1. **Pintura.** O custo cresce com os pixels visíveis, sobretudo em zoom alto e
   HiDPI. Um cache de imagem por página (invalidado na edição) é a saída provável,
   mas **não foi testado**. Fica como condição para o início do M3.
2. **Hit-test.** `QTextLayout.position()` é relativa dentro de célula de tabela:
   usar `blockBoundingRect` para as coordenadas. O `FuzzyHit` atravessa a fronteira
   de página, então o clique precisa ser restrito à página em que caiu.
3. **Qt não faz viúva nem órfã.** Medido: 15 órfãs e 13 viúvas em 95 páginas.
4. **Dispositivo destruído com `QPainter` ativo derruba o processo.** O dispositivo de
   layout precisa viver mais que o painel.
5. **Teclado de teste.** `QTest.keyClick` com acento insere o byte errado, e
   `keyClicks` com acento derruba o processo. Acento entra por `QKeyEvent` com `text()`.
6. **Testes de renderização de texto.** Em offscreen não há famílias de fonte (0
   contra 238 no Windows), e o texto vira caixas. Os testes visuais precisam carregar
   uma fonte com `QFontDatabase.addApplicationFont`.

### Decisão

Arquitetura aprovada para o M3, com a condição do cache de página. O M1 usa a visão
provisória sobre `QTextEdit`, como já estava no roteiro, então a falha de C1 não bloqueia o M1.

## Spike B: ida-e-volta .docx com lxml

**Veredito: passa com ressalvas.** Leitor e escritor próprios sobre `zipfile` e
`lxml` funcionam, com ida-e-volta exata do modelo e validação de ordem. A abertura
no Word não foi verificada, porque não há Word nesta máquina.

| Teste | Resultado |
|---|---|
| T1 ida-e-volta do modelo | 10 parágrafos, 15 runs, 0 avisos |
| T2 python-docx como oráculo (só leitura) | 155 verificações, 0 divergências |
| T3 ordem de filhos e `xml:space` | 0 violações; contraprovas acusam os dois defeitos sabotados |
| T4 integridade do pacote OPC | 8 partes, 5 alvos resolvidos; 3 contraprovas acusadas |
| T5 arquivos hostis | 16 casos com o código esperado; maior tempo 0,026 s |
| T6 QTextDocument | 12 de 12 campos sem perda na fixture |
| T7 desempenho | gravar 0,40 s, ler 0,15 s (meta 5 s); pico de RSS 80 MB sobre base de 34 MB |
| T8 idempotência | modelo e bytes idênticos na segunda ida |

Reexecutei a suíte: 39 verificações, 0 falhas, código 0.

### O que o spike mudou no desenho

1. **Qt não limpa sublinhado com `setFontUnderline(False)`.** O correto é
   `setUnderlineStyle(NoUnderline)`. O negrito em três estados (ligado, desligado,
   indefinido) sai de `hasProperty`, sem passar por HTML.
2. **Qt colapsa margens verticais para o maior valor** (16 px medidos). Se o Word
   soma, o layout diverge. Hipótese não verificada: fica como risco registrado.
3. **`xml:space` só é pego pelo validador de regras do Word.** Sabotado, o round-trip
   e o python-docx continuam passando. Por isso a suíte de gravação precisa do validador.
4. **No Windows, `zipfile` troca `\` por `/` em `ZipInfo.filename`.** O leitor valida
   `orig_filename`; sem isso uma barra invertida passaria.
5. **Runs vizinhos com a mesma formatação se fundem no Qt** (3 viram 2). A ida-e-volta
   compara o modelo normalizado, não a contagem de runs.

Não verificado: Word abrir sem reparo e sem Modo de Compatibilidade; numeração;
campos; imagens; paginação; estilos (fora do modelo ainda); `sectPr`, `tblPr` e styles.

### Decisão

Escritor e leitor próprios, como previsto, a partir do M2. Abrir a amostra no Word
continua como aceite manual.

## Correção feita no M2

A afirmação de que `setFontUnderline(False)` não limpa o sublinhado não se
reproduziu no PySide6 6.11.2: o merge com esse formato limpa o estilo. O que se
reproduz é outra coisa: texto inserido sem formato herda o sublinhado do vizinho.
A ponte usa `setUnderlineStyle(NoUnderline)` de forma explícita, o que vale nos
dois casos. Ver `tests/teste_docx_qt.py`.

## Gate do M3: cache de página e teto de zoom

Feito em 12/10/2026, na mesma máquina dos spikes (Windows 11, Python 3.13.14, PySide6 6.11.2,
`QT_QPA_PLATFORM=offscreen`, fonte Segoe UI, sem cabeçalho). Documento de 582 parágrafos, 95 páginas
A4 com margens Normal. O quadro é `viewport().grab()` do `PainelDocumento` de produção, um processo por
caso, DPR definido por `QT_SCALE_FACTOR`. Gate: p95 ≤ 16 ms em todos os cenários com cache.

**Veredito: PASSA, com o teto de zoom.** Com cache e teto, todos os cenários medidos ficam com p95 ≤ 16 ms
(pior caso: 12,2 ms, DPR 2 a 150%, troca de zoom, fonte de 14 pt). O que faz o gate passar é o teto; o
cache reduz o quadro quente de 3 a 13 ms para 0,2 a 5 ms e dá margem em DPR 2.

### O que foi medido e a decisão

1. **Sem teto, 400% não fecha.** Protótipo, pintura direta sem cache, sem teto: DPR 1,5 a 400% tem quadro
   quente p95 de 29,6 ms, rolagem de 54,3 ms e troca de zoom de 36,6 ms; DPR 2 a 400% tem quadro quente de
   69,7 ms. A causa: acima de uma certa escala de dispositivo, o Qt pinta o texto por caminho, e isso é
   muito mais caro que pelo cache de glifos. Com 11 pt, 400% em DPR 1 ainda passa (p95 de 2,6 a 6,7 ms, com cache e sem, medido antes do ajuste do teto).
2. **Teto de zoom = 300% de escala de dispositivo** (zoom × DPR ≤ 3). Em DPR 1, o zoom vai a 300%; em
   DPR 1,5, a 200%; em DPR 2, a 150%. Fonte de até 14 pt passa em todos os cenários. Fonte de 16 pt já
   não passa: digitação em 300% chega a 24 ms (p95), e 18 pt piora (81 ms). **Redução de escopo:** o
   pedido era 25% a 400%. O teto é o que o gate permite; a alternativa (400% com fonte de 14 pt) mede
   23 a 25 ms de digitação, e o plano pede explicitamente que o escopo seja reduzido e não o número
   maquiado.
3. **Cache de tiles: adotado.** Tiles de 256 px lógicos na coordenada da própria página, no DPR da tela,
   teto de 64 MB, LRU. Na edição, só sai do cache a faixa da linha alterada; se a altura total do
   documento mudou (Enter, quebra de linha, paginação), sai tudo de baixo. A invalidação roda na próxima
   pintura, com o layout já refeito (ver achado 5).
4. **Com teto, o cache não é o que decide o gate, mas melhora tudo que é quadro quente.** Em DPR 1 a 300%,
   o quadro quente cai de 5,6 para 0,7 ms. A digitação com cache fica igual ou um pouco pior em alguns
   casos (300%, 11 pt: 5,5 contra 4,7 ms), porque o tile da linha editada é refeito inteiro.

### Tabela (p95 em ms, 80 quadros por cenário; troca de zoom: 20 amostras)

| Tela | Zoom | Fonte | Cenário | Sem cache (p95, ms) | Com cache (p95, ms) |
|---|---|---|---|---|---|
| DPR 1 | 25% | 11 pt | quadro quente | 3.0 | 0.3 |
| DPR 1 | 25% | 11 pt | rolagem, 120 px por quadro | 3.9 | 1.2 |
| DPR 1 | 25% | 11 pt | digitar, uma letra por quadro | 2.9 | 1.9 |
| DPR 1 | 25% | 11 pt | digitar, Enter a cada 10 letras | 3.2 | 2.7 |
| DPR 1 | 25% | 11 pt | quadro frio, logo apos trocar o zoom | 2.9 | 2.8 |
| DPR 1 | 100% | 11 pt | quadro quente | 4.3 | 0.5 |
| DPR 1 | 100% | 11 pt | rolagem, 120 px por quadro | 4.0 | 0.5 |
| DPR 1 | 100% | 11 pt | digitar, uma letra por quadro | 4.2 | 0.8 |
| DPR 1 | 100% | 11 pt | digitar, Enter a cada 10 letras | 4.7 | 0.7 |
| DPR 1 | 100% | 11 pt | quadro frio, logo apos trocar o zoom | 3.6 | 3.9 |
| DPR 1 | 300% | 11 pt | quadro quente | 5.6 | 0.7 |
| DPR 1 | 300% | 11 pt | rolagem, 120 px por quadro | 5.6 | 2.2 |
| DPR 1 | 300% | 11 pt | digitar, uma letra por quadro | 4.7 | 5.5 |
| DPR 1 | 300% | 11 pt | digitar, Enter a cada 10 letras | 3.5 | 3.3 |
| DPR 1 | 300% | 11 pt | quadro frio, logo apos trocar o zoom | 3.2 | 3.2 |
| DPR 1 | 25% | 14 pt | quadro quente | 3.0 | 0.2 |
| DPR 1 | 25% | 14 pt | rolagem, 120 px por quadro | 3.2 | 1.1 |
| DPR 1 | 25% | 14 pt | digitar, uma letra por quadro | 2.6 | 1.9 |
| DPR 1 | 25% | 14 pt | digitar, Enter a cada 10 letras | 2.5 | 2.1 |
| DPR 1 | 25% | 14 pt | quadro frio, logo apos trocar o zoom | 2.9 | 2.4 |
| DPR 1 | 100% | 14 pt | quadro quente | 3.4 | 0.5 |
| DPR 1 | 100% | 14 pt | rolagem, 120 px por quadro | 3.8 | 0.5 |
| DPR 1 | 100% | 14 pt | digitar, uma letra por quadro | 4.0 | 0.8 |
| DPR 1 | 100% | 14 pt | digitar, Enter a cada 10 letras | 4.5 | 0.8 |
| DPR 1 | 100% | 14 pt | quadro frio, logo apos trocar o zoom | 3.7 | 4.0 |
| DPR 1 | 300% | 14 pt | quadro quente | 3.5 | 0.8 |
| DPR 1 | 300% | 14 pt | rolagem, 120 px por quadro | 3.7 | 1.9 |
| DPR 1 | 300% | 14 pt | digitar, uma letra por quadro | 4.5 | 6.4 |
| DPR 1 | 300% | 14 pt | digitar, Enter a cada 10 letras | 3.6 | 3.3 |
| DPR 1 | 300% | 14 pt | quadro frio, logo apos trocar o zoom | 3.1 | 3.1 |
| DPR 1,5 | 25% | 14 pt | quadro quente | 2.9 | 0.5 |
| DPR 1,5 | 25% | 14 pt | rolagem, 120 px por quadro | 3.5 | 1.5 |
| DPR 1,5 | 25% | 14 pt | digitar, uma letra por quadro | 3.3 | 1.8 |
| DPR 1,5 | 25% | 14 pt | digitar, Enter a cada 10 letras | 3.1 | 2.6 |
| DPR 1,5 | 25% | 14 pt | quadro frio, logo apos trocar o zoom | 3.2 | 3.1 |
| DPR 1,5 | 100% | 14 pt | quadro quente | 7.5 | 1.0 |
| DPR 1,5 | 100% | 14 pt | rolagem, 120 px por quadro | 7.3 | 1.2 |
| DPR 1,5 | 100% | 14 pt | digitar, uma letra por quadro | 7.9 | 1.7 |
| DPR 1,5 | 100% | 14 pt | digitar, Enter a cada 10 letras | 8.0 | 1.7 |
| DPR 1,5 | 100% | 14 pt | quadro frio, logo apos trocar o zoom | 7.1 | 7.2 |
| DPR 1,5 | 200% | 14 pt | quadro quente | 9.0 | 1.4 |
| DPR 1,5 | 200% | 14 pt | rolagem, 120 px por quadro | 7.8 | 3.2 |
| DPR 1,5 | 200% | 14 pt | digitar, uma letra por quadro | 9.5 | 7.2 |
| DPR 1,5 | 200% | 14 pt | digitar, Enter a cada 10 letras | 8.9 | 6.1 |
| DPR 1,5 | 200% | 14 pt | quadro frio, logo apos trocar o zoom | 7.0 | 6.9 |
| DPR 2 | 25% | 14 pt | quadro quente | 6.4 | 3.6 |
| DPR 2 | 25% | 14 pt | rolagem, 120 px por quadro | 6.8 | 5.0 |
| DPR 2 | 25% | 14 pt | digitar, uma letra por quadro | 6.4 | 4.5 |
| DPR 2 | 25% | 14 pt | digitar, Enter a cada 10 letras | 6.3 | 5.6 |
| DPR 2 | 25% | 14 pt | quadro frio, logo apos trocar o zoom | 7.0 | 6.8 |
| DPR 2 | 100% | 14 pt | quadro quente | 13.2 | 5.0 |
| DPR 2 | 100% | 14 pt | rolagem, 120 px por quadro | 12.3 | 4.6 |
| DPR 2 | 100% | 14 pt | digitar, uma letra por quadro | 12.2 | 4.8 |
| DPR 2 | 100% | 14 pt | digitar, Enter a cada 10 letras | 12.2 | 4.7 |
| DPR 2 | 100% | 14 pt | quadro frio, logo apos trocar o zoom | 11.8 | 12.0 |
| DPR 2 | 150% | 14 pt | quadro quente | 12.4 | 5.5 |
| DPR 2 | 150% | 14 pt | rolagem, 120 px por quadro | 14.9 | 7.5 |
| DPR 2 | 150% | 14 pt | digitar, uma letra por quadro | 14.3 | 11.7 |
| DPR 2 | 150% | 14 pt | digitar, Enter a cada 10 letras | 12.6 | 11.9 |
| DPR 2 | 150% | 14 pt | quadro frio, logo apos trocar o zoom | 11.5 | 12.2 |

Cenários: quadro quente (nada muda), rolagem com um passo de roda por quadro (120 px de tela, fixo),
digitar uma letra por quadro, digitar com Enter a cada 10 letras (muda a altura), e quadro frio logo após
trocar o zoom. A rolagem por passo fixo de 120 px é a da roda do Windows (3 linhas de 40 px, sem escala).

### Achados que mudaram o desenho

1. **Pintura de tile fora do corpo.** Um tile que cai só na margem tinha recorte vazio. `setClipRect` com
   retângulo vazio não recorta nada, e o Qt pintava a página inteira para descartar: 45 ms por tile, 140 ms
   por quadro frio em 100%. Corrigido: `desenhar_folha` sai sem pintar quando o recorte é vazio.
2. **Invalidação lia a altura antes do layout.** O sinal `contentsChange` dispara antes de o
   `QTextDocumentLayout` refazer o layout. Lida ali, a altura era a antiga, e a quebra de linha deixava tiles
   velhos na tela (medido: 15 mil pixels diferentes). Corrigido: a mudança é anotada e a invalidação roda na
   pintura seguinte. Teste: `tests/teste_folhas.py`, com contraprova.
3. **O protótipo do gate tinha esse erro**, então a primeira rodada do gate (feita no protótipo do spike)
   subestimou o custo do Enter. Por isso esta tabela é a refeita sobre o produto, e os números do protótipo
   não entram nela, salvo o item 1 (pintura direta sem cache, que não usa tiles).
4. **Teclado: o QTextEdit oculto não serve (opção a rejeitada).** Compartilhando o `QTextDocument`, o
   QTextEdit oculto troca o `pageSize` de (9072 × 14004) para (624 × -1) ao ser criado: o documento de 20
   páginas vira 1 página. A opção de teclado é a (b): controle próprio, com a API do QTextEdit (nomes e
   sinais), o que mantém as suítes M1 e M2 sem reescrever os comandos. Latência de tecla não foi o problema:
   300 teclas num QTextEdit oculto custam 0,21 ms cada.
5. **Quadro quente sem cache é barato em 11 pt** (3 a 6 ms com teto). O cache foi decidido pelo quadro
   quente e pela margem em DPR 2: a 100%, a digitação cai de 12,2 para 4,8 ms (p95).

### Limites registrados

- Fonte de 16 pt ou mais: em 300% a digitação passa de 16 ms (p95). O teto cobre fonte de até 14 pt. Um
  documento com 16 pt ou mais digita mais devagar em escalas altas: é o limite do Qt, não um defeito do
  cache.
- Medidas em offscreen, com a fonte Segoe UI. O custo de pintura no monitor real (com o DWM e a
  composição) não foi medido; a aparência final é pendência manual.
- A 400% com 11 pt, em DPR 1, o pior p95 é 6,7 ms (digitação): o teto não é necessário para esse caso. Se o orquestrador
  quiser 400% de volta para DPR 1 com 11 pt, a mudança é só `ESCALA_DISPOSITIVO_MAXIMA` em
  `editdoc/modelo/folhas.py`, com o aviso de fonte de 14 pt ou mais.

Dados brutos (JSON e log): pasta de rascunho do scratchpad, fora do repositório.

## Medições do M4 (tabelas e imagens)

Feitas no Qt 6.11.2, com o layout a 1440 dpi do produto, antes de fixar os limites.

| Medida | Resultado |
|---|---|
| Digitar numa célula, 50 x 5 | 5,8 ms por tecla (só o layout) |
| Digitar numa célula, 100 x 5 / 200 x 5 / 400 x 5 | 12,7 / 31,4 / 64,3 ms |
| Digitar numa célula, 100 x 20 (2000 células) | 85 ms |
| Digitar numa célula, 2000 x 5 (10000 células) | 731 ms |
| Digitar num parágrafo depois de tabela de 400 x 5 | 8 ms |

O custo é linear no número de células (cerca de 0,06 ms por célula): o Qt refaz a tabela
inteira a cada mudança. Daí o limite de 5000 células do leitor (cerca de 300 ms por tecla no
pior caso) e a pendência abaixo.

Outros fatos medidos, que decidiram o desenho:

- `insertTable` no meio de um bloco parte o bloco: o texto de antes fica acima e o de depois
  vai para o bloco que o Qt cria abaixo da tabela. Sempre há um bloco antes e um depois de cada
  tabela (inclusive entre duas tabelas seguidas e no começo de uma célula).
- Remover a tabela inteira (seleção do quadro) funde o bloco de cima com o de baixo.
- `insertRows` não copia o formato da célula; `insertColumns` copia o da vizinha e repete a
  largura da coluna da esquerda. Todos os comandos de grade entram no desfazer do documento.
- Depois de mudar a grade, a `QTextTableCell` antiga fica inválida: chamar `row()` nela derruba
  o processo (acesso inválido).
- Linha mais alta que a página: o Qt divide o conteúdo da célula entre as páginas; a linha de
  texto que não cabe desce com um deslocamento dentro do bloco (o retângulo do bloco cruza a
  divisa, a linha não).
- O Qt troca o recurso de imagem (bytes) pela imagem decodificada depois de desenhar: os bytes
  originais não podem ficar só no documento.
- `QTextDocument.loadResource` pode ser sobrescrito no PySide6 e é chamado para o recurso que
  falta (imagem colada de outra janela).
- A tabela colada só aparece em `rootFrame().childFrames()` depois do `endEditBlock`.

## Medições do M8 (polimento)

Feitas em 12/10/2026, Windows 11, Python 3.13, PySide6 6.11.2.

### Interface de texto acessível em Python

A ideia era expor a VistaPaginas ao leitor de tela como texto navegável:
`QAccessible.installFactory` com uma classe que herda de `QAccessibleWidget` e de
`QAccessibleTextInterface`, e `interface_cast(TextInterface)` devolvendo o ponteiro C++ da
parte de texto (`shiboken6.getCppPointer(self)[1]`: o Shiboken cria dois objetos C++
separados para a herança dupla, e devolver `self` daria o ponteiro errado). Conferido pelo
UIA de verdade (PowerShell com `System.Windows.Automation`, plataforma `windows`):

| Chamada do cliente UIA | Resultado |
|---|---|
| Nome, papel, `ValuePattern.Value` | funcionam |
| `TextPattern.DocumentRange.GetText(-1)` | funciona: devolve o texto do Python |
| `GetSupportedPatterns()` | **o processo cai**: "Fatal Python error: _PyThreadState_Attach: non-NULL old thread state" |

A causa: o PySide6 6.11.2 não exporta `QAccessibleTextInterface.selection()` nem
`attributes()` (puros no C++, com parâmetros de saída por ponteiro), nem `textAtOffset`. O
UIA chama esses métodos ao montar os padrões, a chamada cai no método puro sem implementação
em Python, e o interpretador quebra. Um leitor de tela (NVDA, Narrador) lista os padrões o
tempo todo. Decisão: sem `QAccessibleTextInterface`. O `PainelDocumento` é exposto por um
`QAccessibleWidget` em Python (sem a parte de texto) com papel `EditableText`, nome
"Documento: <arquivo>", descrição "Página X de Y" e valor = o parágrafo do cursor. Conferido
pelo mesmo UIA: aparece como `ControlType.Edit` com `ValuePattern`, o valor é o parágrafo,
`GetSupportedPatterns()` não derruba nada, e entre os 67 elementos da janela nenhum botão
ficou sem nome. Caminho para depois: um módulo em C++ (fora do escopo do projeto em Python)
ou uma versão do PySide que exporte os dois métodos.

### Pintura do cabeçalho e do rodapé fora do cache

O cabeçalho e o rodapé não entram no cache de tiles: são pintados em cada quadro, em cada
folha visível. Medido pelos critérios do Gate do M3 (p95 de 80 quadros, `viewport().grab()`
da janela de produção, Segoe UI, offscreen, `QT_SCALE_FACTOR` para o DPR), com a amostra do
M5 (capa, pares e ímpares, imagem e tabela no cabeçalho, "Página X de Y" no rodapé) de
2200 parágrafos, 94 páginas:

| Tela | Zoom | Faixas | Quadro quente | Rolagem | Digitar |
|---|---|---|---|---|---|
| DPR 1 | 25% | sem / com | 0,7 / 2,1 | 1,3 / 3,0 | 2,3 / 4,0 |
| DPR 1 | 100% | sem / com | 0,8 / 1,2 | 1,8 / 2,4 | 3,5 / 3,6 |
| DPR 1 | 300% (500 parágrafos) | sem / com | 1,2 / 1,6 | 2,1 / 2,8 | 5,0 / 4,7 |
| DPR 2 | 25% | sem / com | 6,5 / 6,9 | 6,8 / 7,5 | 6,9 / 7,8 |
| DPR 2 | 150% | sem / com | 8,8 / 8,7 | 9,4 / 10,4 | 10,0 / 11,7 |

(ms, p95.) O cabeçalho e o rodapé custam de 0 a 1,7 ms por quadro; o pior caso (DPR 2,
150%, digitando) fica em 11,7 ms, abaixo dos 16 ms. **Passa sem otimização.** O script de
medição ficou no rascunho, fora do repositório.

### Linha vazia antes da tabela

O limite registrado no M4 ("uma linha vazia aparece na tela antes de uma tabela no começo do
documento ou entre duas tabelas") não se reproduz no Qt 6.11.2: o bloco estrutural antes da
tabela informa altura de linha em `blockBoundingRect`, mas a tabela começa em y = 10 twips
(a borda) e duas tabelas seguidas se encostam (vão de 0 twip), tanto ao abrir quanto ao
inserir pela faixa. Travado em `tests/teste_limites.py`.

### docDefaults

O EditDoc gravava no `docDefaults` de todo documento novo o espaçamento do Word (8 pt depois,
1,08), mas a tela não o aplicava: o mesmo arquivo tinha parágrafos colados no EditDoc e
separados no Word. Desde a 0.1.0 a tela aplica o `docDefaults` fora das tabelas (no Word, o
"Table Grid" zera o espaçamento dentro da célula). A suíte inteira continuou passando com a
mudança (1665 verificações na hora da troca).

### O que ficou medido e não foi feito

- Altura de linha da tabela (`w:trHeight`): o Qt não tem altura mínima de linha. Aplicar
  exigiria preencher a célula (padding inferior) depois de cada layout, de novo a cada tecla:
  não é de baixo risco. Fica no arquivo, não na tela.
- Desfazer de estilo durante a edição do cabeçalho: o catálogo de estilos mora no formato do
  quadro raiz do corpo (o PySide não exporta `QAbstractUndoItem`), então o passo vai para a
  pilha do corpo e o parágrafo do cabeçalho para a pilha do cabeçalho. Juntar as pilhas é
  reescrever o desfazer; fica para depois.

## 0.1.7: objetos flutuantes e quebra de texto

Pergunta: como fazer o texto do corpo contornar um objeto flutuante no layout paginado sobre
`QTextDocument`, sem perder o gate do M3 (p95 de digitação ≤ 16 ms)?

### Caminhos considerados

| Caminho | Resultado |
|---|---|
| Layout próprio (`QAbstractTextDocumentLayout` em Python, linhas com `setLineWidth`) | Descartado: refazer tabelas, quadros, quebras e pintura em Python, com o gate em risco. |
| Recuos temporários por bloco (margem esquerda/direita e espaço antes) | Por bloco, não por linha (o parágrafo inteiro fica estreito), e a troca de formato entra no desfazer e no "alterado" (o mesmo arranjo frágil das listas da 0.1.4). |
| `QTextFrame` de verdade com FloatLeft/FloatRight | O quadro é conteúdo: muda posições, entra no texto extraído, no cursor, na busca e no desfazer. |
| **Float de objeto na linha** (`QTextCursor.insertImage(formato, FloatLeft)`): o caractere de objeto aponta, pelo `ObjectIndex`, para um `QTextFrame` sem conteúdo | **Escolhido.** É o mecanismo do próprio `QTextDocumentLayout` (C++): as linhas seguintes evitam o retângulo, linha a linha, e as que não cabem descem (`findY`). O tamanho é o `intrinsicSize` do nosso manipulador. |

### Medido (spike no Qt 6.11.2, 1440 dpi, documento de 40 parágrafos)

- Float de 3000 × 2000 twips no começo do parágrafo: as 8 primeiras linhas começam em
  x = 3000 com largura 6000; as seguintes voltam a x = 0 e 9000. Float da largura toda:
  a linha da âncora fica com largura 0 e o texto recomeça no pé do objeto.
- Digitar com o float no documento: 0,58 ms (p50) e 0,64 ms (p95) por tecla, sem pintura.
- Armadilha 1: escrever acima do parágrafo-âncora desloca o bloco sem refazer as linhas nem
  o float (o float ficou em y = 6526 com o bloco já em 8534). Por isso a conferência depois
  do layout (`Gerente.atualizar`).
- Armadilha 2: apagar o caractere do float deixa o retângulo antigo valendo, mesmo depois de
  refazer o layout inteiro (`markContentsDirty` do documento todo): o frame não é destruído
  porque o pai ainda estava ligado na hora da remoção. Inserir de novo um caractere com o
  `ObjectIndex` não é possível pelo `QTextCursor` (`insertText` o tira). Só o desfazer
  reinsere com o mesmo índice; dentro do grupo de desfazer o pai não está ligado e o Qt
  destrói o frame. Daí a cura: desfazer e refazer a última ação com a reserva zerada.
- Armadilha 3: dois floats no mesmo trecho não se somam; o segundo é empurrado para baixo
  (até de página) se não cabe na largura livre. Os objetos de um parágrafo viram no máximo
  dois floats, um por lado; se os lados se encontram, um só com a largura toda.
- Armadilha 4: `deleteChar` recusa o caractere com `ObjectIndex` (não é imagem): o painel
  apaga por seleção.

### Gate do M3 com objetos flutuantes

p95 de 80 teclas, cada uma com `viewport().grab()`, janela de produção, Segoe UI,
offscreen, DPR 1, 100%. A coluna 0.1.6 é o mesmo script sobre o código da 0.1.6 (extraído do
git para uma pasta temporária). Os dois documentos reais (um manual de 54 páginas com capa de
caixas de texto e imagens, e um capítulo de 4 páginas com faixa no cabeçalho) ficam fora do
repositório.

| Documento | Onde digita | 0.1.6 (ms) | 0.1.7 (ms) |
|---|---|---|---|
| 600 parágrafos, sem objetos | 1º parágrafo | 8,3 | 8,5 |
| 600 parágrafos, imagem à esquerda e caixa à direita | ao lado da imagem | 9,1 | 10,3 |
| idem | longe dos objetos | 5,9 | 6,1 |
| capítulo de 4 páginas (faixa e caixa no cabeçalho) | capa | 3,6 | 4,0 |
| idem | corpo | 3,5 | 4,1 |
| manual de 54 páginas (capa com 5 objetos) | parágrafo das âncoras | 24,4 | 27,8 |
| idem | sumário (página 2) | 29,4 | 27,2 |

O manual já passava do gate na 0.1.6 (o sumário com preenchimento de tabulação e o corpo
pesado); a 0.1.7 não muda isso (a diferença na capa é repintar a imagem da página inteira
nos tiles invalidados). O gate continua valendo para os documentos que passavam. Antes do
cache do plano de reserva, o Qt pedia o `intrinsicSize` 130 vezes por tecla (a cada
pintura do bloco) e o manual chegava a 46 ms.

## 0.1.8: digitação num documento real pesado e cabeçalho por página

Feito em 14/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6 6.11.2,
offscreen, Segoe UI e Calibri carregadas). Documento real (fora do repositório): manual de 51
páginas no EditDoc (58 no Word), 4260 palavras, capa com imagem de página inteira e caixas de
texto, sumário com 11 PAGEREF dentro de links e pontilhado, 49 desenhos, 19 hiperlinks,
controles de conteúdo. Método do gate: janela de produção (1400 × 950), p95 de 80 teclas, cada
uma com `viewport().grab()`; um processo por ponto; a coluna 0.1.7 é o mesmo script sobre o
código da 0.1.7 extraído do git. Mediana de 3 rodadas. Os scripts (`medir.py`, `etapas.py`,
`medir_gate.py`, `matriz.py`) ficaram no rascunho, fora do repositório.

### Perfil (cProfile e cronômetro por etapa, ms por tecla, média de 80)

| Etapa | âncoras 0.1.7 | âncoras 0.1.8 | sumário 0.1.7 | sumário 0.1.8 | corpo 0.1.7 | corpo 0.1.8 |
|---|---|---|---|---|---|---|
| Tecla (texto, relayout do Qt, sinais) | 1,9 | 1,7 | 2,5 | 1,5 | 1,2 | 0,8 |
| Estado da faixa e da galeria (timer de 0 ms) | 0,3 | 0,3 | 1,4 | 0,7 | 0,3 | 0,3 |
| Conferência dos floats (`markContentsDirty`) | 0,7 | 0,6 | 13,9 | 0,9 | 32,7 | 0,8 |
| Tiles refeitos (corpo) | 23,5 | 5,8 | 20,6 | 3,7 | 7,7 | 1,6 |
| dos quais: objetos flutuantes | 1,3 | 0,0 | 6,2 | 0,7 | 0,4 | 0,0 |
| Cabeçalho e rodapé (com os campos refeitos) | 1,9 | 0,1 | 1,3 | 0,1 | 3,1 | 0,1 |
| Total por tecla | 30,6 | 9,6 | 41,8 | 7,9 | 47,8 | 4,7 |

O que o perfil mostrou, por ordem de peso:

1. **Conferência dos floats que nunca converge.** Uma linha do sumário que não cabia no pé da
   página 1 ao lado da reserva da capa desce para a página 2 com a largura estreita (o Qt mede
   a linha ao lado do float e só depois a muda de página). `markContentsDirty` não muda nada, e a
   conferência refazia o trecho 6 vezes por tecla e, como nunca ficava estável, conferia até o
   fim do documento (139 mil chamadas de `_linhas_certas` em 80 teclas). Correção: quando duas
   rodadas seguidas acham as mesmas faixas, as linhas são aceitas (`Gerente._aceitas`, pela
   assinatura das linhas do bloco) e só voltam a ser conferidas se mudarem.
2. **O bloco inteiro saía do cache.** O parágrafo das âncoras tem a altura da folha (o texto
   dele desce para baixo dos objetos): cada tecla refazia 12 a 16 tiles, e cada tile repintava a
   imagem de página inteira, as caixas de texto e o sumário por trás. Agora sai a faixa das
   linhas (a anterior e da linha da mudança até a base do bloco, a de antes ou a de agora; a
   linha de altura zero, só com objetos, não conta), o tile guarda a faixa cortada no corpo da
   página dele, a conferência que refaz um trecho invalida só dali para baixo, e a tecla seguinte
   a um cache limpo já não acha "altura mudou". Âncoras: 16 → 4 tiles por tecla.
3. **Pontilhado ponto a ponto.** O preenchimento da tabulação do sumário era um `drawText` por
   ponto (190 mil em 80 teclas, 2 ms por tile). Agora é um `drawText` com o espaçamento entre
   letras.
4. **Objetos e faixas pintados em cada tile e em cada quadro.** Na tela, cada objeto flutuante é
   pintado uma vez num QPixmap alinhado ao pixel do dispositivo e copiado 1:1 nos tiles (cache
   de 48 MB, objeto até 16 MB); o cabeçalho e o rodapé de cada folha também (24 MB), e com isso
   os campos do cabeçalho já não são refeitos a cada quadro. O PDF e a impressão pintam de
   verdade. A tela com os caches é a da pintura direta (meio pixel no texto, nenhum pixel com
   mais de 40 níveis de diferença).
5. **Tamanho das marcas.** O Qt pede o `intrinsicSize` das marcas de campo e de link a cada
   pintura do bloco (570 vezes por tecla no sumário). Fica guardado pela fonte.

O que foi medido e não precisou de adiamento: os sinais síncronos da tecla (barra de status,
acessibilidade, rótulo da página) somam 0,2 ms; a faixa e a galeria (timer de 0 ms, roda antes
do quadro seguinte) 0,3 a 0,7 ms; a contagem de palavras, os comentários e o painel de navegação
já esperam 300 a 400 ms. A numeração de listas custa 0,1 ms.

### Tabela do gate (p95 em ms, mediana de 3 rodadas)

| Documento | Onde digita | 0.1.7 | 0.1.8 |
|---|---|---|---|
| manual real | parágrafo das âncoras (capa) | 77,1 | 10,6 |
| idem | sumário (página 1, atrás da capa) | 47,9 | 9,6 |
| idem | corpo, 1/3 do documento (página 13) | 91,0 | 6,8 |
| idem | corpo, 2/3 do documento (página 31) | 90,2 | 7,0 |
| 600 parágrafos, sem objetos | 1º parágrafo | 10,9 | 10,4 |
| 600 parágrafos, imagem à esquerda e caixa à direita | ao lado da imagem | 13,7 | 13,9 |
| idem | longe dos objetos | 8,0 | 8,0 |
| capítulo real de 4 páginas (faixa e caixa no cabeçalho) | capa | 4,8 | 4,6 |
| idem | corpo | 7,9 | 5,1 |
| 600 parágrafos, sem objetos, DPR 1 a 300% | 1º parágrafo | 12,1 | 11,3 |
| 600 parágrafos, sem objetos, DPR 2 a 150% | 1º parágrafo | 18,3 | 18,7 |

Os números da 0.1.7 do manual são maiores que os da tabela da 0.1.7 (27 ms): aquela tabela
saiu de outro roteiro (outra janela e outros pontos de digitação), e não se compara com esta;
as duas colunas acima são o mesmo roteiro nas duas versões. A linha de DPR 2 a 150% passa de 16 ms nas
duas versões nesta medida (janela grande, digitando no 1º de 600 parágrafos): 7,7 ms são o Qt
refazendo a posição dos parágrafos de baixo no `insertText` (cresce com o que vem depois do
cursor); repetida 4 vezes, a mediana é 18,2 na 0.1.7 e 18,3 na 0.1.8 (ruído). No gate do M3 o
mesmo caso media 11,7 ms, com a janela menor.

Teste de regressão: `tests/teste_desempenho.py`, com um manual sintético (capa com imagem de
página inteira atrás do texto, título que empurra o parágrafo, sumário com links, PAGEREF e
pontilhado, cabeçalho da primeira página vazio). As verificações que não dependem do relógio
pegam cada correção (com contraprova): refações por tecla na fixture que não converge (0 contra
1 sem aceitar; eram 6), tiles por tecla na capa (4 contra 16 invalidando o bloco), tela com cache
igual à refeita tecla a tecla, objetos e faixas não repintados num quadro novo, pontilhado num
`drawText`. O p95 (capa, sumário e corpo) passa se ficar no gate ou até 2,5× o de um documento
simples medido na mesma hora (a 0.1.7 media 94 ms no sumário sintético contra 4,6 do simples).

### Altura do cabeçalho por página

O corpo usava a mesma altura de cabeçalho em todas as páginas (a maior das variantes). Na capa
do manual (cabeçalho da primeira página vazio, de 706 twips, contra 1080 do padrão), o corpo
começava em 1477 twips em vez de 1134: o título, a caixa vazia e "Portal Documentação" ficavam
em 3,89 / 7,65 / 28,00 cm. Com a 0.1.8: 3,29 / 7,05 / 27,39 cm (o Word mostra 3,29 / 7,05 /
27,4).

Caminhos estudados para a altura variável:

| Caminho | Resultado |
|---|---|
| `pageSize` por página | Não existe: o `QTextDocumentLayout` pagina com um tamanho só. |
| Margem de cima e de baixo do quadro raiz | Vale em todas as páginas (o Qt usa a mesma `pageTopMargin` na primeira e nas outras): só desloca. |
| Margem negativa no primeiro bloco | Daria mais altura só à primeira página, mas é conteúdo: entraria no arquivo, no desfazer, no Enter, e o primeiro bloco pode ser uma tabela. |
| **Topo por página, altura do corpo única** | **Escolhido.** O documento do Qt não muda (os campos, o hit-test no documento e a paginação ficam iguais); muda onde o corpo de cada folha começa. |

Limite registrado: a altura do corpo é a da página efetiva com o maior cabeçalho e o maior rodapé.
Na página com cabeçalho menor o corpo termina mais acima e cabe o mesmo texto que nas outras
(no manual, a capa do Word tem 2 cm a mais de corpo). O número de páginas é o mesmo da 0.1.7.
Teste: `tests/teste_cabecalho_por_pagina.py` (primeira com cabeçalho vazio, par e ímpar com
alturas diferentes, rodapés diferentes; topo por página no layout, no mapa da tela, no PDF e nos
tiles contra o oráculo em twips; número de páginas igual ao do layout com o cabeçalho alto em
todas; objeto relativo ao parágrafo na página 1; clique e zona; contraprova com a altura única).

## 0.1.10: notas de rodapé e de fim no layout paginado

Feito em 14/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6 6.11.2,
offscreen, Segoe UI e Calibri carregadas). Pergunta: o `QTextDocument` do corpo pagina com um
tamanho só (`pageSize`, o limite da 0.1.8); a área de notas tem de encolher o corpo só na
página onde está a referência. Os scripts do spike e da medição ficaram no rascunho, fora do
repositório.

### Caminhos considerados

| Caminho | Resultado |
|---|---|
| Altura do corpo por página | Não existe no Qt (0.1.8). |
| Margem do quadro raiz | Vale em todas as páginas (0.1.8). |
| Float do Qt na referência (o mecanismo da 0.1.7) | O retângulo do float começa na linha da âncora, não no pé da página: bloquearia o texto entre a referência e a área de notas. A margem do quadro do float entra no retângulo. Descartado. |
| `intrinsicSize` de um objeto do EditDoc | Muda só a altura da linha do objeto; não empurra a linha de outro parágrafo. Descartado. |
| Formato fora do desfazer | `setUndoRedoEnabled(False)` zera as pilhas (medido); `QTextBlock.setVisible` esconde, não empurra. Não há propriedade de layout que não seja conteúdo. |
| Paginação própria sobre um layout contínuo | Mudaria toda a geometria (tiles, clique, objetos flutuantes, campos, tabela entre páginas, impressão). Risco alto para 0.1.7 a 0.1.9. Descartado. |
| **Espaçador no fluxo** | **Escolhido.** `PageBreak_AlwaysBefore` com uma marca (`PROP_QUEBRA_NOTA`) no primeiro bloco que não cabe acima da área de notas. Medido: o Qt respeita também no formato da tabela; o bloco vai ao topo da página seguinte com a mesma margem de antes (a distância entre blocos é a maior das duas margens, colapsada, mesmo depois da quebra), então a volta do bloco é simulada sem tirar a quebra. |

Medido no spike (A4, Calibri 11, 600 parágrafos de 6 linhas, 77 páginas): trocar o formato de
um bloco refaz o layout dali para baixo dentro do `setBlockFormat` (6 ms no 10º bloco; 28 trocas
em sequência, com o layout refeito entre elas, 80 ms); trocar o formato do quadro raiz refaz o
documento inteiro (30 ms). Desfazer: `joinPreviousEditBlock` só junta a um comando de bloco de
edição; depois do `insertText` sem bloco (digitação) o ajuste vira um passo próprio
(`availableUndoSteps` conta comandos). Por isso o ajuste do espaçador é um passo anotado que o
desfazer do painel atravessa junto com o passo do usuário (ver docs/ARQUITETURA.md).

Limite registrado: o espaçador move o bloco inteiro. O Word parte o parágrafo e leva só as
linhas que não cabem; aqui, um parágrafo longo que encontra a área de notas deixa o resto do
pé da página em branco. Tabela que começou na página anterior não é empurrada (a nota que não
cabe continua na página seguinte). Nada se sobrepõe: a distribuição só usa o espaço abaixo da
última linha do corpo da página (teste com contraprova em `tests/teste_notas.py`).

### Desempenho

O plano das notas roda na pintura. Primeira versão: 24 ms por tecla num documento de 300
parágrafos e 100 notas (perfil: varrer as marcas a cada tecla, 3 ms; conferir as 30 páginas
com notas, 9 ms; achar o fim do corpo de cada página na distribuição, 5 ms). Depois: as marcas
seguidas pelo `contentsChange`, a conferência começando na página antes da edição e parando
quando uma página fica igual à do plano anterior, e o fim do corpo pela última unidade da página
(busca binária). Documento sem nota nenhuma (inclusive o do Word com só as separadoras) não
roda o plano.

### Tabela do gate (p95 em ms, 80 teclas com `viewport().grab()`, janela 1400 × 950, um processo por ponto, mediana de 3 rodadas)

| Documento | Onde digita | 0.1.9 | 0.1.10 |
|---|---|---|---|
| manual real | parágrafo das âncoras (capa) | 10,3 | 10,1 |
| idem | sumário (ver a nota abaixo) | 95,7 | 95,4 |
| idem | corpo, 1/3 do documento | 5,3 | 5,1 |
| idem | corpo, 2/3 do documento | 5,2 | 5,1 |
| capítulo real de 4 páginas | capa | 3,7 | 3,5 |
| idem | corpo | 4,6 | 4,4 |
| 600 parágrafos, sem objetos | 1º parágrafo | 3,6 | 3,8 |
| 600 parágrafos, DPR 1 a 300% | 1º parágrafo | 4,6 | 4,6 |
| 600 parágrafos, DPR 2 a 150% | 1º parágrafo | 12,6 | 12,5 |
| 300 parágrafos com 100 notas de rodapé | corpo, 1/3 do documento | — | 8,0 |
| idem | digitando dentro de uma nota | — | 10,5 |

O roteiro desta tabela não é o da 0.1.8 (outro script, outros pontos): as duas colunas são o
mesmo roteiro nas duas versões. O ponto "sumário" deste script (o primeiro parágrafo com
tabulação e número no fim) mede 95 ms nas duas versões: é um ponto diferente do sumário da
tabela da 0.1.8 e não muda com as notas; fica como pendência de medição. O gate com notas
(8,0 e 10,5 ms) passa. Teste de regressão: `teste_notas.py` mede o p95 com 100 notas contra um
documento sem notas na mesma hora (gate de 16 ms ou até 2,5 vezes o sem notas).

## 0.1.11: o ponto "sumário" de 95 ms e o teste de tempo

Feito em 14/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6 6.11.2,
offscreen, Segoe UI e Calibri carregadas), com o roteiro da 0.1.10 (`gate.py` e
`gate_todos.py`, no rascunho, fora do repositório): janela 1400 × 950, p95 de 80 teclas com
`viewport().grab()`, um processo por ponto, mediana de 3 rodadas; a coluna 0.1.10 é o código
da 0.1.10 extraído do git.

### O ponto medido

O cenário "sumário" do script procurava o primeiro bloco com tabulação cujo último caractere é
um dígito. A linha do sumário termina na marca de fim do PAGEREF (U+FFFC), então nenhuma
servia e o cursor ia para a posição 0: o começo do primeiro parágrafo, ANTES das âncoras da
capa. Os 95 ms eram desse ponto. O script ganhou o cenário "linha do sumário" (tira as marcas
antes de olhar o dígito): 14,2 ms nas duas versões.

### Perfil (cProfile, 80 teclas na posição 0, 0.1.10)

| Etapa | ms por tecla |
|---|---|
| Tiles refeitos (16 por tecla, a tela inteira) | 60 |
| Conferência dos flutuantes (13 `markContentsDirty`, 1,5 ms cada) | 24 |
| Tecla (texto e relayout do Qt) | 6 |

A capa reserva a folha inteira (a reserva que passa do pé da página é cortada nele). Com texto
antes das âncoras, o Qt põe o float na página 2; o layout incremental desloca os 13 blocos do
sumário (dentro de um controle de conteúdo) com o float de antes (topo 13674, dentro do
retângulo do float), a conferência acha as linhas erradas e os refaz um a um, e eles voltam a
533, exatamente onde estavam antes da tecla. A tela inteira saía do cache por
`refeito_desde`. Correção: as faixas encostadas viram uma chamada só (`flutuantes._juntar`) e,
se os blocos refeitos têm as mesmas linhas e o mesmo texto do fim da conferência anterior, com a
mesma altura do documento (`Gerente.refeito_igual`), a vista não tira nada do cache. Medido:
1 chamada e 5,5 tiles por tecla na fixture (eram 18 e 16); a tela com cache é igual à refeita do
zero (teste com o atalho usado e contraprovas).

### Tabela do gate (p95 em ms)

| Documento | Onde digita | 0.1.10 | 0.1.11 |
|---|---|---|---|
| manual real | parágrafo das âncoras (capa, fim) | 11,2 | 10,6 |
| idem | ponto "sumário" da 0.1.10 (posição 0, antes das âncoras) | 99,4 | 7,9 |
| idem | linha do sumário (de verdade) | 14,2 | 14,2 |
| idem | corpo, 1/3 do documento | 5,0 | 5,2 |
| idem | corpo, 2/3 do documento | 5,1 | 5,1 |
| capítulo real de 4 páginas | capa | 3,7 | 3,7 |
| idem | corpo | 4,5 | 4,5 |
| 600 parágrafos, sem objetos | 1º parágrafo | 3,6 | 3,7 |
| 600 parágrafos, DPR 1 a 300% | 1º parágrafo | 4,5 | 5,0 |
| 600 parágrafos, DPR 2 a 150% | 1º parágrafo | 11,9 | 12,0 |
| 300 parágrafos com 100 notas de rodapé | corpo, 1/3 do documento | 8,4 | 8,7 |
| idem | digitando dentro de uma nota | 10,3 | 10,5 |

A linha do sumário (14,2 ms) passa no gate com pouca folga: a tecla que muda o número de linhas
do parágrafo refaz da linha para baixo (uns 7 tiles); não mudou nesta versão.

Fixture do teste (`teste_desempenho.manual_capa_cheia`): o manual sintético com o título da
capa de 15000 twips (a reserva vira a folha) e o sumário num `w:sdt` da galeria "Table of
Contents". Na 0.1.10: 168 ms, 18 chamadas e 16 tiles por tecla; na 0.1.11, parada, 15 ms (3,3
vezes o documento simples: o sumário refeito e os tiles da linha, que cruzam o sumário). Por
isso a folga desse ponto no teste é 5 vezes o simples, com o teto absoluto.

### Teste de tempo estável

Na máquina carregada (jogos e navegador abertos), o simples vai de 4,7 a 12 ms e o manual
acompanha; uma medida só reprovou o build (35,5 ms contra 10,8). `testar_p95`: 3 rodadas, cada
uma com o simples e todos os pontos intercalados; vale a mediana de cada lado; limite = o gate
(16 ms) ou a folga relativa (2,5 vezes o simples, mais 2 ms), com teto absoluto de 60 ms; o
ponto que passou do limite mede de novo (simples e ponto), até 2 rodadas. Medido nesta máquina,
carregada: capa 25,8, sumário 24,6, corpo 14,6 e antes da capa 39,9 ms, com o simples a 11,5
(todos passam); parada, todos abaixo de 16. O teste leva cerca de 65 s (o teto da suíte é 180).

## 0.1.12: várias seções, cada uma com o seu papel

Feito em 14 e 15/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6
6.11.2, offscreen, dispositivo de 1440 dpi). Scripts no rascunho da sessão, fora do repositório.

### Caminhos considerados

O `QTextDocument` pagina com um `pageSize` só. Para uma página paisagem no meio de um documento em
retrato, o texto tem de refluir com a largura da seção e quebrar de página na altura dela.

| Caminho | Medido | Situação |
|---|---|---|
| Um `QTextDocument` por seção | — | descartado: cursor, seleção, desfazer e localizar atravessando seções teriam de ser refeitos |
| `QTextFrame` filho por seção, largura própria | a largura fixa vale (13000 twips num documento de 9000, o texto quebra em 13000); `PageBreak_AlwaysBefore/After` do quadro valem; a largura e as margens do quadro são px96 (× 15) | serve para a largura |
| margem de baixo do quadro filho como reserva por página | não vale por página: as linhas do quadro vão até a altura da página do documento em todas as folhas (a margem só conta no fim do quadro) | **não serve** para a altura |
| margem de baixo da tabela | também não vale por página | não serve |
| `PageBreak_AlwaysBefore` no primeiro bloco das células de uma linha de tabela | cada célula quebra por conta própria (a linha fica partida em páginas diferentes; com as três células a linha pulou duas páginas) | não serve |
| acolchoamento de baixo na linha anterior | a linha seguinte desce para a página seguinte (o Qt desce a linha que cruza a divisa) | serve, para a tabela |
| `AlwaysAfter` num bloco e `AlwaysBefore` no seguinte | página vazia no meio (bloco B em 28000, páginas de 14000) | serve, para a página em branco |

Escolhido, com o menor risco: o documento continua um só, na maior largura e na maior altura de
corpo entre as seções. A seção mais estreita ganha um recuo direito escondido em cada bloco e
tabela do primeiro nível (o quadro filho daria a largura, mas a seleção do Qt que atravessa um
quadro pega o quadro inteiro, e apagar a quebra entre seções de papéis diferentes exigiria mover
texto entre quadros); a seção mais baixa usa o espaçador das notas da 0.1.10 (bloco inteiro) e,
para a tabela que não pode descer inteira, o acolchoamento da linha anterior; a quebra entre
seções é a quebra de página do Qt, derivada. Detalhes em docs/ARQUITETURA.md, "Seções".

Achados:

- O topo do primeiro bloco depois de uma quebra de página fica ~160 twips abaixo do topo da folha:
  decidir "seção contínua que começa no meio da folha" pelo topo marcava toda seção nova como
  contínua. Vale o fim do parágrafo da quebra na mesma folha.
- O espaçador oscilava na seção mais baixa (361 ajustes em 80 teclas, p95 de 17,5 ms): a volta
  do bloco empurrado simulava só as linhas até o pé da seção, e o Qt põe linhas até o fim da
  página do documento. Corrigido: simular até o fim da página; 6,0 ms.
- `efetiva_da(n)` era pedida ~80 vezes por tecla e montava a página da seção a cada vez (1,7 ms
  por tecla no perfil): em cache por folha até a geometria ou o mapa mudarem.

### Tabela do gate (p95 em ms, 80 teclas com `viewport().grab()`, janela 1400 × 950, um processo por ponto, mediana de 3 rodadas)

O roteiro da 0.1.11 (`gate.py`, `gate_todos.py`); a coluna 0.1.11 é o código do commit da 0.1.11
extraído do git. As três últimas linhas são novas: a fixture de três seções (retrato, paisagem,
retrato; `fixtures_docx.docx_com_secoes(60, 30, 60)`) e o arquivo real de duas seções.

| Documento | Onde digita | 0.1.11 | 0.1.12 |
|---|---|---|---|
| manual real | parágrafo das âncoras (capa, fim) | 10,6 | 10,8 |
| idem | ponto "sumário" da 0.1.10 (posição 0) | 7,8 | 7,5 |
| idem | linha do sumário | 14,5 | 14,7 |
| idem | corpo, 1/3 do documento | 5,2 | 6,0 |
| idem | corpo, 2/3 do documento | 6,6 | 5,5 |
| capítulo real de 4 páginas | capa | 3,7 | 3,8 |
| idem | corpo | 4,8 | 6,2 |
| 600 parágrafos, sem objetos | 1º parágrafo | 4,0 | 4,1 |
| 600 parágrafos, DPR 1 a 300% | 1º parágrafo | 4,7 | 4,8 |
| 600 parágrafos, DPR 2 a 150% | 1º parágrafo | 12,0 | 12,6 |
| 300 parágrafos com 100 notas de rodapé | corpo, 1/3 do documento | 8,6 | 8,5 |
| idem | digitando dentro de uma nota | 10,7 | 10,9 |
| 3 seções (retrato, paisagem, retrato) | corpo, 1/3 do documento | 4,3 | 6,0 |
| idem | na seção paisagem (a mais baixa) | 4,3 | 6,0 |
| arquivo real de 2 seções (13 páginas) | corpo, 1/3 do documento | 48,6 | 51,6 |

Gate (16 ms) passa em todos os pontos da tabela da 0.1.11 e na fixture de três seções. A 0.1.11
lia a fixture como uma seção só (sem a paisagem), por isso o número dela é mais baixo. O arquivo
real de duas seções já passava do gate na 0.1.11 (48,6 ms), sem relação com as seções: no perfil,
o próprio `insertText` do Qt leva 27 ms por tecla e a pintura dos números de lista 11 ms; fica
como pendência. Teste de regressão: `teste_secoes.testar_desempenho` mede o p95 na seção paisagem
contra um documento de uma seção na mesma hora (16 ms ou até 2,5 vezes) e conta os ajustes do
espaçador (no máximo 20 em 80 teclas).

## 0.1.13: controle de alterações (os modos de exibição)

Feito em 15/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6 6.11.2,
offscreen, dispositivo de 1440 dpi). Scripts no rascunho da sessão, fora do repositório.

### Como mostrar e esconder texto sem mexer no documento

Os modos "Sem marcação" e "Original" escondem texto (o excluído, o inserido) e "Toda a marcação"
pinta sublinhado e tachado na cor do autor. Mudar o formato de caractere entraria no desfazer e no
"alterado"; um segundo documento para cada modo exigiria refazer seções, notas e flutuantes.

| Caminho | Medido | Situação |
|---|---|---|
| `QSyntaxHighlighter` (formatos adicionais do layout) | não muda `isModified`, nem o desfazer, nem `revision()`; só o bloco que muda é refeito; refazer tudo (`rehighlight`) com 9 parágrafos: 0,4 a 0,9 ms | **escolhido** |
| texto escondido com fonte de 0,05 pt | ainda 1 twip por caractere (93 escondidos: +93 twips na linha) | não serve |
| espaçamento absoluto negativo | depende do glifo: -1 dá largura negativa (a linha anda para trás) | não serve |
| espaçamento percentual 0 | o Qt trata como "sem espaçamento" (a largura fica) | não serve |
| fonte de 0,01 pt, cor transparente | largura exatamente zero (93 e 200 caracteres escondidos: 1540 twips com e sem eles) | **escolhido** |
| parágrafo inteiro escondido: `QTextBlock.setVisible(False)` + `markContentsDirty` | o `QTextDocumentLayout` respeita: altura 0, o de baixo sobe | **escolhido** |

Achados:

- O tachado e o sublinhado da marcação vêm do mesmo realce; a segunda linha dos movimentos
  (verde, dupla: o Qt não tem sublinhado nem tachado duplo) é pintada à parte, na função da folha.
- Tabulação e quebra de linha manual (U+2028) dentro do texto escondido continuam ocupando
  espaço (a tabulação vai até a próxima parada; a quebra quebra a linha): limite registrado.
- O parágrafo cuja marca foi excluída mas que ainda tem texto continua separado do de baixo no
  modo final (o Word junta os dois): o Qt não esconde o separador de bloco.

### Gate (p95 em ms, 80 teclas com `viewport().grab()`, mediana de 3 rodadas, `teste_desempenho`)

Fixture nova: 400 parágrafos com 5 revisões cada (2000: inserções e exclusões de dois autores e
formatação alterada), Controlar alterações ligado no arquivo: cada tecla é inserção da autora.

| Documento | Onde digita | 0.1.13 |
|---|---|---|
| documento simples (referência) | corpo | 5,0 |
| manual sintético | capa | 9,8 |
| idem | sumário | 9,4 |
| idem | corpo | 6,8 |
| capa cheia | antes das âncoras | 15,7 |
| **2000 revisões, controle ligado** | corpo (parágrafo 120) | **10,8** |

Trocar o modo de exibição no documento de 2000 revisões, com o realce refeito, o layout e a
pintura da tela: 268 a 277 ms em cada um dos quatro modos (critério: menos de 1 s). A lista do
painel de revisões (2000 itens): 51 ms, em cache pela revisão do documento. Teste de regressão:
`teste_desempenho` (o ponto "2000 revisoes, controle ligado" no p95 e
`testar_modos_com_2000_revisoes`).

## 0.1.14: o arquivo "plano" (tabelas), rejeitar o resto das revisões e colunas

Feito em 15/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6 6.11.2,
offscreen, dispositivo de 1440 dpi), com a máquina carregada (um jogo e o navegador abertos: o
documento simples, que parado mede ~5 ms, mediu 9 a 11 ms). Scripts no rascunho da sessão, fora do
repositório; o código do Qt conferido no `qtextdocumentlayout.cpp` do ramo 6.11 do qtbase.

### Por que o `insertText` custa ~27 ms no plano

O arquivo real de duas seções (13 páginas, 152 parágrafos de corpo com 89 itens de lista, 16
tabelas com 362 células e cabeçalho repetido). `insertText` puro (sem pintura), mediana de 30
teclas, conforme o ponto da tecla:

| Bloco onde digita | ms por tecla |
|---|---|
| 0 (começo) | 32,7 |
| 150 (1/4) | 26,0 |
| 194 (1/3) | ~27 |
| 300 (1/2) | 18,7 |
| 420 | 9,8 |
| 560 (fim) | 1,9 |

O custo é proporcional ao que vem DEPOIS do ponto, e só às tabelas: com as tabelas tiradas do
documento, 0,9 ms em qualquer ponto. Num documento sintético: 16 tabelas depois do ponto custam
15,8 ms com página (`pageSize` com altura) e 0,06 ms sem página. O código do Qt explica:

- `QTextDocumentLayoutPrivate::layoutFlow`, para cada quadro (tabela) no fluxo depois do trecho
  editado: `if (document->pageSize().height() > 0.0f) cd->sizeDirty = true;` e refaz o quadro
  (a tabela pode ter mudado de página). Os blocos comuns depois do trecho só são deslocados; as
  tabelas são refeitas, todas, até o fim do documento. O laço só para antes do fim no layout
  preguiçoso (`currentLazyLayoutPosition`), que só existe no layout do documento inteiro.
- `layoutTable` refaz cada célula duas vezes: uma na largura infinita (para as larguras mínima e
  máxima da coluna, mesmo com largura fixa) e uma na largura de verdade; `layoutCell` liga
  `fullLayout = true` ("we get called with different widths all the time"), e cada bloco da
  célula é refeito do zero (`QTextLayout::beginLayout` libera os glifos: o texto é moldado de
  novo). O `goto recalc_minmax_widths` (terceira passada) NÃO acontece no plano (a soma das
  larguras cabe; medido estreitando a última coluna: nada muda).

Caminhos medidos para baixar isso, de fora do Qt:

| Caminho | Medido no plano (começo) | Situação |
|---|---|---|
| tirar as bordas das células (o colapso de bordas do Qt consulta as vizinhas) | 31,3 → 30,1 ms | não resolve |
| tirar formatos de tabela, célula, bloco e caractere | 31,9 → 25,6 ms | não resolve (e perde a aparência) |
| texto de cada célula trocado por "x" | 31,7 → 22,9 ms | o custo é por célula, não só pelo texto |
| `QFont.PreferNoShaping` em tudo | 25,8 → 23,7 ms | não resolve |
| `setLayoutEnabled(False)` em volta da tecla | — | religar refaz o documento inteiro (`documentChanged(0, 0, length)`) |
| layout próprio (`QAbstractTextDocumentLayout` em Python) | — | descartado: refazer a paginação do Qt, tabelas e floats em Python |

Conclusão: com o `QTextDocumentLayout` do Qt, digitar antes de N tabelas custa O(células das N
tabelas), em C++, e não há chave para desligar. O gate de 16 ms no plano não é alcançável nesta
arquitetura enquanto o ponto tiver mais de ~150 células de tabela abaixo dele. Fica como pendência
(caminhos: um documento por trecho entre tabelas, ou adiar o relayout das tabelas de baixo com um
layout próprio — os dois são reescritas grandes).

### O que era do EditDoc, e foi cortado

Perfil da pintura (cProfile, 80 teclas a 1/3, numa célula): a tela inteira (20 tiles) saía do
cache a cada tecla, porque a mudança dentro de tabela tirava a tabela inteira (e a do plano
atravessa páginas); cada tile pedia o retângulo de todos os 89 itens de lista
(`desenhar_rotulos`: 148 mil `blockBoundingRect` em 80 teclas) e interpretava os extras de cada
bloco e fragmento (`propriedades.desenhar`).

- Célula: a tabela com o mesmo retângulo de antes tira só as linhas do texto (bloco do mesmo
  tamanho) ou só a linha da tabela, e só nos tiles da coluna da célula. Plano real a 1/3: 20 → 3,9
  tiles por tecla (na célula a 1/2, 2,1).
- Listas: a faixa vertical de cada item fica em cache até o layout mudar (sinal `update`); o
  Numerador já não recalculava os números ao digitar dentro de um item (0 mudanças de estrutura
  em 80 teclas, conferido): o custo de 11 ms da 0.1.12 era a pintura, não a contagem.
- Bordas e tabulações: o que cada bloco tem para pintar fica em cache até o documento mudar.
- Pintura de um tile do plano (tela inteira refeita, mediana de 10): 4,5 → 2,1 ms.

### Tabela do gate (p95 em ms, 80 teclas com `viewport().grab()`, um processo por ponto, mediana de 3 rodadas intercaladas 0.1.13 x 0.1.14)

Painel de 1000 × 800 da `teste_desempenho` (fixtures em código) e janela de 1400 × 950 (arquivo
real, roteiro `gate_plano.py`); a coluna 0.1.13 é o código do commit da 0.1.13 extraído do git,
medido na mesma hora (a máquina ficou parada nesta medida: o simples a 5,4 ms).

| Documento | Onde digita | 0.1.13 | 0.1.14 |
|---|---|---|---|
| documento simples (referência) | corpo | 5,5 | 5,4 |
| manual sintético | capa | 10,7 | 10,5 |
| idem | sumário | 10,5 | 10,0 |
| idem | corpo | 7,2 | 6,8 |
| capa cheia | antes das âncoras | 16,1 | 15,9 |
| 2000 revisões, controle ligado | corpo | 12,4 | 10,2 |
| **plano sintético** (novo, `documento_plano`) | 1/3 do documento | 64,8 | 50,5 |
| idem | célula a 1/2 | 43,9 | 38,0 |
| idem | item de lista a 1/4 | 62,6 | 51,0 |
| **plano real** (2 seções, 16 tabelas) | 1/3 (numa célula) | 87,1 | 49,9 |
| idem | célula a 1/2 | 57,6 | 35,3 |
| idem | item de lista a 1/4 | 45,6 | 40,0 |

Nenhum ponto da tabela do gate piorou. O plano não chega a 16 ms: no plano real a 1/3 a tecla
sozinha (o `insertText` do Qt) mede 26 a 28 ms e a pintura 10 a 13 ms (na 0.1.13 a pintura refazia
20 tiles por tecla). O gate de 16 ms continua não alcançável nesse documento, pela causa acima.

### Rejeitar (0.1.14)

O estado de antes está inteiro no elemento de mudança (`w:tblPr`, `w:trPr`, `w:tcPr`, `w:sectPr`
de antes). Escolhido: reler esse elemento com o próprio leitor (numa tabela, linha, célula ou seção
de mentira) e aplicar o resultado no Qt, em vez de interpretar cada propriedade de novo. Limites
encontrados: as bordas de tabela que vinham do estilo não são relidas (o estilo de tabela é XML do
arquivo, fora do Qt): só os lados declarados no `w:tblBorders` de antes voltam; o `w:cellMerge`
pediria partir a célula do Qt; a célula inserida sozinha deixaria a linha com uma célula a menos
(o `QTextTable` não tem linha torta).

Modo "Sem marcação" (o que a 0.1.13 deixou de limite), medido de novo: o formato adicional do
`QSyntaxHighlighter` não muda o tamanho de uma imagem (`ImageWidth`/`ImageHeight` de 0,01 no
realce: a imagem continua 200 x 100), não encolhe a tabulação nem desfaz a quebra de linha, e o Qt
não esconde o separador de bloco. Os três continuam limites (exigiriam um manipulador de imagem
próprio e mudar o texto, o que entraria no desfazer).

### Colunas de texto: spike (adiado)

Ideia testada: a página do Qt vira UMA coluna (`pageSize` com a largura da coluna e a altura do
corpo) e a pintura dobra N páginas do Qt numa folha, lado a lado. Spike num `QTextDocument` solto
(2 colunas iguais, A4, 60 parágrafos): as linhas partem entre colunas como entre páginas, a quebra
de coluna é a quebra de página do bloco, o hit-test dobrado acha a posição certa (coluna 2 da
folha 1 → parágrafo 14) e o layout leva 2 a 4 ms. PNG da folha em
`%TEMP%\editdoc_0114_png\spike_colunas_folha*.png` (fora do repositório).

Por que não entrou nesta versão (o que o mecanismo atual teria de mudar):

- o documento é um só, com uma altura de página: numa seção de colunas, cada página do Qt passa a
  ser uma coluna, e a folha passa a valer N páginas. Tudo que hoje supõe "folha n = faixa
  [n·H, (n+1)·H)" muda: o `Mapa` da tela, os tiles (um tile mostraria N faixas), o cursor, a
  seleção, o arraste de objeto, o hit-test, a régua, os objetos flutuantes relativos à página, as
  notas de rodapé por folha, PAGE/NUMPAGES/SECTIONPAGES, a impressão e o PDF;
- a seção contínua com colunas no meio da folha precisaria de páginas do Qt mais baixas que as
  outras (o espaçador das notas daria a altura, mas o balanceamento da última folha é iterativo);
- a quebra de coluna no MEIO do parágrafo (`w:br w:type="column"`, hoje um caractere de objeto) não
  quebra página no Qt: teria de partir o parágrafo, como a quebra de página;
- largura: a seção de colunas teria o recuo direito escondido da 0.1.12 (documento na largura da
  seção mais larga), o que serve; colunas desiguais pediriam larguras diferentes por página.

Risco alto para uma versão que também mexe no layout por desempenho: fica para uma versão própria,
começando pelo `Mapa` folha → páginas (sem colunas, nada muda).

## 0.1.15: digitar antes das tabelas (o plano), spike das saídas que a 0.1.14 não testou

Feito em 15/10/2026, na máquina de desenvolvimento (Windows 11, Python 3.13, PySide6 6.11.2,
offscreen, dispositivo de 1440 dpi), com a máquina carregada (dois jogos e o navegador abertos:
o documento simples, que parado mede ~5 ms, mediu 4 a 12 ms). Código do Qt conferido no
`qtextdocumentlayout.cpp`, `qtextdocument.cpp` e `qtextdocument_p.h` do ramo 6.11 do qtbase.
Scripts no rascunho da sessão (`spike_a.py`, `spike_lazy.py`, `spike_custo.py`, `spike_faixa.py`,
`etapas_pintura.py`, `gate_plano.py`, `gate_todos.py`), fora do repositório.

Meta pedida: p95 ≤ 16 ms digitando no plano real a 1/3 (célula), na célula a 1/2 e no item de
lista (0.1.14: ~50, ~35 e ~40 ms), sem piorar nada.

### Onde vai o tempo (0.1.14, plano real, médias de 80 teclas)

| Ponto | tecla (`insertText` do Qt) | pintura | da pintura: tiles (`desenhar_folha`) | linhas de quebra | resto |
|---|---|---|---|---|---|
| célula a 1/3 | 25,3 | 15,9 | 11,9 (3,9 tiles inteiros) | 1,4 | 2,6 |
| célula a 1/2 | 20,2 | 10,3 | 6,2 (2,1) | 1,5 | 2,6 |
| item de lista | 24,8 | 8,9 | 6,6 (4,0) | 0,3 | 2,0 |

Mesmo com a pintura em zero, a tecla do Qt sozinha passa de 16 ms nos três pontos.

### (a) A cascata depende da altura do bloco mudar? Dá para adiá-la?

| Medida | Resultado |
|---|---|
| tecla que NÃO muda a altura do bloco (117 de 120) × a que muda (3) | 26,7 × 27,4 ms: a cascata é a mesma. No código: `layoutFlow` liga `cd->sizeDirty = true` em todo quadro no fluxo depois do trecho sempre que `pageSize().height() > 0`, sem olhar se algo se moveu. "Absorver" a variação de altura não muda nada. |
| `markContentsDirty` do bloco, sem mudar nada | 25,5 ms (a mesma cascata) |
| layout inteiro (religar o layout + `documentSize`) | 63,2 ms |
| layout preguiçoso do Qt (`currentLazyLayoutPosition`), timers do layout presos por filtro de eventos | só entra pelo layout do documento inteiro (`documentChanged(0, 0, tamanho)`); num clone sem os sinais do EditDoc, a 1ª tecla custou 8,7 ms e a fronteira andou ~1000 caracteres por tecla (`docPos > currentLazyLayoutPosition + lazyLayoutStepSize`, e o passo volta a 1000 a cada mudança): 25 ms de novo na 10ª tecla. Na janela, os sinais pedem o tamanho do documento e o layout termina na 1ª tecla (70 ms). `pageCount` no clone preguiçoso: 10 páginas em vez de 13. **Não serve.** |
| layout próprio que delega ao `QTextDocumentLayout` | impossível pelo PySide: a classe é privada, `setDocumentLayout` apaga o layout anterior (`delete lout`) e não há como criar um segundo para o mesmo documento. |
| quadro flutuante (`FloatLeft`) para a tabela | o Qt só marca a tabela flutuante como suja se ela atravessa página (`positionFloat`), mas ela passa a não se partir entre páginas e o texto anda em volta: muda a paginação. **Não serve.** |

### De onde vem o custo de cada tabela refeita (clone solto do plano, digitando no começo)

| Variação (só no clone) | ms por tecla |
|---|---|
| como está | 32,2 |
| blocos das células escondidos (`setVisible(False)`) | 17,3: metade é a estrutura da tabela (células, bordas, `cellAt`, `row()`/`column()`), não o texto |
| sem colapso de bordas | 26,0 |
| formato de célula vazio (sem bordas nem acolchoamento próprios) | 27,1 |
| os dois juntos | 21,9 |
| célula sem o JSON do EditDoc | 31,7 (nada) |
| sem cabeçalho repetido | 30,6 |
| largura de coluna variável | 32,5 (nada) |

O que cai (um terço, no máximo) muda a geometria da célula (sem o colapso, a borda inteira entra
no acolchoamento; o acolchoamento por lado só existe no formato da célula) e a pintura das bordas
passaria a ser do EditDoc, inclusive no PDF: risco alto para uma versão estável, e a tecla ainda
passaria de 16 ms.

### (b) e (c): tabelas congeladas, layout próprio de tabela, documento por trecho

- **Tabela congelada** (pintada de um cache e com a geometria guardada): o custo está no layout
  do Qt, que roda sobre o documento inteiro; para o Qt pular a tabela ela teria de sair do
  documento ou do fluxo, e isso é conteúdo (desfazer, "alterado", gravação). Esconder os blocos
  (o que não é conteúdo) mudaria a altura de tudo abaixo: número de páginas, campos, notas.
- **Layout próprio só para tabelas** (a tabela como objeto do layout paginado, células como
  subdocumentos): um objeto na linha não se parte entre páginas; para manter as mesmas quebras
  seria preciso refazer em Python a paginação de tabela do Qt (linha que desce, célula que
  continua na página seguinte, cabeçalho repetido) e depois cursor, seleção atravessando tabela,
  localizar, copiar, desfazer, revisões de tabela (0.1.13/0.1.14), comandos de tabela e a ida e
  volta. Reescrita grande.
- **Documento por trecho entre tabelas**: o mesmo problema, maior (cursor, seleção, desfazer e
  localizar atravessando documentos).

Conclusão: com o `QTextDocumentLayout` do Qt 6.11, nenhuma saída corta a cascata das tabelas com
risco aceitável para a 0.1.15. **A meta de 16 ms nesses três pontos não é alcançável nesta
arquitetura**; a tecla do Qt (20 a 28 ms carregado) fica como está.

### O que entrou (a pintura, do EditDoc)

1. **Só a parte da linha nos tiles.** A linha digitada cruzava 2 a 4 tiles, e cada um saía
   inteiro do cache. Agora o tile fica e a parte da linha é anotada; a pintura refaz só ela, num
   pixmap do tamanho do tile com a mesma transformação, e copia os pixels da parte. Caminhos
   medidos e descartados no caminho: juntar as partes de tiles vizinhos numa pintura só, com a
   origem da folha (7,3 ms de pintura a 1/3, contra 10,2 por tile), errava a letra da borda do
   tile em um pixel a 137% (o Qt arredonda a posição de outro jeito para coordenada negativa);
   folgas de 300 twips em volta da parte custavam 10,2 ms, 150 twips ~9, nenhuma folga 7,3 (mas
   a entrelinha exata menor que a letra deixava tinta velha: contraprova no teste).
2. **Dois furos que o tile inteiro escondia**, achados pelo teste pixel a pixel: a linha que
   desce de página dentro do bloco fica abaixo do `blockBoundingRect` (a linha do sumário do
   manual sintético, 210 twips abaixo); e o número de lista recalculado fora da pintura (a janela
   pede o rótulo do cursor) não chegava à pintura, então o Backspace que tira o item vazio da
   lista deixava os números de baixo velhos fora da fileira de tiles da linha.
3. **A lista das quebras de página do usuário** (as linhas tracejadas, desenhadas a cada quadro)
   fica guardada até mudar o número de blocos ou chegar uma troca de formato: eram 1,4 a 2,8 ms
   por tecla olhando centenas de blocos de célula.

Pintura depois (médias de 80 teclas, máquina carregada): célula a 1/3 15,9 → 7,2 ms; a 1/2
10,3 → 6,6; item 8,9 → 7,1. Na fixture `documento_plano`: 7,8 → 4,7, 6,6 → 4,2, 9,4 → 6,9.

### Tabela do gate (p95 em ms, 80 teclas com `viewport().grab()`, um processo por ponto, mediana de 3 rodadas intercaladas 0.1.14 x 0.1.15)

Painel de 1000 × 800 da `teste_desempenho` (fixtures em código) e janela de 1400 × 950 (arquivo
real, `gate_plano.py`); a coluna 0.1.14 é o código do commit da 0.1.14 extraído do git, medido na
mesma hora (simples a 4,6 ms: a carga caiu durante esta medida).

| Documento | Onde digita | 0.1.14 | 0.1.15 |
|---|---|---|---|
| documento simples (referência) | corpo | 4,6 | 4,7 |
| manual sintético | capa | 9,4 | 6,7 |
| idem | sumário | 8,9 | 7,3 |
| idem | corpo | 5,9 | 5,4 |
| capa cheia | antes das âncoras | 15,0 | 12,4 |
| 2000 revisões, controle ligado | corpo | 9,3 | 5,7 |
| plano sintético | 1/3 do documento | 45,0 | 41,2 |
| idem | célula a 1/2 | 34,3 | 30,2 |
| idem | item de lista a 1/4 | 47,0 | 34,3 |
| **plano real** (2 seções, 16 tabelas) | 1/3 (numa célula) | 47,0 | **35,7** |
| idem | célula a 1/2 | 33,6 | **29,3** |
| idem | item de lista a 1/4 | 37,0 | **34,9** |

Nenhum ponto piorou; todos os da tabela de antes melhoraram (a linha digitada refaz menos
pixels em qualquer documento). **O plano continua acima de 16 ms**: o que sobra é a tecla do Qt
(20 a 28 ms nessa máquina), que nenhuma saída de baixo risco corta (acima).

Regressão nos 11 `.docx` reais da pasta Downloads (cópias temporárias, abrir → salvar como →
reabrir → salvar, 0.1.14 e 0.1.15 com o mesmo roteiro): todos gravam nas duas vezes, sem falha na
conferência nem no validador, sem diferença c14n entre a 1ª e a 2ª gravação, e o mesmo número de
páginas da 0.1.14 em cada arquivo (um deles abre com 4 páginas e o salvo reabre com 6 nas duas
versões: diferença que já existia, registrada como pendência).

## 0.1.16: o arquivo que abria com 4 páginas e reabria com 6

O arquivo da pendência da 0.1.15 é um `.docx` gerado por um conversor de PDF: só
`[Content_Types].xml`, `_rels`, `core.xml`, `document.xml` e as imagens. Sem `styles.xml`, sem
`settings.xml`, sem `app.xml`. O corpo é uma imagem da altura da página (95 % do corpo), ~70
parágrafos curtos com `w:spacing w:after="120"` e Arial de 6 a 9 pt, uma quebra de página e outra
imagem.

Diff entre a 1ª abertura (original) e a 2ª (gravado), bloco a bloco no `QTextDocument`: os 79
blocos diferiam; no gravado, todos tinham entrelinha proporcional de 108 % e o da imagem ganhava
10,67 px depois. O docDefaults do modelo era `{}` na 1ª e `{8 pt depois, 108 %, Calibri 11}` na
2ª. O diff c14n entre a 1ª e a 2ª gravação era vazio, porque o erro já estava na 1ª: o leitor
partia do `catalogo_padrao()` (docDefaults vazio, que a tela interpreta como sem espaço,
entrelinha simples e fonte da preferência) e o `xml_base` do escritor gravava, para qualquer
catálogo sem `styles.xml` de origem, o docDefaults do documento novo. Com 1,08, a linha da imagem
(95 % do corpo) passa do corpo e empurra o resto.

O que o Word usa sem `styles.xml`: espaçamento e entrelinha do esquema (ausente = 0 e simples) e,
para a fonte, Times New Roman de 10 pt (`w:sz` ausente = 20 meios-pontos). Não há Word nesta
máquina para conferir a fonte; o espaçamento é o do esquema. O arquivo não tem `app.xml`, então
não há contagem do Word gravada: pela regra acima, o Word mostraria o que o EditDoc mostra agora
na 1ª abertura (4 páginas). Correção: o leitor usa esse docDefaults (`catalogo_sem_estilos`) e o
escritor grava o docDefaults do catálogo ao pé da letra. Resultado: 4/4/4 (abrir, reabrir o
salvo, reabrir o salvo duas vezes).

A conferência não pegava porque só comparava estrutura, texto, estilos, objetos, campos, marcas,
listas e revisões. Desde a 0.1.16 compara também a formatação efetiva que muda o layout (ver
CHANGELOG). Duas decisões: fonte e tamanho que a memória não define não contam (a tela usa a
preferência, que o modelo não vê); comentários e notas continuam sem a formatação (o layout do
corpo é o que importa aqui, e o conteúdo deles continua conferido). Custo medido:

| Medida | 0.1.15 | 0.1.16 |
|---|---|---|
| `conferir` de 3000 parágrafos e 9000 runs (com a releitura), mediana de 7 | 573 ms | 609 ms |
| manual real (2 MB, 52 páginas), na gravação | 232 a 284 ms | 232 a 283 ms |
| arquivo de 13 páginas com sumário, na gravação | 470 a 483 ms | 487 a 497 ms |

Contraprova no arquivo real: o arquivo do escritor antigo é recusado ("formatacao do paragrafo
diferente no paragrafo 1 (espaco_depois_tw 0 -> 160, espacamento_linha_pct 100 -> 108)").

### Páginas: Word × EditDoc ao abrir × EditDoc depois de salvar e reabrir

Offscreen com as fontes do Windows carregadas (Calibri, Arial, Times, Verdana, Cambria...; Aptos
não existe na máquina). Sem elas, o offscreen usa o fallback e as contagens mudam (o arquivo do
defeito dava 4/6 sem as fontes e 4/5 com elas na 0.1.15). Word = `<Pages>` do `docProps/app.xml`
(o que o Word gravou na última vez; "-" = sem `app.xml` ou sem `Pages`).

| Arquivo | Word | 0.1.15 abrir/salvo | 0.1.16 abrir/salvo/salvo 2x |
|---|---|---|---|
| 1: o do defeito (conversor de PDF) | - | 4 / 5 | 4 / 4 / 4 |
| 2 a 4: três variantes de um documento | - | 5 / 5 | 5 / 5 / 5 |
| 5 e 6: o manual, duas cópias (`app.xml` de uma gravação do Word) | 48 | 52 / 52 | 52 / 52 / 52 |
| 7 | 3 | 3 / 3 | 3 / 3 / 3 |
| 8 | 4 | 3 / 3 | 3 / 3 / 3 |
| 9 (com sumário) | 14 | 13 / 13 | 13 / 13 / 13 |
| 10 | - | 27 / 27 | 27 / 27 / 27 |
| 11 | 2 | 2 / 2 | 2 / 2 / 2 |

Sem as fontes (o fallback do offscreen), a 0.1.16 dá 4/4/4, 6, 54/54, 3, 4, 14, 31 e 2 páginas,
sempre iguais nas três aberturas (o 8 e o 9 batem com o Word por acaso: o fallback é mais largo).
Todos gravam nas três vezes, sem falha na conferência nem no validador, sem diferença c14n entre
a 1ª e a 2ª gravação. A diferença que sobra em relação ao Word não vem da gravação (o salvo reabre
igual). Investigado pelas `w:lastRenderedPageBreak` (onde o Word começou cada página na última
gravação) contra a página do mesmo texto no EditDoc:

- **espaço entre parágrafos**: o `QTextDocumentLayout` do Qt 6.11 usa o MAIOR entre o
  `bottomMargin` do bloco de cima e o `topMargin` do de baixo (`layoutBlock`:
  `qMax(blockFormat.topMargin(), previousBlockFormat->bottomMargin())`); o Word soma o espaço
  depois e o espaço antes. O manual usa um estilo de corpo com 12 pt antes e 12 pt depois em 165
  parágrafos: no Word são 24 pt entre eles, no EditDoc 12. Corrigir pede margem derivada dos
  vizinhos, mantida a cada edição (como o recuo escondido da seção): não é de baixo risco;
- **controle de linhas viúvas e órfãs, manter com o próximo, manter linhas juntas** e
  **`contextualSpacing`** não entram no layout (ficam nos extras do `pPr` e voltam ao arquivo). No
  arquivo 8 o Word passa para a página seguinte um parágrafo de três linhas que no EditDoc
  ainda cabe (12 584 twips de 14 004); o EditDoc fica mais denso (3 páginas × 4);
- **entrelinha "múltipla"**: conferida no código do Qt (`getLineHeightParams`: cada linha avança
  `altura × percentual`, a 1ª também) e medida (150 % com Calibri 12: 439,5 twips por linha mais o
  espaço depois), igual ao Word. O `blockBoundingRect` mostra só a altura natural das linhas:
  medir o passo de um bloco ao seguinte, não a altura do retângulo;
- **altura natural da linha no offscreen**: o Arial de 12 pt dá 268 twips (ascendente +
  descendente, sem o `lineGap` da fonte); o Word usa 276 (13,8 pt, com o `lineGap`). Contagem de
  páginas comparável à do Word só no Windows real, não no offscreen.

Fica como pendência (abaixo). Nenhuma dessas diferenças muda entre abrir e reabrir o salvo.

## 0.1.17: paginação mais perto da do Word, medida contra o próprio Word

O oráculo: o Word grava `w:lastRenderedPageBreak` onde começou cada página na última vez que
paginou o arquivo. Cada um vira, numa cópia em memória, um marcador (`w:bookmarkStart/End`, sem
largura) partindo o run; no `QTextDocument`, a posição do marcador diz o parágrafo e a linha em que
o Word quebrou. Para cada quebra: o texto está na mesma página no EditDoc? A página do EditDoc
começa no mesmo parágrafo? Na mesma linha? (Um U+200B no lugar do marcador mudava a altura da
linha: um arquivo ia de 27 a 28 páginas.) Só 5 dos 12 arquivos têm as marcas; o manual foi salvo
pelo EditDoc depois do Word (`Application` = EditDoc no `app.xml`), sem elas: o `Pages` = 48 dele é
o de uma gravação antiga do Word e não pôde ser conferido quebra a quebra.

Medido no Windows real (plataforma `windows` do Qt, janela com `WA_DontShowOnScreen`, nada na
tela) e no offscreen com as fontes do Windows usadas carregadas. Carregar TODAS as fontes no
offscreen mudou o fallback (Arial Unicode): 10 páginas onde o Windows dá 5.

### Causas achadas (por arquivo, na primeira quebra que diverge)

- **Altura da linha.** O Qt 6.11 usa winAscent + winDescent também na plataforma `windows`
  (Arial 12: 268 twips nos dois), sem o lineGap; o Word soma o "espaço externo" (o lineGap do
  hhea que passa da altura do win): 276. Arial e Times New Roman: +3 % a +4 % por linha; Calibri,
  Verdana, Cambria e Segoe UI: nada (medido em `QTextLayout` contra as tabelas da fonte).
- **Parágrafo vazio junto da tabela.** O `QTextDocumentLayout` esconde o bloco vazio logo depois
  de uma tabela (`isEmptyBlockAfterTable`) e o logo antes (`isEmptyBlockBeforeTable`, se não tiver
  fundo). No Word é um parágrafo de verdade. Arquivo 7 (3 páginas, 10 tabelas, cada uma seguida
  de um parágrafo vazio de 1,5 linha): o EditDoc punha a página 2 do Word inteira na 1.
- **Marca de parágrafo.** O parágrafo vazio tem a altura da fonte da marca (`w:pPr/w:rPr`); o
  EditDoc usava a do docDefaults (Arial 12 em vez de Calibri 12 nas caixas vazias do arquivo 7).
- **Espaços junto da tabela.** O Qt ignora o espaço depois do parágrafo antes de uma tabela, o
  espaço antes do parágrafo depois dela e, na célula, o antes do primeiro e o depois do último.
- **Espaço entre parágrafos.** O Qt usa o maior; o Word soma (ECMA-376 17.3.1.33; o colapso é só
  da entrelinha automática do HTML). O `contextualSpacing` tira o espaço entre o mesmo estilo.
  Nos arquivos com oráculo quase não há pares com espaço depois E antes, então o oráculo não o
  separa; ficou pela especificação.
- **Linhas viúvas e órfãs.** Arquivo 8: as três quebras do Word caem no começo de um parágrafo
  que o EditDoc partia com uma linha órfã no pé da página. Ligado por padrão no Word (o arquivo
  não tem `w:widowControl` nenhum).
- **Imagem com entrelinha múltipla.** O proporcional do Qt multiplica a linha da imagem (1,5 x
  a imagem). No arquivo 10, a página 11 do Word tem duas imagens (3480 e 3390 twips), 13 linhas de
  texto (414 cada) e 7 espaços de 160: 1,5 x imagem dá 19 334 twips, mais que a página (14 334);
  a imagem sem o multiplicador dá 13 372 (ou 13 642 com meia linha de texto por imagem), e o
  parágrafo seguinte (988) não caberia: o Word multiplica a linha do texto, não a da imagem.
- **Espaço antes no alto da página.** O `newPage` do Qt faz `y = max(y, topo da página)`: o
  espaço antes que passa da divisa fica em parte na página seguinte. O Word mantém o espaço antes
  inteiro (não há `suppressTopSpacing` nem `suppressSpBfAfterPgBrk` nos arquivos).
- **Não corrigidas:** a página em branco do arquivo 9 (uma quebra de página num parágrafo
  sozinho seguida de uma quebra de seção "próxima página": o Word começa a seção na página
  seguinte à capa, o EditDoc deixa uma página a mais); a viúva de um parágrafo com três linhas ou
  mais em cima (o Word desce UMA linha, o layout do Qt não); a altura das linhas da tabela de
  cabeçalho do arquivo 10 (a primeira quebra do Word vem 1 a 2 linhas antes); o Aptos (arquivos 9
  e 11) não existe na máquina, e o fallback não serve de comparação.

### O que entrou (compensação no formato, `interface/paginacao.py`)

| Parte | Como |
|---|---|
| linha da fonte | entrelinha proporcional x razão Word/Qt da família (`QRawFont`: head, hhea, OS/2); a linha com objeto alto usa a distância somada (`LineDistanceHeight`) |
| espaço somado | o de cima com zero depois, o de baixo com a soma antes; `contextualSpacing` |
| tabela | fundo transparente no vazio de antes; a altura do vazio de depois no espaço do seguinte; os espaços em volta nas margens do quadro |
| marca de parágrafo | o paragrafo vazio com a fonte do `w:pPr/w:rPr` (`para_qt`) |
| regras | viúvas e órfãs (o parágrafo inteiro), manter linhas juntas, manter com o próximo (a cadeia), quebra antes do estilo, espaço antes no alto da página |

Cada parte foi medida contra o oráculo sozinha, numa versão intermediária (ainda sem a regra do
espaço no alto da página e sem a linha da imagem; Windows, quebras certas no mesmo parágrafo /
mesma linha; o arquivo 7 tem 2 quebras, o 8 tem 3, o 10 tem 23; "todas" é a versão final):

| Parte ligada | arq. 7 | arq. 8 | arq. 10 |
|---|---|---|---|
| nenhuma (só a marca de parágrafo) | 0 / 0 | 1 / 0 | 0 / 0 |
| linha | 0 / 0 | 1 / 0 | 1 / 0 |
| espaço | 0 / 0 | 1 / 0 | 0 / 0 |
| tabela | 0 / 0 | 1 / 0 | 2 / 0 |
| regras | 0 / 0 | 1 / 1 | 0 / 0 |
| todas | 2 / 2 | 3 / 3 | 1 / 1 |

### Páginas: Word × EditDoc (Windows e offscreen), 0.1.16 → 0.1.17

Word = `<Pages>` do `docProps/app.xml` ou, sem ele, as marcas + 1.

| Arquivo | Word | Windows 0.1.16 → 0.1.17 | offscreen 0.1.16 → 0.1.17 |
|---|---|---|---|
| 1 (o do defeito da 0.1.16) e a cópia salva pelo EditDoc | - | 4 → 4 | 4 → 4 |
| 2 a 4 | - | 5 → 5 | 5 → 5 |
| 5 e 6: o manual | 48 (gravação antiga) | 52 → 49 | 52 → 49 |
| 7 | 3 | 3 → 3 | 3 → 3 |
| 8 | 4 | 3 → 4 | 3 → 4 |
| 9 (Aptos, que falta) | 14 | 13 → 15 | 13 → 14 |
| 10 | 24 (23 marcas) | 27 → 26 | 27 → 26 |
| 11 (Aptos) | 2 | 2 → 2 | 2 → 2 |

### Acerto das quebras do Word (mesmo parágrafo / mesma linha / texto na mesma página)

| Arquivo | quebras | Windows 0.1.16 | Windows 0.1.17 | offscreen 0.1.16 | offscreen 0.1.17 |
|---|---|---|---|---|---|
| 7 | 2 | 0 / 0 / 0 | 2 / 2 / 2 | 0 / 0 / 0 | 2 / 2 / 2 |
| 8 | 3 | 0 / 0 / 0 | 3 / 3 / 3 | 0 / 0 / 0 | 3 / 3 / 3 |
| 10 | 23 | 0 / 0 / 0 | 1 / 1 / 5 | 0 / 0 / 0 | 1 / 1 / 5 |
| 9 (Aptos) | 13 | 1 / 1 / 6 | 0 / 0 / 9 | 0 / 0 / 5 | 2 / 2 / 11 |
| 11 (Aptos) | 1 | 1 / 0 / 1 | 1 / 0 / 1 | 1 / 1 / 1 | 1 / 0 / 1 |
| total | 42 | 2 / 1 / 7 | 7 / 6 / 20 | 1 / 1 / 6 | 9 / 8 / 22 |

Nos arquivos com as fontes que existem na máquina (7, 8 e 10), o parágrafo da quebra passou de
0 a 6 em 28 e o texto na página certa de 0 a 10. No 10 a primeira quebra já vem 1 a 2 linhas
antes da do Word (a tabela do cabeçalho) e o erro se acumula até o fim (a última quebra fica 46
parágrafos antes; na 0.1.16, 52).

### Desempenho

Custo por tecla (média de 40, `ConjuntoDePaginacao`): compensação 0,3 a 0,8 ms (duas chamadas
por pintura), regras 0,4 a 1,7 ms (2 páginas conferidas); uma tecla em 40 muda uma quebra das
regras e refaz o layout de baixo (até 54 ms no manual sintético e 122 ms no plano, uma vez).
Gate (`teste_desempenho`, p95, mediana de 3 rodadas, mesma máquina, 0.1.16 → 0.1.17): capa
15,5 → 18,3; sumário 18,0 → 20,3; corpo 13,1 → 14,1; antes da capa 26,1 → 27,6; 2000 revisões
13,8 → 14,4; o documento simples de referência 8,9 → 11,6; plano (pintura) 7,3 → 13,3, 6,6 →
10,8, 9,6 → 9,8 (a tecla do Qt, 35 a 38 ms, continua a exceção conhecida). Todos dentro do
critério do teste (ate' 2,5 x o simples). A vista passou a refazer tudo abaixo quando o bloco de
baixo ou a base da tabela se movem (a quebra das regras segura a altura do documento).

### Regressão

Os 12 `.docx` (cópias temporárias, plataforma `windows`): abrir → salvar como → reabrir →
salvar → reabrir: todos gravam, sem aviso, conferência e validador passando, sem diferença c14n
entre a 1ª e a 2ª gravação, mesmas páginas nas três aberturas, documento sem "alterado" ao abrir.

## 0.1.18: tirar os trancos da paginação (medição e histerese da quebra do motivo 3)

A 0.1.18 foi planejada para fazer a recomputação da paginação parar cedo. Antes de mudar código,
mediu-se onde vai o tempo de uma tecla com quebra que muda. O que entrou está em "Histerese" no
fim desta seção.

### O que já converge

`ConjuntoDePaginacao._regras_desde` já para quando a assinatura de cada página (o começo dela:
bloco, linha, topo) volta a bater com o plano anterior, a partir da página editada e da última
mudança (`_inicios`). Por tecla, o paginador confere de 1 a 14 páginas (300 teclas no plano real,
média de 1 a 2). A cadeia de "manter com o próximo" já é avaliada inteira em `_manter_com_proximo`
e `_precisa`, não só o próximo bloco. O que falta convergir não é o paginador.

### Onde vai o tempo (offscreen, `teste_desempenho` como base, janela 1000 × 800)

Medição por tecla (`medir_tecla`, scratchpad fora do repositório): `keyClick` (insertText e o
layout que o Qt refaz) e a pintura, com o paginador dentro da pintura. Uma rodada por ponto, 80 a
400 teclas; o p95 é do total (tecla + pintura).

| Documento (ponto) | teclas | p95 total | pico | teclas com quebra mudando |
|---|---|---|---|---|
| manual sintético (corpo) | 400 | 7,3 ms | 15,7 ms | 4 |
| manual sintético (início, antes da capa) | 120 | 11,0 ms | 34,4 ms | 1 |
| manual sintético (sumário) | 120 | 9,6 ms | 26,3 ms | 2 |
| manual com capa cheia (início) | 200 | 12,7 ms | 29,5 ms | 0 |
| manual real (1/3) | 300 | 7,1 ms | 15,0 ms | 1 |
| plano sintético (1/3) | 400 | 24,8 ms | 39,0 ms | 2 |
| plano sintético (célula) | 200 | 16,8 ms | 35,4 ms | 2 |
| plano sintético (início) | 200 | 24,2 ms | 32,9 ms | 0 |
| plano real (documento de referência, 1/3) | 300 | 16,6 ms | **73,3 ms** | 3 |
| plano de ação real (1/3) | 300 | 4,5 ms | 7,0 ms | 0 |

No plano real, a tecla de pico (9 mudanças de quebra) gastou 39 ms no paginador e 12 ms no
`insertText`; a de 6 mudanças gastou 33 ms. A média do paginador, sem os picos, é 1 a 3 ms por tecla
(`cProfile`: 0,88 s em 309 chamadas de `atualizar_secoes`).

Separação entre o paginador e o Qt (perfil, plano real, 300 teclas): `insertText` 4,1 s (o layout
das tabelas que o Qt refaz, como já medido em 0.1.14); `setBlockFormat` 0,5 s; `endEditBlock` 0,14 s
em 25 chamadas (cerca de 6 ms cada: é o relayout que o Qt faz quando um formato de bloco muda);
o paginador (`regras` + `compensar`) 0,8 s no total. Cada mudança de quebra custa um relayout do Qt
de ~5 ms; por isso o pico é proporcional ao número de mudanças, não ao número de blocos conferidos.

### Causa dos picos: ida e volta de quebras

O rastro das mudanças (`rastro_ajustes`, scratchpad) mostra o que o paginador faz em um pico:

- tecla 57: liga quebra no bloco 216, liga em 422, desliga em 426, liga em 446, liga em 500,
  desliga em 517, desliga em 549, liga em 549, desliga em 549: 9 mudanças, 4 delas no mesmo
  bloco 549;
- tecla 249: liga 215, liga 260, liga 379, liga em 549, desliga em 549, liga em 549: 6 mudanças.

O bloco 549 vai e volta. O motivo 3 ("o parágrafo começa a página, tem espaço antes e não cabe")
liga a quebra; na conferência seguinte, `_avaliar` pergunta por `_precisa` (o bloco ainda precisa
descer, simulado sem a quebra) e desliga, porque sem a quebra o bloco cabe no pé da página de cima;
a mudança seguinte nas páginas de cima faz de novo o bloco começar a página. Isso é um ponto fixo
que não fecha. O `MAX_POR_BLOCO = 3` limita a volta, mas cada volta custa um relayout.

### O que isso diz sobre a meta

- A convergência por assinatura de página já existe, e não é ela que custa.
- O custo que sobra é o relayout do Qt a cada mudança de quebra (~5 ms), e o número de mudanças.
  Os picos de 54 ms e 122 ms da 0.1.17 não foram reproduzidos nesta rodada; o de 73 ms no plano
  real é o maior medido, e as mudanças do mesmo bloco de ida e volta são a parte evitável.
- Para cair de 73 ms para 16 ms, a saída provável é decidir as quebras em Python (simulação sem
  o Qt) e aplicar as mudanças de uma vez num bloco de edição, com a conferência só no fim. Isso é
  reescrita do modelo de quebras, não um ajuste de parada, e mexe nos números de páginas que a
  0.1.17 mediu contra o Word: não foi feito nesta rodada.
### Histerese da quebra do motivo 3 (entrou)

A causa do ping-pong: o motivo 3 liga a quebra quando o bloco já começa a página sem ela
(`primeiro`), e `_precisa` a desliga quando o bloco caberia na página de cima. Com o layout da
página de cima mudando a cada tecla, o bloco 549 do plano real ia e voltava (liga, desliga, liga,
desliga, na tecla 57). Agora:

- liga (motivo 3) só se `_precisa(bloco, anterior)` diz que o bloco precisa descer (o mesmo
  critério de antes, sem folga);
- desliga só se `_precisa(..., margem=HISTERESE_TW)` diz que sobram 720 twips no pé da página de
  cima (`HISTERESE_TW`, `interface/paginacao.py`; zero volta ao comportamento da 0.1.17).

Entre as duas faixas a quebra fica como está. Medido (scratchpad, mesmos scripts):

| Medida | 0.1.17 (`HISTERESE_TW=0`) | 0.1.18 (720) |
|---|---|---|
| tecla 57 do plano real: mudanças de quebra | 9 (bloco 549: 4) | 6 (549: 0) |
| tecla 249 do plano real: mudanças de quebra | 6 | 3 |
| páginas do plano real depois de 300 teclas (1/3) | 16 | 15 |
| oráculo dos .docx de Downloads (páginas; par, lin de cada) | igual | igual |

O oráculo não muda em nenhum dos 15 `.docx` de Downloads (páginas e acerto por parágrafo e linha);
a contagem de páginas ao abrir, no ambiente desta rodada, dá 46 no manual (a 0.1.17 registrou 49
no Windows; não foi reproduzido aqui: sem diferença entre 0 e 720). O gate (intercalado, zero e
720, mesma rodada): manual sintético corpo 7,8 e 7,6 ms; capa cheia no início 14,0 e 14,8 ms (p95
total); sem piora fora do ruído.

Não atingido. Numa rodada tranquila, a tecla 57 do plano real gastou 73 ms no total (39 ms no
paginador); nesta rodada, com a máquina carregada, a mesma tecla gastou ~170 ms (80 a 88 ms no
paginador) com 9 mudanças e ~140 ms (80 ms) com 6. A redução de 9 para 6 mudanças deu só ~8 % no
paginador com a máquina carregada, então o custo por mudança não é só o número delas. Não há
medida tranquila do depois: as duas rodadas de 0 e 720 foram feitas carregadas. A meta de 16 ms
continua exigindo decidir as quebras sem o Qt (ver acima).

Contraprova: `testar_histerese` (tests/teste_paginacao_word.py) usa uma fixture em código com a
faixa estreita (o parágrafo cabe com pouca folga); com `HISTERESE_TW = 0` a suíte acusa. Não
consegui uma fixture sintética que oscile de verdade (as que tentei não oscilam); a oscilação
medida é a do plano real, que não entra no repositório.

### Qualidade de imagem reduzida (entrou)

O corpo (`desenhar_folha`, `interface/vista_paginas.py`) não pedia `SmoothPixmapTransform`: uma
imagem reduzida amostrava o pixel mais próximo e saía serrilhada. Agora o hint vai antes do
`draw` do corpo, dentro do save/restore. Gate (`medir_tecla`, scratchpad fora do repositório;
antes = cópia da árvore sem o hint, depois = com o hint; 3 rodadas intercaladas, 400 teclas cada;
p95 do total, em ms):

| Ponto | antes (r1, r2, r3) | depois (r1, r2, r3) | mediana antes / depois |
|---|---|---|---|
| manual sintético (corpo) | 8,6; 8,0; 7,5 | 7,9; 8,9; 7,5 | 8,0 / 7,9 |
| manual com capa cheia (início) | 16,5; 16,8; 16,3 | 16,5; 17,3; 16,2 | 16,5 / 16,5 |
| documento simples (corpo) | 6,7; 7,4; 6,5 | 6,8; 6,5; 7,7 | 6,7 / 6,8 |

Nenhum ponto passa de 1,5 ms de diferença entre as medianas: sem regressão fora do ruído.

Qualidade: `testar_reducao_suave` (tests/teste_imagens.py) pinta listras verticais de 1 px
(vermelho e branco) reduzidas a 1/4 pelo painel real. O desvio das colunas em relação à metade
de tinta (0 é o ideal) fica em 0,005 com o hint. Contraprova: a mesma imagem pelo QPainter sem o
hint dá 1,000 (0,000 com o hint), e a árvore antes da mudança reprova o teste na tela (1,000).

## 0.1.19: colunas de texto na tela, no PDF e na impressão (spike, adiado)

Spike feito em 22/10/2026, só leitura de código (nenhuma linha do EditDoc alterada, nenhuma medida
nova de tempo). Base: o spike da 0.1.14 (um `QTextDocument` com `pageSize` de uma coluna, as N
páginas do Qt dobradas numa folha, layout de 2 a 4 ms) e o código da 0.1.18.

Meta pedida: `w:cols` igual (num, space, equalWidth), quebra de coluna (`w:br type="column"`),
`w:sep`, e seção contínua com colunas no meio da página.

### Mecanismo avaliado

- Dobrar páginas do Qt em folhas (o spike da 0.1.14). O Qt continua com uma altura de página, e
  cada folha passa a ser N páginas do Qt lado a lado. O custo está em todo lugar que supõe
  "folha n = Qt page n" (ver contagem abaixo).
- Uma coluna por `QTextFrame` ou por `QTextDocument` por seção: descartado (cursor, seleção,
  desfazer e localizar atravessando colunas teriam de ser refeitos; já era o caso da 0.1.12).
- Colunas como pintura pura sobre o texto de uma coluna: não existe, o fluxo do texto é do Qt.

### Custo de integração (contagem no código da 0.1.18, `editdoc/` sem testes)

| Área | Onde o pressuposto mora | Efeito |
|---|---|---|
| Mapa e tiles | `LayoutPaginado.hb` (11 arquivos), `pagina_de_y` (4), `numero_paginas` (6), `VistaPaginas._tile`, `desenhar_folha` | Um tile passa a mostrar N faixas; o `Mapa` vira folha → páginas do Qt |
| Cursor e caret | `retangulo_cursor` (5 arquivos), `pagina_do_cursor` (3), `ajustar_para_pagina` (3), `_retangulo_do_caret` | O x do caret vem da coluna, não só do y |
| Hit-test | `painel_documento.posicao_em` e os `hitTest` de `posicao_em`, arraste e alças (4 pontos só nele), `objetos.py:185`, `notas.py:1094`, `paginacao.py:450` (que testa `pagina * hb`), `vista_paginas.py:94,1536` | Cada ponto de clique tem de virar (folha, coluna, y) e voltar |
| Seleção e arraste de objeto | `_arraste`, `_geometria_do_arraste`, `flutuante_das_faixas_em` | Dependem de hit-test e de folha |
| Objetos flutuantes | `flutuantes.Contexto.topos/folhas` e `_folha_para_flutuantes` | O relativo à página passa a ser relativo à coluna |
| Notas de rodapé | área de notas por folha (`interface/notas.py`), `paginacao.py` (compensação de notas) | A nota fica no pé da folha, não da coluna |
| Campos | `campos_da_folha`, PAGE, NUMPAGES, SECTIONPAGES (10 arquivos do pacote citam os campos) | O número de página é da folha; NUMPAGES conta folhas |
| Paginação (0.1.17/0.1.18) | `interface/paginacao.py` (694 linhas): assinatura por página, histerese do motivo 3, espaçador das notas, `_avaliar` | Toda a regra de quebra é por página do Qt; com colunas, a "página" da regra vira coluna e a altura da folha muda |
| Seção contínua no meio da folha | `ConjuntoDeSecoes.mapear`, `secao_da_folha`, `topo_da_pagina` | A seção contínua começa numa coluna, e a altura da coluna não é a da folha: precisa de páginas do Qt de alturas diferentes, e o balanceamento da última folha é iterativo |
| Quebra de coluna no meio do parágrafo | `leitor.py:533` (vira `MarcaQuebra("coluna")`), `modelo/documento.py:274` | Hoje é caractere de objeto; o Qt não quebra coluna. Teria de partir o parágrafo, como a quebra de página |
| Impressão e PDF | `impressao.py` (509 linhas), `preparar_para_impressao`, `leitor_pdf` dos testes | A folha impressa tem N colunas; o PDF e a impressão repetem o mapa |
| Desfazer | comandos de edição e `formato do quadro raiz` | Pouco afetado: colunas são formato de seção (já passam pelo `ConjuntoDeSecoes`) |
| Gravação | `formato_docx/secoes.py` (w:cols em c14n) | Já preserva w:cols; a escrita de `w:br type="column"` e de `w:sep` seria nova |

Conclusão do spike: o layout do texto em colunas do Qt funciona (a medida da 0.1.14 continua
valendo), mas o que muda é o mapa folha → página do Qt, e ele está em cursor, hit-test, tiles,
notas, campos, paginação com compensação, impressão e PDF. Não há como fazer isso como "um
ajuste na pintura".

### Veredito

Não entra na 0.1.19. Risco alto para o arquivo real (a paginação da 0.1.17/0.1.18 foi medida
página a página contra o Word; mexer no mapa a põe em risco) e sem como medir a interação com
o cursor e a impressão sem uma sessão de tela no Windows. O aviso de colunas fica como está. Caminho
para uma versão própria, na ordem: (1) separar no `ConjuntoDeSecoes` a folha da página do Qt, sem
colunas (nada muda, testes atuais passam); (2) colunas iguais só em seção de quebra de página
(folha = N páginas do Qt, sem seção contínua); (3) quebra de coluna no parágrafo e `w:sep`;
(4) seção contínua com colunas no meio da folha, por último.

## 0.1.20: folha × página do Qt (passo 1 das colunas, sem mudança de comportamento)

Primeiro passo do caminho de "0.1.19": separar a folha (página impressa ou visível, com cabeçalho,
rodapé e margens da seção) da página do Qt (unidade de paginação do QTextDocument). Hoje as duas
coincidem: a folha n é a página n do Qt, faixa [n*hb, (n+1)*hb). A identidade mora numa só camada,
`modelo/folhas.MapaFolhas` (sem Qt), exposta como `LayoutPaginado.mapa`: `topo(n)`, `fim(n)`,
`pagina_de_y(y, folga)`, `folha_de_y(y, folhas)`, `folha_da_pagina(p)`.

### O que migrou (trechos trocados, em editdoc/)

| Arquivo | Trechos | Uso |
|---|---|---|
| `modelo/folhas.py` | 6 | `Mapa` (tela/documento) passa pela camada; a própria camada |
| `interface/notas.py` | 52 | planos das notas: `_topo`/`_fim`/`_pe`, `_medir`, espaçadores, distribuição, área de notas por folha (`painter.translate`) |
| `interface/paginacao.py` | 11 | regras do Word: páginas de linha e de tabela, hit-test da pagina, assinatura, pe' da pagina |
| `interface/vista_paginas.py` | 9 | desenho da folha (`translate`, recorte), tiles (`_tile`, `_repintar_partes`), faixa de quebra, rolagem |
| `interface/secoes.py` | 3 | `mapear`: primeira folha de cada seção (a conversão página do Qt -> folha fica explícita) |
| `interface/layout_paginado.py` | 3 | criação do mapa e `pagina_de_y` (cursor, clique, caret) |
| `ponte_qt/flutuantes.py` | 3 | `Contexto.pe_da` e `folha_de` (objetos flutuantes) |
| `ponte_qt/campos.py` | 2 | `_indice` (campos PAGE e NUMPAGES: a folha de um y) |
| `interface/impressao.py` | 3 | comentários na margem da folha (impressão e PDF) |
| `interface/painel_documento.py` | 2 | clique em flutuante na folha; posição da imagem selecionada |
| `edicao/objetos.py` | 1 | ancoragem de objeto (`_bloco_para_ancora`) |

Somam 95 trechos de texto (cada um pode ser uma ou mais ocorrências). O que sobrou de `hb` é altura
da página (chave de cache, limite do corpo, `hb - 1`), não deslocamento de folha: `grep` no
`editdoc/` mostra só essas leituras.

### Ficou acoplado, e por quê

- `pagina_de_y` e `pagina_do_cursor` continuam com o nome de antes (testes e a janela usam; trocar
  o nome seria reescrever verificação). O que mudou é quem faz a conta: a camada.
- Folhas a mais (só notas de fim e de rodapé continuadas, depois do texto) não têm página do Qt. O
  plano de notas as trata como `n >= paginas_do_texto()` com a conta da identidade (`topo(n)`).
  Quando as colunas vierem, este é o ponto que precisa de resposta própria da camada.
- Paginação (0.1.17/0.1.18) continua contando páginas do Qt: é a regra certa para o passo 1, e a
  camada só converte. Com colunas, a regra passa a ser por folha; isso é o passo 2.
- `ConjuntoDeSecoes` continua com `info.hb` (altura do corpo de cada seção): é geometria da seção, não
  conversão de folha.

### Medido

- Suíte: base 3384 verificações (`git` HEAD 87959e4); depois, 3391 (7 da camada, com contraprova) e
  0 falhas. `teste_notas` chamava `_medir(cat, hb)`, `_linhas_da_pagina(med, k, hb)` e
  `_distribuir(..., hb, ...)` (assinatura privada): as chamadas passaram a usar a camada, sem retirar
  nenhuma verificação.
- Regressão: 14 `.docx` reais de uma pasta pessoal (somente leitura, nomes fora do repositório): abrir, salvar,
  reabrir, salvar, na 0.1.19 e na 0.1.20 (`QT_QPA_PLATFORM=windows`, fontes do Windows). Páginas
  abertas e reabertas iguais em todos; c14n de todas as partes (datas de criação e alteração do
  `docProps/core.xml` fora, porque são a hora do salvamento) iguais em todos; o salvo 1 e o salvo 2
  iguais nos 14. Saída JSON idêntica nas duas árvores.
- Gate de desempenho (`tests/teste_desempenho.py`, p95 de 80 teclas com a pintura, mediana por ponto,
  3 rodadas intercaladas 0.1.19 e 0.1.20, em ms):

| Ponto | 0.1.19 (rodadas 1, 2, 3) | 0.1.20 (rodadas 1, 2, 3) | Diferença máxima |
|---|---|---|---|
| capa | 8,3 · 7,7 · 8,0 | 8,0 · 7,9 · 8,0 | 0,3 |
| sumário | 9,5 · 9,0 · 9,3 | 9,1 · 8,8 · 8,8 | 0,5 (a 0.1.20 mais rápida) |
| corpo | 7,0 · 6,6 · 6,5 | 6,7 · 7,2 · 6,3 | 0,6 (sinal trocado: ruído) |
| antes das âncoras da capa | 12,8 · 12,9 · 12,6 | 12,7 · 12,7 · 12,4 | 0,2 |
| 2000 revisões | 5,8 · 6,0 · 5,9 | 5,7 · 5,9 · 5,7 | 0,2 |

Nenhum ponto passa de 1,5 ms, e o sinal da diferença troca de rodada para rodada: ruído. Os 6
gates passaram nas duas versões.

### Veredito do passo 1

Feito, sem mudança de comportamento: mesmas páginas, mesmos pixels (suíte de tela e de PDF), mesmo
arquivo salvo (c14n da regressão). O próximo passo é o 2 (colunas iguais só em quebra de página),
que é o primeiro com folha ≠ página do Qt de verdade; ele continua adiado até a sessão de tela no
Windows.

## 0.1.22: página em branco antes da quebra de seção (quebra de página no próprio parágrafo)

O defeito, na 0.1.17 já anotado como "não corrigido" (arquivo 9, "a página em branco"): um parágrafo que
só tem `w:br type="page"` seguido do parágrafo com o `w:sectPr` (quebra de seção "próxima página").
Confirmado no código e no documento de referência (SIM, Aptos ausente nesta máquina): o SIM tem o
parágrafo só-quebra (bloco 9) e o parágrafo com o `sectPr` (bloco 10), e no `w:body` o `lastRenderedPageBreak`
do Word cai no "Sumário" (o bloco 11): o Word põe a quebra e a seção na página da capa.

Causa: `formato_docx/leitor._paragrafos` lê o parágrafo só-quebra como `quebra_antes` dele mesmo, e
`ponte_qt/para_qt` grava isso como `PageBreak_AlwaysBefore`: o Qt começa uma página nesse parágrafo (vazio).
O `sectPr` vira `PageBreak_AlwaysAfter` (quebra derivada, `interface/secoes.conferir_formatos`), e a
seção seguinte começa numa página depois: a página do parágrafo só-quebra fica sozinha.

Medido na 0.1.20 (Windows, `QT_QPA_PLATFORM=windows`): SIM com 15 páginas; a página 2 contém só o
parágrafo só-quebra e o `sectPr`, e o Sumário começa na 3.

### O que mudou

- Parágrafo só-quebra (sem runs, sem `sectPr` no mesmo `w:p`): `PageBreak_AlwaysAfter` (`para_qt`).
  Ele fica na página de cima, como no Word. Com texto (digitado depois), o `de_qt` separa o texto
  e um parágrafo só-quebra depois dele, para o arquivo voltar igual.
- Quebra do usuário no fim (`ponte_qt/secoes.quebra_so_depois`): não é a quebra derivada da seção.
  `interface/secoes.conferir_formatos` não liga a quebra derivada da seção quando o parágrafo de
  cima é só-quebra (`_quebra_do_usuario_logo_antes`): a quebra do usuário já termina a página.
- Regras do Word (`interface/paginacao._avaliar`): o bloco que vem depois de uma quebra do usuário no
  fim do parágrafo não recebe quebra das regras (viúva, manter com o próximo, topo). Sem isso a
  quebra das regras entrava logo depois e a página em branco voltava (o Contrato ia de 6 a 7 páginas).
- Linha "Quebra de página" (`interface/vista_paginas._blocos_com_quebra`): para a quebra no fim, a
  linha vai no fim do parágrafo que a leva (a lista guarda o bloco seguinte, que a linha desenha acima).
- Enter, copiar e colar: o Enter tira a quebra do bloco novo (como antes). O HTML do Qt leva
  `page-break-after` e o colar devolve a quebra (medido no teste).

Nada disso muda o arquivo gravado: o `w:br type="page"` continua no mesmo parágrafo; `c14n` igual à 0.1.20
nos 14 `.docx` de Downloads (regressão abrir-salvar-reabrir-salvar).

### Páginas e acerto das quebras (oráculo `lastRenderedPageBreak`, Windows, 14 arquivos de Downloads)

Acerto = (mesmo parágrafo / mesma linha) da página que o Word começa, por marca do Word.

| Arquivo | quebras do Word | páginas antes | páginas depois | acerto antes (par/lin) | acerto depois (par/lin) |
|---|---|---|---|---|---|
| doc_01 | 0 | 4 | 4 | 0/0 | 0/0 |
| doc_02 | 0 | 4 | 4 | 0/0 | 0/0 |
| doc_03 | 0 | 5 | 5 | 0/0 | 0/0 |
| doc_04 | 0 | 5 | 5 | 0/0 | 0/0 |
| doc_05 | 0 | 5 | 5 | 0/0 | 0/0 |
| doc_06 | 0 | 6 | 6 | 0/0 | 0/0 |
| doc_07 | 0 | 49 | 49 | 0/0 | 0/0 |
| doc_08 | 0 | 49 | 49 | 0/0 | 0/0 |
| doc_09 | 0 | 49 | 49 | 0/0 | 0/0 |
| doc_10 | 2 | 3 | 3 | 2/2 | 2/2 |
| doc_11 | 3 | 4 | 4 | 3/3 | 3/3 |
| doc_12 | 23 | 26 | 26 | 1/1 | 1/1 |
| doc_13 | 1 | 2 | 2 | 1/0 | 1/0 |
| doc_14 (SIM) | 13 | 15 | 13 | 0/0 | 1/1 |

O SIM: Word = 14 páginas. Com a correção, o Qt põe a capa numa página, o sumário na 2, e o "1. Histórico" na 3
(como o Word, pelas marcas 1 e 2). A partir daí as páginas do EditDoc condensam mais texto que as do Word
(o Word começa a página 4 no bloco 109, "Anexo IV"; o EditDoc a começa no 121): a fonte Aptos não existe nesta máquina e o
fallback tem a linha mais baixa (já anotado na 0.1.17). A contagem de 13 não é a de 14 do Word por isso,
e não é só a quebra. Uma variante intermediária, sem a regra que impede a quebra das regras logo depois da quebra do
usuário, dava 14 páginas, mas com uma página em branco entre o sumário e o histórico, que o Word não tem:
foi descartada.

### Gate de desempenho (p95 da digitação, 80 teclas com pintura, uma medida por processo)

Árvore base = 0.1.20 (`git archive HEAD`), árvore nova = 0.1.22, alternadas, offscreen, um processo por medida (ms):

| Rodada | manual base | manual novo | simples base | simples novo |
|---|---|---|---|---|
| 1 | 5,93 | 5,65 | 6,81 | 6,91 |
| 2 | 6,09 | 5,65 | 6,74 | 7,37 |
| 3 | 5,65 | 5,49 | 6,60 | 7,94 |
| 4 (novo primeiro) | - | - | 7,01 | 6,47 |
| 5 (novo primeiro) | - | - | 7,31 | 7,02 |
| 6 (novo primeiro) | - | - | 6,91 | 6,65 |
| 7 (novo primeiro) | - | - | 6,45 | 6,88 |

Diferença máxima do novo sobre a base: 1,34 ms num simples (rodada 3), abaixo de 1,5 ms; nas rodadas 4 a 7
a diferença oscila de -0,54 a +0,43 ms. Manual: negativo nas três. Dentro do ruído.

### Contrapartes e limites

- Copiar só a marca de um parágrafo só-quebra (seleção de 1 caractere) não leva a quebra, nas duas árvores
  (medido: 0.1.20 e 0.1.22). Já era assim; não foi tratado.
- Ctrl+Enter num parágrafo vazio continua como antes (a quebra no bloco novo, `PageBreak_AlwaysBefore`).
  Ao salvar e reabrir, o mesmo trecho vira parágrafo só-quebra (no fim). Pode haver uma linha de diferença
  entre a tela da sessão e a tela depois de reabrir. Não medido.
- A linha "Quebra de página" de um parágrafo só-quebra fica no fim dele (o bloco seguinte começa a página).
- Não conferido no Word: abrir o SIM salvo pela 0.1.22 (esperado 14 páginas no Word, sem a página em branco) e
  o arquivo com quebra digitada no parágrafo só-quebra.

## 0.1.23: PySide6 6.12.0 (troca de dependência, sem mudança de código)

Troca de `PySide6-Essentials==6.11.2` por `==6.12.0` (`requirements.txt`; `lxml` e os demais não mudam).
O projeto usa só o Essentials: o `PySide6_Addons` não entra. O `.spec` não cita versão. Plataforma de
medição: Windows 11, Python 3.13.17, offscreen para a suíte e o gate, `windows` para o oráculo e a regressão.

Venv de teste em `%TEMP%\ed123` (fora do repo), com `PySide6-Essentials` 6.12.0, shiboken6 6.12.0, lxml 6.1.3,
python-docx 1.2.0 e pyinstaller 6.22.3. O `.venv` do repo ficou em 6.11.2 até o fim.

### Suíte e build

| Verificação | 0.1.22 (6.11.2) | 0.1.23 (6.12.0) |
|---|---|---|
| `tests/rodar_todos.py` (offscreen) | 3411 ok, 0 falhas | 3411 ok, 0 falhas (`teste_base` passou com a seção do CHANGELOG) |
| Build (suíte, PyInstaller, autoverificação, fumaça, ZIP) | BUILD OK, autoverificação "EditDoc 0.1.22" | BUILD OK, autoverificação "EditDoc 0.1.23"; a `Qt6Core.dll` embutida diz 6.12.0 |

O build da 0.1.23 foi feito com o Python do venv de teste, repetindo as cinco etapas do `build.bat`
(o `build.bat` fixa o `.venv` do repo). Nenhum `EditDoc.exe` estava aberto.

### Páginas (oráculo `lastRenderedPageBreak`, Windows, 14 `.docx` de Downloads, somente leitura)

Obs.: o enunciado falava em 15 arquivos; a pasta tem 14 `.docx`, e o oráculo e a regressão usam os 14.

| Doc | Quebras do Word | Páginas 0.1.22 | Páginas 0.1.23 | Acerto 0.1.22 (par/lin) | Acerto 0.1.23 (par/lin) |
|---|---|---|---|---|---|
| 01 | 0 | 4 | 4 | 0/0 | 0/0 |
| 02 | 0 | 4 | 4 | 0/0 | 0/0 |
| 03 | 0 | 5 | 5 | 0/0 | 0/0 |
| 04 | 0 | 5 | 5 | 0/0 | 0/0 |
| 05 | 0 | 5 | 5 | 0/0 | 0/0 |
| 06 | 0 | 6 | 6 | 0/0 | 0/0 |
| 07 | 0 | 49 | 49 | 0/0 | 0/0 |
| 08 | 0 | 49 | 49 | 0/0 | 0/0 |
| 09 | 0 | 49 | 49 | 0/0 | 0/0 |
| 10 | 2 | 3 | 3 | 2/2 | 2/2 |
| 11 | 3 | 4 | 4 | 3/3 | 3/3 |
| 12 | 23 | 26 | 26 | 1/1 | 1/1 |
| 13 | 1 | 2 | 2 | 1/0 | 1/0 |
| 14 (SIM) | 13 | 13 | 13 | 1/1 | 1/1 |

Nada piorou. A medição da 0.1.23 foi feita na árvore final; a da 6.12 sobre o código 0.1.22 deu o mesmo.

### Regressão (abrir, salvar, reabrir, salvar; 14 `.docx`)

Em todos os 14: c14n igual à 0.1.22 em todas as partes (comparação por hash da forma canônica, `core.xml`
sem a data de gravação), mesmo número de páginas na abertura e na reabertura, e salvo 1 igual ao salvo 2.

### Gate de desempenho (p95 da digitação, `gate_p95.py`, 80 teclas com pintura, um processo por medida, ms)

Três rodadas intercaladas (rodada 1 base primeiro, rodada 2 novo primeiro, rodada 3 base primeiro):

| Rodada | manual 0.1.22 | manual 0.1.23 | simples 0.1.22 | simples 0.1.23 |
|---|---|---|---|---|
| 1 | 6,42 | 6,31 | 7,88 | 8,30 |
| 2 | 6,45 | 6,25 | 8,78 | 8,17 |
| 3 | 6,61 | 6,09 | 7,79 | 7,46 |

Diferença (0.1.23 menos 0.1.22): manual -0,11, -0,20 e -0,52 ms; simples +0,42, -0,61 e -0,33 ms. A maior
diferença positiva é +0,42 ms, abaixo de 1,5 ms, e o mesmo código varia até quase 1 ms entre rodadas. Dentro do ruído.

### Limites

- Não medido no Windows com o Word: a paginação do SIM segue em 13 páginas (o Word dá 14), pela mesma causa
  de fonte ausente anotada na 0.1.22.
- A leitura de tela (limite do PySide6) não foi reavaliada na 6.12.

## Pendências

- 0.1.15: a tecla antes das tabelas do plano (20 a 28 ms do `QTextDocumentLayout`) só sai com
  uma reescrita (layout próprio para tabelas ou documento por trecho; ver "0.1.15"). O `.docx`
  real que abria com 4 páginas e reabria com 6 foi resolvido na 0.1.16.
- 0.1.16: paginação mais perto da do Word: feita na 0.1.17 (ver "0.1.17"). Conferir no Word: a
  fonte do texto sem formatação num arquivo sem `styles.xml` (Times New Roman 10).
- 0.1.22: abrir no Word, sem reparo, o SIM salvo pela 0.1.22 (esperado 14 páginas e sem página em branco
  entre a capa e o sumário) e um arquivo com texto digitado no parágrafo só com a quebra (ver "0.1.22").
- 0.1.17: a viúva de três linhas ou mais (descer uma linha só), a quebra de página seguida de
  quebra de seção "próxima página" (página a mais) e o espaço no começo e no fim da célula (a
  altura das linhas de tabela entrou na 0.1.26; a viúva e o espaço da célula foram medidos na
  0.1.26 e não entraram: ver "0.1.26"); conferir no Word a soma dos espaços (o oráculo não a
  separou) e a linha da imagem com entrelinha múltipla (imagem + meia linha do texto, deduzido do
  arquivo 10).
- 0.1.26: a primeira quebra do doc_12 (Word bloco 36, EditDoc 37): resolvida na 0.1.27 (rodapé com
  o parágrafo vazio depois da tabela e recuo esquerdo negativo, juntos; ver "0.1.27"). O doc_12 da
  quebra 3 em diante foi medido na 0.1.28 e não é defeito do EditDoc que o oráculo confirme: as
  marcas do arquivo não são uma paginação consistente do conteúdo atual (ver "0.1.28").
  Confirmado em 02/11/2026: aberto no Word para Windows, o doc_12 tem 26 páginas, o mesmo número do
  EditDoc (o "24" vinha das marcas gravadas pelo Word for the web). Fica o
  doc_14, mais alto que o do Word nas tabelas (quebras antes das do Word), com a fonte Aptos 9 nas
  células (ver "0.1.26").

- C5 (teclas mortas ABNT2, AltGr e Win+.) pelo roteiro em `spikes/pagina/RESULTADO.md`.
- 0.1.10: abrir no Word, sem reparo, um arquivo com notas gravado pelo EditDoc (nota nova,
  editada, convertida, com marca personalizada). O ponto "sumário" de 95 ms foi medido e
  corrigido na 0.1.11 (era a posição 0, antes das âncoras da capa).
- 0.1.11: abrir no Word, sem reparo, o arquivo que não salvava até a 0.1.10, gravado pela 0.1.11.
- 0.1.12: abrir no Word, sem reparo, um arquivo de três seções (uma paisagem, cabeçalhos
  herdados, página ímpar) gravado pelo EditDoc, e um com quebra de seção inserida e apagada.
- 0.1.12/0.1.14: digitação no arquivo real de duas seções a 1/3: a parte do EditDoc foi cortada
  na 0.1.14 (87 → 50 ms no roteiro da janela de 1400 × 950); o resto é o `insertText` do Qt, que
  refaz todas as tabelas abaixo do ponto (26 a 28 ms). Caminhos: um documento por trecho entre
  tabelas, ou layout próprio das tabelas de baixo (reescritas grandes).
- 0.1.14: abrir no Word, sem reparo, um arquivo com linha e coluna excluídas com o controle ligado,
  um movimento (recortar e colar) e as rejeições de tabela, célula e seção.
- 0.1.14: colunas de texto na tela e no PDF (spike feito, adiado: ver "0.1.14"; reavaliado na
  0.1.19, adiado de novo: ver "0.1.19", começando pela separação folha × página do Qt). Passos 2 e 3
  feitos na branch `colunas` (ver "Colunas iguais: passos 2 e 3"); falta o passo 4 (seção contínua)
  e abrir no Word um arquivo de colunas salvo pelo EditDoc para comparar as quebras de coluna.
- 0.1.13: abrir no Word, sem reparo, um arquivo com alterações controladas gravado pelo EditDoc
  (digitar, apagar, formatar e Enter com o controle ligado, dois autores; aceitar e rejeitar
  parte delas) e conferir que o Word mostra as mesmas revisões, autores e datas.
- Abrir uma amostra `.docx` gerada pelo spike no Word, sem reparo. As amostras estão
  em `%TEMP%\claude\...\scratchpad\spike-docx`, fora do repositório.
- Cache de página: medido no Gate do M3 (acima). Adotado com teto de zoom.
- Fonte embutida para os testes de renderização visual.
- M4: abrir no Word, sem reparo, a amostra `tests/saida/amostra_m4_tabelas_imagens.docx` (gerada
  pela suíte, fora do repositório) e um arquivo salvo pelo EditDoc com tabela e imagem.
- M4: digitação em tabela grande (acima de ~250 células passa de 16 ms por tecla). Caminhos:
  layout incremental próprio da tabela, ou adiar o relayout para depois da tecla.
- M8: usar o EditDoc com NVDA e com o Narrador (nomes, "Página X de Y", dicas de tecla) e
  conferir o tema escuro na tela real (no offscreen o esquema de cores não muda).

## 0.1.25: margem interna da célula (w:tcMar) na tela

Diagnóstico por quebra (scripts no scratchpad, fora do repositório; `diag.py`, `geo.py`). Para cada quebra
do Word (`w:lastRenderedPageBreak`), o bloco e a tabela onde o Word começa a página e o bloco e a tabela
onde o EditDoc começa a mesma página. O oráculo só bate com a referência na plataforma `windows`
(`QT_QPA_PLATFORM=windows`): em `offscreen`, o manual dá 46 páginas em vez de 49.

Os rótulos doc_NN seguem a ordem de nome em string (case-sensitive), não a ordem de Path do Windows.

Causa achada no doc_14: a quebra 3 do Word cai dentro de uma tabela de 10 linhas (stakeholders). 359
células trazem `w:tcMar` de 50 twips em topo e base (e 90 na esquerda e na direita). A tela usava só a
margem da tabela (`w:tblCellMar`, 10 twips), então a linha ficava mais curta que a do Word e a quebra
caía 11 blocos depois.

O que entrou: `formato_docx/propriedades.margens_da_celula_tw` lê o `w:tcMar` dos extras da célula, e
`ponte_qt/para_qt.aplicar_formatos_das_celulas` usa essa margem lado a lado, com a margem da tabela como
fallback. O `w:tcMar` continua nos extras e volta ao arquivo como veio: a gravação não muda.

Medido (oráculo, Windows, 14 arquivos de Downloads, páginas | par/lin):
- doc_14: 13 | 1/1 -> 14 | 3/3 (Word: 14 páginas).
- Os outros 13: iguais a 0.1.24.
- Regressão abrir-salvar-reabrir-salvar: c14n igual à 0.1.24 nos 14; salvo1 == salvo2 em todos.
- Suíte completa: 3416 verificações ok, 0 falhas. Novas: 6 em `teste_paginacao_word`
  (`testar_margem_da_celula`); a contraprova com a correção desligada dá 3 falhas.
- Gate p95 (offscreen, 3 rodadas intercaladas base x nova): manual dentro do ruído (-0,35 a +0,49 ms);
  simples +0,36 a +1,04 ms (abaixo de 1,5 ms); plano com dispersão grande (31 a 49 ms nos dois lados),
  a direção inverte na rodada 2 (-6,9 ms). Não consistente pelo critério; fica como ressalva, sem
  nova rodada.

Não entrou (diagnosticado, fica para a próxima versão):
- Altura mínima de linha (`w:trHeight`). A tela não aplica (`Linha.altura_tw` só é guardada). O Qt não tem
  altura de linha em `QTextTableCellFormat`; a emulação seria por preenchimento inferior da célula, com a
  altura natural da linha. O experimento de altura natural pela geometria dos blocos de célula deu valores
  inconsistentes (`blockBoundingRect` dentro de célula não serve direto), então não foi implementado. Suspeita
  para o doc_12: a quebra 1 diverge (bloco 36 no Word, 37 no EditDoc) fora de tabela, depois de uma tabela
  inicial com `trHeight` (440, 379, 413, 418, 540 twips).
- Espaço antes do primeiro e depois do último parágrafo da célula (o Qt ignora). Não medido isoladamente.
- Viúva de três linhas ou mais (o Qt desce uma linha só). Não apareceu como causa nas quebras medidas.

Experimento descartado: folga uniforme na margem de baixo de todas as tabelas (0, 150 e 300 twips). Com
folga, piora os docs 10 a 14 (doc_10 3 -> 5 páginas; doc_14 13 -> 16). O erro não é uniforme por tabela.

## 0.1.26: altura da linha de tabela, espaço na célula e viúva de três linhas

Oráculo `w:lastRenderedPageBreak` dos 14 `.docx` de Downloads (rótulos doc_NN, ordem de nome em string),
plataforma `windows`, scripts no scratchpad (fora do repositório): `oraculo.py` (páginas, acerto e, por
quebra, o bloco e a linha do Word e do EditDoc), `geo.py` (geometria das unidades e das linhas de tabela),
`sonda_linha.py` (altura da linha de tabela no Qt), `exp_*.py` (experimentos aplicados por cima do layout).

Referência 0.1.25 (páginas | par/lin): doc_01..09 = 4, 4, 5, 5, 5, 6, 49, 49, 49 (sem quebras do Word);
doc_10 3 | 2/2; doc_11 4 | 3/3; doc_12 26 | 1/1 (Word: 24 páginas, 23 quebras); doc_13 2 | 1/0;
doc_14 14 | 3/3.

### Frente 1: `w:trHeight` (entrou)

Nos 14, `w:trHeight` só aparece sem `hRule` (o Word lê como "pelo menos"): 1 linha no doc_10, 1 no doc_11 e
10 no doc_12. Nenhum tem `exact` nem `auto` (as duas regras têm fixture em código).

Sonda do Qt (tabela de borda colapsada, plataforma `windows`): a altura da linha é o acolchoamento de cima
e de baixo, mais o avanço das linhas da célula (com a entrelinha compensada: 276 twips em Arial 12, não os
268 do retângulo do bloco), mais meia borda de cima e meia de baixo (sz 4: 10 twips; sz 12: 30; sz 24:
60). É a conta de `_altura_da_celula`; o acréscimo no acolchoamento dá a altura pedida com erro < 1,5
twip (`testar_altura_da_linha`).

Diagnóstico da primeira quebra do doc_12 (Word começa a página 2 no bloco 36, o EditDoc no 37): a tabela
inicial (8 linhas, `trHeight` 440, 379, 413, 418, 540, 60, 260, 260) fica 363 twips mais alta com a
altura do arquivo (linhas 0, 1 e 4 eram mais baixas que o pedido). O bloco 36 desce de 13605 para 13968,
mas a linha dele ainda cabe (topo + altura = 14236, pé da página 14334): faltam 98 twips. A suspeita da
0.1.25 não se confirmou sozinha. Um primeiro experimento (acolchoamento medido pelo retângulo do bloco,
sem o avanço da entrelinha 1,5) acertava a quebra 1, mas exagerava 270 twips (linha 4: 254 em vez de
116) e perdia a quebra 3: foi descartado por medir errado, não adotado.

Resultado com a implementação (páginas | par/lin, e o detalhe por quebra): os 14 iguais à 0.1.25, quebra
por quebra (doc_10..14 com o mesmo bloco e linha em cada quebra). Entrou porque a regra da frente era
"melhorar ou ficar igual em todos" e a altura da linha na tela fica como a do Word (fidelidade visual).

Salvar: o leitor lia `hRule="auto"` como "pelo menos" e o escritor gravava `atLeast`. Agora
`Linha.altura_auto` guarda o auto e o escritor o devolve (a conferência compara). Nos 14 não há `auto`: a
regressão dá c14n igual à 0.1.25.

Custo por tecla (`_alturas_das_linhas`, mediana em 86 teclas): manual 0,004 ms, simples 0,003 ms,
plano 0,08 ms (0,23 ms na primeira versão, que lia o JSON e o acolchoamento de todas as linhas da tabela
editada; agora só as linhas da faixa, e a linha sem altura e sem a marca `PROP_WORD_ALTURA` sai sem ler
o acolchoamento).

### Frente 2: espaço antes/depois do parágrafo na célula (não entrou)

Experimento: somar no acolchoamento da célula o espaço antes do primeiro parágrafo e o depois do último
(o Qt os ignora). Nos 14, só o doc_14 tem o caso (362 células, todas com 20 twips depois do último
parágrafo; nenhuma com espaço antes). Variantes: antes e depois, só antes, só depois.
- antes e depois / só depois: doc_14 3/3 -> 2/2 (piora); os outros 13 iguais.
- só antes: igual em todos (não há o caso).

O doc_14 já fica mais alto que o do Word nas tabelas (as quebras do EditDoc vêm antes das do Word, por
exemplo a 5: Word na linha 10 da tabela, EditDoc na 9); as células usam Aptos 9, e somar o espaço depois
aumenta a diferença. A regra do Word (o depois do último parágrafo da célula conta) não foi negada, mas
o oráculo não a pede enquanto a altura das linhas do doc_14 não bater.

### Frente 3: viúva de três linhas ou mais (não entrou)

Contagem nos 14 (parágrafo partido entre páginas com 3+ linhas em cima e 1 embaixo, controle de viúvas
ligado): doc_07, doc_08 e doc_09 com 2 casos cada, doc_12 com 2 (blocos 153 e 165). Protótipo: o bloco
ganha no espaço antes (propriedade própria, o valor de verdade continua em PROP_WORD_ANTES) o bastante para
a penúltima linha de cima passar do pé da página, no meio da faixa em que só ela desce; com histerese.
Resolveu 5 dos 8 casos (os 2 do doc_12 e 1 em cada um dos docs 07 a 09).

Oráculo: os 14 iguais em páginas e em acerto. No doc_12 as quebras 8 e 9 mudam de linha (153/3 -> 153/2,
165/4 -> 165/3), mas o Word as põe nos blocos 169 e 178 (o EditDoc já está 16 blocos adiantado ali). Pela
regra da frente ("implementar se o oráculo pedir"), não entrou; o código foi desfeito.

### Regressão, desempenho e suíte

- Abrir-salvar-reabrir-salvar nos 14: c14n igual à 0.1.25; salvo1 == salvo2; páginas abertas e reabertas
  iguais.
- Gate p95 (offscreen, 3 rodadas intercaladas base 0.1.25 x 0.1.26, ms): manual 7,91/6,87, 6,16/6,41,
  6,40/7,28; simples 7,90/7,70, 8,58/7,67, 7,49/7,44; plano 24,62/25,64, 26,01/24,70, 24,81/24,96. Sem
  piora consistente (a direção inverte em todos), nenhum ponto acima de 1,5 ms.
- Ressalva da 0.1.25 (simples +0,4 a +1 ms): o documento simples não tem tabela, e a mudança da 0.1.25
  (`aplicar_formatos_das_celulas`) não roda nele. 5 rodadas intercaladas 0.1.24 x 0.1.25 no simples:
  +1,42, -0,09, +0,04, -0,04, +0,28 ms. Era ruído.
- Suíte completa: 3432 verificações ok, 0 falhas (3416 + 16 de `testar_altura_da_linha`). Contraprova: sem
  `_alturas_das_linhas` 7 falham; com o leitor lendo `auto` como `atLeast` (o da 0.1.25), 7 falham.
- Build: BUILD OK, autoverificação "EditDoc 0.1.26", fumaça de janela e ZIP.

## 0.1.27: a primeira quebra do doc_12 (rodapé com tabela e recuo esquerdo negativo)

Oráculo `w:lastRenderedPageBreak` dos 14 `.docx` de Downloads (rótulos doc_NN, ordem de nome em
string), plataforma `windows`, scripts no scratchpad (fora do repositório): `diag1.py` (geometria da
página efetiva, das faixas e de cada bloco: topo, avanço e altura natural das linhas, margens,
valores de verdade), `oraculo.py` (páginas, acerto e, por quebra, bloco e linha do Word e do
EditDoc, com experimentos aplicados por cima), `largura.py` (posição e largura de cada linha),
`exp_recuo.py`. A referência da 0.1.26 se repetiu (doc_12 26 | 1/1, os outros iguais).

### O que foi medido na página 1 do doc_12

Corpo do EditDoc: topo 1134, altura 14334 (pé 15468), rodapé de 661 twips a 709 do pé. Do bloco
21 ao 36, todas as linhas são Arial 12 com entrelinha 1,5: avanço 413,8 (Word: 2355/2048 x 240 x
1,5 = 414,0), altura natural 268. O bloco 36 começa em 13967,7; a linha natural termina em 14235,7
(cabe por 98) e a linha inteira, em 14381,5.

Candidatos medidos e descartados para a quebra 1:
- `w:docGrid` e `w:snapToGrid`: não existem no arquivo (nem no `sectPr`, nem nos estilos).
- Compatibilidade: só `compatibilityMode` 15 e cinco ajustes que não mexem na altura da linha.
- Cabeçalho: tabela de uma linha (Arial 9) e um parágrafo vazio; no Word, 207 + 207 = 414 twips a
  partir de 709 = 1123, abaixo da margem de 1134. Não empurra o corpo (nem no EditDoc, 201).
- Tabela inicial: com o `trHeight` da 0.1.26, 3765 twips; as linhas batem com a conta do Word
  (conteúdo, `trHeight` e meia borda). A célula "Página 1 de 21" quebra em 2 linhas nos dois
  (1615 twips de texto em 1450 de célula).
- Parágrafos vazios no corpo: o de entre as duas tabelas entra na margem da tabela de baixo com
  529 twips; a conta do Word dá 539,5 (160 + 1,5 x 253). A margem foi calculada com a entrelinha
  ainda sem a compensação (369 em vez de 379,9). Defeito real, mas de 10,9 twips (não explica 98).
- Linha inteira no pé da página (o Word exigiria o avanço de 1,5 linha caber, e não só a linha
  natural): experimento com a altura mínima do Qt (que testa a linha inteira) nos blocos de linhas
  iguais. Acerta a quebra 1 do doc_12, mas piora o doc_10 (2/2 -> 1/1) e a quebra 3 do doc_12.
  Descartado.

### A causa: o rodapé do Word tem um parágrafo vazio que o Qt esconde

O rodapé é uma tabela de uma linha (Calibri 8, 2 linhas: 392 no Qt, 390,6 no Word) seguida de
DOIS parágrafos vazios (Calibri 11: 269 no Qt, 268,6 no Word). O `QTextDocumentLayout` esconde o
vazio logo depois da tabela (como no corpo, CLAUDE.md "tabela e parágrafo vazio no Qt", 0.1.17), e a
faixa não tem a compensação do corpo: a altura medida é 661, a do Word 927,7. O pé do corpo do
Word fica em 16838 - 709 - 927,7 = 15201,3 (altura 14067,3, não 14334).

Com 14067,3: o bloco 36 não cabe (a linha natural termina em 14235,7, a linha inteira em 14381,5)
e o 35 cabe dos dois jeitos (13821,9 e 13967,7): a quebra 1 cai no 36, como no Word. A quebra 2 do
Word ([52, 7], no meio do parágrafo) também passa a bater na linha.

Experimento (a altura da faixa soma a do parágrafo vazio que o Qt esconde junto de tabela; o
rodapé fica com 930, o corpo com 14065), oráculo nos 14:
- doc_12: 26 | 1/1 -> 27 | 2/2 (quebras 1 e 2 no bloco e na linha do Word; da 3 em diante o EditDoc
  quebra mais cedo que antes).
- Os outros 13: iguais à 0.1.26, quebra por quebra.

### Por que a correção do rodapé não entrou sozinha (primeira rodada)

A regra desta versão era não piorar nenhum dos 14, e as páginas do doc_12 vão de 26 para 27 (Word:
24). A piora não é da correção: um segundo erro, que puxava para o outro lado, fica à mostra.
O doc_12 tem recuo esquerdo de -567 twips em quase todos os parágrafos (e `tblInd` de -572 nas
tabelas). O Qt ignora o recuo esquerdo negativo: medido na plataforma `windows`, a linha do bloco
52 fica em x = 0 com 9638 de largura (o corpo), não em -567 com 10205. O texto justificado quebra
em mais linhas que no Word (a última linha do bloco 53 tem 5 caracteres), e cada página do
EditDoc leva menos texto. Com o rodapé curto, o corpo 267 twips mais alto compensava em parte.

Experimento do recuo (só diagnóstico: o documento 567 twips mais largo e 567 somados no recuo de
cada bloco e tabela do primeiro nível):
- só o recuo: 26 | 1/1, a quebra 1 continua no 37 (o recuo não é a causa da quebra 1);
- rodapé + recuo: 26 | 2/2 (quebras 1 e 2 certas, páginas iguais à 0.1.26). Da quebra 8 em diante
  o EditDoc fica uma página atrás (Word 169, EditDoc 153): outra causa, não investigada.

Próximo passo: rodapé e cabeçalho com o parágrafo vazio junto de tabela (a altura da faixa e a
posição do rodapé na folha) junto com o recuo esquerdo negativo no corpo (o Qt não o faz: precisa
de outro mecanismo, por exemplo a largura do documento e o recuo de todos os blocos deslocados,
com a pintura, o clique, a régua, os flutuantes e as tabelas no lugar certo). Medir de novo nos 14.

### O que entrou (segunda rodada)

1. Faixa com tabela (`cabecalhos.FaixaQt.altura`): a altura do Qt mais a dos parágrafos vazios do
   primeiro nível logo depois de uma tabela (`escondida()`: espaço antes + linha + espaço depois,
   em cache pela revisão e pela largura). O rodapé do doc_12 fica com 930 twips (Word 927,7).
2. Recuo esquerdo negativo (`interface/desvio.py`). Mecanismo:
   - `D` = o maior recuo negativo do primeiro nível do corpo (parágrafo: esquerdo + primeira linha
     quando negativa; tabela: `w:tblInd` do JSON), limitado pela menor margem esquerda das seções;
   - o QTextDocument fica `D` twips mais largo e a página efetiva tem `margem_esq_tw - D` e
     `desvio_tw = D` (`modelo/pagina.com_desvio`, em `LayoutPaginado._efetiva` e na efetiva de cada
     seção). Pintura (tiles e parte refeita), caret, seleção, clique, flutuantes, PDF e impressão já
     põem o corpo na folha pela efetiva: nada mudou neles;
   - cada bloco e tabela do primeiro nível ganha `D` no recuo esquerdo (`PROP_RECUO_DESLOCADO` =
     UserProperty + 51, "extra;total;tinha"), num passo anotado do desfazer, como os recuos
     escondidos das seções. Medido no doc_12 (Windows): a linha do bloco 52 vai de x = 1134 e 9638
     de largura para x = 567 e 10205 (as do Word); a tabela de `tblInd` -572 desce 572 twips para a
     esquerda; a tinta na tela começa em 553 twips da folha (antes 1123).
   Armadilhas achadas no caminho:
   - quem lê o recuo do usuário não pode ler `bf.leftMargin()` (tem o `D`): `de_qt`
     (`props_de_bloco`), a régua, a faixa, o "Aumentar recuo", as listas (`posicoes` conta da margem)
     e as tabulações (contam da margem) usam `estilos.recuo_esquerdo_real`; quem grava usa
     `estilos.definir_recuo_esquerdo`;
   - o bloco sem recuo próprio ganha `BlockLeftMargin`: sem o "tinha" da marca, o `de_qt` gravaria
     `w:ind w:left="0"` em todo parágrafo (a regressão c14n acusaria);
   - o bloco de recuo -D fica com total 0, igual ao de um formato sem a propriedade: a marca só vale
     com `BlockLeftMargin` presente, e `recompor_bloco` (trocar o estilo) tira a marca;
   - quem quer a coluna do arquivo soma `desvio_tw`: a área de notas (pintura, clique e caret), a
     referência "coluna" dos flutuantes, a largura das faixas com seções, a largura das notas e a
     largura útil do `de_qt` (colunas em porcentagem) e dos objetos na linha (`_desvio_tw` no
     documento);
   - a tabela no Qt só tem `max(0, recuo)` no quadro: o recuo de verdade vem do JSON (`recuo_tw`);
   - copiar tira o deslocamento do HTML (bloco e quadro), como o recuo escondido da seção.
   Limites: `D` só cresce numa edição (diminui ao reabrir); com seções de margens diferentes, `D` é
   um só; o cabeçalho e o rodapé não têm o deslocamento (o recuo negativo neles continua ignorado).
3. O defeito pequeno (margem da tabela depois do vazio entre tabelas com a entrelinha sem a
   compensação, 10,9 twips no doc_12): corrigido e medido, não mudou nenhuma quebra dos 14 (o
   detalhe por quebra ficou idêntico); pela regra ("se ajudar") não entrou.

Oráculo (páginas | par/lin), 0.1.26 -> 0.1.27:
- doc_01..09: 4, 4, 5, 5, 5, 6, 49, 49, 49 -> iguais (sem quebras do Word);
- doc_10 3 | 2/2, doc_11 4 | 3/3, doc_13 2 | 1/0, doc_14 14 | 3/3 -> iguais, quebra por quebra;
- doc_12 26 | 1/1 -> 26 | 2/2 (Word 24). As quebras 1 e 2 caem no bloco e na linha do Word ([36, 0]
  e [52, 7]); a 3 em diante continua antes da do Word, e da 8 em diante uma página atrás (Word 169,
  EditDoc 154): outra causa, não investigada.

Regressão abrir-salvar-reabrir-salvar nos 14: c14n igual à 0.1.26, salvo1 == salvo2, páginas abertas
e reabertas iguais (doc_12 26/26).

Gate p95 (offscreen, rodadas intercaladas base 0.1.26 x 0.1.27, ms): manual 5,50/5,89, 7,34/11,50,
7,41/6,52 (mais duas: 6,03/5,77, 5,59/5,75); simples 8,70/7,47, 8,32/8,78, 8,31/8,34; plano
24,28/26,71, 29,74/26,12, 24,82/25,29. A direção inverte em todos: sem piora consistente (o +4,2 da
rodada 2 do manual não se repetiu).

Suíte: 3459 verificações ok, 0 falhas (3432 + 27 novas em `teste_paginacao_word`:
`testar_recuo_negativo`, com a contraprova do deslocamento desligado, e `testar_rodape_com_tabela`,
com a contraprova sem o vazio escondido).

## 0.1.28: o doc_12 da quebra 3 em diante (diagnóstico; nada mudou no código, sem versão nova)

Oráculo `w:lastRenderedPageBreak` dos 14 `.docx` de Downloads (rótulos doc_NN, ordem de nome em
string), plataforma `windows`, scripts no scratchpad (fora do repositório): `q12.py` (bloco, linha e
célula de cada quebra, Word × EditDoc), `geo.py`/`blocos.py` (topo, altura, linhas, margens e valores
de verdade de cada bloco), `linhas.py`/`largura.py` (largura de cada linha; quebra gulosa com as
larguras de projeto da fonte, com e sem kerning), `continuo.py` (o conteúdo entre duas marcas do Word
medido num clone do documento sem paginar), `inicios.py` (início de TODAS as páginas do EditDoc contra
cada marca), `xmlidx.py`/`rpr.py`/`num.py` (o XML dos parágrafos, dos runs e das listas). A referência
da 0.1.27 se repetiu nos 14 (doc_12 26 | 2/2).

### Quebra 3: o EditDoc já começa a página onde o Word começa

O EditDoc começa a página 4 no bloco 60, um parágrafo vazio SEM `w:r`; a marca do Word está no
bloco 61. Um parágrafo sem run não tem onde guardar o `w:lastRenderedPageBreak`. E o bloco 60 não
cabe na página 3 do Word: do bloco 52 (linha 7) ao 59 são 31 linhas Arial 12 com entrelinha 1,5
(414 twips) e 1360 de espaços somados, 14 042 de altura natural; com o 60, 14 456, acima dos 14 065
do corpo. A página 4 do Word começa no 60, como no EditDoc; o oráculo conta como erro porque compara
o bloco da marca.

Larguras conferidas na página 3 (blocos 52 a 61): a quebra gulosa com as larguras de projeto do Arial
dá o mesmo número de linhas do Qt em todos os parágrafos, com ou sem kerning (o Qt aplica o kerning
do Arial: "2011)" mede 596 twips, 614 sem). As listas (`ind left=-284 firstLine=0`, marcador e
tabulação até 0) põem o texto no mesmo x do Word. Não há `vanish`, `w:w`, `w:spacing` de caractere,
`w:kern` nem fonte trocada nos runs dessas páginas.

### Da quebra 4 em diante: as marcas não são uma paginação do conteúdo atual

Medido no layout contínuo (clone sem paginar; altura do conteúdo entre duas marcas do Word, menos o
espaço antes da linha da marca):
- páginas 1 e 2 do Word: 13 968 e 13 900 (cabem; a linha seguinte não cabe): calibram a linha de 414
  twips (com 410 ou menos o Word teria posto mais uma linha na página 2);
- página 4 (blocos 61 a 70): 14 484, 35 linhas uniformes de 414 sem espaço entre parágrafos. Cabem no
  máximo 34 (33 x 414 + 268 = 13 930; 34 x 414 + 268 = 14 344 > 14 065). Conferido também à mão, pelo
  XML: 6 + 6 + 1 + 6 + 1 + 4 + 1 + 5 + 1 + 4 linhas;
- página 5 (71 a 86): 14 840, cerca de duas linhas a mais do que cabe; nenhuma linha de lista mudaria
  de número com outra largura plausível (a segunda linha mais curta pediria o texto começando 58 twips
  à esquerda do Word);
- páginas 16 e 21: 14 416 e 14 718, também cheias demais; em todas as páginas cheias demais o EditDoc
  quebra um bloco antes (é o "quebra antes do Word" da 0.1.27);
- páginas 8 (blocos 135 a 168) e 22 (354 a 392): 27 363 e 27 635 twips, 1,95 corpo cada, sem marca no
  meio (no paginado dá o mesmo: 27 726 entre as marcas 21 e 22). Na 22 é só texto: nenhum layout cabe
  isso numa página. Faltam pelo menos duas marcas, e a contagem "24 páginas" (marcas + 1) está
  subestimada.

Com as duas páginas sem marca, o Word teria 26 páginas, como o EditDoc. As marcas que coincidem com o
começo de ALGUMA página do EditDoc (qualquer número): 12 de 23 no bloco, 10 na linha. As marcas 9 a 15
caem no mesmo bloco que as páginas 10 a 16 do EditDoc (deslocadas pela página sem marca), e a última
marca (bloco 415) começa a página 26 do EditDoc.

O arquivo foi salvo pelo "Microsoft Word for the web" (`docProps/app.xml`, sem `<Pages>`); os outros
quatro com marcas vêm do Word para Windows ou Mac e trazem `<Pages>` = marcas + 1. No doc_14, o mesmo
`continuo.py` não acha nenhum trecho de duas páginas sem marca. Tudo indica texto editado depois da
última paginação que gravou as marcas (não medido diretamente: o arquivo não guarda essa paginação);
as marcas do doc_12 servem de oráculo só até a quebra 2.

### Decisão

Nenhuma causa do lado do EditDoc confirmada pelo oráculo da quebra 3 em diante: nada mudou no código,
sem versão nova e sem publicação. A única diferença de layout vista no caminho (o resto da entrelinha
1,5 da última linha de uma página passa para o alto da página seguinte no Qt: o bloco 60 começa 124
twips abaixo do topo da página 4) não muda nenhuma quebra conferível. Para reabrir o doc_12, primeiro
uma referência nova: abrir no Word para Windows, salvar (o Word grava as marcas e o `<Pages>`) e medir
de novo.

## 0.1.28: a linha da Aptos (USE_TYPO_METRICS) e o doc_14

A Aptos foi instalada na máquina de medição (só no usuário). Até aqui o doc_14 (Aptos 9 nas células,
Aptos no corpo, `docDefaults` com Aptos 10,5) era medido com uma fonte substituta. Com a Aptos, a
referência da 0.1.27 se repetiu nos 14 menos o doc_14: 14 | 3/3 -> 14 | 2/2 (Word: 14 páginas, 13
marcas). Oráculo `w:lastRenderedPageBreak`, plataforma `windows`, scripts no scratchpad (fora do
repositório): `q12.py` (bloco, linha e célula de cada quebra), `blocos.py`/`geo.py` (topo, altura,
linhas e entrelinha de cada bloco), `tabs.py` (quadro das tabelas), `trpr.py` (`w:trPr`, `docDefaults`,
compatibilidade), `metr.py` (tabelas `head`, `hhea` e `OS/2` lidas do arquivo da fonte), `exp.py`
(os 14 com o detalhe por quebra, com experimentos aplicados por cima).

### Métricas da Aptos

| fonte | upm | hhea asc/desc/gap | typo asc/desc/gap | win asc/desc | USE_TYPO_METRICS |
|---|---|---|---|---|---|
| Aptos (e Bold) | 2048 | 1923 / -577 / 0 | 1923 / -577 / 0 | 2068 / 563 | ligado (OS/2 v4) |
| Arial | 2048 | 1854 / -434 / 67 | 1491 / -431 / 307 | 1854 / 434 | desligado (v3) |
| Calibri | 2048 | 1536 / -512 / 452 | 1536 / -512 / 452 | 1950 / 550 | desligado |

O Qt na plataforma `windows` respeita o bit: a Aptos de 100 pt tem ascendente 125 e descendente 37
(px), a tipográfica (1,2207 eme); Aptos 9 dá 220 twips por linha, a mesma altura da Calibri 9.
`unidades_da_linha_word` calculava o Word pelo `win` (2631 unidades, 1,2847 eme) e
`fator_da_familia` dava 1,0526: toda linha de Aptos fora das tabelas ganhava 5,3% (entrelinha
proporcional 105,3% no lugar da simples; 121% no lugar de 115%). As células não levam a compensação
(espaçamento simples, sem `PROP_WORD_LINHA`), então as linhas das tabelas já tinham a altura certa; o
corpo entre as tabelas é que ficava alto.

### Quebra por quebra (Word × EditDoc: bloco, linha, célula)

| quebra | Word | 0.1.27 com Aptos | com a linha tipográfica |
|---|---|---|---|
| 1 | 11, 0 | 10, 0 | 10, 0 |
| 2 | 49, 0 | 49, 0 (certa) | 49, 0 (certa) |
| 3 | 109, 0, linha 4 da tabela | 107, 0, linha 3 | 108, 1, linha 3 (2.ª linha da célula) |
| 4 | 136, 0 | 134, 0 | 136, 0 (certa) |
| 5 | 190, 0, linha 10 | 178, 0, linha 7 | 193, 1, linha 10 (2.ª linha) |
| 6 | 244, 0, linha 3 | 234, 0, linha 2 | 244, 0, linha 3 (certa) |
| 7 | 276, 0 | 272, 0 | 275, 0 |
| 8 | 328, 0 | 323, 0, célula | 325, 0 |
| 9 | 411, 0 | 398, 0, célula | 409, 0 |
| 10 | 432, 0 | 425, 0 | 429, 0 |
| 11 | 460, 0 | 448, 0 | 457, 0 |
| 12 | 522, 0 | 500, 0 | 517, 0 |
| 13 | 549, 0 | 549, 0 (certa) | 549, 0 (certa) |

Com a linha do `win`, o EditDoc começava cada página antes do Word (até 22 blocos na quebra 12);
com a tipográfica, a distância cai para 1 a 5 blocos, e duas quebras passam a cair no bloco e na
linha do Word (4 e 6).

### Candidatos medidos

- Linha tipográfica para a fonte com `USE_TYPO_METRICS` (OS/2 versão 4 ou mais): entrou.
  `modelo/paginacao.unidades_da_linha_word` devolve typoAscender - typoDescender + typoLineGap nos
  dois lados (Word e Qt) quando o bit está ligado; o `fator_da_familia` da Aptos vai a 1,0002.
  Nos 14, a Aptos é a única fonte com o bit (Arial, Times New Roman, Calibri, Calibri Light e Verdana
  não o têm): mudam só o doc_13 (1/0 -> 1/1, a quebra cai na linha 8 do bloco 14, como no Word) e o
  doc_14 (2/2 -> 4/4); os outros 12 ficam iguais quebra por quebra (doc_03 a 05 também usam Aptos e
  não têm marcas: páginas iguais).
- Espaço depois do último parágrafo da célula (20 twips nas 362 células do doc_14), por cima da
  linha tipográfica: 4/4 -> 3/3 (quebras 4 e 6 se perdem; o EditDoc volta a quebrar antes). Como na
  0.1.26, não entrou.
- `w:tcMar`: já entra desde a 0.1.25 (50 twips em cima e embaixo; a linha de uma linha de texto tem
  220 + 50 + 50 + 10 de borda = 330).
- `w:trHeight`: não há no doc_14.

### O que sobra no doc_14 (não corrigido)

- Quebra 1: o bloco 10 é o parágrafo da quebra de seção, sem `w:r` (não tem onde guardar a marca);
  o parágrafo 9 tem a quebra de página. A página 2 do Word começa nele também, como no doc_12
  (quebra 3): artefato do oráculo, não diferença de layout.
- Quebra 5: das 113 linhas de tabela do doc_14, 97 têm `w:cantSplit` (e 13 `w:tblHeader`, que o
  EditDoc já repete). O Word leva a linha 10 inteira para a página seguinte; o Qt não conhece
  "não partir a linha" e parte a linha entre as duas linhas de texto. É do lado das tabelas.
- Quebra 3: o Qt parte a linha 3 da tabela com 163 twips sobrando na página (a segunda linha de
  texto terminaria em 14 123 de 14 286); com `cantSplit` o Word a mantém inteira. A causa da folga
  no Qt não foi isolada.
- Quebras 7 a 12: o EditDoc começa 1 a 5 blocos antes do Word, depois das tabelas com `cantSplit`
  (cada linha partida no EditDoc empurra o resto). Medir de novo quando `cantSplit` existir.

### Regressão, suíte e desempenho

- Abrir-salvar-reabrir-salvar nos 14 (com a Aptos): c14n igual à 0.1.27; salvo1 == salvo2; páginas
  abertas e reabertas iguais.
- Suíte completa: 3464 verificações ok, 0 falhas (3459 + 5 novas em `teste_paginacao_word`,
  `testar_metricas_tipograficas`, com a tabela OS/2 gerada no teste; mais uma conferência do fator
  da Aptos que só roda com a fonte visível ao Qt). Contraprova com o `modelo/paginacao.py` da 0.1.27:
  2 falhas.
- Gate p95 (offscreen, 3 rodadas intercaladas base 0.1.27 x 0.1.28, ms): manual 8,60/8,99,
  6,89/7,25, 6,31/6,40; simples 8,79/8,72, 9,74/8,36, 11,19/8,00; plano 27,23/26,44, 27,64/27,05,
  26,75/26,72. O manual fica +0,1 a +0,4 nas três (abaixo de 1,5 ms; a mudança roda uma vez por
  família, no cache do fator, não por tecla); o plano continua acima de 16 ms como desde a 0.1.15.

## Colunas iguais: passos 2 e 3 (branch `colunas`, sobre a 0.1.28, sem versão nova)

Passo 2 do caminho de "0.1.19": colunas iguais (`w:cols` com `num`, `space`, `equalWidth`) numa seção
que começa e termina em folha nova. Passo 3 em parte: `w:sep` e a quebra de coluna no começo ou no
fim do parágrafo. O passo 4 (seção contínua com colunas no meio da folha) continua de fora, com o
aviso COLUNAS. Sessão com tela do Windows (capturas na plataforma `windows`).

### Mecanismo

- A página do Qt é a coluna; a folha junta N páginas do Qt lado a lado. A seção de colunas tem a
  largura de fluxo da coluna (`InfoSecao.largura_fluxo`), e o recuo escondido da 0.1.12 (documento na
  largura da seção mais larga) faz o resto: o `QTextDocument` continua um só, com uma altura de página.
- `modelo/folhas.MapaFolhas` ganhou os grupos (`GrupoDeColunas`: primeira página do Qt, quantas,
  colunas, passo, largura, `w:sep`). `topo(p)`/`fim(p)` continuam sendo a faixa da PÁGINA DO QT p;
  o que é da folha passa por `folha_da_pagina`, `paginas_da_folha`, `colunas_da_folha`,
  `deslocamento(p)` e `coluna_no_x`. Sem grupos, todas as contas são a identidade de antes (o caminho
  sem colunas não passa pelo código novo: `tem_colunas()` decide antes).
- Quem decide que seção mostra colunas: `modelo/secoes.colunas_na_tela` (sem Qt), usado pelo leitor
  (aviso COLUNAS só para a que fica em uma coluna: contínua, `nextColumn`, seguinte contínua,
  larguras diferentes, coluna com menos de 360 twips) e pela tela (`ConjuntoDeSecoes.calcular`). O
  `w:cols` é lido do XML da seção (`formato_docx/secoes.colunas_iguais`); nada muda na gravação.
- `ConjuntoDeSecoes._mapear_com_colunas`: primeiro a página do Qt em que cada seção começa, depois os
  grupos na camada (`layout.mapa`), e só então a primeira folha de cada seção. A página em branco de
  evenPage/oddPage depois de uma seção de colunas fica numa folha só dela. Uma seção de uma coluna só
  (sem `w:cols`) no mesmo documento continua no caminho de seções da 0.1.12 (`multiplas()` passa a
  valer também com uma seção de colunas).
- `LayoutPaginado.numero_paginas()` conta folhas; `pagina_qt_de_y`/`pagina_qt_do_cursor` dão a página
  do Qt (a coluna); `ajustar_para_pagina` trabalha na página do Qt.

### O que funciona (com teste em `tests/teste_colunas.py`, 73 verificações, cada uma com contraprova)

| Área | Como |
|---|---|
| Tela (tiles) | `desenhar_folha` → `_desenhar_colunas`: cada página do Qt pintada no x da coluna, recorte até o meio do vão; tinta nas duas colunas e vão em branco (pixels) |
| Cache de tiles | a faixa do tile cobre todas as colunas da fileira (de mais, nunca de menos); com colunas o tile sai inteiro (sem a parte refeita da 0.1.15, que supõe folha = página do Qt) |
| Caret e ida/volta | `Mapa.doc_para_tela`/`tela_para_doc` com a camada: caret na coluna 2 no x dela; tela → doc → tela exato |
| Clique | `posicao_em` fica na página do Qt clicada (coluna 2 → página do Qt 1); contraprova na coluna 1 |
| Seleção | o realce sai nas duas colunas (pixels azuis nas duas; sem seleção, nenhum) |
| Setas | ↓ na última linha da coluna 1 vai ao alto da coluna 2 (o Qt anda na ordem do texto); ↑ volta |
| PageUp/PageDown | com colunas, uma altura de TELA (`posicao_em` no ponto de baixo): fica na coluna 1 mais abaixo, depois vai à folha 2 na coluna 1. Sem colunas, o código de antes |
| PAGE/NUMPAGES | o campo do corpo dá o número da folha da coluna (`campos._indice` pela camada); NUMPAGES e a barra de status contam folhas |
| Notas de rodapé | o plano das notas continua por página do Qt, que agora é a coluna: a nota fica no pé da coluna da referência, como o Word (nota na largura da coluna); `desenhar_notas` pinta a área de cada coluna no lugar dela |
| PDF e impressão | a mesma `desenhar_folha`: uma página por folha, o texto da coluna 2 na página dela e o da página do Qt seguinte só na próxima; impressão em `PdfFormat` igual |
| `w:sep` | linha de 0,75 pt no meio do vão, na altura do corpo, entre colunas com texto na folha |
| Quebra de coluna | no começo do parágrafo: o parágrafo vai à coluna seguinte; no fim: o seguinte vai. É quebra derivada (`PROP_QUEBRA_SECAO`, os bits da 0.1.12): não vira quebra de página no arquivo (a gravação volta com as duas `w:br type="column"` e sem `type="page"`) |
| Duas seções | uma coluna e depois duas: folhas, mapa, largura de cada uma |

Capturas na plataforma `windows` (fontes do Windows, fora do repositório): colunas com a linha do
`w:sep`, o caret visível depois de "Parag" na coluna 2 (15 de 15 pixels pretos na posição calculada),
o clique em (626, 320) na coluna 2 pondo o cursor no parágrafo 14 (página do Qt 1, folha 1) e a nota
de rodapé no pé da coluna da referência.

### O que não funciona (limites registrados)

- Seção contínua com colunas no meio da folha (passo 4): uma coluna, aviso COLUNAS, como antes.
- Colunas de larguras diferentes (`equalWidth="0"` com `w:col` diferentes): uma coluna, aviso.
- Quebra de coluna no MEIO do parágrafo: o Qt não quebra página dentro do bloco; o texto segue na mesma
  coluna (o arquivo volta igual).
- Balanceamento da última folha (o Word equilibra só antes de uma quebra contínua, que é o passo 4).
- A linha do `w:sep` vai até o pé do corpo; o Word a para no fim da coluna mais longa.
- Objetos flutuantes numa seção de colunas: desenhados na coluna da âncora (`Contexto.folha_de` pela
  camada), mas "relativo à coluna" usa a margem da folha, e o arraste ancora na primeira coluna.
- Régua: mostra o corpo da folha, não a coluna. Notas: num documento com seção de colunas e seção de
  uma coluna, todas as notas ficam na largura da coluna (a largura das notas é uma só).
- O espaço antes do primeiro parágrafo da coluna 2 entra no alto da coluna (é o `newPage` do Qt, o
  mesmo do alto de uma página sem colunas).

### Sem colunas, nada muda (medido na mesma hora, base `b712a09` = 0.1.28 x branch)

- Suíte (sem `QT_QPA_PLATFORM`): base 3464 verificações, branch 3537 (as 73 de `teste_colunas`), 0
  falhas nas duas.
- Oráculo de páginas (14 `.docx` reais, plataforma `windows`): JSON idêntico nas duas árvores; doc_01 a
  09 = 4, 4, 5, 5, 5, 6, 49, 49, 49; doc_10 3|2/2; doc_11 4|3/3; doc_12 26|2/2; doc_13 2|1/1; doc_14
  14|4/4. Nenhum dos 14 tem seção com `w:cols` de mais de uma coluna.
- Regressão c14n (abrir, salvar, reabrir, salvar): todas as partes iguais nos 14, salvo 1 = salvo 2,
  páginas abertas e reabertas iguais.
- Gate de desempenho (`teste_desempenho`, mediana do p95 de cada ponto, ms; 3 rodadas intercaladas
  branch, base). Uma primeira série foi descartada: a máquina ficou carregada (um jogo aberto) a partir
  da 2ª rodada e tudo dobrou nas duas árvores (capa 20 a 21 ms em ambas), sem diferença de sinal fixo.

| Ponto | branch (r1, r2, r3) | base (r1, r2, r3) |
|---|---|---|
| capa | 8,5 · 8,4 · 8,4 | 9,5 · 8,5 · 8,6 |
| sumário | 8,9 · 9,8 · 9,3 | 10,2 · 9,6 · 24,4* |
| corpo | 6,9 · 7,2 · 7,1 | 7,4 · 7,3 · 16,7* |
| antes das âncoras da capa | 13,5 · 12,9 · 12,6 | 12,8 · 13,2 · 13,3 |
| 2000 revisões | 6,2 · 6,3 · 6,4 | 6,4 · 7,0 · 6,2 |

\* pico de carga na 3ª rodada da base (ela reprovou o próprio ponto nessa rodada; as outras passaram).
A branch passou nas três, todos os pontos abaixo de 16 ms; a diferença branch − base troca de sinal
entre as rodadas e nenhuma passa de +1,5 ms de forma consistente (a maior a favor da base: +0,7 no
"antes das âncoras" da 1ª rodada, −0,3 na 2ª). O caminho sem colunas não executa código novo por
tecla além de `mapa.tem_colunas()`.

### 0.1.30: a "regressão" do plano era o núcleo E

Uma medição posterior comparou a 0.1.28 (medida na véspera) com a 0.1.29 (medida no dia) no plano
(`documento_plano`, pontos 1/3, célula e item) e viu o dobro: tecla do Qt 17 → 35 ms, pintura
5 → 12 ms, com o documento simples e os pontos do manual iguais. Conferido em 29/10/2026:

- Intercalado, sem fixar núcleo (mediana de 3, ms, total · tecla · pintura): 1/3 44,9 · 35,2 · 11,2
  (0.1.28) x 47,2 · 35,9 · 10,4 (0.1.29); célula 34,7 · 25,3 · 10,5 x 35,9 · 25,5 · 10,6; item
  39,3 · 29,4 · 10,3 x 39,8 · 29,5 · 10,4. As duas lentas, e iguais.
- Mesmo ponto (1/3) com afinidade fixa (`start /affinity`, i7-12700KF: 8 núcleos P = máscara
  `FFFF`, 4 núcleos E = `F0000`): nos P, tecla 17,4 a 21,9 nas duas; nos E, 35,5 a 36,3 nas duas.
- Intercalado nos P (mediana de 3; 0.1.28 · 0.1.29 · main): tecla 1/3 16,7 · 16,6 · 16,6; célula
  11,8 · 11,8 · 11,9; item 13,8 · 13,6 · 13,8; pintura 4,9 a 5,8 nas três; simples e corpo iguais.
- cProfile de 80 teclas com pintura no 1/3 (núcleos P): 1,943 s (0.1.28) x 1,939 s (0.1.29); 68%
  no `insertText` do Qt (1,32 s nas duas), 216 `draw` e 147 `_invalidar_faixa` nas duas. A 0.1.29
  faz ~24 chamadas Python a mais por tecla (os `tem_colunas()`), sem custo mensurável.

Causa: o Windows (Thread Director) põe o processo de medida, sem janela em primeiro plano e com jogos
abertos, nos núcleos E, que levam o dobro em tudo o que é CPU. O simples e o manual também dobram
lá, mas a 1-2 ms a diferença some no p95; no plano, que é 70% `insertText`, aparece inteira. As
medidas da 0.1.28 de 28/10 já alternavam entre 16 e 37 ms de tecla no mesmo ponto.

Novo ponto (`testar_plano_sobre_o_qt`): a referência é o próprio Qt, um `clone()` do documento do
painel com a mesma página, recebendo o mesmo caractere na mesma posição logo depois de cada tecla.
As duas medidas rodam no mesmo núcleo e na mesma hora; a razão (mediana) não muda:

| Ponto | tecla/Qt P | tecla/Qt E | pintura/Qt P | pintura/Qt E |
|---|---|---|---|---|
| 1/3 | 1,37 · 1,38 | 1,43 | 0,34 · 0,36 | 0,38 · 0,39 |
| célula | 1,55 · 1,58 | 1,56 · 1,58 | 0,58 | 0,60 · 0,61 |
| item | 1,74 · 1,78 | 1,79 · 1,80 | 0,56 · 0,57 | 0,61 · 0,62 |

A 0.1.28 dá o mesmo (1,43 · 1,57 · 1,77; pintura 0,36 · 0,60 · 0,60). Limites: tecla 2,2x, pintura
1,1x. Contraprovas: o EditDoc refazendo o trabalho do Qt em dobro a cada tecla (um caractere a mais
e desfeito no mesmo bloco de desfazer) dá 2,75 a 2,87x; o cache de tiles perdido a cada tecla dá a
pintura 1,59 a 1,74x. Tirar o tile inteiro (sem a parte da 0.1.15) só leva a pintura do item de
0,57 a 0,68x: esse caso continua com a verificação sem relógio de `testar_plano` (tiles por tecla).

Para medir à mão no Windows: fixar o núcleo (`cmd /c start /affinity FFFF /wait /b python ...`) ou
comparar sempre intercalado na mesma hora; nunca uma medida de ontem contra uma de hoje.

### Próximo

Passo 4 (seção contínua com colunas no meio da folha: páginas do Qt de alturas diferentes e o
equilíbrio da última folha) e a quebra de coluna no meio do parágrafo (partir o parágrafo, como a
quebra de página). Antes de publicar: abrir no Word um arquivo de colunas salvo pelo EditDoc.

## experimento/tabelas: layout do corpo por trechos entre tabelas (ramo de teste, sem versão)

Ramo `experimento/tabelas`, sobre a 0.1.29. Liga só com `EDITDOC_TRECHOS=1` (sem a variável, nada
muda: o `LayoutPaginado` continua com o `QTextDocumentLayout` do Qt). Objetivo: a tecla antes das
tabelas (0.1.14 e 0.1.15) em até 16 ms. Medido em 28 e 29/10/2026, máquina compartilhada com outros
dois processos de medição; scripts no scratchpad (fora do repositório): `spike_trechos.py`,
`verificar_trechos.py`, `medir_plano.py`, `gate_janela.py`, `rodadas*.ps1`, `oraculo_arvore.py`.

### A saída barata (adiar o relayout das tabelas de baixo): não dá sem mudar conteúdo

Lido no `qtextdocumentlayout.cpp` (ramo 6.10 do qtbase): o laço de `layoutFlow` só para antes do fim
no layout preguiçoso (`currentLazyLayoutPosition`, que só nasce de `documentChanged(0, 0, tamanho)`,
e então o Qt apaga as linhas de TODOS os blocos, medido na 0.1.15) ou quando `absoluteY()` passa de
`QFIXED_MAX`. Medido o segundo caminho com um bloco "sentinela" logo abaixo da tecla, crescido só por
formato adicional de um `QSyntaxHighlighter` (fora do conteúdo e do desfazer): a fonte do Qt fica
limitada (acima de ~3000 pt a linha volta a 37 twips) e 75 caracteres a 3000 pt dão 5,2 milhões de
twips, abaixo dos ~8,4 milhões do `QFIXED_MAX`; moldar a fonte gigante custa mais que a cascata (43 ms
a 1000 pt). Sem um jeito de cortar o laço do Qt dentro do mesmo documento, não há o que adiar.

### O caminho escolhido: um documento por trecho, sob um layout próprio do documento

O documento do usuário (D) continua um só: edição, cursor, seleção, desfazer, localizar, gravação,
revisões e comandos de tabela não mudam. Muda o layout de D: `editdoc/interface/trechos.py`
(`LayoutPorTrechos`, um `QAbstractTextDocumentLayout` em Python) pagina D em pedaços. Cada trecho é um
`QTextDocument` próprio (fragmento de D do bloco depois de uma tabela do primeiro nível até a tabela
seguinte, inclusive) com o `QTextDocumentLayout` do Qt. A tecla refaz só o trecho dela: no máximo uma
tabela do primeiro nível.

- **Mesma página.** O layout do Qt só depende do y em que o trecho começa (o bloco logo depois de uma
  tabela não soma margem com o anterior). O trecho k começa com um espaçador (tabela 1 × 1 sem borda,
  linha de altura fixa) ajustado até o topo do primeiro bloco (S_k) cair onde ele cai no trecho k-1,
  que termina com uma cópia de S_k. Referência pelo topo do BLOCO, não da 1.ª linha: a linha que não
  cabe no pé da página desce dentro do bloco (doc_10). S_k no alto da página (o espaçador não chega a
  zero): trecho sem espaçador. O vazio "escondido" depois da tabela fica na borda direita dela: o
  espaçador tem a largura da tabela de cima.
- **Linhas em D.** O EditDoc lê `block.layout()` direto (cursor, setas, listas, réguas): as linhas
  de cada bloco de D são criadas com a mesma largura e posição das do trecho (`setLineWidth`, e
  `setNumColumns` quando um objeto muda a largura). `resizeInlineObject` como o do Qt (flutuante
  não ocupa a linha) e o manipulador de imagem vem de um documento auxiliar.
- **Manipuladores.** Os do EditDoc guardam estado por documento (reserva dos flutuantes, campo por
  página): no trecho, cada um é um delegado que pergunta ao de D com D e a posição em D.
- **Mudança.** Texto: o trecho repete a troca com um fragmento de D. Só formato (mesmo texto, mesmo
  tamanho, inclusive atravessando células): copia formatos de bloco, caractere, tabela, célula,
  visibilidade e realce, sem trocar o texto. Estrutura (tabela do primeiro nível que entra ou sai,
  mudança que atravessa trechos, objeto com quadro entrando): remonta tudo, na hora (o EditDoc lê
  linhas logo depois da mudança; bloco sem linha derruba `retangulo_cursor_em`, medido em
  `teste_listas`). Se o trecho sai do passo com D (texto diferente), o bloco de D fica sem linha e
  tudo é remontado.
- **Cascata.** Só quando o fim do trecho editado muda de lugar (o topo de S_{k+1}), e para no
  primeiro trecho cujo começo não mudou.

### Posições: iguais às do layout do Qt sobre o documento inteiro

`verificar_trechos.py` / `tests/teste_trechos.py`: cada linha de cada bloco (inclusive nas células)
contra um clone de D com o `QTextDocumentLayout`, ao abrir, depois de 20 teclas antes das tabelas,
numa célula e num item, Enter, Backspace e desfazer. Plano sintético (16 tabelas, 17 trechos): 0
diferenças em todas as etapas. Arquivos reais (Windows): doc_01, doc_07, doc_12, doc_13 e doc_14 com
0 diferenças, doc_10 e doc_11 com 1 bloco a 1,0 twip (o espaçador anda em passos de 1 twip; o topo
fracionário fica até 1 twip acima) e os vazios escondidos depois de tabela até 1,2 twip.

### Oráculo e ida e volta

Oráculo `w:lastRenderedPageBreak` (plataforma `windows`), com e sem `EDITDOC_TRECHOS`, igual à
referência da 0.1.29: doc_01..09 = 4, 4, 5, 5, 5, 6, 49, 49, 49; doc_10 3 | 2/2; doc_11 4 | 3/3;
doc_12 26 | 2/2; doc_13 2 | 1/1; doc_14 14 | 4/4. Regressão (abrir, salvar, reabrir, salvar, 14
arquivos) com e sem a variável: c14n igual em todas as partes, mesmas páginas, salvo 1 = salvo 2.

### Gate (p95 em ms, 80 teclas com `viewport().grab()`, um processo por medida, mediana de 3 rodadas intercaladas)

Base: a 0.1.29 (main, 5802e08) extraída do git; ramo com `EDITDOC_TRECHOS=1`. Painel de 1000 × 800 da
`teste_desempenho` (total, e entre parênteses tecla / pintura):

| Ponto | 0.1.29 | ramo |
|---|---|---|
| documento simples (referência) | 5,7 (1,8 / 3,9) | 6,6 (2,2 / 4,4) |
| plano sintético, 1/3 | 46,8 (35,5 / 13,0) | 30,3 (10,8 / 19,6) |
| plano sintético, célula a 1/2 | 35,4 (24,8 / 11,2) | 19,8 (6,6 / 14,8) |
| plano sintético, item a 1/4 | 39,5 (29,2 / 11,1) | 20,1 (6,0 / 14,9) |
| manual, capa | 8,4 | 10,8 |
| manual, sumário | 9,4 | 12,7 |
| manual, corpo | 7,3 | 9,0 |
| capa cheia, antes das âncoras | 12,7 | 9,2 |
| 2000 revisões, controle ligado | 6,3 | 17,7 |

Janela de 1400 × 950 com o doc_14 (o "plano" real, 16 tabelas), total / tecla:

| Ponto | 0.1.29 | ramo |
|---|---|---|
| 1/3 | 36,5 / 26,1 | 20,1 / 8,2 |
| célula a 1/2 | 37,0 / 19,8 | 25,6 / 6,6 |
| item a 1/4 | 53,5 / 34,5 | 28,8 / 8,8 |

Na mesma medida feita sobre a 0.1.28 (antes do rebase), o plano sintético no ramo deu 10,5 / 9,7 /
10,7 ms (total) contra 22,1 / 20,8 / 19,8 da 0.1.28: os três pontos no gate. Da 0.1.28 para a 0.1.29
a própria base dobrou no plano (tecla 17 → 35 ms, pintura 5 → 12 ms, com o simples igual): o custo
novo é da 0.1.29 e está nos dois lados; investigar no main.

### O que o protótipo resolve e o que não resolve

- A tecla do Qt antes das tabelas cai de 25 a 35 ms para 6 a 11 ms (sintético) e de 20 a 35 ms para
  7 a 9 ms (doc_14 na janela), com as mesmas quebras de página e a mesma gravação.
- O resto não é mais do Qt: é Python. Cada mudança de D passa por `documentChanged` em Python
  (fragmento, cópia das linhas, cache de retângulos), e cada `blockBoundingRect` da pintura e da
  paginação do EditDoc vira uma chamada em Python. Documento sem tabela paga 0,5 a 2 ms a mais por
  tecla; o de 2000 revisões, que faz ~30 mudanças por tecla (marca de revisão, realce, compensação),
  passa de 6 para 18 ms; trocar o modo das revisões passa de 1 s (o realce do documento inteiro
  remonta tudo). A paginação do EditDoc (`atualizar_secoes`: compensar e regras) roda na pintura e
  muda formatos; cada mudança é repetida no trecho.
- Suíte com `EDITDOC_TRECHOS=1` (3555 verificações na 0.1.29): `teste_listas`, `teste_revisoes`,
  `teste_flutuantes`, `teste_tabelas` e `teste_trechos` passam; `teste_desempenho` reprova 3: a troca
  de modo das revisões (1,36 s, limite 1 s) e duas contraprovas da conferência dos flutuantes (o
  defeito do Qt que elas provocam de propósito não aparece no layout por trechos). Sem a variável: a
  suíte inteira passa (3555 verificações, 0 falhas).

### O que falta para virar versão

1. Tirar o custo de Python por mudança: juntar as mudanças de uma tecla (a marca de revisão, o
   realce e a compensação chegam em ~30 `documentChanged`) e repetir no trecho uma vez, antes da
   pintura, sem deixar bloco de D sem linha; e trocar o modo das revisões sem remontar tudo.
2. Remontar só os trechos tocados (hoje: inserir ou tirar tabela do primeiro nível, colar
   atravessando tabelas e o objeto com quadro remontam o documento inteiro; ~23 remontagens ao abrir o
   plano, 7 s contra 2 s).
3. Rever as contraprovas da conferência dos flutuantes com o layout novo (o defeito que elas medem é
   do layout do Qt).
4. Conferir à mão: PDF e impressão (a pintura sai do trecho; a suíte de PDF passa com a variável),
   seleção atravessando tabelas e trechos, localizar, colunas (0.1.29) dentro de um trecho, seção com
   papel diferente entre trechos, cabeçalho e rodapé (continuam no layout do Qt).
5. `w:cantSplit` (97 das 113 linhas do doc_14): o trecho usa a paginação de tabela do próprio Qt, que
   parte qualquer linha; implementar a linha inteira descendo continua sendo trabalho à parte, e o
   layout por trechos não atrapalha nem ajuda.
6. Decidir se o gate passa a ser medido com o layout por trechos ligado só em documento com tabela
   (o custo de Python fica para quem ganha com ele).

### Segunda rodada (sobre a 0.1.30, medida só nos núcleos P)

A "regressão 0.1.28 → 0.1.29" da primeira rodada não existe: era o Windows pondo o processo nos
núcleos E. Daqui em diante, cada medida num processo com afinidade fixa nos núcleos P
(`start /affinity FFFF`), base e ramo intercalados, mediana de 3 rodadas (`rodadas_p.ps1`).

O que entrou, na ordem pedida:

1. **Por tecla, o custo do main.** O caso que pesava era Controlar alterações numa célula: o Qt
   avisa a mudança como "a célula inteira, até a marca de parágrafo" (31 → 32 caracteres), e o
   fragmento do Qt de uma célula inteira vira seleção de célula; o trecho ganhava um bloco, saía
   do passo com D e era remontado a cada tecla. Agora a marca de parágrafo no fim da faixa fica
   de fora (o formato dela é copiado), o texto dentro de um bloco é repetido com o formato de cada
   fragmento, e a célula é comparada por linha e coluna. Juntar as mudanças de uma tecla não foi
   preciso: o plano com Controlar alterações ligado passou de 22,8 ms (main) para 10,2 ms.
   Trocar o modo das revisões num documento de 2000 revisões COM 8 tabelas: 1,24 a 1,27 s no
   main, 0,60 a 0,88 s no ramo (o documento inteiro "sujo" sem mudar o texto copia os formatos em
   cada trecho, sem remontar).
2. **Remontar só os trechos tocados.** Tabela do primeiro nível que entra ou sai, mudança que
   atravessa trechos e trecho que sai do passo: os trechos antes ficam, os depois só andam `delta`,
   os do meio são montados de novo e a cascata segue até o começo de um trecho não mudar (no
   teste, a tabela nova monta 3 trechos e desfeita monta 2, de 17). Abrir o plano: 2,16 s no main,
   2,33 s no ramo (era 7 s): o documento abre no layout do Qt e troca uma vez, no fim.
3. **As duas contraprovas dos flutuantes.** Passam: documento sem tabela fica no layout do Qt
   (item 6), e o manual sintético não tem tabela. A contraprova nova da 0.1.30 (o trabalho do Qt
   em dobro a cada tecla) custa pouco no layout por trechos (só o trecho); no ramo ela também
   remonta os trechos a cada tecla, a regressão equivalente desse layout.
4. **Pintura conferida por código** (`teste_trechos.testar_pintura`): cada folha pintada como no
   papel (`impressao.pintar_pagina`, a mesma do PDF e da impressão) e o corpo com uma seleção que
   atravessa três trechos, no layout por trechos e no do Qt, comparados pixel a pixel; também duas
   colunas (0.1.29) com tabelas e uma seção paisagem entre seções retrato. Diferença: no máximo
   0,8% dos pixels (o trecho começa até 0,6 twip, 0,03 pt, fora do lugar, porque a altura da
   tabela do espaçador anda em passos de 1 twip, e a letra ou a borda da seleção cai no pixel
   vizinho); colunas e seções 0%. Contraprova: um trecho 600 twips fora dá 3 a 10%. A divisa de
   pintura entre trechos fica 60 twips abaixo do fim da tabela: a borda de baixo dela passa do fim
   do quadro.
6. **Só com tabela.** `trechos.vigiar` troca o layout no laço de eventos quando o documento passa
   a ter (ou deixa de ter) tabela no primeiro nível, e a janela troca logo depois de preencher o
   documento ao abrir. Na troca, os manipuladores, o dispositivo e a ligação do numerador das
   listas passam para o layout novo, e `markContentsDirty` do documento inteiro: o EditDoc já tinha
   moldado blocos sem o dispositivo durante a troca (linha de 19 twips em vez de 269, medido).

Oráculo (os `.docx` de teste agora são 16: dois arquivos novos entraram na pasta, e os rótulos
andaram), com e sem `EDITDOC_TRECHOS`, idêntico: doc_01..09 = 4,4,5,5,5,6,49,49,49; doc_10 3 | 0/0;
doc_11 3 | 2/2; doc_12 4 | 3/3; doc_13 26 | 0/0; doc_14 26 | 2/2; doc_15 2 | 1/1; doc_16 14 | 4/4
(doc_11, 12, 14, 15 e 16 são os antigos doc_10 a doc_14, com os mesmos números). Ida e volta (16
arquivos): c14n igual com e sem a variável, mesmas páginas, salvo 1 = salvo 2. Suíte: 3591
verificações, 0 falhas, com e sem `EDITDOC_TRECHOS=1`.

#### Gate nos núcleos P (p95 em ms, total; entre parênteses, a tecla)

| Ponto | 0.1.30 | ramo |
|---|---|---|
| documento simples | 6,0 (1,8) | 6,1 (1,9) |
| plano, 1/3 | 21,8 (16,4) | **10,1** (4,6) |
| plano, célula a 1/2 | 18,1 (11,8) | **8,4** (3,0) |
| plano, item a 1/4 | 18,7 (13,6) | **7,9** (2,5) |
| plano com Controlar alterações, 1/3 | 22,8 (16,8) | **10,2** (4,5) |
| manual, capa | 8,9 | 8,6 |
| manual, sumário | 9,8 | 9,6 |
| manual, corpo | 7,8 | 7,4 |
| capa cheia, antes das âncoras (7 rodadas) | 14,4 | 14,3 |
| 2000 revisões, controle ligado | 6,8 | 6,6 |

Janela de 1400 × 950 com o "plano" real (doc_16), total / tecla: 1/3 19,1 / 13,7 → 11,0 / 4,4;
célula 18,4 / 10,4 → 11,9 / 3,5; item 26,9 / 18,4 → 14,5 / 4,4.

Nenhum ponto pior que o main; o plano inteiro (sintético e real, na janela) abaixo de 16 ms.

#### O que ainda falta para virar versão

- Ligar sem a variável (decidir o padrão) e escrever o CHANGELOG e o README.
- Conferir no Word, sem reparo, um arquivo com tabelas editado com o layout por trechos (a
  gravação não muda: o c14n é o mesmo, mas a conferência manual é a regra do projeto).
- O resto de até 0,6 twip do espaçador (pixel vizinho no antisserrilhado): sumiria com um
  espaçador que ande em frações de twip; o acolchoamento da célula também é arredondado (tentado).
- `w:cantSplit` continua fora (a tabela usa a paginação do próprio Qt).

## 0.1.31: o layout por trechos vira o padrão em documento com tabela

O que estava no ramo `experimento/tabelas` (seções "experimento/tabelas" e "Segunda rodada" acima)
entra como padrão: documento com tabela no primeiro nível usa o `LayoutPorTrechos`; sem tabela, o
layout do Qt. `EDITDOC_TRECHOS=0` desliga (escape documentado no README). A suíte roda uma segunda
passada com `EDITDOC_TRECHOS=0` nas suítes que abrem documento com tabela (`rodar_todos.py`,
`SEGUNDA_PASSADA_SEM_TRECHOS`), e `teste_trechos.testar_padrao_e_desligado` confere o padrão e o
escape. Os números do gate, do oráculo e da regressão são os da "Segunda rodada" (o código é o
mesmo; só o padrão mudou), conferidos de novo na versão (CHANGELOG, 0.1.31).

## 0.1.32: um formulário do Office (modelo de tarefas semanais) no Word e no EditDoc

O mesmo arquivo (um modelo do Office: título, Nome/Mês/Ano, grade colorida de 5 dias × 6 linhas)
aberto no Word e na 0.1.31. Sete diferenças na tela; a investigação, item a item, pelo XML de uma
cópia do arquivo (o original não entra no repositório; as estruturas estão geradas por código em
`tests/teste_formulario.py`).

Estrutura: duas tabelas. A de cima (`Table Grid` com as bordas desligadas, grade 6138/3955/2885/1052)
tem o título em mescla vertical na primeira coluna; na linha 1 os rótulos "Nome:", "Mês:", "Ano:"
(estilo "Cabeçalho do formulário", `w:vAlign` bottom); na linha 2 os valores (estilo
"Informações"). A de baixo (sem estilo de tabela, grade 1276 + 5 × 2563) tem a linha dos dias
(estilo "Dia/Data", com `w:framePr` no estilo) e seis linhas de `w:trHeight` 1396; a primeira
coluna é o rótulo da linha (estilo "Categoria", baseado no "Cabeçalho do formulário"), com fundo
mais forte (`themeFillTint` 66) e borda direita de `sz` 18. Todo texto está em controle de
conteúdo (`w:sdt`) com `w15:appearance w15:val="hidden"`.

| Item | Causa | Correção |
|---|---|---|
| 2, 3, 7 e parte do 4 | O formato da célula do Qt e o formato de caractere do primeiro bloco dela são o MESMO caractere (medido: `setBlockCharFormat` no primeiro bloco troca o `QTextTableCell.format()`, e um `setFormat` depois volta). Os parágrafos "Categoria", "Dia/Data", "Título", "Cabeçalho do formulário" e "Informações" têm estilo com caractere: `_escrever_paragrafo` trocava o formato e apagava fundo, bordas, `vAlign` e o `PROP_CELULA` (com a altura da linha e o `trPr`). | `mergeBlockCharFormat` no começo de célula |
| 1 | `w:caps` (e `w:spacing` 20) no rPr do ESTILO: o leitor de estilos só guarda o que o modelo representa (negrito, cor, fonte...), e a tela só aplicava o `w:caps` dos extras do run | `Estilo.aparencia`, aplicada na tela |
| 4 (resto) | Com o layout por trechos, a mescla vertical da tabela de cima parecia deslocar a linha 2 uma coluna (o valor "Nome" embaixo do título). Era o mesmo formato apagado: com a correção da célula a linha 2 fica no lugar nos dois layouts (`EDITDOC_TRECHOS=0` já mostrava certo) | a mesma da célula |
| 5 | A fonte do tema estava certa (theme: Calibri nas duas; o `minorHAnsi` do docDefaults vira Calibri). O cursor ao abrir fica no bloco estrutural antes da tabela, sem família própria; `estado.ler` devolvia "" e a caixa ficava com a fonte que tinha (a da interface) | família padrão do documento quando o formato não tem |
| 6 | O colchete da marca de controle era pintado sempre; os controles do modelo são de aparência oculta (o Word nunca mostra a moldura deles) | colchete só no controle do cursor (não oculto) ou com as marcas de formatação |

A perda no arquivo, que nenhum gate pegava: salvo pela 0.1.31, o modelo perdia 6 de 36 `w:shd`,
12 de 42 `w:tcBorders`, os 8 `w:vAlign`, 9 `w:trPr` (`trHeight`, `cantSplit`) e uma mescla
vertical, e a primeira e a segunda gravação diferiam (`salvo1 == salvo2` falso na regressão). A
conferência pós-gravação não compara a formatação da célula; fica como pendência (uma conferência
nova pode recusar arquivos que hoje salvam: medir antes nos 17).

Oráculo de páginas (17 `.docx`, plataforma windows, base 0.1.31 e 0.1.32 na mesma hora): 13 iguais.
Mudam os três do manual (49 → 48: os estilos de título dele têm `w:spacing` e `w:caps`/`w:smallCaps`,
que agora valem; o `Pages` do `app.xml` de uma gravação antiga do Word é 48, seção "Páginas: Word ×
EditDoc" acima) e o modelo (1 → 2). No modelo a grade agora tem as linhas do Word (2,46 cm), e o
parágrafo vazio do fim desce para a 2ª página: o corpo do EditDoc tem a altura da página com o
rodapé mais alto (rodapé com PAGE da 2ª página em diante, 642 twips embaixo); a 1ª página do Word,
com `titlePg` e sem rodapé de primeira página, usa a margem de 187 e tem 455 twips a mais. Corpo de
altura diferente por página é a limitação da 0.1.8 (o `QTextDocument` pagina com um `pageSize` só);
não entra aqui.

Regressão abrir-salvar-reabrir-salvar (c14n contra a 0.1.31): 15 iguais. Diferem só no
`word/document.xml` o modelo e um documento de 26 páginas, e só por linhas A MAIS (diff das duas
gravações): no modelo 12 `w:tcBorders`, 9 `w:trPr`, 8 `w:vAlign`, 1 `w:vMerge` e os `w:shd`
devolvidos; no de 26 páginas, 4 `w:vAlign` de células cujo primeiro parágrafo tem estilo com
caractere. Nos dois, a 1ª e a 2ª gravação agora são iguais. No de 26 páginas ainda faltam 6
`w:vAlign` de células de continuação de mescla vertical (já faltavam; o Word usa o `vAlign` da
célula de início; pendência).

Layout por trechos: com o formato da célula apagado (o estado da 0.1.31), a estrutura do teste
(cabeçalho com mescla vertical e grade com rótulo de estilo) derruba o processo ao abrir (access
violation em `trechos._montar_trecho`, `b.layout().formats()`), na 0.1.31 e na 0.1.32 com a
correção sabotada; o arquivo real do modelo não caía. Com a correção a estrutura não chega lá; a
causa no trechos não foi isolada. A contraprova da altura no teste roda com `EDITDOC_TRECHOS=0`.

Desempenho: a moldura do controle procura o controle do cursor andando até 400 blocos para trás;
digitando fora de controle num bloco sem marca não há busca (`_conferir_controle`), e documento sem
controle não passa por ali. Gate abaixo.

Gate (p95 em ms da tecla com a pintura, núcleos P fixos, 0.1.31 e 0.1.32 intercaladas; mediana
de 3 rodadas, e de 6 nos pontos do plano e no corpo, que variaram de 9 a 19 ms nas duas versões
nesta máquina):

| Ponto | 0.1.31 | 0.1.32 |
|---|---|---|
| documento simples | 6,4 | 6,6 |
| plano, 1/3 | 14,0 | 14,2 |
| plano, célula | 11,7 | 10,4 |
| plano, item de lista | 8,9 | 8,5 |
| manual (capa, sumário, corpo) | 8,9 / 10,1 / 8,7 | 9,0 / 9,9 / 8,7 |
| capa cheia, antes das âncoras | 15,2 | 14,5 |
| 2000 revisões | 7,0 | 7,2 |

Nenhuma piora consistente (todas abaixo de 0,3 ms, dentro do ruído).

## 0.1.33: sumário (inserir e atualizar)

**Referências > Sumário > Inserir sumário** e **Atualizar Sumário** (inteiro, ou só os números pela
seta do botão), como no Word. Código em `modelo/sumario.py` (opções do TOC e linhas, sem Qt) e
`edicao/sumario.py` (Qt); testes em `tests/teste_sumario.py` (99 verificações, nas duas passadas).

#### Como ficou

- O sumário é o campo que o EditDoc já preservava desde a 0.1.3: marca de início com o código
  `TOC \o "1-3" \h \z \u` no começo da primeira linha, fim num parágrafo próprio depois da
  última, como o Word grava. Cada linha: estilo "toc N" (Sumário N, criado por
  `Estilos.garantir` com os valores do Word: 5 pt depois, 11 pt de recuo por nível), tabulação
  à direita com pontilhado na largura útil da seção (nos extras do parágrafo, `w:tabs`), o texto
  do título, e o número como resultado de um `PAGEREF _Toc... \h`, tudo dentro de um hiperlink
  interno para o marcador. O título ganha o marcador oculto `_Toc` + 9 dígitos; o que já tem um
  (sumário vindo do Word) fica com ele. Ctrl+clique na linha usa o caminho do link interno que já
  existia (0.1.3): o cursor vai ao título.
- Título = bloco com nível de estrutura (`PROP_NIVEL`: o do estilo "Título N" ou o direto), dentro
  dos níveis do `\o` (sem `\o`, 1 a 9, como o Word). `\h` liga o hiperlink, `\n` tira o número.
  `\t`, `\f`, `\l`, `\b`, `\c` e `\a` não são reconstruídos (aviso na barra de status); "só os
  números" funciona em qualquer TOC que tenha PAGEREF.
- O número é o que o PAGE mostraria na folha onde o título começa: `layout.pagina_do_cursor` (a
  folha, pela camada `mapa`, com colunas) e `contexto_campos.valor("PAGE", folha)` (formato e
  recomeço da seção). Testado com romanos e com a seção 2 recomeçando em 1 (a linha diz "1" na
  folha 2).
- Ordem do comando: layout em dia (`preparar_para_impressao`), as linhas entram com a página de
  antes, o layout é refeito (o sumário empurra o texto) e os números são corrigidos (até 3
  rodadas, o número novo pode mudar a largura da linha). A contraprova do teste tira a correção
  (`RODADAS = 0`): a Introdução, posta no pé da folha por busca binária de linhas curtas (a medida
  da fonte muda entre offscreen e Windows), fica com o número de antes e o teste acusa.

#### Desfazer em um passo (medido)

A primeira versão juntava a correção dos números ao passo do usuário com `joinPreviousEditBlock`.
Medido na janela: entre o passo do usuário (33 comandos internos do Qt) e a correção, o
`preparar_para_impressao` gravou ajustes anotados do layout (`ConjuntoDeNotas.passos` = {38, 42});
a correção juntada ao último deles levou a contagem a 46, que a anotação não conhecia, e o Ctrl+Z
desfazia só os números (o sumário ficava, com os números de antes). Agora a correção é um passo
próprio e anotado (`edicao/sumario._anotar`): o desfazer do painel passa pelos anotados (47, 42,
38) e desfaz o do usuário; o refazer refaz tudo. Os títulos são guardados por `QTextCursor` no
começo do bloco, não por `QTextBlock`: partir o bloco no começo do título (cursor ali ao inserir)
deixaria a referência no pedaço vazio.

#### Sumário do Word sem atualizar

Nada roda ao abrir nem ao salvar. No teste, o sumário de três parágrafos da fixture (hiperlink,
PAGEREF, fim no 3º parágrafo) volta em c14n igual ao que o Word gravou, e o document.xml e o
styles.xml salvos pela janela são os do escritor direto (nenhum estilo criado). Atualizado, as
linhas saem dos títulos, os marcadores `_Toc1`/`_Toc2` do Word são reaproveitados, o REF de fora
fica, o fim continua no parágrafo próprio, e o arquivo passa no validador, abre sem aviso e na
conferência.

#### Medidas (base = main 0.1.32, 808e415; ramo = `sumario` com a 0.1.33)

- Suíte completa, QT_QPA_PLATFORM ausente: 5082 verificações, 0 falhas (inclui a segunda passada
  `EDITDOC_TRECHOS=0` e as 30 do `teste_formulario`); com `EDITDOC_TRECHOS=0` em tudo: 3725, 0 falhas.
- Oráculo de páginas (22 .docx de Downloads, plataforma `windows`): JSON da base e do ramo
  idênticos (páginas, quebras do Word, acerto por parágrafo e por linha), nenhum erro.
- Regressão abrir-salvar-reabrir-salvar em c14n dos mesmos 22: JSON idêntico ao da base.
- Gate nos núcleos P (`start /affinity FFFF`, 3 rodadas intercaladas, p95 total em ms, mediana
  base / ramo): simples 5,64 / 5,93; plano_terco 9,21 / 8,73; plano_celula 8,24 / 7,86;
  plano_item 7,69 / 7,40; plano_rev 9,71 / 9,45; capa 7,91 / 7,92; sumario 8,74 / 8,85;
  corpo 6,61 / 6,95; cheia 12,20 / 12,32; revisoes 5,84 / 5,63. Ruído: o comando não toca no
  caminho da tecla.

#### O que falta

- Conferir no Word, sem reparo, um arquivo com sumário inserido e um atualizado pelo EditDoc
  (a estrutura segue a do Word e o validador passa; a regra do projeto é abrir no Word).
- A linha não traz o número de lista do título ("1.2"), que o Word põe com uma tabulação.
- Com o controle de alterações ligado, inserir e atualizar não são marcados como revisão.
- O título do sumário ("Sumário", estilo "TOC Heading") e o controle de conteúdo que o Word
  põe em volta (galeria "Sumário automático") não são criados: só o campo.
## 0.1.34: cantSplit, a linha de tabela que não se parte (medido sobre a 0.1.33)

`w:cantSplit` na tela, no PDF e na impressão, nos dois modos de layout (por trechos, o padrão, e
`EDITDOC_TRECHOS=0`). O cabeçalho repetido (`w:tblHeader`) já era o `headerRowCount` do Qt; aqui ele
entra na conta (a altura dele vale para "a linha cabe numa página"). Medido em 17/11/2026, plataforma
`windows`, 22 `.docx` de Downloads (rótulos doc_NN pela ordem do nome; os números andaram com os
arquivos novos: o doc_14 das seções antigas é o doc_19, o doc_16 é o doc_21). Scripts no scratchpad,
fora do repositório.

### O que o Qt faz com uma linha (`layoutTable`, ramo 6.10)

O Qt parte qualquer linha de tabela entre as linhas de texto. Só leva a linha inteira para a página
seguinte (`dropRowToNextPage`) quando a PRIMEIRA linha de texto de TODAS as células dela já não cabe
no pé da página; nesse caso ele estica a linha de cima até o pé (`heights[r-1] = pageBottom -
rowPositions[r-1]`). Se a linha que desce é a primeira ou está dentro do cabeçalho repetido, a tabela
inteira desce (`r <= headerRowCount`). O Qt também reserva no pé e no alto de cada página da tabela a
margem de CIMA do quadro (o espaço depois do parágrafo de cima, `effectiveBottomMargin` soma o
`topMargin`), enquanto o Word não reserva essa margem no pé (conta medida no doc_19, quebra 3).

### Mecanismo (`interface/paginacao.py`, parte `"inteira"` das regras)

Não há altura mínima a pedir ao Qt, mas há o arranjo dele: se a primeira linha de texto da linha de
baixo não cabe, ele a leva e estica a de cima. A linha de cima ganha então, no acolchoamento de baixo
das suas células, o empurrão que falta para a primeira linha de texto da de baixo passar do pé
(`PROP_WORD_INTEIRA`, em px96; o mesmo passo anotado do desfazer da altura da linha, 0.1.26). Linha
sem cantSplit, ou que cabe, ou que é mais alta que a página (parte, como no Word): empurrão zero. A
primeira linha, as do cabeçalho repetido e a primeira depois dele levam a tabela inteira: a quebra
das regras no quadro da tabela (`PROP_QUEBRA_REGRA` 4), com a histerese `HISTERESE_LINHA_TW` (60
twips) para sair. A decisão roda dentro de `_regras_desde` (pagina a pagina, para quando a página
começa onde começava), com a tentativa por linha limitada como a dos blocos. Linha com mescla
vertical (`rowSpan` > 1) fica como o Qt a faz. O `de_qt` não lê o acolchoamento nem a quebra do
quadro: o arquivo gravado não muda.

Um desvio medido: quando a linha CABE no Word (o pé do Word é mais baixo que o do Qt pela margem de
cima da tabela) mas o Qt a partiria, o ramo deixa o Qt partir. Empurrá-la a faria descer uma linha
que o Word mantém na página (doc_19, quebra 3: o primeiro experimento a empurrava e piorava de
(108, linha 1) para (107, 0) contra o (109, 0) do Word). O teste fixa as duas direções.

### Oráculo (`w:lastRenderedPageBreak`), base (main 0.1.33, 02499dc) x branch, mesma hora, nos dois modos

Páginas | par/lin (blocos e linhas certos do Word, de N marcas). Idêntico com e sem
`EDITDOC_TRECHOS`; nenhum arquivo pior em nenhuma quebra:

| arquivo | base | branch |
|---|---|---|
| doc_01 a doc_16 (sem marcas) | 4, 4, 1, 5, 5, 5, 6, 2, 48, 48, 48, 3, 4, 3, 1, 1 | iguais |
| doc_17 | 3 \| 2/2 de 2 | 3 \| 2/2 |
| doc_18 | 4 \| 3/3 de 3 | 4 \| 3/3 |
| doc_19 | 14 \| 4/4 de 13 | 14 \| **5/5** |
| doc_20 | 26 \| 0/0 | 26 \| 0/0 |
| doc_21 | 26 \| 2/2 de 23 | 26 \| 2/2 |
| doc_22 | 2 \| 1/1 de 1 | 2 \| 1/1 |

Só o doc_19 muda (97 das 113 linhas de tabela têm `cantSplit`, 13 `tblHeader`). Quebra 5 (o Word a
leva para a linha 10 da tabela, bloco 190): antes o Qt partia a linha (bloco 193, 2.ª linha de
texto), agora a linha 10 desce inteira e a quebra cai no bloco 190, como no Word. As outras 12
quebras do doc_19 não mudam. O doc_21 (23 marcas, 2 certas) fica igual quebra por quebra.

### Testes (`tests/teste_paginacao_word.py`, `testar_linha_inteira` e `testar_cabecalho_e_primeira_linha`)

Fixtures geradas em código (tabela de duas colunas, quatro linhas de texto por linha, `cantSplit`,
cabeçalho `tblHeader`, a mais alta que a página), varridas por deslocamentos do texto de cima até
achar os pontos em que o Qt parte: (a) sem a parte nova o Qt parte linhas com cantSplit
(contraprova); (b) com ela, nenhuma linha partida e a que não cabia começa a página seguinte; (c)
sem cantSplit a mesma linha continua partida e nada é empurrado (contraprova); (d) o empurrão é o
mínimo: o pé da linha de cima fica no pé da página, não além; (e) a linha que cabe no Word fica como
o Qt a faz, e a que não cabe desce; (f) a linha desce logo abaixo do cabeçalho repetido; (g) a
primeira linha e a primeira depois do cabeçalho levam a tabela inteira, e a quebra sai quando sobra
espaço acima; (h) o PDF (a mesma pintura da impressão) tem a linha numa folha só, e sem a parte nova
em duas (contraprova); (i) mais alta que a página: parte, sem empurrão; (j) editar acima e desfazer
refazem e desfazem o arranjo; (k) o documento gravado é o mesmo com e sem a parte (cantSplit volta
como veio, sem `tcMar` nem quebra). 154 verificações no arquivo, nos dois modos.

### Regressão, suíte e desempenho

- Abrir-salvar-reabrir-salvar nos 22: c14n (salvo 1 e salvo 2, todas as partes) e páginas idênticos aos da
  base (main 0.1.33), com e sem `EDITDOC_TRECHOS`. O salvo 1 já difere do salvo 2 em 7 arquivos na
  própria base (doc_04, 05, 06, 13, 19, 20, 21), igual na branch: não é desta mudança.
- Suíte completa (`rodar_todos.py`, segunda passada com `EDITDOC_TRECHOS=0` incluída): 5126
  verificações, 0 falhas (a medida anterior, sobre a 0.1.32, deu 4928).
- Gate (p95 em ms, 80 teclas com pintura, núcleos P por `start /affinity FFFF`, mediana de 5 rodadas
  intercaladas, total com a tecla entre parênteses; base 0.1.33 x branch): documento simples 5,53 /
  5,87; plano 1/3 9,00 (3,90) / 9,16 (3,92), célula 8,27 / 8,59, item 6,94 / 7,57; plano com controle
  de alterações 9,86 / 9,87; manual capa 8,02 / 7,91, sumário 9,25 / 8,82, corpo 7,14 / 6,67; capa
  cheia 12,86 / 11,69; 2000 revisões 5,58 / 6,13. Janela de 1400 × 950 com o doc_19: 1/3 8,64 / 8,85,
  célula 27,89 / 27,69, item 10,00 / 10,14. Maior diferença: +0,63 ms (plano, item); nenhum ponto
  com piora de 1,5 ms. O custo por tecla da parte nova no caso comum é só ler a propriedade da célula
  da coluna 0 de cada linha (a primeira versão lia o JSON de todas as células: foi cortada antes da
  medida). Na medida sobre a 0.1.32 o resultado foi o mesmo (diferenças de -1,39 a +0,37 ms).

### Limites

- Linha com mescla vertical e linha com tabela dentro da célula (a altura natural não é conhecida):
  ficam como o Qt as faz.
- A linha que cabe no Word mas o Qt parte (margem de cima da tabela): fica partida (ver acima).
- O empurrão é do acolchoamento de baixo da linha de cima; ela cresce no desenho (a borda de baixo
  desce com ela), como quando o próprio Qt leva uma linha inteira.

## 0.1.35: colunas, o que a 0.1.29 deixou (branch `colunas2`, sobre a 0.1.34)

Tarefa: fechar o que "Colunas iguais: passos 2 e 3" listou em "O que não funciona", por ordem de valor,
parando de cada item quando o risco passar do aceitável. Leitura de código e sessão com tela do Windows
(capturas na plataforma `windows`, `viewport().grab()`, fora do repositório). Nenhum arquivo do Word foi
aberto nesta sessão: o que se diz do Word abaixo é o comportamento documentado, não medido aqui.

### 1. Equilíbrio da última folha: nada a fazer fora do item 2

O Word equilibra as colunas só antes de uma quebra de seção **contínua**. No fim do documento e antes de
uma seção em página nova ele enche a coluna 1 até o pé e deixa o resto na 2 (para equilibrar o fim do
documento é preciso pôr uma quebra contínua no fim). O EditDoc já faz exatamente isso nos dois casos que
a tela mostra (a seção de colunas começa e termina em folha nova). O único caso que pede equilíbrio é a
seção seguida de contínua, que é o item 2: sem ele não há o que implementar, e implementar equilíbrio no
fim do documento seria diferir do Word.

### 2. Seção contínua com colunas no meio da folha (e o equilíbrio): não feito

O que precisaria existir: na primeira folha da seção de colunas, as colunas têm a altura que sobrou
(`corpo - t`, com `t` a altura do texto de uma coluna que vem antes); com equilíbrio, uma altura `u`
menor que a do corpo, achada por tentativa; e o texto depois da seção continua sob as colunas, na
largura toda. Em termos do Qt: páginas de altura diferente **cortadas no meio do parágrafo**, e uma
mesma página do Qt com dois deslocamentos (x e y) no meio dela (o fim da coluna 2 e o texto de largura
toda que vem depois ficam na mesma página do Qt).

Por que não, medido no código (nenhuma linha foi escrita para isto):

- O `QTextDocumentLayout` só corta linhas em múltiplos de `pageSize().height()`. O único outro corte é
  a política de quebra de página **no começo de um bloco**.
- O espaçador que o EditDoc já tem para a "página mais curta" (`interface/notas.py`, `_conferir_pagina`
  e `_marcar`: a seção mais baixa da 0.1.12 e as notas) liga `PageBreak_AlwaysBefore` numa **unidade**
  (bloco ou tabela) inteira. O parágrafo que passa do pé curto desce inteiro; se é o primeiro da página,
  ele continua e o Qt o corta em `hb`, passando do pé curto. Numa seção de duas colunas de um parágrafo
  só (o caso comum) o equilíbrio daria tudo na coluna 1 ou tudo na 2.
- Cortar no meio do parágrafo pede dividir o bloco na linha (estrutura derivada pelo layout, como a
  quebra de coluna do item 3, mas decidida a cada tecla e refeita até convergir): desfazer, cursor,
  seleção, âncoras de comentário e marcadores, numeração de lista e a conferência pós-gravação veriam um
  parágrafo que o usuário não criou. Avaliado e descartado.
- Um float de largura toda como enchimento (a reserva dos objetos flutuantes) exigiria um caractere âncora
  no texto; o layout próprio por trechos (0.1.31) é cópia de documento e perderia cursor e desfazer,
  que a 0.1.19 já descartou; pintar a região em colunas de um documento à parte quebra a pintura (listas,
  campos, revisões e seleção vêm do documento do usuário).
- `MapaFolhas` guarda um deslocamento por **página do Qt**; o texto abaixo das colunas pede deslocamento
  por faixa dentro da página (cursor, clique, seleção, setas, PageUp/Down, notas, PDF e impressão
  teriam de ser refeitos).

Fica o aviso COLUNAS e a seção em uma coluna, como antes (`teste_secoes.testar_continua_e_colunas`).
Caminho, se for retomado: um layout próprio de corpo (como o `LayoutPorTrechos`, mas paginando por
linha com alturas de página por região) e o `MapaFolhas` por regiões; é um projeto de versão própria.

### 3. Quebra de coluna no meio do parágrafo: feito

`w:br w:type="column"` no meio do texto de um parágrafo, numa seção cujas colunas a tela mostra
(`modelo/secoes.colunas_na_tela`), parte o parágrafo em dois em `modelo/documento.normalizar`
(`_partir_quebras_de_coluna`): a quebra vira o primeiro item do parágrafo de depois, e a quebra "no
começo do parágrafo" da 0.1.29 faz o resto (nada novo no layout). `normalizar` é o ponto certo porque o
leitor, a conferência pós-gravação (que normaliza os dois lados) e o escritor passam por ele: o que o
Qt devolve com a quebra no meio (colado, por exemplo) e o arquivo relido ficam iguais.

- Propriedades dos pedaços: espaço antes só no primeiro, espaço depois e `w:sectPr` só no último (a
  marca de revisão do parágrafo também), recuo positivo da primeira linha só no primeiro.
- Não parte: item de lista (o de baixo ganharia número), campo ou controle de conteúdo que atravessa
  a quebra, quebra sem texto antes ou depois (já é caso de começo/fim). Quem não parte fica com a quebra
  no meio do bloco, inerte, como antes.
- Fora das seções que a tela mostra em colunas nada muda (o parágrafo volta inteiro).
- O arquivo salvo tem a `w:br` no mesmo ponto do texto e uma marca de parágrafo a mais, exatamente como a
  quebra de página no meio do texto (`leitor._paragrafos`). Não foi aberto no Word.

### 4. Colunas desiguais e `nextColumn`: não feito

`equalWidth="0"` com `w:col` de larguras diferentes: no Qt cada bloco tem uma largura só (a do documento
menos o recuo direito escondido da 0.1.12); a largura de uma "coluna" depende da página do Qt em que a
linha cai, que depende do layout, que depende da largura (laço que não converge: o parágrafo que
atravessa duas colunas teria linhas em duas larguras no mesmo bloco, e o Qt só tem uma). `nextColumn`
é a seção que começa no meio da folha (item 2). Colunas `equalWidth="0"` com todas as larguras e vãos
iguais já contavam como iguais desde a 0.1.29 (`formato_docx/secoes.colunas_iguais_de`); a 0.1.35 só
guarda `Secao.desiguais` para o resto, que continua com o aviso COLUNAS.

### 5. Linha do `w:sep`, régua e flutuantes: feito

- **`w:sep`**: `vista_paginas.fim_do_texto_da_coluna(layout, p)`: a base da última linha da coluna
  (página do Qt `p`), em cache por revisão, geração das seções e plano de notas; folha com nota de
  rodape vai até o pé do corpo. A linha de uma folha vai até a coluna mais longa dela. Pixels: com a
  coluna 1 curta (quebra de coluna) e a 2 mais longa, a linha existe até o fim da 2, passa do fim da 1 e
  não passa dali (mais de 7 000 twips do corpo ficam sem linha); folha cheia: a linha chega a menos
  de 1 000 twips do pé (as regras de viúva e órfã deixam o texto um pouco acima).
- **Régua**: `Regua._colunas()` (coluna do cursor, quantas, deslocamento, largura e passo, em cache por
  posição e revisão). O zero da régua é a esquerda da coluna do cursor, a área branca é cada coluna e o vão
  fica cinza como a margem; os marcadores de recuo contam da coluna. Sem colunas, o código de antes.
- **Flutuantes**: `Contexto.coluna_do_y` dá o deslocamento e a largura da coluna da âncora, e
  `Gerente.referencia` os põe em `coluna_x`/`coluna_w` (antes, sempre a margem da folha): o objeto
  "relativo à coluna, à esquerda" cai na coluna 2 quando a âncora está nela. O arraste
  (`edicao/objetos._bloco_para_ancora`) reancora no parágrafo da coluna sob o canto do objeto, não na
  primeira coluna da folha (valia também para o arraste na mesma folha).

Testes: `tests/teste_colunas.py`, de 73 para 115 verificações (as 42 novas passam também na plataforma
`windows`; as duas falhas daquela plataforma, "sem seleção, nada azul" e "a referência está na coluna 2",
já falhavam na base 0.1.34 nela e não são de nenhuma mudança desta versão).

### Sem colunas, nada muda (medido na mesma hora, base 0.1.34 = `08e5fe9` x branch)

- Suíte (`tests/rodar_todos.py`, sem `QT_QPA_PLATFORM`, nas duas passadas: layout por trechos e
  `EDITDOC_TRECHOS=0`): 5210 verificações, 0 falhas (as 42 novas de `teste_colunas.py` incluídas).
- Oráculo de páginas (`w:lastRenderedPageBreak`, 22 .docx de uma pasta pessoal, plataforma `windows`,
  rótulos doc_NN, os dois modos): JSON **idêntico** nas duas árvores (22 de 22), sem erro. Páginas | quebras
  certas por bloco/linha: doc_01 4, doc_02 4, doc_03 1, doc_04 5, doc_05 5, doc_06 5, doc_07 6, doc_08 2,
  doc_09 48, doc_10 48, doc_11 48, doc_12 3, doc_13 4, doc_14 3, doc_15 1, doc_16 1, doc_17 3 | 2/2,
  doc_18 4 | 3/3, doc_19 14 | 5/5, doc_20 26, doc_21 26 | 2/2, doc_22 2 | 1/1.
- Regressão c14n (abrir, salvar, reabrir, salvar; todas as partes do pacote; `docProps/core.xml` sem as
  datas): **todas as partes iguais** nos 22 arquivos, nos dois modos; salvo 1 = salvo 2 e páginas abertas =
  reabertas nos 22. O script de antes dava `C14NError` em 7 dos 22 (doc_04, 05, 06, 13, 19, 20, 21) nas duas
  árvores (o erro já existia na base: o `etree.tostring(method="c14n")` do lxml recusa essas partes); essa
  rodada usa a serialização comum quando o c14n falha, e aí os 22 saem sem erro e iguais.
- Gate de desempenho (núcleos P, afinidade `FFFF`, uma medida por processo, rodadas intercaladas
  base/branch; `medir.py`, p95 de 80 teclas com pintura, em ms, total e (tecla); mediana de 3 rodadas):

| Ponto | base 0.1.34 | branch | diferença |
|---|---|---|---|
| simples | 6,63 (1,91) | 6,49 (1,86) | -0,14 |
| plano 1/3 | 10,59 (4,67) | 12,39 (5,31) | +1,80 (ver abaixo) |
| plano célula | 8,96 (3,00) | 9,09 (2,90) | +0,13 |
| plano item | 8,98 (2,59) | 8,92 (2,43) | -0,06 |
| plano com revisões | 10,25 (4,32) | 11,27 (4,79) | +1,02 (ver abaixo) |
| capa | 9,34 (3,37) | 9,12 (3,36) | -0,22 |
| sumário | 9,63 (3,17) | 10,37 (3,37) | +0,74 (ver abaixo) |
| corpo | 7,77 (2,10) | 7,40 (1,95) | -0,37 |
| cheia | 13,60 (3,57) | 13,80 (3,54) | +0,20 |
| 2000 revisões | 6,46 (1,17) | 6,40 (1,23) | -0,06 |
| janela doc_14, 1/3 | 3,95 (0,68) | 4,64 (0,66) | +0,69 |
| janela doc_14, célula | 3,40 (0,58) | 3,50 (0,59) | +0,10 |
| janela doc_14, item | 4,14 (0,67) | 3,99 (0,67) | -0,15 |

  O plano 1/3 passou de 1,5 ms só pela mediana de 3 rodadas, e a causa está num pico isolado: na 3ª
  rodada a branch deu 18,01 ms total com tecla 5,31 e pintura 5,98 (a soma não fecha: a medida teve um
  tranco), enquanto na 1ª a branch foi 1 ms MELHOR que a base. Por isso o ponto, o sumário e o plano com
  revisões foram medidos de novo, 5 rodadas intercaladas: plano 1/3 **+0,55** (10,73 | 11,28), sumário
  **-0,46** (10,91 | 10,45), plano com revisões **+0,10** (11,18 | 11,28), simples -0,09. Nessa série a
  base também teve um pico (plano 1/3, 1ª rodada, 38,65 ms) e a branch outro (plano com revisões, 3ª
  rodada, 23,99; sumário, 5ª rodada, 15,70): a diferença troca de sinal de uma rodada para outra e nenhum
  ponto fica consistentemente 1,5 ms pior. Código novo por tecla no caminho sem colunas: um `tem_colunas()`
  por pintura da régua (`Regua._colunas`); o resto roda ao abrir e salvar (`normalizar`).
- Capturas (plataforma `windows`, fora do repositório): a quebra no meio do parágrafo leva o "Depois da
  quebra" ao alto da coluna 2 e o "Antes" fica no fim da coluna 1 (o cursor na coluna 2; a régua com o
  zero na esquerda da coluna 2, as duas colunas brancas e o vão cinza, conferido por pixel: 255,255,255 em
  ambas e 208,212,218 no vão); a linha do `w:sep` termina na base da coluna 2 (a mais longa), bem acima
  do pé do corpo, passando do fim da coluna 1.

## 0.1.36: corretor ortográfico (API do Windows)

Medido em 17 e 20/11/2026, Windows 11, plataforma `windows` e `offscreen`, 22 `.docx` de Downloads
(rótulos doc_NN pela ordem do nome; só contagens, nenhum texto de documento aqui). Scripts no
scratchpad, fora do repositório.

### Via escolhida e licença (regra 5)

A API de verificação ortográfica do Windows (`ISpellCheckerFactory`, Windows 8 ou mais novo), por
`ctypes` da biblioteca padrão: o pacote não ganha dicionário, biblioteca nem dependência, e portanto
nenhuma licença nova (AVISOS_DE_TERCEIROS.md só registra o componente do sistema). Ela usa os idiomas que
o usuário instalou e o dicionário pessoal dele, e a verificação é local (o texto não sai do
computador). As alternativas foram descartadas por licença ou por embutir dicionário, sem medida:
Hunspell/Nuspell (LGPL/MPL, mais os dicionários, de licenças variadas) e Enchant (LGPL, biblioteca C),
`pyspellchecker` e `symspellpy` (MIT, mas lista de frequência embutida, sem as regras de flexão do
português), LanguageTool (LGPL, Java).

Sonda da API (`CoCreateInstance` da fábrica, `GetSupportedLanguages`, `Check`, `Suggest`) nesta máquina:
idiomas instalados en-CA, en-LR, en-PH, en-US e pt-BR; `IsSupported("pt-PT")` dá verdadeiro (cai no
pt-BR), `xx-YY` e `fr-FR` falso. `Check` acha a palavra sem sentido, devolve os índices em UTF-16 (o
`windows._para_python` converte: com um emoji antes da palavra o índice do Python é 1 a menos), não
marca URL, e-mail, número, `COVID-19` nem `iPhone`, e marca a palavra repetida com a ação "excluir"
(`CORRECTIVE_ACTION` 3). `Check` custa ~1,2 ms para 528 caracteres (~85 palavras): ~0,23 ms por 100
caracteres; criar o corretor de um segundo idioma, ~2 ms. O primeiro corretor (a fábrica mais o
dicionário) leva a primeira fatia a 17 a 22 ms, uma vez por sessão.

### Pintar, não formatar

O sublinhado é pintado por cima do texto (`interface/ortografia.desenhar`, depois do realce das
revisões, só com `tela=True`). A alternativa seria `QTextCharFormat.SpellCheckUnderline` num
`QSyntaxHighlighter`, descartada por projeto e sem medida: o realce das revisões já é o único usuário
dos formatos adicionais do bloco, que o layout por trechos copia a cada refeita (`b.layout().formats()`),
e cada `rehighlight` refaz o layout do bloco. Pintar não toca o `QTextDocument`: nada no desfazer, no
"alterado", no arquivo, na impressão nem no PDF (testado, com contraprova).

### Varredura

Tecla: só reinicia o `QTimer` (350 ms). Parado, a varredura começa no bloco do alto da tela e anda em
fatias de 6 ms. Resultado por texto do bloco, então o bloco que mudou é o único sem entrada. Dentro de
`tests/teste_ortografia.py`: 400 blocos de corretor lento (2 ms cada) viram 134 fatias, a maior de 8,4
ms; uma fatia verifica 3 blocos; uma segunda varredura não chama o corretor; uma tecla muda exatamente 1
bloco (contraprova: sem o cache, todos de novo).

Corretor real nos 22 arquivos (a varredura inteira, em fatias): o maior (582 blocos, 464 verificações)
leva 0,22 s em 24 fatias, a maior de 21,7 ms (a primeira, com a criação do corretor); os outros,
de 0,00 a 0,14 s. O doc_07 marca `en-US` no docDefaults e tem o texto em português: 1357 erros em 2142
palavras (63%). É o limite do idioma do arquivo, como no Word sem detecção automática; escolher o idioma
em Arquivo > Opções resolve (o idioma escolhido vale para todo o texto).

### Regressão, oráculo e suíte

- Oráculo de paginação (`w:lastRenderedPageBreak`, 22 arquivos, plataforma `windows`, base 0.1.35
  c1cd6d1 x branch rebaseada, mesma hora, com e sem `EDITDOC_TRECHOS`; antes do rebase, contra a 0.1.34
  08e5fe9, igual): idêntico, quebra por quebra, nos dois modos.
- Abrir, salvar, reabrir, salvar nos 22: páginas e hash de cada parte (c14n; nas partes que o lxml não
  canoniza, os bytes) idênticos aos da base, nas duas variantes do ramo: padrão e com o corretor real
  ligado e a varredura feita e pintada antes de gravar (18 dos 22 arquivos tinham palavras sublinhadas).
  O arquivo gravado não muda e nenhum `w:proofErr` é criado.
- Suíte completa (`rodar_todos.py`, segunda passada com `EDITDOC_TRECHOS=0` incluída), sobre a
  branch rebaseada no main 0.1.35: 5371 verificações, 0 falhas (antes do rebase, sobre a 0.1.34: 5287;
  `teste_ortografia` tem 161).

### Gate de desempenho (p95 em ms, 80 teclas com pintura, `start /affinity 00FF`, núcleos P)

Três variantes, intercaladas (a ordem gira a cada rodada), cada medida num processo com afinidade
fixa, mediana de 4 rodadas, total com a tecla entre parênteses: **base** (main 0.1.34), **ramo** (o código
novo, sem corretor: só os ganchos) e **ort** (corretor real do Windows, varredura feita antes de medir,
sublinhado na tela). Máquina compartilhada com outras sessões: a dispersão entre rodadas chega a 3 ms.

| ponto | base | ramo | ort | ramo-base | ort-base |
|---|---|---|---|---|---|
| documento simples | 6,22 (1,92) | 6,72 (1,98) | 7,38 (2,06) | +0,50 | +1,16 |
| plano 1/3 | 10,87 (4,78) | 10,50 (4,58) | 10,42 (4,69) | -0,37 | -0,45 |
| plano célula | 9,04 (3,00) | 9,30 (3,23) | 9,05 (3,21) | +0,26 | +0,01 |
| plano item | 8,84 (2,53) | 8,74 (2,65) | 8,66 (2,51) | -0,10 | -0,18 |
| plano com revisões | 11,02 (4,57) | 11,59 (4,89) | 13,88 (5,33) | +0,57 | +2,86 |
| manual capa | 8,76 (3,38) | 9,00 (3,37) | 9,06 (3,33) | +0,24 | +0,30 |
| manual sumário | 10,19 (3,32) | 10,10 (3,36) | 11,03 (3,34) | -0,09 | +0,85 |
| manual corpo | 7,63 (1,94) | 8,00 (2,24) | 8,62 (2,05) | +0,37 | +1,00 |
| capa cheia | 14,70 (4,16) | 14,04 (3,77) | 13,76 (3,48) | -0,65 | -0,94 |
| 2000 revisões | 6,73 (1,20) | 6,75 (1,32) | 6,77 (1,29) | +0,02 | +0,04 |
| janela doc_14, 1/3 | 4,31 (0,81) | 4,48 (0,90) | 4,57 (0,78) | +0,17 | +0,25 |
| janela doc_14, célula | 4,58 (0,84) | 4,25 (0,84) | 4,79 (0,80) | -0,34 | +0,20 |
| janela doc_14, item | 4,35 (0,81) | 4,48 (0,82) | 4,88 (0,96) | +0,13 | +0,54 |

Leitura: o **ramo sem corretor** (o que a suíte e quem desliga a opção usam) fica entre -0,65 e +0,57 ms,
nenhum ponto 1,5 ms pior, e a tecla em si (o número entre parênteses) não muda: o gancho do
`contentsChange` é um `QTimer.start`. Com o **corretor ligado e o sublinhado na tela** o custo é
a pintura da onda: o texto de teste repete as mesmas palavras sublinhadas em todos os parágrafos, então
cada tile repintado pela tecla desenha ondas (pior caso, não o de um documento real). Em todos os pontos o
p95 fica abaixo de 15 ms (o teto é 16). O único ponto com diferença acima de 1,5 ms é o plano com
revisões (+2,86), que não se repete numa medida no mesmo processo (A/B de 6 rodadas alternando
ligado e desligado: -0,29 ms); nos pontos com sublinhado de verdade a mesma medida deu +0,6 (simples), +1,0 a
+1,25 (manual corpo) e +0,25 (plano 1/3). Um registro anterior (3 rodadas, antes de as otimizações abaixo
entrarem) tinha +1,8 no simples e +2,4 no corpo.

Repetido depois do rebase sobre o main 0.1.35 (colunas, c1cd6d1), 3 rodadas intercaladas, mesmos
núcleos: ramo-base de -2,37 a +1,13 ms (maior: plano 1/3 +1,13, dispersão de 3 ms entre rodadas) e
ort-base de -4,64 a +1,08 (simples +1,08, manual corpo +1,00, capa cheia +0,48, janela doc_14 de -0,62 a
+0,43). Nenhum ponto com piora consistente de 1,5 ms.

Otimizações feitas por causa dessa medida (perfil com `cProfile`, que infla de 3 a 5 vezes): `desenhar`
só prepara o painter quando há onda a pintar (a faixa que a tecla repinta quase nunca tem); só as linhas
do bloco que cruzam o recorte são pintadas; a varredura de blocos para uns 300 twips depois do recorte (eram
2000); o resultado do bloco digitado (o que não tem entrada) fica numa memória curta, porque a tecla pinta o
mesmo texto de 4 a 8 vezes (um tile por parte). Uma onda custa ~26 µs em `QPainterPath` (contra 51 µs em
polilinha e 108 µs em segmentos soltos, medido).

### Limites

- Só o corpo: cabeçalho, rodapé, notas e caixas de texto não são verificados. Só ortografia (sem
  gramática). Parágrafo de mais de 30 mil caracteres não é verificado.
- O idioma vem do arquivo (ou das Opções): documento marcado com o idioma errado mostra quase tudo
  sublinhado. Trecho num idioma sem dicionário instalado fica sem verificação; o idioma do documento
  sem dicionário desliga a verificação com aviso.
- O resultado vale por texto de bloco: dois blocos de texto igual com `w:lang` diferente
  compartilham o resultado até um deles mudar (não ocorre em arquivo real; não medido).
- "Ignorar tudo" vale até abrir outro documento ou fechar o programa; "Adicionar ao dicionário" grava no
  dicionário pessoal do Windows (vale para os outros programas). A fumaça de teste da API nunca o chama.
- Não conferido no Word: o aspecto da onda (amplitude, espessura) foi ajustado à vista, não medido.

## 0.1.37: legendas, índice de ilustrações, referência cruzada e o resto do sumário

Aba **Referências**: **Inserir Legenda**, **Índice de Ilustrações**, **Referência Cruzada** e
**Atualizar Campos** (F9); no sumário, o número de lista do título, `\t`, `\b` e o título "Sumário".
Código em `modelo/legendas.py` (SEQ, a contagem, REF e PAGEREF, sem Qt), `edicao/legendas.py`,
`edicao/referencias.py`, `interface/dialogo_legendas.py` e, no sumário, `modelo/sumario.py` e
`edicao/sumario.py`; testes em `tests/teste_legendas.py` (240 verificações, nas duas passadas).

#### Como ficou

- **Legenda** = parágrafo no estilo "caption" (Legenda, criado com os valores do Word se faltar:
  9 pt, itálico, cor `44546A`, 10 pt depois) com o rótulo, o campo `SEQ Rótulo \* ARABIC` (o número é
  o resultado) e o texto (" – texto", sem pontuação no começo). Entra acima ou abaixo da tabela do
  cursor ou do parágrafo do cursor (a imagem, a equação). O bloco vazio que o Qt exige ao lado da
  tabela (estrutural) e o bloco vazio que fecha o documento depois da última tabela são ocupados
  pela legenda; com bloco de texto ali, entra um bloco novo.
- **Numeração**: `modelo/legendas.numerar` conta por identificador na ordem do documento
  (`\* ARABIC|roman|ROMAN|alphabetic|ALPHABETIC`, `\c`, `\r n`, `\h`, `\s n`). SEQ com opção que o
  EditDoc não conhece (formato por extenso, SEQ que cita marcador) fica fora da conta e volta ao
  arquivo como veio. **Inserir** recontas o rótulo dentro do mesmo bloco de edição (um Ctrl+Z desfaz
  legenda, estilo e renumeração, como o Word renumera ao inserir). **Apagar e mover** não renumeram
  sozinhos: **Atualizar Campos** (F9). Só o resultado que difere do contado é reescrito.
- **Atualizar Campos** (`edicao/referencias.atualizar_campos`): SEQ e REF (texto do marcador, de
  agora) num passo; PAGEREF de todo o documento (inclusive as linhas dos sumários) depois do layout,
  num passo anotado (o mesmo `_anotar` do sumário). Sumário e índice não são refeitos por F9 (só os
  números de página deles).
- **Índice de ilustrações** = o TOC com `\c "Rótulo"` pelo mesmo caminho do sumário
  (`edicao/sumario.titulos` junta `\o`, `\t`, `\b` e `\c`): as entradas são os parágrafos com SEQ do
  rótulo, no estilo "table of figures" (Índice de Ilustrações, criado), com `_Toc` no parágrafo da
  legenda, hiperlink e PAGEREF. **Atualizar Sumário** só pega TOC sem `\c`, **Atualizar Índice** só
  os com `\c` (fora de todos, refaz todos num passo só, de baixo para cima).
- **Referência cruzada**: alvo = título, legenda ou marcador do usuário; o marcador `_Ref` + 9
  dígitos cobre o trecho citado (título e legenda inteira: o texto do parágrafo; rótulo e número:
  do começo do parágrafo ao fim do SEQ; só o número: o SEQ) e é reaproveitado quando já existe um
  igual (`referencias._normal` tira as marcas de marcador das pontas antes de comparar). Campo
  `REF m \h`, `REF m \r \h` (número de lista, sem o ponto final; "0" sem lista, como o Word) ou
  `PAGEREF m \h`.
- **Sumário**: o título numerado por lista leva o número na linha ("1.2", tabulação e texto; a
  tabulação à esquerda em 440 twips por nível, como o Word); `\t "Estilo;nível;..."` (separador `;`
  ou `,`, pelo nome, nome na tela ou id do estilo) e `\b marcador` entram nas entradas;
  **Sumário > Inserir sumário com título** põe o parágrafo "Sumário" no estilo "TOC Heading"
  (baseado no Título 1 com `outlineLvl 9`: sem o 9 ele herdaria o nível 0 e entraria nas entradas).
- Interface: `Referências > Legendas` (Inserir Legenda, Referência Cruzada, menu Índice de
  Ilustrações, Atualizar Campos). Os três diálogos têm nome em todo controle e a ordem de Tab segue a
  leitura (conferido por `teste_legendas` com o `Capturador` do `teste_acessibilidade`).

#### Provas (`tests/teste_legendas.py`)

Inserir (imagem acima e abaixo, tabela no meio, no começo e no fim do documento, equação, rótulo
novo, sem rótulo); um Ctrl+Z; mover a figura C (imagem e legenda) para o alto: os números ficam
velhos (3, 1, 2) e F9 deixa 1, 2, 3, com a contraprova que troca `contar` e mantém tudo velho;
apagar a legenda do meio; salvar (validador, begin/separate/end, instrText, `xml:space`, estilo no
styles.xml, conferência pós-gravação) e reabrir (mesmos bytes ao regravar); `.docx` com campos do
Word (SEQ complexo, `\c`, SEQ com marcador, REF): sem atualizar, o `document.xml` é o do escritor e
os parágrafos dos campos voltam iguais em c14n (o `w:id` dos marcadores é normalizado: o escritor
sempre o renumerou); índice com as linhas esperadas, páginas conferidas por outro caminho (origem
da primeira linha), atualizar o inteiro depois de mover, só os números (contraprova: depois de
empurrar, o número fica velho), dois índices; referência a todos os tipos com marcador reaproveitado,
um desfazer, F9 e a contraprova da leitura do marcador.

#### O que ficou de fora

- Legenda de imagem dentro de célula (com o cursor na célula a legenda vai na tabela inteira) e de
  tabela dentro de tabela; legenda de parágrafo que termina seção.
- Referência cruzada "acima/abaixo" (`\p`), REF `\n`/`\f`/`\d`/`\t`, SEQ com formato por extenso e
  SEQ com marcador: ficam como vieram (F9 não os toca).
- Com o controle de alterações ligado, inserir e atualizar não viram revisão (como o sumário).
- Nenhum arquivo gerado foi aberto no Word ainda (a estrutura segue a do Word e passa no validador).
- Entradas TC (`\f`, `\l`) e o índice sem rótulo e número (`\a`) continuam sem reconstrução; o
  controle de conteúdo "Sumário automático" do Word não é criado (só o campo e o título).

#### Medidas (base = origin/main 0.1.36, e1f8362; ramo = `legendas`)

- Suíte completa, QT_QPA_PLATFORM ausente (`rodar_todos.py`, com a segunda passada `EDITDOC_TRECHOS=0`):
  5856 verificações, 0 falhas; `teste_legendas` 231 + 240 nas duas passadas (a primeira rodou antes do
  teste de tabela no começo e no fim, que achou o bloco vazio do fim do documento e fez a legenda
  ocupá-lo).
- Oráculo de páginas (22 .docx de Downloads, plataforma `windows`): o JSON da base (origin/main
  0.1.36) e o do ramo são idênticos byte a byte (páginas, quebras do Word, acerto por parágrafo e
  por linha), sem erro.
- Regressão abrir-salvar-reabrir-salvar em c14n dos mesmos 22: JSON idêntico ao da base.
- Gate nos núcleos P (afinidade FFFF por `ProcessorAffinity`, 3 rodadas intercaladas, p95 total em ms,
  mediana base / ramo): simples 5,42 / 5,92; plano_terco 9,83 / 10,03; plano_celula 8,28 / 8,78;
  plano_item 7,76 / 8,14; plano_rev 10,72 / 10,54; capa 9,04 / 8,30; sumario 9,51 / 9,26; corpo
  7,25 / 7,35; cheia 13,16 / 13,23; revisoes 5,86 / 6,01. O "simples" subiu 0,5 ms em 3 e em 5 rodadas;
  repetido com 9 rodadas intercaladas deu 5,51 / 5,48 (diferença de -0,03), e uma base contra uma cópia
  dela mesma varia de -0,25 a +0,05 e -0,53 em outros pontos: ruído de máquina compartilhada (outras suítes
  rodavam), nenhuma piora consistente de 1,5 ms. O comando não toca no caminho da tecla.
- Não foi gerado o .exe (`build.bat`) nesta branch: o squash no main e o build ficam com quem publica.

## 0.1.38: a margem de cima da tabela que atravessa a página (branch `paginacao2`, "Paginação 2", medido sobre a 0.1.34 e a 0.1.35; reconferido sobre a 0.1.37)

Oráculo `w:lastRenderedPageBreak` dos 22 `.docx` de Downloads (rótulos doc_NN pela ordem de `sorted(Path)`
do oráculo; plataforma `windows`), medido em 17/11/2026. Scripts no scratchpad, fora do repositório
(`oraculo.py`, `comparar.py`, `estrutura.py`, `folga.py`, `sonda_cruza.py`, experimentos por
monkeypatch em `oraculo_exp.py`). Referência (main 0.1.34), páginas | par/lin: doc_17 3 | 2/2 de 2; doc_18
4 | 3/3 de 3; doc_19 14 | 5/5 de 13; doc_20 26 | sem marcas; doc_21 26 | 2/2 de 23; doc_22 2 | 1/1 de 1.

### (a) doc_19: o Qt perde a margem de cima da tabela em cada página que a tabela atravessa

Medido com uma fixture em código (parágrafo, tabela de duas colunas com cabeçalho repetido, 100
linhas; margem de cima da tabela m = 240 twips, o espaço depois do parágrafo de cima):

- a tabela começa m abaixo do parágrafo de cima (certo: é o espaço depois dele, que o Qt ignora no
  bloco);
- na página seguinte a tabela recomeça em `topo da página + m` (a primeira linha depois do cabeçalho
  repetido fica em 286 + 240 = 526 do topo; o Word a põe em 286);
- no pé da página o Qt reserva m: com 440 twips livres depois da linha 2, a linha 3 (286) não cabe
  (286 + 240 > 440); o Word a põe.

Os três números do Qt são a mesma grandeza (`effectiveTopMargin`); o Word tem m só no começo. No doc_19:
as tabelas 150 e 225 (margens de 120 e 100 twips) recomeçam a página a 120 e 100 twips do topo
(o bloco da primeira linha depois do cabeçalho fica em cabeçalho + m + 55, onde 55 = 50 de `tcMar` + 5
de meia borda); a tabela 101 (q3) tem a linha 3 que cabe no Word, com 108 twips sobrando, e o Qt a
parte (reserva de 120).

A primeira quebra afetada por isso é a q7 do doc_19: o EditDoc começa a página 8 no bloco 275 e o Word
no 276. Na página 7 (que começa na linha 3 da tabela 225) o EditDoc perde os 100 twips do alto, e o
bloco 275 (845 twips, 3 linhas) deixa de caber por poucos twips. As quebras q8 a q12 herdam essa
diferença (o EditDoc está 3, 2, 3, 3 e 5 blocos antes do Word): medido na altura contínua (layout sem
paginar, clone do documento), todas as páginas do Word cabem numa página do EditDoc (o conteúdo entre
duas marcas dá de 13 206 a 14 254 de 14 286 twips), isto é, nenhuma delas é altura demais do corpo:
é o carregamento da diferença da q7 de página em página.

### Experimentos (aplicados por cima da 0.1.34, desfeitos; nenhum entrou)

1. **Tabela que atravessa a página com margem de cima menor** (m × f, em `_linha_inteira`, quando a
   tabela tem linhas em duas páginas; f = 0,25, 0,5 e 0,75; f = 0 piora o doc_17):

   | arquivo | base | f = 0,25 / 0,5 / 0,75 |
   |---|---|---|
   | doc_19 | 14 \| 5/5 | 14 \| **7/7** (os três iguais) |
   | doc_17, 18, 21, 22 | 3 \| 2/2, 4 \| 3/3, 26 \| 2/2, 2 \| 1/1 | iguais, quebra por quebra |
   | doc_20 (sem marcas) e doc_01 a 16 | | iguais em páginas, exceto doc_08 com f = 0,5: 2 → 1 página (a contagem do Word; ver adiante) |

   Quebra a quebra do doc_19, f = 0,5 (bloco, linha, linha da tabela; W = Word): q3 (109, 0, r4) certa
   (a base partia a linha 3); q7 (276) certa; q8 (328) certa; q9 (411) certa; q10 (432) certa; q11
   (459, W 460); q12 (521, W 522). Pioram: q4 (137, W 136, a base estava certa), q5 (r11, W r10) e q6
   (r4, W r3), as duas últimas por herança da q4.

   A q4 piora porque a página 4 do EditDoc (que agora começa na linha 4 da tabela 101, como a do Word)
   deixa o bloco 136 caber com 85 twips sobrando e o Word não o deixa: falta ao EditDoc pelo menos 85
   twips de altura nessa página, e a base escondia isso porque a página começava com uma linha
   partida da tabela (uma linha de texto e o espaço dela a mais). Essa altura que falta (as candidatas: espaço depois do último
   parágrafo da célula, 20 twips nas 362 células, 60 nas caixas de uma célula; a altura do parágrafo
   vazio escondido depois da tabela) não está isolada: ver o experimento 2.

2. **Espaço depois do último parágrafo da célula** (o Qt o ignora; o Word, em princípio, o soma): +20
   twips em todas as células e depois o valor real do último parágrafo (20, e 60 nas caixas): doc_19
   5/5 → 2/2 nos dois; com a margem de cima reduzida da (1): 2/2 e 4/4. As quebras vêm todas antes do
   Word. A página 3 refuta: o Word põe a linha 3 da tabela 101 inteira na página 3 e a conta do
   EditDoc deixa 108 twips sobrando depois dela, e as 17 linhas de tabela dessa página somariam 340
   twips. Como na 0.1.26 e na
   0.1.28, a regra do Word não foi negada, mas o oráculo não a aceita enquanto a altura das linhas não
   for a do Word.

3. **Margem de cima zerada em todas as tabelas** (diagnóstico): q3 e q7 a q12 certas ou a um bloco,
   mas q4 a q6 pioram e o espaço antes de cada tabela some (o doc_17 vai de 2/2 a 0/0). Somando +20
   twips nas células junto com a margem zerada, o doc_19 chega a 7/7 (q3, q7 a q10 certas) mas o doc_21
   piora (2/2 → 1/1) e o espaço antes das tabelas continua perdido: não é correção.

### O que entrou, e por que só em parte

A compensação (1) tem causa medida e melhora 7 quebras do doc_19 (5/5 → 7/7; a distância das quebras
q7 a q12 ao Word cai de 1 a 5 blocos para 0 a 1), mas aplicada a toda tabela que atravessa a página
ela piora três quebras do mesmo arquivo (q4, q5, q6: um bloco ou uma linha de tabela cada) por
revelar uma diferença de altura da página 4 que não tem causa demonstrada (seguinte).

A quebra q3 (a linha 3 da tabela 101, que cabe no Word e o Qt parte) é a que revela a q4: puxar o
pedaço da linha de volta para a página 3 dá à página 4 mais 85 twips que o Word não tem. Medido por
tabela (a margem menor só na tabela indicada): a 225 sozinha dá q7 a q10 certas e q11 e q12 a 1
bloco, sem piorar nada; a 150 sozinha não muda nada; a 101 sozinha dá q3 certa, q4 a q6 piores. Entrou
a variante que não reduz a tabela em que o Qt parte uma linha no MEIO dela (a última pode ser a
partida): ela fica como na 0.1.34, o limite já registrado ali. Nesta variante:

| arquivo | base 0.1.35 e 0.1.37 (iguais) | 0.1.38 |
|---|---|---|
| doc_19 | 14 \| 5/5 de 13 | 14 \| **9/9** (q7 a q10 certas; q11 e q12 a 1 bloco de 3 e 5) |
| doc_08 (o modelo de tarefas semanais) | 2 páginas | **1** (a do Word: a última linha da tabela, partida pela reserva, volta inteira) |
| doc_17, 18, 20, 21, 22 e os 14 sem marcas | iguais | iguais, quebra por quebra |
| 25 arquivos do Word de outras pastas (ext_NN), 66 quebras exatas | | as 66 no mesmo lugar; ext_11, 3 quebras melhores (94 → 95, 132 → 135, 163 → 164, do Word 105, 147, 171); **ext_22 igual** (a tabela de 60 linhas tem linha partida no meio: fica como estava) |

Nos dois modos de layout (por trechos e `EDITDOC_TRECHOS=0`) o resultado é o mesmo: nenhuma quebra
de nenhum arquivo ficou pior.

O que a variante acrescenta ao experimento (1): a decisão fica nas regras de quebra (`_margem_que_atravessa`,
com o layout em dia; a tecla na tabela não a decide, só a mantém), com uma marca no formato da tabela
(`PROP_WORD_REDUZIDA`) e histerese para voltar (a tabela reduzida que deixa de atravessar só volta à margem
inteira se coubesse mesmo com ela); e a regra do `w:cantSplit` compara a altura com o y do Word (`_deslocamento_da_margem`:
na primeira página da tabela o Qt fica acima do Word pelo que a margem perdeu, nas seguintes abaixo
dela). Primeira tentativa: a reducao se decidia pela diferenca entre a margem aplicada e a recalculada, e o
mesmo documento deu 2 páginas aberto depois de outro e 1 aberto sozinho (a compensação do espaço mede a linha
do vazio escondido de um jeito diferente conforme o estado das fontes: 233 contra 239 twips): a marca no
formato tirou a dependência de ordem.

### Verificação final da 0.1.38 (27/11/2026, branch sobre o main em 0.1.37)

- **Oráculo** (22 de Downloads e 25 ext_NN, plataforma `windows`, base = a árvore da 0.1.37, ramo = a
  0.1.38, por trechos e `EDITDOC_TRECHOS=0`): os dois modos dão o mesmo resultado e o mesmo da medida
  sobre a 0.1.35. Exatas por bloco e linha: Downloads 13 → 17 (todas as 4 a mais no doc_19: 5 → 9 de 13), ext 66 → 66; 6 quebras melhores no doc_19 (q7 a q12), 3 no ext_11, **nenhuma pior**,
  quebra a quebra, nos 47 arquivos (os 14 de Downloads sem marcas conferidos pelo número de páginas: só o
  doc_08 muda, 2 → 1). ext_22 (tabela longa com linha partida no meio) igual nas 8 quebras.
- **Regressão c14n** (abrir, salvar, reabrir, salvar; 22 arquivos, nos dois modos): todas as partes do
  zip gravado iguais à base nos 22, o salvo 1 igual ao salvo 2 nos 22; a única diferença é a contagem de
  páginas do doc_08 (2 → 1), a esperada.
- **Suíte completa** (`tests/rodar_todos.py` sem `QT_QPA_PLATFORM`, com a segunda passada
  `EDITDOC_TRECHOS=0`): 5927 verificações, 0 falhas.
- **Gate de desempenho** (p95 por tecla, processo próprio com afinidade nos núcleos P via
  `Start-Process` + `ProcessorAffinity`, 4 rodadas intercaladas base/ramo, mediana; ms, total base →
  ramo): simples 6,47 → 7,25; plano a 1/3 12,03 → 11,89; plano com revisões 14,46 → 12,28; sumário
  10,96 → 11,71; capa cheia 14,11 → 15,05; doc_19 em janela (plano a 1/3, em célula, em item de lista)
  13,87 → 14,36, 17,62 → 17,93 e 14,42 → 14,87. Nenhuma piora chega a 1,5 ms (a maior, +0,95); os
  pontos sem tabela que atravessa a página não passam pelo código novo e variam entre rodadas no mesmo
  tanto.

### A altura que falta na página 4 do doc_19 (segunda rodada)

Com a compensação (1) a página 4 do EditDoc começa onde a do Word (linha 4 da tabela 101) e o bloco
136 cabe com 85 twips sobrando (o Word não o deixa caber). O conteúdo da página: cabeçalho repetido
(330) e as linhas 4 a 10 da tabela 101, o vazio escondido depois dela (123), a caixa de uma célula
(124), o título 126, o parágrafo 127, a segunda caixa (128, 14 linhas), o vazio escondido depois dela
(132) e os blocos 133 a 135. Medido por acréscimo, com a compensação (1) ligada:

| acréscimo na página 4 | doc_19 |
|---|---|
| nenhum | 7/7 (q4, q5, q6 pioram) |
| +60 na base de cada tabela de 1 × 1 (as duas caixas; 30 não basta, 45 a 90 sim, 120 piora o doc_17 e o doc_21) | **10/10** |
| a caixa 124 sozinha, a 128 sozinha, ou a 323 (página 8) sozinha | 7/7 |
| +40, +60 ou +80 em cada vazio escondido depois de tabela (123, 132 e o do fim da página 9) | **10/10** |
| +10 ou +20 na base de toda tabela | 7/7 |
| +8 em toda célula (e 52 nas caixas) | 5/5 |
| +20 em toda célula e mais 40 nas caixas (o espaço depois real de cada tipo) | 2/2 |

O que a tabela diz: a falta está nas duas caixas juntas ou nos dois vazios escondidos (cada um
sozinho, ou uma parte menor, não fecha os 85 twips), numa faixa de 85 a uns 180 twips; as linhas das
tabelas comuns não têm nada a acrescentar (8 twips por célula já estraga o doc_19 inteiro). Os dois
candidatos têm o mesmo efeito no oráculo e nenhum tem regra do Word que o explique: o espaço depois do
último parágrafo da célula valeria 20 nas linhas comuns (que não aceitam) e 60 nas caixas; o vazio
escondido tem entrelinha simples (`w:pPr` só com `w:after="60"`, e o Normal do arquivo não tem
espaçamento) e a altura que o EditDoc lhe dá (256 + 60) é a da linha dele. Descartados na caça: a
largura do texto da caixa (a borda esquerda de 3 pt reduzindo a largura pela borda inteira em vez da
metade que o Qt usa: o doc_19 continua 7/7), o kerning e o hinting (recontando as linhas de cada
parágrafo sem eles: a mesma contagem), a altura do cabeçalho repetido (330, a da própria linha), as bordas das caixas (sem borda em cima e embaixo) e a entrelinha
(os vazios são simples, as caixas e o corpo 1,15, como no arquivo).

Corpus de conferência maior (25 `.docx` salvos pelo Word, com 1 a 94 marcas, 10 com tabela; pastas do
usuário fora de Downloads; só números aqui, rótulos ext_NN): a compensação (1), com e sem os
acréscimos, deixa 66 de 66 quebras exatas no mesmo lugar, melhora 3 quebras do ext_11 (uma tabela que
o EditDoc desce antes do Word: 94 → 95, 132 → 135, 163 → 164 contra 105, 147 e 171 do Word) e piora 3
do ext_22 (uma tabela só, de mais de 60 linhas, em que o EditDoc já quebra 2 linhas depois do Word e a
compensação o deixa 1 a 2 linhas mais longe: as linhas dessa tabela estão mais baixas no Word que no
EditDoc, outra diferença, não investigada). Os acréscimos não mudam nenhum resultado nesse corpus: ele não
separa os dois candidatos.

O doc_08 (o modelo de tarefas semanais da 0.1.32) muda de 2 para 1 página com a compensação (1), e
1 é a contagem do Word (a seção "0.1.32" acima registra que o modelo tem uma página no Word e que a
0.1.32 o levou de 1 para 2 por causa do corpo mais baixo da segunda página): é a segunda confirmação
independente da causa (1), e não uma regressão.

Para fechar: um segundo arquivo do Word com uma caixa de 1 × 1 (tabela de uma célula com `tcMar` de 120
e espaço depois de 60) ou com um parágrafo vazio entre duas tabelas, e uma marca de página colada a
um deles, separaria "espaço depois do último parágrafo da célula, só de 45 em diante" de "altura do
vazio escondido". Depois, aplicar (1) por dentro do `_regras_desde` (a decisão "a tabela atravessa"
só vale com o layout em dia) e ajustar `_cabe_ou_desce` ao deslocamento de y que a margem menor cria
(as linhas da primeira página ficam m − m' acima do Word, as das seguintes m' abaixo).

### (b) doc_21: não dá para medir

As únicas cópias de 26 páginas em Downloads são o doc_20 (gravado pelo EditDoc, revisão 11, mudado em
02/11: sem marcas, e com texto alterado) e o doc_21 (as 23 marcas, salvo pelo Word for the web). Não há
cópia do Word para Windows. A q3 a q7 do EditDoc cai 1, 1, 3, 3 e 4 blocos antes do Word, e da q19 em
diante as quebras do EditDoc coincidem com as do Word deslocadas de uma marca (q19 do EditDoc = q18 do
Word, q20 = q19, q21 = q20...): o Word tem páginas sem marca, como no doc_12 (0.1.28). Nenhum
experimento acima muda o doc_21; as quebras 3 em diante ficam sem referência.

### (c) Outros desvios

Nenhum sistemático além do da margem de cima da tabela. Medidos e descartados: o parágrafo vazio
escondido depois da tabela no doc_19 tem entrelinha simples (não perde os 15% de 1,15); as caixas de
uma célula do doc_19 não têm borda em cima nem embaixo; doc_17, doc_18 e doc_22 batem quebra por
quebra.
## 0.1.39: endurecimento contra .docx hostil ou corrompido (branch `endurecimento`, sobre a 0.1.37, mesclada com a 0.1.38)

Um editor público abre arquivo de terceiros: esta versão procura, por código, o que um `.docx` hostil ou
danificado faz com o EditDoc, e corrige o que achar. Regras do projeto que guiaram tudo: o documento
aberto é dado, nunca código; nada de ler arquivo local nem usar a rede por causa do conteúdo; gravação
atômica; nenhum documento real no repositório (as fixtures são geradas por código nos testes; o gerador
completo e os resultados brutos ficaram fora do repositório, no scratchpad).

### Método

- **Corpus**: 491 `.docx` hostis gerados por código, em 14 famílias: zip (truncado, vazio, lixo no começo e no
  fim, entrada duplicada, nomes com `..`, caminho absoluto, `\`, NUL, 60 mil caracteres, fluxo `:`, nome
  reservado, bomba de descompressão de 12 a 300 MB, 4 990 a 65 000 entradas, 2 000 entradas sobre o mesmo
  dado, tamanho declarado falso, CRC, deflate e deslocamento corrompidos, criptografado, bzip2, lzma), pacote
  (`[Content_Types]`, relações com tipo errado, ciclo, alvo externo `file:`, UNC, `http:`), codificação
  (UTF-16, UTF-7, Latin-1, BOM, NUL, controle, referência numérica inválida, bidi), XML (DTD, entidades
  recursivas, XXE `file://` e `http://` em nove partes, parâmetro, XInclude, `xml:base`), profundidade (sdt,
  tabela, hyperlink, fldSimple, ins, smartTag, customXml, VML, math, caixa de texto em caixa de texto),
  volume (1 milhão de parágrafos, 2 milhões de runs, atributo de 10 MB, 100 mil atributos, 50 mil
  namespaces, 100 mil seções, 200 mil marcadores), números absurdos (16 valores em `w:ind`, `w:spacing`,
  `w:sz`, `w:pgSz`, `w:tab`, tabela, desenho: 112 casos), tabelas, listas e numeração (ciclos, `ilvl` inválido,
  100 mil definições), estilos (ciclos de `basedOn`, `link`, `next`, cadeia de 5 000, 100 mil estilos),
  campos (instrução de 10 MB, 1 000 aninhados, `INCLUDETEXT`, `INCLUDEPICTURE`, `DDEAUTO`, `HYPERLINK
  file:`, `REF` em ciclo), comentários, revisões, notas (auto-referência, ciclo), cabeçalhos, 91 imagens
  (PNG, JPEG, GIF, BMP, TIFF, WebP, ICO, SVG com entidades, `<image href=file:>`, `use` em ciclo, EMF e WMF
  com registros de tamanho zero) e partes preservadas (macro, OLE com `MZ`, cadeia de 1 200 partes).
- **Execução**: cada caso num subprocesso, num Job Object do Windows com limite de memória (1,2 GB no modo
  `ler`, 2,5 GB no modo `janela`) e tempo máximo (90 e 150 s). Modo `ler`: `leitor.ler`. Modo `janela`: ler,
  `JanelaPrincipal.carregar`, pintar, `_modelo_atual`, escrever e ler de novo (offscreen).
- **Fuzz mutacional** na árvore XML: 10 000 sementes sobre 14 `.docx` válidos (completo, objetos, notas,
  seções, campos, links, estilos do Word, pacote do Word, tabela e imagem, cabeçalhos, revisões, listas,
  colunas, comentários), 1 a 3 mutações cada (apagar, duplicar, trocar, mover, atributo com valor ruim,
  texto ruim, trocar o nome do elemento, embrulhar, esvaziar), ler, escrever e reler.
- **Auditoria**: 97 dos casos que citam arquivo local, rede, programa ou imagem de fora (links, imagens
  vinculadas, SVG, XXE, EMF, WMF, TIFF, partes preservadas) rodaram com `sys.addaudithook` (abertura de
  arquivo suspeito, soquete, resolução de nome, processo, DLL) e um servidor TCP em `127.0.0.1:1`: **nenhum
  evento e nenhuma conexão** (controle: o mesmo gancho acusa `open(win.ini)` e `connect` ao servidor).

### O que o fuzz achou (antes), e a correção

| # | Defeito | Prova de antes | Correção |
|---|---|---|---|
| 1 | Documento com mais de ~500 páginas ou 25 000 campos derrubava o processo (acesso inválido) | `retangulo_cursor_em` num bloco sem linhas: `lineAt(-1)` devolve linha "válida" e `cursorToX` cai; 14 mil parágrafos de uma linha, 3 000 de 8 linhas e 25 000 campos caíam | `lineCount() > 0` antes de `lineAt` (3 pontos); acima de `QFIXED_MAX` o Qt não monta o resto e a tela mostra o começo |
| 2 | Custo quadrático ao abrir parágrafo com muitos runs | 1 000 runs 8 s, 2 000 runs 35 s, 5 000 mais de 120 s; 500 controles 21 s, 500 marcadores 11 s, 2 000 campos 68 s | `beginEditBlock` por parágrafo em `_escrever_paragrafo`; `markContentsDirty` único acima de 16 campos |
| 3 | Custo quadrático ao abrir tabela grande | 200 linhas 7 s, 300 linhas 13 s, 500 linhas 39 s, 2 000 linhas mais de 120 s | tabela de 150 linhas ou mais num bloco de edição (a menor muda a paginação de 5 dos 22 documentos de prova: ficou como era) |
| 4 | 100 mil atributos numa tag | 62 a 83 s de CPU (libxml2, tempo quadrático) em 1 MB | recusa antes do parse: 500 atributos seguidos (`XML_ATRIBUTOS_EXCEDIDOS`, 0,6 s) |
| 5 | Sem teto de elementos nem de parágrafos | 200 mil parágrafos: 670 MB só no leitor e mais de 150 s para abrir; 50 mil: 55 s | `ELEMENTOS_MAXIMOS` 2 milhões e `PARAGRAFOS_MAXIMOS` 60 mil por parte, contados nos bytes |
| 6 | Parte do zip danificada | CRC, deflate, deslocamento e tamanho comprimido zero: "Erro inesperado" (`ERRO_INTERNO`) | `ZIP_CORROMPIDO`, com mensagem em português |
| 7 | Arquivo lido por inteiro e sem conferir o tipo | `ler("CON")` ficava lendo o console (travava); arquivo de 10 GB entrava na memória | `os.stat` regular, `arquivo_bytes` 512 MB (`ARQUIVO_ILEGIVEL`, `ARQUIVO_GRANDE`) |
| 8 | Temporário da gravação aberto com "wb" | link físico `doc.docx.ewnew` para outro arquivo: o outro arquivo era truncado | `"xb"`; sobra comum apagada; resto: nome único |
| 9 | Destino que não é arquivo comum | `CON.ewnew` dava `OSError` genérico; `nul.docx`, `a.docx:oculto`, pasta, `\\.\NUL` não eram vistos | `validar_destino` (`DestinoInvalido`), antes de escrever, também para PDF e texto |
| 10 | Abria e nunca mais gravava | `sectPr` com filho repetido ou fora de ordem; nota que cita nota; nota sem parágrafo, com id repetido ou tipo desconhecido; `lvl` sem `ilvl` | filho repetido sai e o resto é ordenado; a nota (ou a parte) inválida volta do modelo, não do XML de origem; `lvl` inválido sai também do XML de origem. 60 de 3 000 sementes caíam aqui; 20 ainda caem |
| 11 | 5 000 comentários | 36 a 85 s para abrir | limite de 2 000 |
| 12 | 2 000 objetos flutuantes | 49 a 105 s para abrir (o plano é quadrático) | limite de 500 flutuantes (`flutuantes`) |
| 13 | Metadados de recuperação forjados | nome, caminho e avisos com bidi, controle e 5 000 caracteres iam inteiros ao diálogo | `texto_limpo` (500 caracteres), 50 avisos |
| 14 | Pedido forjado na instância única | 500 caminhos abriam 500 janelas; caminho com NUL levantava; conexões abertas e caladas guardavam 1 MB cada | 16 arquivos, `caminho_aceitavel`, 16 conexões, 60 janelas |
| 15 | Corretor | caractere solto de substituto UTF-16 levantava `UnicodeEncodeError` e desligava a verificação | `_seguro` troca por espaço |
| 16 | Destino somente leitura | dizia "aberto em outro programa" | diz que é somente leitura |

### Tabela de casos hostis (caso, antes e depois; 491 casos, modo `ler`; "janela" quando só ali aparece)

| Família (casos) | Antes | Depois |
|---|---|---|
| zip truncado, vazio, zeros, lixo no fim (4) | `ZIP_INVALIDO` | igual |
| zip com lixo no começo, comentário de 60 KB, `.docx` dentro de `.docx` (3) | abre | igual |
| entrada duplicada (1) / só a caixa muda (1) | `ZIP_NOME_DUPLICADO` / abre | igual |
| nome de parte com `..`, `/`, `C:\`, `\\srv`, `\`, NUL, 60 mil caracteres, `..` no meio (8) | `ZIP_NOME_INVALIDO` | igual |
| nome com `:`, `CON.xml`, ponto no fim, RLO, pasta (5) | abre (o pacote é lido em memória, nada vira arquivo) | igual |
| bomba de espaços de 12, 100 e 120 MB; 300 MB declarados (4) | `ZIP_RAZAO_ABSURDA` (3), `ZIP_TAMANHO_EXCEDIDO` | igual |
| 2 000 entradas sobre o mesmo dado de 60 MB (1) | `ZIP_RAZAO_ABSURDA` | igual |
| 4 990 entradas (1) / 5 100 e 65 000 (2) | abre / `ZIP_MUITAS_ENTRADAS` | igual |
| tamanho declarado gigante (1) | `ZIP_TAMANHO_EXCEDIDO` | igual |
| CRC, deflate, deslocamento, tamanho comprimido zero, tamanho declarado menor (5) | `ERRO_INTERNO` | `ZIP_CORROMPIDO` |
| criptografado, bzip2, lzma, compressão 99 (4) | `ZIP_CRIPTOGRAFADO`, `ZIP_COMPRESSAO_NAO_SUPORTADA` | igual |
| `[Content_Types]` ausente, vazio, malformado, tipo errado, 200 mil `Override` (5) | abre (3), `XML_MALFORMADO` (2) | igual |
| relações: ausentes, apontando para si, `..`, `C:\`, UNC, 150 mil, id repetido (9) | recusa ou abre sem ler fora do pacote | igual |
| relação do tipo errado (estilo para PNG, cabeçalho para PNG, numeração para `[Content_Types]`) (4) | `XML_MALFORMADO` ou abre | igual |
| link para `file:`, UNC, `http:`, `javascript:`, `cmd`, `ms-msdt:`, 2 MB, NUL, `..` (9) | abre, o link fica texto | igual (auditoria: nenhum acesso) |
| imagem vinculada a `file:`, UNC, `http:` (3) | quadro com o nome | igual (auditoria: nenhum acesso) |
| codificação: UTF-16 (3), UTF-7, Latin-1, declaração falsa | `XML_CODIFICACAO_NAO_SUPORTADA` | igual |
| controle, NUL, `&#0;`, `&#xFFFE;`, substituto, `&#x110000;`, UTF-8 inválido (7) | `XML_MALFORMADO` | igual |
| BOM UTF-8, bidi no texto (2) | abre | igual |
| DTD/XXE em 9 partes com `file:` e `http:` (18), parâmetro, DTD externa, `doctype` minúsculo, UTF-16 (21) | `XML_DOCTYPE_PROIBIDO` | igual |
| DTD só em `docProps/app.xml` (2) | abre (parte regenerada) | igual |
| XInclude, `xml:base`, instrução de processamento, `<!DOCTYPE` no texto escapado (4) | abre (nada é resolvido) | igual |
| profundidade: 50 `sdt` abre; 200 e mais, tabela, math, caixa em caixa (13) | `XML_PROFUNDIDADE_EXCEDIDA` | igual |
| hyperlink, fldSimple, ins, smartTag, customXml, VML a 100 e 250 níveis (13) | abre | igual |
| 5 milhões de `&amp;`, texto de 20 e 60 MB, 1 milhão de parágrafos, 2 milhões de runs (5) | `ZIP_RAZAO_ABSURDA` | igual |
| 100 mil atributos (1), 50 mil namespaces (1) | abre em 83 s (1) e 0,4 s (1) | `XML_ATRIBUTOS_EXCEDIDOS` em 0,2 s |
| 200 mil parágrafos, 100 mil linhas ou colunas de tabela, 100 mil seções (4) | abre; no modo janela, 44 a 142 s e o processo morria (acesso inválido) | `XML_PARAGRAFOS_EXCEDIDOS` em 0,5 s |
| 50 mil parágrafos, 50 mil quebras de página (2) | janela: o processo morria (acima de ~500 páginas) | janela: abre em 55 e 40 s |
| 112 casos de número absurdo (`w:ind`, `w:spacing`, `w:sz`, `w:pgSz`, `w:tab`, tabela, desenho) | abre | igual (os 16 do `sectPr` não gravavam: ver abaixo) |
| `sectPr` com filho repetido ou fora de ordem (16 de `w:pgSz`...) | abre e **não grava** (`ESCRITA_INVALIDA`) | abre e grava |
| nota que cita a si ou a outra nota (2) | abre e não grava | abre e grava, com aviso `NOTA` |
| tabela sem células, sem linhas, grade zero, `gridSpan` de 1 bilhão, `vMerge` de 20 mil (8) | abre | igual |
| listas: `numId`, `ilvl` inválidos, ciclos, 100 mil definições, `lvlText` de 10 MB (16) | abre ou `ZIP_RAZAO_ABSURDA` | igual |
| estilos: ciclos, cadeia de 5 000, 100 mil estilos (15) | abre; 100 mil em 16 a 35 s | igual |
| campos: instrução de 10 MB, 1 000 aninhados, 25 000, perigosos (8) | abre; 25 000 caía (janela) | abre (25 000 em 46 s) |
| comentários: 5 000, bidi e controle no autor, ciclo de respostas (7) | abre; 5 000 em 36 a 85 s | abre; limite de 2 000 |
| revisões: 200 mil, autor de 3 MB, mover sem par (8) | abre | igual |
| notas: 20 mil, auto-referência (7) | abre; auto-referência não gravava | abre e grava |
| cabeçalho: 5 MB, 10 mil campos, 30 mil linhas, ciclo de relações (7) | abre; 10 mil campos travava (mais de 150 s) ou caía | abre em 17 s |
| imagens (91): dimensões de 2 bilhões a 0, PNG com IDAT de 1,2 GB, JPEG 65535, GIF, BMP, TIFF, WebP, ICO, SVG com entidades, `use` em ciclo, caminho local, EMF e WMF com registros zerados | abre (quadro cinza quando a prévia é recusada) | igual (nenhuma leitura local, nenhuma conexão) |
| partes preservadas: macro, OLE com `MZ`, cadeia de 1 200, ciclo de relações, customXml com DTD (6) | abre; a parte inválida não volta | igual |
| dispositivo no lugar do arquivo: `CON`, `NUL`, `COM1`, pasta (4, teste) | `ler("CON")` travava | `ARQUIVO_ILEGIVEL` |
| gravar em `CON`, `nul.docx`, `aux.`, `a.docx:x`, `\\.\NUL`, pasta (10, teste) | `OSError` genérico ou gravava no lugar errado | `DestinoInvalido` |
| fuzz mutacional (10 000 sementes) | nenhuma exceção fora de `ErroDocx`, nenhum travamento; 2% (60 de 3 000) abriam e não gravavam | igual; 0,7% (20 de 3 000) ainda não gravam |

### SAST e dependências

- **raptor-win** (Semgrep + regras RAPTOR + p/python + p/secrets, `--sca --secrets`, 241 arquivos da árvore
  inteira, `V:\DEV\raptor-win` na versão do dia): credenciais, 0; SCA, 0 (6 dependências no
  `requirements*.txt`, 15 com o `.venv`: 13 fixadas, checadas no OSV.dev); SAST, 6 achados, **todos falsos
  positivos**, nenhum no pacote `editdoc/`:
  - `path-join-traversal` (CRITICAL) em `spikes/pagina/testes_pagina.py:42, 1110, 1112`: o caminho de saída
    do spike vem da variável `SPIKE_SAIDA` do desenvolvedor, não de arquivo aberto; o spike nem é
    empacotado;
  - `dangerous-subprocess-use-tainted-env-args` (ERROR) em `tests/teste_associacao.py:168`: o `subprocess.run`
    leva o PowerShell, `-File` e um caminho do próprio repositório, sem `shell=True`;
  - `python` (HIGH, "dados em cabeçalho de resposta HTTP") em `app.py:272` e `tests/teste_formulario.py:201`:
    atribuição a `os.environ` (a pasta temporária da autoverificação e a variável de ambiente de um teste),
    sem HTTP em lugar nenhum.
- **pip-audit**: não instalado nesta máquina; o equivalente é o OSV.dev do raptor-win (mesma base de dados do
  pip-audit): PySide6-Essentials 6.12.0, lxml 6.1.3, python-docx 1.2.0 e pyinstaller 6.22.3 (e o resto do
  `.venv`) sem vulnerabilidade conhecida.

### Limites que ficaram

- Acima de ~500 páginas (`QFIXED_MAX`, 8,4 milhões de twips) o Qt não monta o layout do resto: o documento
  abre e salva (nada se perde), mas a tela e a paginação só cobrem o começo.
- Cerca de 0,7% das mutações aleatórias de partes preservadas (estilos, cabeçalhos, tabela dentro de
  cabeçalho, movimento de revisão sem par, `w:id` repetido entre revisões) ainda abrem e não gravam; a
  mensagem diz para exportar o texto ou o PDF. A causa comum é o XML de origem preservado que o validador do
  escritor recusa; cada caso novo se resolve como os de nota e de numeração (a parte volta do modelo).
- A abertura de 50 mil parágrafos leva ~1 min e de 60 mil perto de 70 s, com a janela parada: o leitor roda
  na thread da interface.
- Título e autor de `docProps/core.xml` não têm teto de tamanho (5 MB passam e vão para os metadados do PDF).
- Caixa de texto dentro de caixa de texto com o mesmo `wp:docPr id` abre e não grava.
- Os testes de contraprova do link físico plantado precisam de `os.link` (o ambiente de teste tem); o link
  simbólico não foi testado (o Windows exige privilégio que esta conta não tem), mas `"xb"` recusa nome
  existente de qualquer tipo, link incluído.
- Nenhum arquivo gerado foi aberto no Word.

### Medidas (base = origin/main 0.1.37, a8d7909; ramo = `endurecimento`)

- Suíte completa, QT_QPA_PLATFORM ausente (`rodar_todos.py`, com a segunda passada `EDITDOC_TRECHOS=0`):
  5977 verificações, 0 falhas, 81 execuções (67 suítes e 14 na segunda passada); `teste_endurecimento`: 112.
- Contraprova: o mesmo `teste_endurecimento.py` copiado para a base (origin/main 0.1.37, a8d7909) falha em
  todos os grupos que testam um defeito (zip corrompido, 20 mil atributos, elementos, dispositivo, `sectPr` fora
  de ordem, nota que cita nota, campos, bloco sem linhas, destino, temporário plantado, somente leitura,
  flutuantes, recuperação, pedido, conexões, corretor, abrir sem custo quadratico: 3 000 runs em 96 s, tabela de
  400 linhas em 26 s, 800 campos em 35 s, contra 0,3 a 0,7 s); `ler("CON")` fica pendurado (o teste da base
  estoura o tempo). Os dois grupos que não acusam defeito na base (mini-fuzz, painéis com texto hostil) são
  guardas de regressão.
- Oráculo de páginas (22 .docx de Downloads, plataforma `windows`): 4 rodadas intercaladas (base, ramo, base,
  ramo); os 4 JSON são idênticos byte a byte (páginas, quebras do Word, acerto por parágrafo e por linha). A
  primeira versão do bloco de edição na tabela mudou 5 documentos (doc_08, 13, 14, 17, 18) e foi limitada às
  tabelas de 150 linhas ou mais por causa disso.
- Regressão abrir-salvar-reabrir-salvar em c14n dos mesmos 22, nos dois modos (padrão e `EDITDOC_TRECHOS=0`):
  JSON idêntico ao da base, sem erro, salvo1 = salvo2 e páginas abertas = reabertas em 22.
- Gate nos núcleos P (afinidade FFFF por `ProcessorAffinity`, 3 rodadas intercaladas, p95 total em ms, mediana
  base / ramo): simples 6,35 / 5,69; plano_terco 9,17 / 10,60; plano_celula 8,40 / 9,17; plano_item 8,83 / 7,77;
  plano_rev 10,89 / 10,74; capa 8,33 / 8,29; sumario 9,46 / 9,49; corpo 7,13 / 7,22; cheia 12,71 / 13,07;
  revisoes 6,38 / 6,22; no doc_14: terco 4,08 / 4,22, celula 3,51 / 3,65, item 3,69 / 3,62. O plano_terco
  subiu 1,43 ms em 3 rodadas; repetido com 9 rodadas intercaladas (plano_terco, plano_celula, simples) deu
  9,50 / 9,42, 8,26 / 8,63 e 5,72 / 5,74: ruído de máquina compartilhada, nenhuma piora de 1,5 ms. Nada do
  que muda toca no caminho da tecla (só abrir, gravar e os limites).
- Corpus no modo janela (ramo, 373 casos que passam do `ler`): 369 abrem, pintam, gravam e reabrem; 3
  recusados (os 2 de atributos e a caixa de texto em caixa de texto, que não grava); 1 estourou os 150 s
  (200 mil parágrafos, medido antes do limite de parágrafos, que agora o recusa em 0,5 s). Os tempos variam
  até 2 vezes com a carga da máquina (outros processos de teste rodavam).
- Não foi gerado o .exe (`build.bat`) nesta branch: o squash no main e o build ficam com quem publica.
- **Reconferido depois de mesclar com a 0.1.38** (origin/main 725e761, que muda a paginação da tabela): suíte
  completa 6039 verificações, 0 falhas; oráculo de páginas e regressão c14n (os dois modos) dos 22 documentos
  idênticos aos da 0.1.38 (4 rodadas do oráculo, JSON idêntico byte a byte); gate nos núcleos P, 3 rodadas
  intercaladas, mediana base / ramo: simples 5,71 / 5,84; plano_terco 9,81 / 9,37; plano_celula 8,47 / 8,91;
  plano_item 7,87 / 7,73; plano_rev 10,67 / 10,64; capa 8,27 / 8,31; sumario 9,62 / 9,40; corpo 7,14 / 7,16;
  cheia 12,87 / 12,69; revisoes 6,13 / 6,24; doc_14: terco 3,58 / 3,83, celula 3,47 / 3,49, item 3,65 / 3,73
  (nenhuma diferença acima de 0,5 ms).


## 0.1.40: colunas de larguras diferentes (aproximação por recuo escondido)

Pedido: o que sobrou das colunas na 0.1.35. A seção contínua com colunas no meio da folha (item 2) segue
sem solução fora de um layout próprio de corpo. As colunas desiguais (item 4) foram feitas por
aproximação: o recuo direito escondido da 0.1.12, por bloco, no lugar de uma largura por coluna.

### O que foi medido

Documento de teste (código em `tests/teste_colunas.py`, `docx_desiguais`): duas colunas, 2800 e 5800
twips com vão de 426, corpo de 9026, parágrafos de ~3 linhas na coluna larga.

Duas regras para a largura de cada bloco, medidas nas mesmas fontes:

1. **Pela posição do layout de agora** (a primeira versão): uma rodada acerta os blocos de uma
   página, o que vem depois só muda no layout novo. Abrir: 40 parágrafos, 12 rodadas; 100, 16; 300
   (42 páginas do Qt), 47 rodadas e 0,56 s. Com o teto de 8 rodadas o documento de 300 parágrafos
   não assentava e caía na coluna estreita. Digitar no começo do documento: cascatas de 50 a 150
   rodadas (de 0,3 a 2,1 s) por palavra, mais rodadas que páginas (a correção de uma página muda a
   posição da seguinte, que já tinha sido corrigida). Corrigir só a primeira página errada de cada
   rodada (frente de onda) não ajudou: 100 a 208 rodadas.
2. **Por previsão numa passada** (a que ficou, `_simular_larguras`): a posição de cada bloco é a de
   agora mais o que os blocos de cima mudam de altura ao trocar de largura, com as linhas
   escalando com a largura disponível. Digitar (palavras de 6 teclas no começo do documento): 2 a
   4 conferências na maioria; as piores, de 0,15 s (6 páginas do Qt) a 0,3 s (14) e perto de 1 s
   (26 e 39 páginas). Abrir: 6 páginas, 0,2 a 0,4 s; 14, 0,25 a 0,5 s; 26, 1 s; 39, 0,9 s.
   Não é exata (a linha que não coube no pé, a viúva e o "manter com o próximo" mudam a posição
   de um modo que a previsão não vê): o layout confere e o que errou se acerta nas rodadas
   seguintes.

Com uma tabela de 25 linhas no meio de 300 parágrafos, abrir levou 1,4 s (regra 1).

### Decisões

- **Largura do bloco = coluna onde ele começa; o que atravessa colunas = a mais estreita.** Largura de
  um bloco que cai em duas colunas não existe no Qt (uma só por bloco). Com a da coluna onde começa, a
  linha que cai numa coluna mais estreita passaria do vão. Com a mais estreita, só fica curta.
- **Previsão em vez de rodadas cegas.** Ver as duas regras acima. Um preditor melhor (quebrar o texto
  de cada bloco na outra largura com `QTextLayout`) não foi tentado: o documento usa métricas de
  1440 dpi que um `QTextLayout` avulso não reproduz sem calibrar.
- **Fallback por tempo e não por detecção de ciclo.** O laço só tem ponto fixo garantido se os blocos
  de cima não mudarem; na prática assenta, e o orçamento cobre o resto sem estado novo.
- **Conferência do documento inteiro** nas seções desiguais, porque o texto de cima muda a coluna de
  todos os blocos de baixo.
- **Fora:** estender as notas à coluna larga (a área de notas é uma só por página do Qt), tabela que
  usa a largura da coluna (ela segue a largura das colunas do arquivo), parágrafo partido ao meio.

### Verificação

`tests/teste_colunas.py`: 168 verificações (115 antes). Na plataforma `windows`, as duas falhas que a
0.1.35 já registrava ("sem seleção, nada azul", "a referência está na coluna 2"), nenhuma nova. As
suítes de seções, folhas, régua, notas, `docx_qt`, `docx_modelo`, fidelidade, flutuantes, ordem e
higiene passam. Nenhum dos .docx de prova do usuário tem colunas desiguais, então o oráculo de
paginação não muda. **Não foi aberto no Word**: o que se diz do Word aqui é o comportamento documentado.

## 0.1.49: seção contínua com colunas no meio da folha (spike da branch `colunas3`, sem versão nova: parou no spike)

Pedido: suportar na tela, no PDF e na impressão a seção contínua com colunas que começa no meio da folha
(hoje: uma coluna e o aviso COLUNAS; o arquivo volta como veio), com o equilíbrio que o Word faz antes da
quebra de seção contínua. Regra do pedido: se o spike não achar abordagem segura (sem regressão de paginação,
de ida e volta e de desempenho), parar e entregar só o relatório. **Resultado: parado no spike. Nenhuma linha
de código do pacote foi mudada, não há versão 0.1.49, o comportamento e o arquivo são os da 0.1.48.**

Base lida: "0.1.19", "Colunas iguais: passos 2 e 3", "0.1.35", "0.1.40", "experimento/tabelas", `MapaFolhas` e
`GrupoDeColunas` (`modelo/folhas.py`), `LayoutPorTrechos` (`interface/trechos.py`). Experimentos com o Qt 6.12
(PySide6, plataforma `offscreen`, pixels; script no scratchpad, fora do repositório).

### O que se precisa (a geometria de uma folha com a seção contínua no meio)

Folha com texto de largura toda em cima (altura `t`), as N colunas embaixo e, às vezes, texto de largura toda
depois:

- colunas de altura `hb - t` na primeira folha da seção (sem equilíbrio, se a seção termina em página nova);
- colunas de altura `u` achada por tentativa na última folha, se a seção é seguida de quebra contínua (o
  equilíbrio: o Word só equilibra aí);
- altura `hb` nas folhas do meio;
- o texto depois da seção continua sob as colunas, na largura toda, na MESMA folha.

Ou seja: páginas de coluna de alturas diferentes cortadas **na linha**, dentro do parágrafo, e uma folha cujo
fim da coluna 2 e cujo texto de largura toda ficam abaixo um do outro.

### Medido no Qt (o que o layout nativo deixa fazer)

`QTextDocument` com `pageSize` (200 x 400) e linhas de 23 px:

1. **Corte só em múltiplos da altura da página.** 60 parágrafos de uma linha: 17 linhas na página 1 e 17 na
   2, a primeira da página 2 em y = 400. Um bloco único de 400 palavras: 17 linhas na 1, 17 na 2. Nada no
   formato de bloco, de quadro ou do documento muda o ponto do corte de UMA página.
2. **Margem do quadro raiz é igual em todas as páginas.** `topMargin` 30 e `bottomMargin` 50: as páginas 0, 1
   e 2 começam em 30 e a última linha acaba em ~326 em todas. Não há margem por página, então nem a zona
   morta no alto das colunas 2..N (para elas terminarem em `hb - t` sem tirar texto da coluna 1) nem o pé
   curto saem daí.
3. **A quebra de página antes do bloco é o único corte livre, e é de bloco inteiro** (`PageBreak_AlwaysBefore`
   no bloco 2: o bloco 2 sobe para y = 400 e o que vem depois o acompanha). É o espaçador da página mais
   curta da 0.1.12 e das notas (`interface/notas.py`). Numa seção de colunas com um parágrafo só (o caso
   comum), o equilíbrio daria tudo na coluna 1 ou tudo na 2. E o parágrafo que sozinho passa do pé curto
   continua, o Qt o corta em `hb` e o texto passa do fim da coluna (pior que a uma coluna com aviso).
4. **Float de largura toda que não cabe no pé da página vai para o alto da seguinte.** Um quadro flutuante
   de 200 x 100 ancorado no bloco 16 (y ~ 1122, pé da página 3 em 1200) ficou em y = 1200, e o texto
   seguinte desceu para baixo dele. É a única forma nativa de reservar altura no alto de uma página em
   granularidade de LINHA, mas a âncora tem de ser um caractere no texto, na linha certa, que só se conhece
   depois do layout.

### Abordagens avaliadas

| Abordagem | Veredito |
|---|---|
| **A. Espaçador de bloco inteiro** (o da página mais curta, 0.1.12 e notas), com a primeira folha em `hb - t` e a última em `u` | Descartada. Granularidade de bloco: colunas desequilibradas, tudo numa coluna num parágrafo só, e parágrafo mais alto que a coluna passa do pé (medida 3). Resultado pior que uma coluna com aviso. |
| **B. Float de largura toda como enchimento no alto das colunas 2..N e no pé da última** | Descartada. Pede um caractere âncora (e o plano de reservas refeito até convergir, a cada tecla) no meio do texto do usuário: desfazer, cursor, seleção, `toPlainText`, comentários e marcadores, listas, a conferência pós-gravação e o c14n veriam um caractere que o usuário não criou. É a mesma razão do item 2 da 0.1.35. |
| **C. Partir o parágrafo na linha do corte** (estrutura derivada, como a quebra de coluna da 0.1.35) | Descartada: aquela divisão é decidida UMA vez, pelo arquivo (`normalizar`); esta seria decidida pelo layout, a cada tecla, e voltaria ao arquivo como parágrafo a mais. |
| **D. "Bloco de altura fixa" com o texto das colunas desenhado de um documento à parte** | Descartada (0.1.19 e 0.1.35): cursor, seleção, listas, campos, revisões e desfazer vêm do documento do usuário. |
| **E. Altura de página pequena e comum** (o documento inteiro com `pageSize` de uma linha, folha = K páginas do Qt) | Descartada: o parágrafo e a tabela maiores que a página do Qt são cortados na linha mais alta que ela; todas as regras de paginação (0.1.17, 0.1.18, tabela que atravessa a página, `cantSplit`) contam páginas de `hb`. |
| **F. Layout próprio do corpo com uma `pageSize` por região** (generalizar o `LayoutPorTrechos`) | A única que dá a geometria certa; ver abaixo. É um projeto, não um passo. |

### Por que a F não é segura nesta sessão

O `LayoutPorTrechos` já mostra o caminho (layout de Python que pagina cópias do documento por trecho e
preenchem o `QTextLayout` dos blocos de D), e o gate dele mostra que o custo aceitável existe. Mas o motor foi
feito para UMA altura de página: cada trecho k começa com um espaçador (tabela 1 x 1) para cair na mesma
altura-na-página que tem em D, e `desloc` é sempre múltiplo de `hb`. Para a região de colunas seria preciso:

1. **Documento de região com a altura da coluna** (`hb - t`, `hb`, `u`: três alturas numa seção só). O Qt só
   tem uma por documento, então a região se parte em sub-trechos por folha, e o corte entre eles cai no meio
   de um parágrafo: o sub-trecho seguinte começaria com a cópia da CAUDA do parágrafo (a quebra de linha da
   cauda só bate com a do original se o recuo da primeira linha, a justificação, a tabulação e o espaçamento
   forem conferidos), e a tecla teria de refazer duas cópias.
2. **Equilíbrio por tentativa**: `u` achado por bisseção sobre o layout do sub-trecho (cada passo é um layout
   de documento), a cada tecla na seção.
3. **Espaço de D com a ordem do texto diferente da ordem de y**: o texto depois da seção, na mesma folha, fica
   no mesmo grupo de páginas de D das colunas (a última coluna e ele dividem a página do Qt), e a primeira
   folha tem a coluna 1 e o texto de cima na página 1 do grupo. O `GrupoDeColunas` passa de "N páginas iguais
   lado a lado" para "N páginas com faixa vazia, faixa de coluna e faixa de largura toda", e `topo(p)`,
   `fim(p)`, `deslocamento(p)`, `coluna_no_x`, `pagina_de_y` e `folha_de_y` passam a depender do y DENTRO da
   página (cursor, clique, seleção, setas, PageUp/PageDown, notas, campos, PDF e impressão).
4. **Regras de paginação por página do Qt** (`interface/paginacao.py`, 1249 linhas: viúva e órfã, tabela que
   atravessa a página, `cantSplit`, margem que atravessa; histerese da 0.1.18): numa região com `pageSize`
   própria a "página" da regra é a coluna e o pé muda de folha para folha.
5. **Notas de rodapé** (uma área por página do Qt, no pé da folha, não da coluna da região), **flutuantes**
   (`Contexto.topos`, `coluna_do_y`), **campos** PAGE e NUMPAGES e a **régua** assumem "página do Qt = faixa
   de `hb`".
6. **Tabela dentro da região de colunas** (o trecho por tabela do layout atual) e **seção desigual** (0.1.40,
   recuo escondido por bloco) dentro do mesmo layout.
7. O motor de trechos hoje só liga com tabela, porque "o layout do Qt é mais barato que o trecho único em
   Python" (0.1.31): ligá-lo em documento sem tabela, só por causa da região, é exatamente o caso que o gate de
   desempenho não cobre (nenhum ponto do gate tem seção contínua com colunas).

Cada item muda código que a 0.1.17, a 0.1.18 e a 0.1.31 mediram contra o Word, o que tira a única garantia
barata (o caminho sem colunas contínuas não passa pelo código novo) assim que o código novo compartilha o
mapa. Sem uma sessão com o Word aberto ao lado, para a conferência da posição de cada linha do corte, o risco de
um documento com seção contínua ficar PIOR que a seção em uma coluna com aviso é real e não dá para medir só com o
oráculo `lastRenderedPageBreak` (ele só marca o começo das páginas, não o das colunas).

### Veredito e caminho, se for retomado

Não entra. O aviso COLUNAS e a seção em uma coluna ficam (`teste_secoes.testar_continua_e_colunas`).
Ordem sugerida para uma versão própria, cada passo com a suíte e o oráculo verdes:

1. `GrupoDeColunas` com faixas por página (altura útil e deslocamento y de cada coluna), usado primeiro só
   para `hb - t` na primeira folha de uma seção que acaba em página nova (sem equilíbrio, sem texto depois).
2. Sub-trecho de região no `LayoutPorTrechos` (altura da coluna como `pageSize` própria, cauda do parágrafo
   copiada), medindo a tecla na região (p95 <= 16 ms nos núcleos P, mediana de rodadas intercaladas).
3. Texto depois da seção na mesma folha e o equilíbrio por bisseção, por último.

Antes de qualquer linha: abrir no Word os documentos de prova (um boletim de duas colunas com título em largura
toda, uma seção contínua de três colunas entre dois textos) para ter o oráculo de posição por coluna, que o
`lastRenderedPageBreak` não dá.

## Equações: inserir, desenhar e editar (branch `equacoes`, sobre a 0.1.48, sem número de versão ainda)

Pedido: inserir e EDITAR equações (antes `m:oMath`/`m:oMathPara` só se preservavam, como uma etiqueta
"Equação: …"). O spike mediu o que o Qt faz com um objeto de linha que desce abaixo da linha de base, porque
disso depende a equação cair no texto. Experimentos com o Qt 6.12 (PySide6), plataformas `offscreen` e
`windows`, layout num dispositivo de 1440 dpi (a unidade é o twip), scripts no scratchpad, fora do repositório.

### O que o Qt faz com o objeto na linha

Só há dois comportamentos para o `QTextObjectInterface` (`intrinsicSize` + `drawObject`):

- `AlignNormal` (o padrão): subida = a altura inteira, descida 0. O retângulo dado ao `drawObject` tem a base
  na linha de base do texto.
- `AlignMiddle`: descida = `max(H/2 - xHeight/4, 0)` e subida = `H - descida`, com `xHeight` o valor INTEIRO
  de `QFontMetrics` da fonte do formato resolvida contra a padrão do documento, no dispositivo de tela, e `H`
  em unidades de layout. Medido (descida real de objeto alto): Calibri 11 pt, x = 7, desloca 1,75; Calibri
  20 pt, x = 13, desloca 3,25; Arial 11 pt, x = 8, desloca 2,0; igual nas plataformas `windows` e `offscreen`.
  (Uma primeira medição achou `xHeight/2` em ponto flutuante; estava errada, só valia na ordem de grandeza.)
- O retângulo do `drawObject` inclui a margem do documento (4 px a 96 dpi = 60 unidades de layout).
- **O Qt pinta o objeto `AlignMiddle` centrado na caixa da linha** (subida + descida + folga entre linhas do
  texto), não pela linha de base. As duas coisas só coincidem quando o objeto manda na linha: subida maior ou
  igual a `ascent + leading` da fonte do texto (214 unidades para Calibri 11 pt). Uma fração em 11 pt (H =
  314) tem subida 159 < 165 e saía 21,5 unidades (1 pt) mais baixa que o texto.

### Decisão

- A equação que desce menos que 0,27 em (`x^2`, `\sqrt{x}`, `a_i`, somatório com índices ao lado na linha)
  usa `AlignNormal`: a base do objeto fica na linha de base e o pouco que desce se pinta na folga de baixo da
  linha; a linha cresce só o que a equação sobe. Sempre `AlignMiddle` fazia `x^2` abrir 0,7 em de vazio
  embaixo e crescer a linha à toa.
- A que desce mais (fração, matriz, delimitador alto, somatório em bloco) usa `AlignMiddle` com `H = 2 *
  max(a - meio, d + meio, topo_da_linha - meio)`, onde `topo_da_linha` é `ascent + leading` no dispositivo de
  1440 dpi. A linha de base da equação cai na do texto com erro 0 nas medições (Calibri 11 pt: fração,
  fração aninhada, matriz de 2 e de 4 linhas, parênteses crescidos; `teste_equacoes.testar_linha_de_base`
  confere com tolerância de 0,75 unidade). O preço:
  a fração na linha deixa a linha com 427 unidades (21 pt) em vez de 320 (16 pt).
- `PROPS_DE_OPACO` ganhou `TextVerticalAlignment`: sem isso a letra digitada depois da equação herdava o
  `AlignMiddle` do caractere anterior.
- O replicador de `LayoutPorTrechos.resizeInlineObject` (motor de trechos, que roda com tabela) usa a mesma
  fórmula; a suíte roda também com `EDITDOC_TRECHOS=0`.

### Formato e limites

- Texto linear (UnicodeMath e LaTeX simples) como formato de edição; é editável só a equação que ele
  representa sem perda (`analisar(linear(arvore)) == arvore`). Fora disso: preservada, só de leitura, com o
  motivo (fração inclinada, sem barra fora do binômio, limite acima, caixa, borda, fantasma, `eqArr`,
  `groupChr`, `sPre`, propriedade desconhecida).
- OMML hostil: aninhamento >= 60 recusado como "grande demais", >= 200 como "XML inválido", 200 mil runs
  recusados em ~100 ms; entidade externa nunca lida; `ler` não levanta nunca.
- Fora: quebra automática de equação longa (encolhe até 40% e passa da margem), numeração de equação,
  edição de equação dentro de caixa de texto, cabeçalho e rodapé (só o clique no corpo a seleciona).
- A linha de base da equação em bloco e em tabela com o motor de trechos foi conferida só pelas contas do
  replicador, sem o Word ao lado. Nenhuma paginação de documento de teste existente mudou.

### Desempenho (gate da digitação)

Núcleos P (afinidade 0xFFFF), 6 rodadas intercaladas (a base, a 0.1.48 extraída do HEAD, e a branch alternando
quem vai primeiro), p95 de 80 teclas com a pintura, mediana das rodadas, em ms (base -> branch): simples
8,17 -> 8,03; capa 9,68 -> 9,32; sumário 11,72 -> 11,25; corpo 7,72 -> 7,76; 2000 revisões com controle ligado
8,40 -> 8,39. Nenhuma diferença passa de 0,5 ms, para cima ou para baixo (o ruído entre rodadas é de ~1 ms),
muito longe de 1,5 ms; o maior p95 foi 12,2 ms, abaixo dos 16. Um documento de 260 parágrafos com 20 equações
na linha: p95 4,4 a 5,6 ms digitando longe e na mesma linha da equação. Uma primeira série de 5 rodadas, antes
de o `equacao_selecionada` do atualizador olhar `characterAt` antes de ler o formato, deu +0,3 a +0,4 ms no
corpo, no sumário e nas revisões; o guarda barato zerou a diferença: o documento sem equação não aloca cursor
nem lê formato por causa da equação ao andar com o cursor.
## Formas 2: galeria, grupos, alinhar, gradiente e sombra (branch `formas2`, sobre a 0.1.48 + docs, sem versão nova)

Cinco itens pedidos; os cinco entraram, cada um com os limites abaixo. Nenhum mexe na paginação (o espaço que o
Qt reserva para o objeto é o do `wp:extent`, como antes) nem no caminho da digitação de um documento sem formas.

### 1. Galeria de formas (entrou, sem alças de ajuste)

- `modelo/geometrias.py` (sem Qt) devolve, para cada `prst`, os caminhos em coordenadas da caixa (`caminhos(prst,
  w, h, ajustes)`): 136 predefinições conhecidas, 135 delas na galeria da faixa. Os `adj` do arquivo são lidos e
  respeitados na pintura; `aplicar` não tem chave de ajuste e o `avLst` volta como veio. Valor fora de faixa é
  limitado (nunca exceção) e o número de comandos de um caminho tem teto (`MAXIMO_DE_COMANDOS`, 4000).
- Forma desconhecida segue preservada e aparece como retângulo.
- Aproximadas (não idênticas às do Word): setas curvas, fitas, pergaminhos, sol, balões de nuvem, "armazenamento
  interno" e "fita" do fluxograma, e a barra inclinada de `mathNotEqual`. O dano é só visual.
- Não feito: alça amarela de ajuste na tela e campo de ajuste na caixa Formatar forma. Exigiria editar `avLst` com
  as fórmulas de cada forma (o que cada `adj` significa em pontos), com contraprova contra o Word; fica para uma
  rodada que tenha o Word aberto como oráculo.
- Caminho aberto (chaves, conectores) pinta só o traço; o Qt preenche com OddEvenFill por padrão.

### 2. Agrupar e desagrupar (entrou)

- `formato_docx/grupos.py` (sem Qt). O grupo é gravado como o Word grava (`wpg:wgp` com `cNvGrpSpPr`, `grpSpPr/a:xfrm`
  com `chOff` 0,0 e `chExt` = `ext`, filhos `wps:wsp`, `pic:pic` e `wpg:grpSp`), relativo à página, `wrapNone` (ou a
  quebra comum das peças). Só o `Choice` é gravado: não há `Fallback` de VML. O Word abre; programas sem `wpg`
  não veem o grupo.
- Desagrupar devolve os objetos no lugar certo da folha, aplicando a escala `ext / chExt`; um `wpg:grpSp` interno
  vira um grupo (`wgp`). Ida e volta (agrupar, desagrupar, agrupar) devolve a mesma caixa.
- Recusas, sempre com o motivo e sem exceção: grupo girado ou espelhado (desagrupar), mais de 500 peças, mais de 10
  níveis, peça que não é forma, imagem ou grupo (tabela, gráfico), grupo vazio, e mais de 2000 objetos na ação.
- Documento hostil (aninhamento de 40, 200 e 3000 níveis, 700 filhos, 3000 objetos): recusa antes de mexer no
  documento. O lxml seguro rejeita aninhamento acima de 256; a profundidade se mede com busca iterativa.
- Medido: agrupar 500 peças leva 1,8 s (uma vez, num passo de desfazer).
- Não feito: grupo girado não se desagrupa (as peças teriam de ganhar a rotação e o deslocamento do centro).

### 3. Seleção múltipla, alinhar e distribuir (entrou)

- Ctrl ou Shift + clique soma ou tira um objeto flutuante da seleção; contorno tracejado nos extras. A seleção de
  vários vale só no corpo (não no cabeçalho, rodapé ou nota), na mesma página, e não inclui objeto na linha do
  texto. Ela se invalida quando o documento muda (`doc.revision()`).
- Setas movem todos de uma vez, num único bloco de edição. Delete e Backspace apagam só o objeto principal (os
  outros ficam): apagar vários de uma vez não entrou.
- Alinhar (esquerda, centro, direita, topo, meio, base) e distribuir (horizontal, vertical), em relação à seleção, à
  página ou à margem; mínimo 2 objetos para alinhar à seleção, 3 para distribuir à seleção, 1 e 2 em relação à página
  ou à margem. Um passo de desfazer por ação. Usa `mover(reancorar=False)`: o objeto não troca de parágrafo.
- Armadilha achada: `Gerente.lista()` é guardada por `doc.revision()`, que só muda ao fim do bloco de edição. Chamar
  `objeto_na_folha` dentro do bloco guarda uma lista velha e os objetos andam errado; os retângulos são calculados
  antes do bloco.
- Controle de alterações: o objeto se comporta como os outros (mover é mudança de posição, sem marca de revisão).

### 4. Gradiente e sombra (entrou)

- `a:gradFill` linear de duas cores com ângulo (`a:lin ang`), lido até 16 paradas, escrito com duas; a cor de tema
  continua `schemeClr`. Gradiente de caminho (`a:path`) é lido e pintado com a primeira cor, sem editar.
- `a:effectLst/a:outerShdw` (cor, `blurRad`, `dist`, `dir`, `algn`, `rotWithShape`), inserido depois de `a:ln`.
  O desfoque é aproximado por 4 camadas translúcidas e a folga de pintura cresce com a sombra, para a tecla não
  deixar resto na tela. Sombra em linha ou conector: não pintada (a linha não tem corpo).
- Só o que o usuário muda é reescrito; o resto do `spPr` volta igual.

### 5. Texto na forma (entrou)

- `bodyPr anchor` (t, ctr, b) e margens `lIns`, `tIns`, `rIns`, `bIns` na caixa Formatar forma (em pt); o diálogo
  devolve só o que mudou. A caixa de texto já usava o `anchor` e as margens na pintura.

### Medidas

- Suíte completa (`tests/rodar_todos.py`, `QT_QPA_PLATFORM` ausente, com a rodada `EDITDOC_TRECHOS=0` que o próprio
  roteiro faz): 15792 verificações, 0 falhas. Os testes novos também passam com `EDITDOC_TRECHOS=0` avulso.
- Gate de desempenho (`tests/teste_desempenho.py`, núcleos P, afinidade 0xFFFF, 3 rodadas intercaladas base x ramo,
  mediana das medianas de p95 por ponto, ms; base = `aa7e550` extraído com `git archive`):

  | ponto | base | formas2 |
  |---|---|---|
  | capa | 8,2 | 8,2 |
  | sumário | 9,5 | 9,2 |
  | corpo | 6,7 | 7,1 |
  | antes das âncoras da capa | 12,3 | 12,9 |
  | 2000 revisões, controle ligado | 6,1 | 6,8 |
  | plano, terço | 5,5 | 6,1 |
  | plano, célula | 6,2 | 5,9 |
  | plano, item | 5,7 | 6,1 |

  Todos abaixo de 16 ms e com piora abaixo de 1 ms (a maior, 0,7 ms, na mesma ordem da dispersão das rodadas da
  própria base). O caminho da tecla ganhou só `if self._extras` na pintura e um teste de `fig.sombra is not None`
  em `_folga_de_pintura`.
- Os documentos reais de Downloads não foram abertos nesta rodada: nada nas mudanças toca leitura, paginação ou
  o `lastRenderedPageBreak`; a conferência de ida e volta (escrever, ler, escrever, c14n igual) está em
  `teste_formas_grupos.testar_arquivo`.
