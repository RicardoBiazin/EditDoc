# Notas da aba "Layout da Tabela"

Este arquivo reúne o texto pronto para quem for integrar o ramo `tabela_layout`: um parágrafo para o CHANGELOG, o texto do README e as linhas para o CLAUDE.md. Pode ser apagado depois de integrado. A versão não foi alterada.

## 1. Parágrafo para o CHANGELOG

Aba contextual "Layout da Tabela", que só aparece com o cursor dentro de uma tabela e volta para a aba anterior ao sair dela. Ela reúne os comandos de tabela que já existiam (inserir e excluir linhas e colunas, mesclar, dividir, excluir tabela) e acrescenta o que o Word tem e o EditDoc não editava. O diálogo "Propriedades da tabela" tem quatro abas: Tabela (largura preferida em cm ou %, alinhamento, recuo, largura fixa e margens padrão das células), Linha (altura "pelo menos" ou "exata", permitir quebra da linha entre páginas e repetir como cabeçalho), Coluna (largura da coluna do cursor) e Texto alternativo (título e descrição, gravados em `w:tblCaption` e `w:tblDescription`). Novos comandos: Repetir linha de cabeçalho, Autoajuste (ao conteúdo, à janela, largura fixa), Distribuir colunas e linhas uniformemente, bordas da seleção (todas, externas, internas, cada lado, nenhuma e o diálogo "Estilo da borda"), sombreamento da seleção (cor livre, seis cores rápidas e sem cor) e Ordenar (texto ou número, crescente ou decrescente, por coluna, com ou sem linha de cabeçalho, só a seleção ou a tabela toda). Cada comando é um único passo de desfazer, as propriedades gravadas respeitam a ordem dos filhos de `w:tblPr`, `w:trPr` e `w:tcPr`, e salvar e reabrir não muda a forma canônica (c14n). A ordenação recusa, com mensagem, tabelas com mesclagem vertical ou horizontal, com controle de alterações ligado ou com marcas de revisão pendentes. A aba ganhou a dica de tecla Alt+T. Suíte nova: `tests/teste_tabela_layout.py`, registrada em `tests/rodar_todos.py`.

## 2. Texto para o README

Funcionalidades:

- Aba contextual "Layout da Tabela" (aparece só com o cursor numa tabela), com os grupos Tabela, Linhas e Colunas, Mesclar, Tamanho da Célula, Dados e Bordas e Sombreamento.
- Propriedades da tabela: largura preferida em cm ou %, alinhamento e recuo, largura fixa, margens padrão das células, altura da linha (pelo menos ou exata), permitir quebra da linha entre páginas, repetir linha de cabeçalho, largura da coluna e texto alternativo (título e descrição).
- Autoajuste ao conteúdo, à janela ou largura fixa; distribuir colunas e linhas uniformemente.
- Bordas (todas, externas, internas, por lado, nenhuma, com estilo, espessura e cor) e sombreamento das células selecionadas.
- Ordenar por coluna (texto ou número, crescente ou decrescente, com ou sem linha de cabeçalho).
- Cada comando desfaz em um passo só e sobrevive a salvar e reabrir o .docx.

Limites:

- As mudanças de propriedades da tabela, da linha e da célula não são registradas como alteração rastreada (não gera `w:tblPrChange`, `w:trPrChange` nem `w:tcPrChange`).
- Ordenar recusa, com uma mensagem, tabelas com células mescladas na vertical ou na horizontal, com o controle de alterações ligado ou com marcas de revisão pendentes, e tabelas com menos de duas linhas.
- O autoajuste ao conteúdo estima a largura pelo texto com as métricas da fonte a 96 dpi; não é idêntico ao do Word, principalmente com imagens e texto muito formatado.
- Distribuir linhas usa a média das alturas medidas na tela; as alturas gravadas são "pelo menos".
- Não há quebra de texto ao redor da tabela (`w:tblpPr`) nem grade de alinhamento de células.
- O diálogo "Estilo da borda" aplica a mesma borda ao lado escolhido; bordas diferentes por célula continuam sendo feitas selecionando as células e aplicando em separado.

## 3. Linhas para o CLAUDE.md

Linha para a lista "Estrutura":

- `edicao/tabelas_layout.py` — propriedades da tabela (largura, alinhamento, recuo, margens, altura de linha, cantSplit, cabeçalho, texto alternativo), autoajuste, distribuir, bordas e sombreamento da seleção e ordenar; `interface/dialogo_tabela.py` — diálogos de propriedades, ordenar e borda; aba contextual em `interface/faixa.py` (`ABA_TABELA`).

Linhas para a tabela de armadilhas:

| Armadilha | O que fazer |
|---|---|
| `QTextDocumentFragment` não aplica o formato do primeiro bloco ao ser inserido (ordenar, mover conteúdo de célula) | Guardar `blockFormat` e `charFormat` do primeiro bloco e restaurá-los explicitamente depois de inserir o fragmento |
| Fora do layout paginado as unidades são px a 96 dpi; dentro dele são twips (dispositivo de 1440 dpi) | Converter com `_escala_do_layout` (`documentLayout().paintDevice().logicalDpiY()/96`) antes de comparar ou gravar alturas |
| `w:tblCaption` e `w:tblDescription` fora da ordem de `ORDEM_TBLPR` mudam o c14n ao reabrir | Gravar em `extras` da tabela ordenando os filhos por `ORDEM_TBLPR` (`fx_props.filhos_de` e `canonico`) |
| `headerRowCount` só vale para as primeiras linhas e não pode cortar uma mesclagem vertical | `definir_cabecalho` recusa quando a linha de corte atravessa um `vMerge`; conferir `_cabecalho_inteiro` |
| `QTextTableCell` fica inválida depois de inserir ou remover linhas e colunas | Guardar inteiros (linha e coluna) e pedir a célula de novo com `cellAt` |
| A altura da linha mora no JSON de cada célula que começa nela (`altura_tw`, `altura_exata`, `altura_auto`, `extras_linha`) | Ao ordenar, mover só o conteúdo e o formato da célula; as propriedades de linha ficam onde estão |
| Scripts Python em heredoc do shell: `\n` e acentos viram caracteres de verdade ou se corrompem | Editar com a ferramenta de edição ou gravar em modo binário (`'wb'`) e usar `\\n` quando o texto precisa conter a sequência |
