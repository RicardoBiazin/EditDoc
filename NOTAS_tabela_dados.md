# Notas da tarefa tabela_dados (dados em tabelas e listas)

Base: v0.1.47. Sugestão de versão: 0.1.48. Nenhum arquivo de versão, CHANGELOG, README ou CLAUDE.md foi alterado; os textos abaixo ficam para o coordenador colar.

## (a) Parágrafo para o CHANGELOG

0.1.48: dados em tabelas e listas, como no Word. Classificar ordena parágrafos (grupo Parágrafo da aba Início) e linhas de tabela (aba Layout da Tabela, grupo Dados) por até três chaves, cada uma como texto, número ou data, crescente ou decrescente, com opção de linha de cabeçalho e de ignorar maiúsculas e minúsculas; o texto segue a ordem do português do Brasil (QCollator), a linha inteira anda junto com a formatação, a linha marcada como cabeçalho repetido fica no lugar, tabelas com células mescladas na vertical ou na horizontal são recusadas com o motivo, e tudo vale um único Ctrl+Z. Fórmula de tabela insere um campo `=` (SUM, AVERAGE, MIN, MAX, COUNT, PRODUCT, mais ABS, INT, SIGN, MOD, ROUND e IF; ABOVE, LEFT, A1:B3; operadores + - * / ^; formato `\# "0,00"`; vírgula decimal) gravado como fldChar e instrText com o resultado em cache, e o F9 recalcula pelo mesmo caminho dos demais campos calculados (campos_calculados), sem eval nem exec e com erros mostrados como texto ("!Erro de sintaxe", "!Divisão por zero"). Converter texto em tabela e tabela em texto (tabulação, ponto e vírgula, vírgula ou parágrafo) preserva os trechos formatados e também vale um único Ctrl+Z. Novas suítes: teste_classificar, teste_formulas_tabela e teste_converter_tabela. O antigo Ordenar da aba Layout da Tabela passou a abrir o mesmo diálogo Classificar.

## (b) Texto para o README

Dados em tabelas e listas:

- Classificar (Início, grupo Parágrafo, para parágrafos ou itens de lista selecionados; Layout da Tabela, grupo Dados, para as linhas da tabela). Até três chaves. Cada chave tem tipo Texto, Número ou Data e ordem crescente ou decrescente. Opções: "A lista tem linha de cabeçalho" e "Ignorar maiúsculas e minúsculas". Texto segue a ordem do português do Brasil (acentos e cedilha contam como no dicionário). Número e data aceitam o formato brasileiro (1.234,56 e 31/12/2026). Valores vazios ou que não se leem como número ou data vêm primeiro na ordem crescente. Em tabela, cada linha anda inteira, com a formatação das células, e a linha de cabeçalho repetido continua no topo. Em parágrafos, a chave pode ser um campo separado por tabulação, ponto e vírgula ou vírgula.
- Fórmula (Layout da Tabela, grupo Dados): insere na célula do cursor um campo `=` com o resultado já calculado. Funções SUM, AVERAGE, MIN, MAX, COUNT, PRODUCT, ABS, INT, SIGN, MOD, ROUND e IF. Referências ABOVE, LEFT, células como B2 e intervalos como A1:B3. Operadores + - * / ^ e parênteses. Formato numérico opcional, por exemplo `\# "0,00"`. Separador de argumentos: ponto e vírgula. F9 recalcula as fórmulas junto com os outros campos; um campo marcado como travado não muda. Fórmulas lidas de arquivos do Word que o EditDoc não entende ficam como estão.
- Converter texto em tabela e tabela em texto (Inserir, Tabela, e Layout da Tabela): separador tabulação, ponto e vírgula, vírgula ou parágrafo; o número de colunas vem da linha mais larga e o EditDoc sugere o separador provável. Os trechos formatados continuam formatados.

Limites conhecidos: classificar recusa, com o motivo, tabela com células mescladas nas linhas que se moveriam, controle de alterações ligado, linha ou parágrafo com revisão pendente, seleção de parágrafos que atravessa tabela e parágrafo com quebra de seção, nota, comentário ou marca de campo que ficaria partido; no máximo 3 chaves e 20.000 linhas ou parágrafos; a ordem de texto usa a localidade pt-BR do Qt, que pode variar entre versões do Qt em caracteres raros. Fórmulas: ABOVE e LEFT param na primeira célula vazia e ignoram células de texto, como no Word; a própria célula não entra na soma; um nome de marcador (bookmark) como referência faz o EditDoc deixar o campo como o Word o gravou; não há AND, OR, NOT, DEFINED, TRUE e FALSE; resultados acima de 1e15 viram erro. Converter texto em tabela: de 1 a 63 colunas; a conversão inversa recusa tabela com outra tabela dentro de uma célula, com controle de alterações ligado ou com revisão pendente, e só converte a tabela inteira.

## (c) Linhas para o CLAUDE.md

Estrutura:

- `modelo/classificar.py`: regras puras da classificação (Chave, Opcoes, `ordem`, `numero_do_texto`, `data_do_texto`, `campos_do_texto`); sem Qt. `edicao/classificar.py`: aplica em tabela e em parágrafos (QCollator pt-BR, fragmentos, uma etapa de desfazer). `tabelas_layout.py` só tem os invólucros `ordenar` e `problema_de_ordenar`.
- `modelo/formulas_tabela.py`: analisador de descida recursiva e avaliador de fórmulas `=` (sem eval/exec, nunca levanta exceção: devolve texto de erro ou `None` quando não é para recalcular). `edicao/formulas_tabela.py`: liga o avaliador à tabela do Qt (grade, resultado, inserir). O F9 entra por `edicao/campos_calculados.trocas` (caminho único; não criar F9 paralelo).
- `edicao/converter_tabela.py`: texto em tabela e tabela em texto. `interface/dialogo_classificar.py`, `dialogo_dados_tabela.py` e `dados_tabela_janela.py` (DadosDeTabela): diálogos e ganchos da janela.
- Testes: `teste_classificar.py`, `teste_formulas_tabela.py`, `teste_converter_tabela.py`, registrados em `rodar_todos.py` (e na segunda passada com EDITDOC_TRECHOS=0).

Armadilhas:

- Comandos de classificar, fórmula e conversão alteram o documento: nunca entram em `protecao.LEITURA`.
- Classificar move a célula inteira (formato da célula e propriedades da linha viajam com ela); a linha de cabeçalho repetido (tblHeader) não se move. Células mescladas: recusar com motivo, não tentar adivinhar.
- Selecionar até um parágrafo vazio no fim não o inclui (o cursor termina no começo dele); testes e conversão contam isso.
- Fórmula: a própria célula fica fora de SUM(ABOVE) e afins; campo com campo aninhado no código ou fora de tabela devolve `None` (fica como veio). O separador de argumentos é `;`, e `,` só vale quando não está entre dígitos (senão seria decimal).
- Número em pt-BR usa NBSP e ponto de milhar em `numero_do_texto`; em arquivos de texto escrever com a sequência ` `, porque o NBSP literal se perde ao gravar.
- Não chamar `eval`, `exec` nem `int()` direto no texto da célula: use `numero_da_celula` e `numero_do_texto`.
