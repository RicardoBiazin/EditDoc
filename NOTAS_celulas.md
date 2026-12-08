# Notas para o merge: Dividir células (versão sugerida 0.1.41)

Este arquivo é provisório: o dono do merge copia cada parte para o lugar dela (CHANGELOG, README,
CLAUDE.md), sobe a versão e apaga este arquivo. A branch `celulas` não mexe em VERSAO, `versao.txt`,
`editdoc.manifest`, CHANGELOG, README nem CLAUDE.md.

## (a) Parágrafo para o CHANGELOG

```
## 0.1.41 - AAAA-MM-DD

"Dividir células" divide de verdade: a célula (ou a seleção) vira N colunas e M linhas, em qualquer
tabela, como o diálogo do Word. Antes só desfazia uma mescla anterior. O comando abre o diálogo
"Dividir células" (número de colunas, número de linhas e, com várias células selecionadas, "Mesclar
células antes de dividir"); está no menu de contexto da tabela e em Inserir > Tabelas > Mesclar. A
célula mesclada abre o diálogo com a própria grade (2 x 2 para uma mescla 2 x 2): confirmar desfaz a
mescla, como antes.

- **Como o arquivo fica**: dividir uma célula de largura W em N colunas cria N-1 `w:gridCol` novos
  (W é repartida em partes iguais; se já existe uma linha da grade perto do ponto (até 1% da largura, no máximo 30 twips), ela é
  usada e nenhuma coluna nasce); as células das outras linhas que atravessam o ponto novo ganham `w:gridSpan`.
  Dividir em M linhas cria `w:tr` novos e as células das outras colunas ganham `w:vMerge`
  (`restart` na linha original, `continue` nas novas). O conteúdo fica na primeira parte (a de cima,
  a da esquerda). Células já mescladas que cobrem colunas ou linhas suficientes só se repartem, sem
  coluna ou linha nova (N igual ao número de colunas da célula usa a grade que existe).
- **Como funciona no Qt**: `splitCell` do Qt só divide célula já mesclada. O EditDoc abre colunas e
  linhas na grade (`insertColumns`, `insertRows`), junta o que o Qt cria a mais (`mergeCells`),
  solta a célula em 1 x 1 e junta cada pedaço. Um passo de desfazer. A divisão da seleção sem
  "mesclar antes" divide cada célula sozinha (as colunas novas de uma célula alargam as vizinhas).
- **Limites**: cada coluna nova precisa ter 0,2 cm (113 twips); o resultado respeita os limites de
  63 colunas, 2000 linhas e 5000 células; a célula com exclusão rastreada (`w:cellDel`, ou linha com
  `w:del`) recusa dividir, com a mensagem. A linha nova de um cabeçalho repetido também repete no
  alto da página. As partes novas não herdam as marcas de revisão da célula (`w:cellIns`,
  `w:cellDel`, `w:cellMerge`, `w:tcPrChange`) nem a altura da linha (a linha nova fica automática).
  Com o controle de alterações ligado a divisão não é rastreada, como inserir linha ou coluna e
  mesclar (o limite é o mesmo já documentado para a estrutura da tabela).
- **Defeito do Qt contornado**: `QTextTable.insertColumns` corrompe a grade quando a célula de
  referência vem de uma mescla vertical que começou acima (189 de 3000 tabelas sorteadas; a tabela
  de uma coluna só, toda mesclada, derruba o processo). `_inserir_coluna_na_grade` solta essas
  células por linha antes e as junta depois. `insertRows` tem defeito parecido quando a linha
  inserida fica toda coberta por mesclas verticais, o que a divisão nunca pede (sempre há célula nova
  nas colunas da célula dividida).
- **Testes**: `tests/teste_celulas_dividir.py` (planejador, célula comum e mesclada, seleção,
  cabeçalho e revisões, desfazer, arquivo, janela e fuzz de 191 divisões sorteadas com conferência do
  arquivo gravado).
```

## (b) README, seção "Tabelas"

Trocar, na lista de limites (hoje: `... com aviso); "Dividir células" só desfaz` + `mescla. A altura de linha ...`):

```
  acima de 5000 células a tabela abre como parágrafos, com aviso); "Dividir células" só desfaz
  mescla. A altura de linha do arquivo vale ...
```

por (o limite antigo sai):

```
  acima de 5000 células a tabela abre como parágrafos, com aviso). A altura de linha do arquivo
  vale ...
```

E acrescentar onde o README lista o que as tabelas fazem (recursos):

```
- Dividir células (0.1.41): a célula, ou a seleção, vira N colunas e M linhas, em qualquer tabela
  (menu de contexto e Inserir > Tabelas > Mesclar). As outras linhas da tabela ganham `gridSpan` e as
  outras colunas ganham mescla vertical, como o Word grava; o texto fica na primeira parte; a
  célula mesclada volta ao que era com o valor que o diálogo já oferece. Um passo de desfazer. Com
  o controle de alterações ligado a divisão não é rastreada (como inserir linha ou coluna).
```

No CHANGELOG antigo (0.1.4 ou a seção do marco M4, "Limites deste marco") a frase `"Dividir células" só desfaz mescla (não divide uma célula simples em várias).` é histórica: não mexer.

## (c) Linhas para a tabela de armadilhas do CLAUDE.md

```
| `QTextTable.insertColumns` com mescla vertical (0.1.41) | O Qt poe a celula nova ANTES da celula que esta' em (linha, pos) (no fim da tabela, antes da 1.a da linha de baixo). Se essa celula vem de uma mescla vertical que comecou acima, a nova cai na linha errada e a grade fica corrompida (189 de 3000 tabelas sorteadas; tabela de uma coluna so', toda mesclada, derruba o processo). Nunca chamar `insertColumns` direto onde pode haver `rowSpan`: `edicao/tabelas._inserir_coluna_na_grade` solta as celulas por linha (`splitCell`) e junta depois. `insertRows` tem defeito parecido quando a linha nova fica toda coberta por mesclas (a divisao nunca pede). |
| dividir celula (0.1.41) | O Qt so' divide celula ja' mesclada (`splitCell(r, c, nl, nc)` mantem a 1.a parte com nl x nc e solta o resto em 1 x 1). A celula comum e' dividida abrindo colunas/linhas na grade, juntando o que o Qt cria a mais e juntando cada pedaco (`_dividir_na_grade`). `QTextTableCell` guardada fica invalida a cada passo: so' inteiros e `QTextCursor` (o cursor da celula acompanha a edicao; a divisao da selecao sem mesclar usa um por celula, de tras para frente). `splitCell`/`mergeCells` com celula vazia nao acrescentam paragrafo. |
| formato da celula dividida (0.1.41) | A parte nova copia o JSON da celula (bordas proprias, sombreamento, alinhamento) SEM as marcas de revisao (`cellIns`, `cellDel`, `cellMerge`, `tcPrChange`): uma `cellIns` copiada faria "excluir coluna" remover de verdade. A altura da linha (`altura_tw`, `extras_linha`) so' vai para parte na MESMA linha; parte em linha nova fica automatica; parte em linha antiga que a celula atravessava usa a da primeira outra celula que comeca nela (e' dela que `de_qt` le' a altura da linha). |
| fuzz de grade (0.1.41) | Qualquer mudanca na grade (inserir, mesclar, dividir) se testa com grades sorteadas de mesclas alinhadas e conferencia da grade (`_grade_valida`: cada posicao coberta por uma celula so'), do texto, da largura das outras celulas e do arquivo gravado e relido. Teste com tabela 3 x 3 sem mescla nao pegou o defeito do `insertColumns`. |
```
