# Notas da branch `comparar` (Revisão > Comparar)

Material para o lead mesclar. Nada aqui foi aplicado ao CHANGELOG, ao README nem ao CLAUDE.md.
A versão não foi alterada (a numeração 0.1.44 abaixo é a sugestão: main já está na 0.1.43).

## (a) Parágrafo para o CHANGELOG

### 0.1.44 - Comparar documentos

**Revisão > Comparar** compara o documento aberto (o revisado) com outro arquivo `.docx` ou `.odt`
(o original) e mostra as diferenças como alterações controladas, com autor "Comparação" e a data
da comparação, num documento NOVO (uma janela sem arquivo e alterada, como Arquivo > Novo e a mala
direta). Os dois documentos não mudam. Uma caixa "Inverter" troca os papéis, e o diálogo diz sempre
qual é o original e qual é o revisado. A comparação é em três níveis: bloco (parágrafo ou tabela,
pelo `difflib`), parágrafo (os parecidos são casados por similaridade de palavras, com programação
dinâmica) e palavra (palavras, espaços e sinais). Tabela de mesma grade é comparada célula a célula;
de grade diferente, a tabela inteira sai excluída e a nova entra inserida (cada linha leva a marca
de linha excluída ou inserida). Imagem e objeto são iguais se o conteúdo tem o mesmo hash;
diferentes viram excluído mais inserido. Opções: ignorar maiúsculas e minúsculas, ignorar espaços e o
nome do autor. O texto de cada lado mantém a formatação de onde vem (o inserido e o igual, do
revisado; o excluído, do original); a formatação em si não é comparada. Um resumo mostra inserções,
exclusões e parágrafos alterados. Limites: 5000 parágrafos por documento (recusa com mensagem),
2000 átomos por parágrafo, prazo de 120 s, e um progresso com Cancelar. Prova: aceitar todas as
alterações do resultado reproduz o revisado e rejeitar todas reproduz o original (no texto), em 1000
pares sorteados no modelo, 80 no arquivo gravado e relido e 24 na tela, além dos casos
escritos à mão. Testes em `tests/teste_comparar.py`.

## (b) Texto para o README

Recursos (na lista de Revisão):

- **Comparar documentos**: Revisão > Comparar. O documento aberto é o revisado; você escolhe o
  original (ou inverte). O resultado é um documento novo, sem salvar, em que as diferenças aparecem
  como alterações controladas (autor "Comparação") por parágrafo e por palavra; tabelas de mesma
  grade são comparadas célula a célula. Aceitar todas dá o revisado; rejeitar todas dá o original.
  Opções: ignorar maiúsculas e minúsculas, ignorar espaços. Mostra um resumo (inserções, exclusões
  e parágrafos alterados) e mostra um progresso com Cancelar se demorar.

Limites (na seção de limites conhecidos):

- Comparar não compara a formatação (negrito, fonte, estilo, alinhamento, recuo, lista): cada texto
  mantém a formatação do documento de onde vem.
- Comparar só vê o corpo: cabeçalhos, rodapés, notas, comentários e propriedades da página ficam
  como no documento revisado.
- As alterações controladas que os dois documentos já tinham são tratadas como aceitas.
- Equação (m:oMath) não tem alteração controlada no EditDoc: o resultado traz a do revisado, sem
  marca, e a comparação avisa que houve diferença.
- Até 5000 parágrafos por documento e 120 s; documentos maiores são recusados com mensagem.
- Aceitar a exclusão de um parágrafo que vem logo antes de uma tabela (e não tem outro parágrafo
  de cima para levar a marca) deixa um parágrafo vazio.
- Combinar (aceitar as diferenças de um segundo documento como alterações do autor dele) não foi
  feito.

"Fora desta versão": tirar "Comparar documentos" se constar ali; acrescentar "Combinar documentos"
(aceitar as diferenças de um segundo documento como revisões do autor dele). O mecanismo está
pronto em `modelo/comparar.comparar` (basta o autor e um modo que não reescreva a data), falta a
interface e a decisão de como tratar o desacordo entre três versões.

## (c) Linhas para o CLAUDE.md

Lista "Estrutura" (uma linha):

- Comparar documentos (0.1.44): `modelo/comparar.py` (sem Qt: `comparar`, `como_aceito`, `Opcoes`,
  `Relatorio`, `ErroComparar`; átomos, casamento de blocos e de parágrafos, marcas no fim),
  `formato_docx/comparar.py` (marca de linha inserida/excluída no `w:trPr`),
  `interface/comparar_janela.py` (`Comparador`: diálogo, leitura do outro arquivo, progresso,
  resumo, `novo_com_modelo`), `interface/dialogo_comparar.py`, grupo Comparar em `Faixa._montar_revisao`;
  testes em `tests/teste_comparar.py`.

Tabela de armadilhas (linhas prontas):

| `modelo/comparar` e marca de parágrafo | A marca excluída (inserida) de um parágrafo junta o texto dele com o do parágrafo de baixo ao aceitar (rejeitar). Sem parágrafo de baixo (fim da lista, ou uma tabela) não há com quem juntar e sobra um parágrafo vazio: `_ajustar` leva a marca para o parágrafo de cima (como o Word faz com o último parágrafo) e, sem ele, funde o último excluído com o último inserido. Tabela inteira excluída (inserida) é transparente na mesma direção. |
| `difflib` e parágrafo vazio | Um parágrafo vazio casado com outro vazio, longe, serve de âncora e empurra o texto de verdade para excluído e inserido. O parágrafo vazio ganha chave própria no alinhamento (`_chave_de_alinhamento`) e é casado depois, na região que mudou. |
| `dataclass` e `list.index` | `Paragrafo` tem `__eq__` por valor: `lista.index(p)` acha o primeiro parágrafo IGUAL (dois vazios inseridos), não o próprio. Para achar a posição de um bloco, comparar com `is`. |
| comparar e equação | O escritor não grava `w:ins`/`w:del` em volta de `m:oMath`: a equação excluída reabre como se não tivesse marca. A comparação deixa a equação fora das alterações (só a do revisado entra, sem marca) e avisa. |
| comparar e ignorar espaços | O espaço do ORIGINAL numa mudança com palavras nunca sai da mudança (senão rejeitar junta palavras: "x yz"). Só a mudança que é só de espaço some, e o espaço do revisado nas pontas de uma mudança vira texto igual. |
| remover tabela inteira ao resolver revisão | `edicao/revisoes._remover_tabela` (0.1.44) parte o bloco de novo, como `edicao/tabelas.excluir_tabela`; antes, aceitar a exclusão (ou rejeitar a inserção) de uma tabela inteira fundia o parágrafo de cima com o de baixo. Única mudança fora dos arquivos novos além de comandos/faixa/janela. |
| aceitar exclusão de parágrafo (0.1.13) | `edicao/revisoes._resolver_marca` junta o texto de baixo com o formato do parágrafo de CIMA (o primeiro bloco), ao contrário do Word, que fica com o do parágrafo de baixo. Visível ao aceitar a exclusão de um título no resultado da comparação: o parágrafo seguinte herda o estilo. Não foi mexido nesta branch. |
