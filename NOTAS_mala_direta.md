# Notas da mala direta (para o coordenador juntar)

Branch `mala_direta`, a partir de `263ff33` (v0.1.41). Versão, CHANGELOG, README e CLAUDE.md não foram
tocados: abaixo está o texto pronto para cada um. `tests/rodar_todos.py` já tem a suíte nova
(`teste_mala_direta.py`, também na segunda passada sem trechos). `tests/teste_acessibilidade.py` ganhou
a letra `M` na conferência das dicas de aba (a aba Correspondências entrou).

## (a) CHANGELOG

### Mala direta (aba Correspondências)

Aba nova **Correspondências**, entre Referências e Revisão, como no Word. **Selecionar fonte de dados**
lê um CSV (separador `;`, `,`, tabulação ou `|` detectado, ou o da linha `sep=;` do Excel; UTF-8 com ou
sem BOM, UTF-16 com BOM e cp1252) ou a primeira planilha de um `.xlsx` (só valores, lido com `zipfile` e
`lxml`, sem dependência nova). A fonte é dado, nunca código: nada é avaliado (fórmula de planilha só
tem o último resultado lido; `.xlsm`, `.xls`, `.xlsb` e `.ods` são recusados), o valor entra no
documento como texto de run, sem os controles que o XML 1.0 não aceita, e nunca vira campo. Limites, todos com
mensagem em português: 64 MB de arquivo, 100 mil registros, 256 campos, 1 MB por célula, 5 milhões de
células, entidade/DOCTYPE e caminho fora do pacote no `.xlsx`, parte de zip grande demais ou muito
compactada. **Inserir campo de mesclagem** põe no cursor `MERGEFIELD Nome \* MERGEFORMAT` com o resultado
«Nome», como o Word grava (nome com espaço entre aspas); um `MERGEFIELD` de arquivo do Word, com `\b`, `\f`,
`\* Upper` etc., `NEXT` e `IF` voltam como vieram. **Visualizar resultados** (liga e desliga) abre uma
janela à parte com o texto do documento com os valores do registro, e primeiro, anterior, próximo, último e
ir ao registro; ela não troca o texto do documento (nem o desfazer, nem o "alterado": o salvar grava os
campos). **Concluir e mesclar > Editar documentos individuais** gera um documento NOVO numa janela
nova, sem salvar (fechar pergunta), com uma cópia do corpo por registro separadas por quebra de página
(com várias seções, a última seção fecha cada cópia): cada campo vira o valor, com a formatação do
campo, mais `\b`, `\f` e a caixa (`Upper`, `Lower`, `FirstCap`, `Caps`) que a instrução pedir; escolhe-se
todos, o atual ou um intervalo (até 2000 registros por mesclagem, até 50 000 parágrafos no resultado).
**Mesclar e exportar PDF** faz o mesmo e abre o Exportar PDF do resultado. O resultado não leva o
`w:mailMerge` do settings.xml nem o caminho da fonte de dados. Limites: `NEXT`, `IF`, `SKIPIF`, `SET`,
`ASK` e `FILLIN` ficam como estão (não são avaliados; a tela avisa); campo de mesclagem em cabeçalho,
rodapé ou caixa de texto não é trocado; comentários e notas do modelo não vão para as cópias; número de
planilha sai como guardado (sem moeda nem porcentagem) e data pelo formato da célula (`dd/mm/aaaa`).
Prova: `tests/teste_mala_direta.py`.

## (b) README

Recursos (seção de recursos, junto de Referências):

- Mala direta (aba Correspondências): fonte de dados em CSV ou `.xlsx` (primeira planilha, só valores),
  Inserir campo de mesclagem (`MERGEFIELD`), Visualizar resultados (janela à parte, registro a registro, o
  documento não muda) e Concluir e mesclar > Editar documentos individuais (documento novo, uma cópia
  por registro, quebra de página entre elas) ou Mesclar e exportar PDF.

Limites (seção de limites):

- Mala direta: a fonte é dado e nunca é executada (fórmulas, macros e conexões não são lidas; `.xls`,
  `.xlsm`, `.xlsb` e `.ods` são recusados: salve como `.xlsx` ou CSV). Limites: 64 MB, 100 mil registros,
  256 campos, 1 MB por célula; 2000 registros por mesclagem (use um intervalo para mesclar em partes) e 50
  mil parágrafos no resultado. Só o texto do corpo recebe `MERGEFIELD` (cabeçalho, rodapé, notas e caixas
  de texto não são trocados na mesclagem). `NEXT`, `IF`, `SKIPIF`, `SET`, `ASK` e `FILLIN` são preservados e
  não avaliados. Os comentários e as notas do modelo não vão para os documentos mesclados. Número de
  planilha sai como guardado, sem formato de moeda ou porcentagem. "Visualizar resultados" é uma janela de
  texto (sem formatação), não o texto do próprio documento.

"Fora desta versão": remover "mala direta," da lista (a linha passa a ser: "revisão com controle de
alterações, editar equações e formas ..." mantendo o resto igual).

## (c) CLAUDE.md

Linha para a lista **Estrutura**:

- Mala direta: `modelo/mala_direta.py` (limites, `Fonte`, `ErroDeDados`, `MERGEFIELD`, valor do campo; sem
  Qt), `modelo/mesclagem.py` (`mesclar`: uma cópia do corpo por registro, `previa`; sem Qt),
  `armazenamento/fonte_dados.py` (CSV e `.xlsx` com `zipfile` + `lxml`, limites e arquivo hostil),
  `formato_docx/mala_direta.py` (`sem_fonte_de_dados`: tira o `w:mailMerge` do settings do resultado),
  `edicao/mala_direta.py` (`inserir_campo`, `campos`), `interface/mala_direta_janela.py` (`MalaDireta`: o
  estado da janela e os comandos da aba), `interface/dialogo_mala_direta.py` (diálogos e a
  `JanelaDaPrevia`), `Faixa._montar_correspondencias`, `GerenteDeJanelas.novo_com_modelo`; testes em
  `tests/teste_mala_direta.py`.

Linhas para a tabela **Armadilhas já conhecidas**:

| Onde | Armadilha |
|---|---|
| fonte de dados | Valor da fonte é dado: entra só como `Run.texto` (passa por `sanear_valor`), nunca por parser de campo, `eval` nem fórmula. Um valor como `{ MERGEFIELD X }` ou `=cmd|...` fica texto. O teste carrega valores assim e confere que o arquivo gravado não tem `instrText` nem `fldChar`. |
| `csv.field_size_limit` | É global do processo: `ler_csv_bytes` fixa o limite de 1 MB por célula e devolve o anterior num `finally`. Sem isso o limite padrão (128 KB) derruba o CSV legítimo, e deixar o novo vaza para o resto do programa. |
| `.xlsx` | Ler só o `<v>` (resultado guardado): nunca a fórmula. Data é número serial: só vira data pelo `numFmtId` do estilo da célula (14 a 22, 27 a 36, 45 a 47, 50 a 58 ou formato próprio com `y`, `d`, `h`, `m`, `s` e sem `0`/`#`); sem o `styles.xml` fica o número. `date1904` muda a base. Conferir o tamanho de cada parte lendo (`read(limite + 1)`), não só `file_size`, e recusar `<!ENTITY`/`<!DOCTYPE`. |
| `settings.xml` do modelo | O Word guarda a ligação com a fonte em `w:mailMerge` (com uma relação externa para o arquivo). O documento mesclado sai sem isso (`sem_fonte_de_dados`), senão o Word pergunta por uma fonte que não existe mais e o caminho do arquivo de dados vai junto. |
| mesclar | Cada cópia é `deepcopy` do corpo normalizado; marcador repetido ganha `_N` (nome é único no documento); comentário e nota não vão (id repetido); `NEXT`/`IF` ficam como campo, sem avaliar. Corpo que começa por tabela leva um parágrafo vazio com a quebra de página (`quebra_antes` só existe em parágrafo). |
| Visualizar resultados | Não troca o texto do campo no `QTextDocument`: o resultado é texto editável entre as marcas, e trocá-lo por registro poria o desfazer, o "alterado" e o arquivo salvo em risco. A janela mostra `mesclagem.previa` do modelo atual; o documento fica igual (o teste confere texto, passos de desfazer e `isModified`). |
| aba nova | Aba nova muda `faixa.ABAS`, a letra em `dicas_teclas.LETRAS_DAS_ABAS` (M) e a lista de dicas em `tests/teste_acessibilidade.py`. |
