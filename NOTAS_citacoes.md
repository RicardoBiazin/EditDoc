# Notas da frente "citacoes" (para o coordenador juntar em CHANGELOG, README e CLAUDE.md)

Este arquivo não faz parte do produto: apague depois de passar o texto para os arquivos de destino.
Versão, data e contagens de verificações ficam por conta de quem faz a junção.

## a) Parágrafo para o CHANGELOG

- **Referências > Citações e Bibliografia.** Gerenciar fontes (livro, artigo de periódico, capítulo de
  livro, site, relatório e tese: etiqueta, vários autores ou instituição, título, ano, edição, editora,
  cidade, periódico, volume, número, páginas, endereço e data de acesso), Inserir citação (campo
  `CITATION Etiqueta \l 1046`, com páginas, prefixo, sufixo e "suprimir autor/ano"), Editar citação, menu
  Estilo de citação (ABNT, APA e Numérico) e Inserir bibliografia ou "Referências" com título (campo
  `BIBLIOGRAPHY \l 1046`, parágrafos no estilo "Bibliography"). As fontes são gravadas como o Word grava:
  `customXml/itemN.xml` com `b:Sources` (e o `SelectedStyle` do estilo), `itemPropsN.xml` com o GUID da
  bibliografia, relação no `document.xml.rels` e tipo de conteúdo. O F9 (e Atualizar Campos) refaz o texto
  das citações e da bibliografia pelo mesmo caminho dos outros campos; um Ctrl+Z desfaz cada inserção,
  edição, mudança de estilo e atualização. ABNT: `(SILVA, 2020, p. 10)` e referências da NBR 6023 em ordem
  alfabética, com o título em negrito; APA: `(Silva, 2020)` e referências com o título em itálico;
  Numérico: `[1]` pela ordem da primeira citação. Documento do Word com fontes de outro programa ou de outro
  estilo abre e salva sem perda: a fonte que não mudou volta byte a byte, a que mudou mantém o que o EditDoc
  não modela, e o `customXml` de terceiros fica intacto. Arquivo hostil (GUID inválido, mais de 5000 fontes,
  fonte sem etiqueta, XML quebrado) vira aviso, nunca exceção.
- Estilo de parágrafo "Bibliography" criado ao usar a bibliografia; `CITATION` entra na lista dos campos que
  o F9 refaz.
- Provas: `tests/teste_citacoes.py` e `tests/teste_bibliografia.py` (contagens no relatório final).

## b) Texto para o README

### Citações e bibliografia

Aba Referências > grupo Citações e Bibliografia.

- **Gerenciar Fontes** cadastra, edita e exclui as fontes do documento. Tipos: livro, artigo de periódico,
  capítulo de livro, site, relatório e tese. A etiqueta (tag) é gerada do sobrenome e do ano (`Silva2020`,
  `Silva2020a`...) e não muda depois de criada.
- **Inserir Citação** põe o campo `CITATION` no cursor. Dá para escolher mais de uma fonte, páginas,
  prefixo, sufixo e suprimir autor ou ano. **Editar Citação** muda isso na citação em que o cursor está.
- **Estilo** troca o estilo do documento todo (ABNT, APA ou Numérico) e refaz as citações e a bibliografia.
- **Bibliografia** insere a lista das fontes citadas (só as citadas), com ou sem o título "Referências".
  **Atualizar bibliografia** ou F9 refazem a lista.
- O Word abre as citações e a bibliografia como campos nativos e as atualiza com as mesmas fontes.

Limites:

- Só ABNT, APA e Numérico são formatados. Documento com outro estilo do Word (Chicago, MLA, ISO 690...) abre,
  mostra o estilo no menu como não marcado e deixa citações e bibliografia como vieram; o gerenciador de
  fontes continua funcionando.
- O ABNT que o EditDoc grava no arquivo (`\ABNT.XSL`) só é entendido pelo Word se o usuário tiver esse
  arquivo de estilo instalado; sem ele o Word usa o estilo padrão ao atualizar a bibliografia dele.
- Citação e bibliografia só no corpo do texto (não em cabeçalho, rodapé, nota ou caixa de texto).
- Campo `CITATION` ou `BIBLIOGRAPHY` com opção que o EditDoc não entende (`\z`, `\p` na bibliografia etc.)
  fica como veio; a barra de status diz por quê.
- Fonte de tipo que o EditDoc não conhece (filme, patente, entrevista...) aparece no gerenciador como
  "outro", é citada e listada com os campos comuns, e volta ao arquivo como estava.
- Arquivo com mais de 5000 fontes ou com a parte das fontes ilegível: o gerenciador fica indisponível e as
  fontes voltam ao arquivo como estão.
- Máximo de 2000 caracteres por campo de texto e 100 autores por fonte.
- Referências em ABNT usam as regras gerais da NBR 6023 (autor em maiúsculas, `et al.` a partir de quatro
  autores, `[S. l.: s. n.]`, `[s. d.]`); casos especiais (autor corporativo hierárquico, legislação,
  documento em meio eletrônico específico) não são cobertos.

## c) Linhas para o CLAUDE.md

### Estrutura

- Citações e bibliografia: `modelo/citacoes.py` (fontes, catálogo, instrução do `CITATION` e do
  `BIBLIOGRAPHY`, texto das citações e das referências em ABNT, APA e numérico; sem Qt),
  `formato_docx/citacoes.py` (leitura e escrita do `b:Sources` em `customXml/itemN.xml`, GUID no itemProps,
  avisos), `edicao/citacoes.py` (inserir, editar, estilo, bibliografia, o resolvedor que o F9 chama),
  `interface/citacoes_janela.py` (`ControleDeCitacoes`: guarda o catálogo no editor, lê ao abrir e devolve ao
  pacote ao gravar), `interface/dialogo_fontes.py`; o F9 passa pelo `edicao/campos_calculados.contexto`
  (`Contexto.citacao`) e a bibliografia por `edicao/referencias.atualizar_campos`; testes em
  `tests/teste_citacoes.py` e `tests/teste_bibliografia.py`.

### Armadilhas

| Armadilha | O que fazer |
|---|---|
| fontes são parte opaca do pacote | O `Catalogo` só regrava a parte `b:Sources` se `modificado` for verdadeiro; fora disso `formato_docx/citacoes.aplicar` devolve o mesmo objeto de pacote. Cada fonte lida guarda o XML original (`bruto`, c14n): a que não mudou volta igual e a editada mantém os filhos que o EditDoc não modela (`b:Month`, `b:Comments`...). Fonte sem etiqueta, repetida ou outro filho da raiz ficam em `restos`. Nunca criar uma segunda parte de fontes se já existe uma. |
| GUIDs | O `ds:itemID` do itemProps e o `b:Guid` de cada fonte precisam ser GUID válido (`{8-4-4-4-12}`). Inválido vira aviso (`FONTES_GUID`, `FONTES_GUID_FONTE`) e o EditDoc grava um novo só se as fontes mudarem; `aplicar` põe GUID estável nas fontes novas, senão cada gravação mudaria os bytes. |
| arquivo hostil | `ler` nunca levanta exceção (`FONTES_ILEGIVEIS`); mais de 5000 fontes ou parte acima de 32 MB vira `bloqueio` e nada é regravado. XML de terceiros só pelo `opacos.parser_seguro()`. Parte `customXml` com XML quebrado, vazia ou com DTD é descartada pelo leitor do pacote, com o aviso
`PARTE_PERDIDA`, antes de chegar ao catálogo (o `ler` das fontes ainda se defende por conta própria). |
| estilo que o EditDoc não formata | `Catalogo.estilo` é `None` (Chicago etc.): `texto_da_citacao` devolve `None` e o F9 deixa o campo como veio. Não presumir ABNT. |
| `availableUndoSteps` não conta passos | Nos testes, "um passo de desfazer" se prova com um Ctrl+Z que restaura o texto inteiro; o contador cresce com o tamanho da edição. Igualdade do contador só serve para provar "nada mudou" (F9 sem mudança). |
| F9 sem passo extra | `edicao/citacoes._trocas_das_citacoes` só devolve troca quando o texto muda; o F9 com tudo certo não pode criar passo de desfazer (testado). |
| campo no fim do documento | `citacao_do_cursor` considera o cursor logo depois do fim do campo como dentro dele: o teste que quer "cursor fora de citação" não pode usar o fim do documento se a última coisa for uma citação (abriria o diálogo de verdade e travaria a suite). |
| comandos novos não são de leitura | Nenhum id de citação ou bibliografia entra em `modelo/protecao.LEITURA`; o teste confere que todos são recusados em documento só para leitura. |
| tabela de autores | O botão do canto de um `QTableWidget` não tem nome acessível: `dialogo_fontes._tabela` o nomeia (`teste_acessibilidade.Capturador` acusa). |
| `\l 1046` | O Word grava o idioma na instrução; o EditDoc escreve sempre `\l 1046` e lê qualquer número de até 5 dígitos. |

## Arquivos compartilhados alterados (para conferir na junção)

- `editdoc/modelo/estilos.py`: estilo latente "Bibliography" (depois de "index heading").
- `editdoc/modelo/campos_calculados.py`: `CITATION` em `TIPOS`, `Contexto.citacao`, ramo em `resultado`.
- `editdoc/edicao/campos_calculados.py`: `contexto()` passa `ed_citacoes.resolvedor(editor)`.
- `editdoc/edicao/referencias.py`: `atualizar_campos` também atualiza a bibliografia.
- `editdoc/interface/comandos.py`: nove comandos novos (nenhum em `LEITURA`).
- `editdoc/interface/faixa.py`: grupo "Citações e Bibliografia" na aba Referências (recolhe antes de Notas e
  Sumário).
- `editdoc/interface/janela_principal.py`: `ControleDeCitacoes`, ganchos, leitura no `carregar`, gravação em
  `_modelo_atual`, `sintonizar`.
- `tests/rodar_todos.py`: as duas suites novas (e na segunda passada sem trechos).
- `dicas_teclas.py` não foi tocado (os códigos de dica são atribuídos sozinhos).
