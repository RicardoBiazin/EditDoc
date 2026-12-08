# Notas da branch `lista` (editar a definição de uma lista)

Texto pronto para quem integrar a branch. Nada disto foi aplicado em CHANGELOG, README nem
CLAUDE.md, e a versão não foi mexida (o texto abaixo assume que a entrada será a 0.1.41).

## (a) Parágrafo para o CHANGELOG

### 0.1.41: editar a definição de uma lista

Até a 0.1.40 o EditDoc não editava a definição de uma lista que veio do arquivo (fonte, recuo ou
texto do número de um nível): a galeria só criava definições novas. Agora, com o cursor num item de
lista (numerada ou de marcadores), "Definir novo formato de número..." e "Ajustar recuos da
lista..." (botões Numeração e Marcadores da Página Inicial e menu de contexto do item) abrem um
diálogo que edita, para cada nível de 1 a 9, o formato do número (1, a, A, i, I, 01, marcador,
nenhum), o texto do número (`%1.%2)`), o "iniciar em", o alinhamento, a posição do número, o recuo
do texto, o que vem depois do número (tabulação, espaço ou nada) e a fonte, o negrito e a cor do
número. A mudança vale para a lista inteira, como no Word: o nível muda dentro da definição
(`w:abstractNum`), e todo parágrafo que a usa passa a ter o número, o recuo e a fonte novos; o
parágrafo com recuo próprio mantém o dele. Um Ctrl+Z desfaz a edição inteira. Na gravação só o
`w:lvl` que mudou é remendado, campo a campo: o resto do `numbering.xml` (w:tplc, rsid, língua no
`rPr`, outras listas, todas as instâncias) volta igual em c14n, e o `w:ind` perde os
`leftChars`/`hangingChars` que mandariam mais que os twips. Valores fora do que o arquivo aceita
(caractere de controle, texto acima de 256 caracteres, cor inválida, recuo absurdo) são corrigidos
antes de gravar. Testes novos: `tests/teste_listas_edicao.py` (115 verificações).

## (b) Texto para o README

Em "Numeração de listas", trocar a frase "o EditDoc não edita a definição de uma lista do arquivo
(fonte, recuo ou texto do número de um nível); a galeria cria definições novas" por:

> A galeria (Página Inicial > Numeração ou Marcadores) cria definições novas, e "Definir novo
> formato de número..." e "Ajustar recuos da lista..." editam a definição da lista do item do
> cursor, nível a nível (formato, texto, iniciar em, alinhamento, posição do número, recuo do texto,
> o que vem depois do número, fonte, negrito e cor). A edição vale para a lista inteira, inclusive
> para as listas do arquivo que usam a mesma definição, e se desfaz com Ctrl+Z.

Em "Limites conhecidos":

> - Editar a definição muda a definição inteira (`w:abstractNum`), como o Word: duas listas que
>   usam a mesma definição (as do arquivo que a compartilham, e as criadas pela galeria com o mesmo
>   formato) mudam juntas. Uma lista cujo nível vem de um `w:lvlOverride` muda só ela.
> - A edição recompõe o recuo dos parágrafos do documento em edição (corpo e células). Itens da
>   mesma lista em cabeçalho ou rodapé mudam de número, fonte e texto na hora, mas mantêm o recuo
>   antigo (gravado como recuo próprio). Editar a definição de dentro do cabeçalho ou rodapé não foi
>   testado (o catálogo fica no corpo, e o desfazer é o do documento da faixa).
> - O diálogo não edita tabulações do nível, "estilo ligado ao nível", reinício, "numeração legal"
>   (`w:isLgl`) nem o marcador de figura. O que o arquivo tinha disso fica como está.
> - Controle de alterações: a edição da definição não é rastreada como mudança de formatação.
> - Formatos que o EditDoc não calcula (japonês, hebraico...) aparecem como "Mantido do arquivo" e
>   só saem se o usuário escolher outro formato.

## (c) Linhas para a tabela de armadilhas do CLAUDE.md

| Onde | Armadilha |
|---|---|
| `Numeracao.editar_nivel` | A definição é da ABSTRATA, e o "iniciar em" que o usuário não mexeu não pode subir para ela: a instância que recomeça em 5 (`w:startOverride`) é a que vale no nível efetivo (`nivel_de`), e copiá-lo para a abstrata faria as outras instâncias começarem em 5. `editar_nivel` só grava o início novo se ele difere do efetivo, e o `startOverride` acompanha. |
| `numbering.xml` editado | A lista do arquivo editada entra em `Numeracao.editadas()` (diferença contra `originais`) e no JSON do quadro raiz em `abstratas_editadas`/`instancias_editadas`; sem isso o desfazer perde a edição. O escritor remenda só o `w:lvl` que mudou (`remendar_lvl`); campo que ele não sabe remendar (tabulações, `w:pStyle`, `w:isLgl`...) refaz o `w:lvl` inteiro. |
| `w:ind` do nível | `w:leftChars`/`w:hangingChars` mandam mais que `w:left`/`w:hanging`: ao trocar o recuo, apagar os `...Chars`. Senão o Word ignora o valor novo. |
| `w:lvl` e `ordem.validar` | O validador de ordem só confere `pPr` e `rPr`, não os filhos de `w:lvl`. Remendar tira e recoloca `w:lvlText`, `w:suff`...: reordenar com `_ordenar_seguro` (a lista de `ORDEM_LVL`, filho de outro namespace no fim). `tests/teste_listas_edicao.py::_desordem` confere. |
| recuo do item de lista | O bloco do Qt guarda o recuo EFETIVO (o do nível já somado). Ao editar o nível, os blocos precisam de `recompor_bloco` com o catálogo velho e o novo (`_Edicao.trocar` com a lista DIRETA do bloco, não a efetiva, ou o título numerado pelo estilo ganharia `numPr` próprio): o que difere do recuo velho é recuo próprio e fica. |
| diálogo de lista | Campo em cm arredonda (720 tw = 1,27 cm = 720,09 tw). O diálogo guarda o valor mostrado e só recalcula os twips se o campo mudou; senão abrir e aplicar sem mexer alteraria o arquivo. Idem o texto com caractere da fonte Symbol (mostrado em Unicode): só vale o campo se foi editado. |
| valores do diálogo | `Numeracao.editar_nivel` passa por `sanear_nivel`: `w:lvlText` acima de `LIMITES["lista_texto"]` (256) faz o leitor descartar o `numbering.xml` inteiro na próxima abertura, e caractere de controle em atributo faz o `lxml` levantar `ValueError` na gravação. |
