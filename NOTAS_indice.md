# Notas do branch `indice` (índice remissivo)

Texto pronto para quem for fechar a versão. Nada aqui foi aplicado ao CHANGELOG, ao README nem ao
CLAUDE.md, e a versão não foi mudada. Apague este arquivo ao incorporar.

## (a) Parágrafo para o CHANGELOG

Índice remissivo, como no Word: **Referências > Índice > Marcar entrada** (Alt+Shift+X) insere um
campo `XE` oculto (`w:vanish`) depois da seleção, com a entrada, a subentrada opcional
(`Principal:Sub`, dois-pontos para o terceiro nível), a página em negrito e/ou itálico (`\b`, `\i`) e
a referência cruzada (`\t "Consulte X"`). **Inserir índice** põe no cursor o campo
`INDEX \h "A" \z "1046"` com o resultado pronto: a letra de cada grupo ("Título do Índice
Remissivo"), as entradas em ordem alfabética sem acento e sem caixa (estilos "Remissivo 1" a
"Remissivo 9", recuo suspenso), subentradas, "Consulte X" no lugar da página e os números de página do
layout do EditDoc (formato e recomeço da seção, como o PAGE). **Atualizar índice** refaz o resultado e
**F9** (Atualizar campos) refaz o índice cujo texto mudou. Os números são texto, como o Word grava: o
índice é escrito com as páginas de antes e corrigido depois do layout refeito (o índice empurra o
texto), em até 3 rodadas, num passo só de desfazer. O `XE` e o `INDEX` de um arquivo do Word voltam
como vieram (c14n) até o usuário atualizar; o `INDEX` com opção que o EditDoc não refaz (`\b \d \e \f
\g \k \l \p \r \s \y`, ou `\h` com outro formato) fica como veio, a barra de status diz por quê, e
nem o F9 mexe nele. `\c` (colunas) e `\z` são lidos e preservados (as colunas são da seção em volta
do campo, não do campo). `XE` com `\r` (marcador) vira o trecho de páginas ("3–5"); `XE` com `\f`
(tipo) só entra no `INDEX \f`, que o EditDoc não refaz, então fica fora do índice padrão. O texto
digitado logo depois de uma marca de `XE` (ou de qualquer campo oculto) não herda mais o `w:vanish`
(antes sairia oculto no arquivo). Estilos novos no catálogo: `index 1` a `index 9` e `index heading`.
Prova: `tests/teste_indice.py`, 178 verificações (modelo, marcar, inserir, atualizar, F9, salvar e
reabrir, XE/INDEX do Word c14n, opção desconhecida, índice grande que empurra o texto, faixa e
diálogos), nas duas passadas (com e sem trechos). Não foi aberto no Word.

## (b) README

Em "Limites conhecidos", **remover** `índice remissivo,` da lista "Fora desta versão:" e **acrescentar**:

- Índice remissivo (versão a definir): só o texto do corpo entra (um `XE` em cabeçalho, rodapé,
  nota ou caixa de texto não é contado), e não há "Marcar tudo" (a marca é uma por vez). O `XE` fica
  como dois colchetes finos na tela e na conta da largura da linha (como qualquer campo; não saem na
  impressão nem no PDF), e se apaga selecionando o trecho. O formato do índice é o "Do modelo" do
  Word (entrada, vírgula e páginas; sem tabulação à direita, sem colunas geradas pelo EditDoc: o `\c`
  do arquivo e a seção em volta ficam como vieram). Subentrada "em linha" (`\r`), intervalo de páginas
  automático (`\p`, `\g`), tipo de entrada (`\f`), separadores (`\e`, `\k`, `\l`) e cabeçalho que não
  seja a letra (`\h` com outro texto) não são refeitos: o índice com essas opções continua como veio.
  A ordem é alfabética sem acento e sem caixa; não segue a ordenação do idioma do documento (`\z`) nem
  a leitura em japonês (`\y`). Entradas que só diferem na caixa viram uma (grafia da primeira).

E, na seção de recursos (perto do **Sumário**), um item curto: "**Índice remissivo**: Referências >
Índice > Marcar entrada (Alt+Shift+X), Inserir índice e Atualizar índice; F9 também o refaz."

## (c) Linhas para a tabela de armadilhas do CLAUDE.md

Estrutura (lista "Estrutura"): `modelo/indice.py` (XE e INDEX, leitura e escrita da instrução, ordem,
linhas, sem Qt), `edicao/indice.py` (marcar, inserir, atualizar, páginas, estabilizar),
`interface/dialogo_indice.py`; o F9 chama `edicao/indice.atualizar` por `edicao/referencias`;
testes em `tests/teste_indice.py`.

| Onde | Armadilha |
|---|---|
| XE oculto e o texto digitado depois (0.1.41) | A marca do XE leva `<w:vanish/>` nos extras (`PROP_RPR_EXTRA`) e o texto digitado logo depois herda o formato da marca: sairia oculto no arquivo. `pq_props.sem_oculto(cf)` tira o `w:vanish` do formato digitado, só depois de marca (`painel_documento`: digitar e Enter). Texto oculto de propósito do usuário não é tocado. |
| números do INDEX são texto (0.1.41) | O resultado do INDEX não tem PAGEREF: o texto muda com o layout, e o próprio índice empurra o que vem depois. `edicao/indice._estabilizar` refaz o resultado até as linhas não mudarem (3 rodadas), cada correção num passo anotado (`ed_sumario.anotar`); sem isso um Ctrl+Z deixaria o índice com a página errada. |
| F9 e o índice (0.1.41) | `atualizar_campos` só refaz o INDEX cujo texto difere do novo (`so_se_mudou`): refazer sempre criaria um passo de desfazer e sujaria o documento a cada F9. A diferença só de formatação (negrito de um `\b` novo) não conta. |
| XE sem separate (0.1.41) | O campo XE nasce `sem_resultado=True` e o escritor só omite o `separate` quando o fim vem logo depois do início; texto digitado entre as marcas faz o escritor gravar o `separate`. |
| opção do INDEX que não se refaz (0.1.41) | `modelo/indice.reconstruivel` devolve o motivo e `atualizar` e F9 deixam o campo como veio (não só o `Atualizar índice`: o F9 também pula). Lista: `\b \d \e \f \g \k \l \p \r \s \y` e `\h` diferente de "A" ou vazio. |
| escapes do XE (0.1.41) | Dois-pontos separa nível e aspas fecham o texto: `instrucao_xe` põe barra em `\\`, `\"` e (na entrada principal) em `\:`; `ler_xe` desfaz. O dois-pontos da subentrada separa o terceiro nível, de propósito. |
| fixture com `w:t` (0.1.41) | O escritor não grava `xml:space="preserve"` num `w:t` sem espaço nas pontas: fixture do Word com `preserve` à toa quebra a comparação c14n (`teste_indice._corpo_do_word` não usa). |
| patch de teste por heredoc (0.1.41) | `python - <<EOF` com barra invertida em string normal vira escape (`\b`, `\i`) e o teste "passa" lendo outra coisa; para texto com barra, arquivo `.py` pela ferramenta Write ou Edit. |
