# Notas do branch campos2

Para quem integra: estes textos entram no CHANGELOG.md, no README.md e no CLAUDE.md na hora da
versão. Este branch não mexe nesses arquivos nem na versão.

## (a) Parágrafo para o CHANGELOG

**Campos de sumário, índice e cálculo (campos2).** *Marcar entrada de sumário* (Referências >
Sumário, Alt+Shift+O) insere o campo `TC` oculto com texto, nível (`\l`), tipo (`\f`) e "sem número
de página" (`\n`); *Atualizar sumário* passa a refazer o `TOC` com `\f` (tipo), `\l` (níveis das
entradas `TC`), `\a` (só o texto depois do rótulo e do número da legenda) e `\t "Estilo,nível,..."`
(já refeito desde a 0.1.37, agora junto com as entradas `TC`); a ordem das linhas segue o documento.
Índice remissivo: o diálogo *Marcar entrada* ganhou o tipo (`\f`) e o grupo **Marcar tudo** (marca
todas as ocorrências do texto no corpo, com opções de ignorar maiúsculas, acentos e só palavras
inteiras, num passo de desfazer, até 1 000 entradas); *Inserir índice* ganhou o tipo e
"Subentradas na mesma linha"; o `INDEX` agora é refeito com `\r`, `\p` (intervalo de letras), `\f`,
`\e`, `\k`, `\l`, `\g` e `\b`. **F9 (Atualizar campos)** passou a recalcular `DATE` e `TIME` (com
`\@` em português: `dd/MM/yyyy`, `d 'de' MMMM 'de' yyyy`, `HH:mm`, AM/PM), `NUMWORDS` e `NUMCHARS`
(a contagem do EditDoc, a mesma de Ferramentas > Estatísticas), `IF` e `COMPARE` simples (literais e
campos de dentro já resolvidos) e a converter `PAGE`, `NUMPAGES` e `SECTIONPAGES` comuns de
cabeçalho e rodapé em campos de página; só o que é determinístico, o resto fica como veio. Cada
operação é um passo de desfazer (os cabeçalhos e rodapés ficam no desfazer deles), o arquivo salvo
sai igual ao de abrir e salvar de novo e as suítes 0.1.33/0.1.37/0.1.41 seguem passando (o teste
que listava `\f`, `\l` e `\a` como "não refeitos" agora os trata como refeitos).

## (b) Texto para o README

Recursos (trocar/complementar as frases do Sumário e do Índice remissivo):

- **Entrada de sumário** (campos2): **Referências > Sumário > Marcar entrada de sumário**
  (Alt+Shift+O) pergunta o texto, o nível (1 a 9), o tipo (uma letra, `\f`) e "Sem número de
  página" e insere um campo `TC` oculto. **Atualizar sumário** lista as entradas `TC` junto com os
  títulos, na ordem do documento: `\f` escolhe o tipo (sem `\f`, o tipo C), `\l "a-b"` os níveis das
  entradas, `\o`, `\t "Estilo,nível,..."`, `\n`, `\a` (índice de legendas só com o texto depois do
  rótulo e do número) e `\b` como antes. Entrada sem número de página (`\n` no `TC`) sai sem
  tabulação nem número.
- **Marcar tudo** (campos2): no diálogo *Marcar entrada* do índice remissivo, o botão marca a
  entrada em todas as ocorrências do texto no corpo (ignorar maiúsculas, ignorar acentos, só
  palavras inteiras), num passo de desfazer, sem repetir um `XE` igual já colocado logo depois e até
  1 000 entradas. O `INDEX` é refeito com `\r` (subentradas na mesma linha, "Entrada: págs; sub,
  págs"), `\p` (só um intervalo de letras), `\f` (tipo; o `XE` também grava `\f`), `\e`, `\k`, `\l`,
  `\g` e `\b`.
- **F9 calcula campos** (campos2): `DATE` e `TIME` (`\@` em português: `dd/MM/yyyy`,
  `d 'de' MMMM 'de' yyyy`, `dddd`, `HH:mm`, `h:mm AM/PM`, com `\* Upper|Lower|FirstCap|Caps`),
  `NUMWORDS` e `NUMCHARS` (caracteres sem espaços, a contagem do EditDoc), `IF` e `COMPARE`
  simples (`=`, `<>`, `<`, `>`, `<=`, `>=`; números comparam como números; `=` aceita `?` e `*`;
  `REF`, `SEQ`, `PAGEREF` e outros campos de dentro só se já tiverem resultado), `PAGE`, `NUMPAGES`
  e `SECTIONPAGES` comuns de cabeçalho e rodapé viram campos de página. O corpo mantém `PAGE` e
  `NUMPAGES` como campo vivo (o layout pinta).

Limites (trocar os limites antigos do Sumário e do Índice remissivo por estes):

- `TOC` com `\s` (número de seqüência), `\d` (separador de seqüência) e `\p` (separador antes do
  número) não é refeito: o sumário fica como veio, com aviso.
- `INDEX` com `\d`, `\s` e `\y` não é refeito. O `XE` só vale no corpo (não em cabeçalho, rodapé,
  nota ou caixa). A ordem é alfabética sem acento e sem caixa, não a do idioma (`\z`).
- Subentradas em linha (`\r`) seguem o formato aproximado do Word ("Entrada: págs; sub, págs");
  `\p` aceita um intervalo de letras e `\g` troca só o separador de intervalo de páginas.
- Marcar tudo não atravessa parágrafos nem objetos, ignora o resultado de campos e para em 1 000
  entradas (o aviso diz quantas).
- F9: `DATE`/`TIME` com `\l`, `\s`, `\u`, `\h`, `\#` ou letra de formato desconhecida ficam como
  vieram; `NUMWORDS`/`NUMCHARS` com `\#` ficam como vieram. `NUMCHARS` conta caracteres sem espaços
  do corpo; o valor é o do texto de antes de trocar os campos (um F9 seguinte acompanha). `IF` só
  com duas comparações simples e um texto para cada ramo; campo de dentro com `MERGEFIELD`
  («Campo» não mesclado), erro (`Erro!`) ou aspas no resultado deixa o `IF` como veio. Cabeçalho e
  rodapé: as trocas de `DATE`/`TIME` e a conversão de `PAGE` ficam no desfazer do próprio
  cabeçalho, não no do corpo. Campo desconhecido, travado (`fldLock`) ou com objeto no resultado
  fica como veio.

## (c) Linhas para o CLAUDE.md

Tabela de armadilhas:

| Armadilha | O que fazer |
|---|---|
| `TC` e `XE` são ocultos com `w:vanish`, sem `separate`; o marcador `_Toc` do `TC` envolve o próprio campo | Cursor com `setKeepPositionOnInsert(True)` ao criar o marcador; use `ed_sumario.formato_de_marca_oculta` para o formato da marca |
| `TOC \f` sem `\f` no `TC` lista o tipo C; `\a` tira o rótulo, o número e a pontuação inicial | Um `TC` sem `\f` tem tipo `C`; `instrucao_tc` não grava o tipo C nem o nível 1 |
| Opções novas do `TOC` e do `INDEX` entram em `Opcoes`; o que não se entende bloqueia a reconstrução (`reconstruivel`/`_NAO_ENTENDIDAS`) | Só `\s \d \p` (TOC) e `\d \s \y` (INDEX) ficam bloqueados; teste novo em vez de afrouxar `teste_indice`/`teste_sumario` |
| Campo calculado no corpo: um campo `PAGE`/`NUMPAGES` com texto vira campo vivo (`Run.campo`) ao ler de volta; trocá-lo por texto faz a conferência acusar "campo diferente" | O F9 não troca `PAGE`/`NUMPAGES`/`SECTIONPAGES` no corpo; no cabeçalho `converter_paginas` já cria o campo vivo |
| `sem_resultado` só sobrevive à gravação quando o campo fecha logo (sem run de resultado) | Em teste de campo sem resultado, não ponha run de texto no meio |
| F9 com relógio: `DATE`/`TIME` dependem de `edicao/campos_calculados.agora` | Teste troca `ed_calc.agora` por um relógio fixo e restaura no `finally` |
| `NUMWORDS`/`NUMCHARS` dependem do texto de antes das trocas | Dois F9 seguidos podem mudar a contagem uma segunda vez; teste espera isso |
| Faixas (cabeçalho e rodapé) são `QTextDocument` à parte com desfazer próprio | `atualizar_faixas` usa um bloco de edição por documento de faixa |

Lista Estrutura:

- Campos completos (campos2): `modelo/campos_calculados.py` (DATE, TIME, NUMWORDS, NUMCHARS,
  PAGE, IF e COMPARE, sem Qt), `edicao/campos_calculados.py` (contexto, trocas, cabeçalho e rodapé),
  `interface/dialogo_campos.py` (Marcar entrada de sumário), `Marcar tudo` em
  `edicao/indice.py` e `interface/dialogo_indice.py`, `edicao/estatisticas.contar_corpo`; testes em
  `tests/teste_campos_completos.py`.
