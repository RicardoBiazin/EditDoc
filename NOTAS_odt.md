# Notas da frente `odt` (exportar e abrir OpenDocument)

Texto pronto para quem reunir os branches. Nada aqui foi aplicado ao `CHANGELOG.md`, ao `README.md`
nem ao `CLAUDE.md`, e a versão não foi mudada (sugestão: 0.1.42, nos três lugares).

Este arquivo some depois da reunião; apague-o junto.

## (a) Parágrafo para o CHANGELOG

### OpenDocument (.odt): exportar e abrir

**Arquivo > Exportar > OpenDocument (.odt)** grava o documento da tela num `.odt` (ODF 1.3) e o
**Abrir** passa a aceitar `.odt` (e a associação "Abrir com" aceita a extensão: `associar.ps1 .docx
.odt`). Sem dependência nova: só `zipfile` e `lxml`, escrevendo o formato pela especificação da OASIS.
A exportação leva parágrafos e títulos, estilos de parágrafo e de caractere (com o estilo pai),
negrito, itálico, sublinhado, tachado, sobrescrito, subscrito, cor, fonte e tamanho, alinhamento,
recuos, espaçamento, entrelinha, quebra de página, listas numeradas e com marcador de vários níveis
(com "continuar" e "recomeçar"), tabelas (mesclas, bordas, fundo, alinhamento vertical, linha de
cabeçalho, altura de linha, tabela dentro de tabela), imagens na linha do texto, hiperlinks e
marcadores, notas de rodapé e de fim, cabeçalho e rodapé (padrão, primeira página e páginas pares),
número de página (`PAGE`/`NUMPAGES`), papel, margens e título/autor. O `.odt` é gravado com a troca
atômica de sempre e relido antes de substituir qualquer arquivo; o que o formato não leva
(comentários, alterações controladas, caixas de texto e formas, gráficos, equações, imagens
flutuantes, campos fora `PAGE`/`NUMPAGES`, seções e colunas, formatação que o modelo não representa)
vem num aviso depois de gravar, nunca em silêncio.

Abrir um `.odt` converte para o modelo do EditDoc (o mesmo do `.docx`) e abre **sem caminho**: o
Salvar pergunta onde gravar o `.docx` (sugerindo o nome do `.odt` com a extensão trocada), e o `.odt`
original nunca é alterado. A faixa amarela e a lista de objetos preservados dizem o que não foi
convertido (caixas de texto, formas, imagens ancoradas ou vinculadas, comentários, alterações
controladas aceitas, campos que viram texto, índices que viram texto, formatação sem equivalente), e
o que perde ao salvar pede a confirmação de sempre. Um `.odt` de terceiros é dado, não código: macros
e scripts nunca são executados nem copiados (avisados); DOCTYPE e entidades XML são recusados;
imagem ou link para arquivo local, rede ou fora do pacote nunca é lido; valem os limites da 0.1.39
(bomba de compressão, nome de parte com `..`, tamanho, atributos, elementos, profundidade). Código
novo de erro de arquivo (`ODT_*`) sempre vira mensagem em português. Modelo (`.ott`), planilha,
`.fodt` e arquivo criptografado são recusados com mensagem própria. Suíte nova: `teste_odt.py`.

## (b) Texto para o README

Em **Recursos** (junto de "Exportar PDF e texto"):

- **OpenDocument (.odt)**: Arquivo > Exportar > OpenDocument grava o documento num `.odt` (ODF 1.3, o
  formato do LibreOffice) e Arquivo > Abrir aceita `.odt`. O `.odt` aberto
  é convertido e fica sem nome: Salvar grava um `.docx` novo (o `.odt` não é alterado). O que não é
  convertido aparece na faixa amarela e em "Objetos preservados".

Em **Limites** (o que o `.odt` não leva):

- Exportar: comentários, alterações controladas (saem como aceitas), caixas de texto, formas,
  gráficos, equações e imagens flutuantes, campos além do número de página (viram texto fixo),
  quebras de seção e colunas (viram quebra de página e uma coluna) e a formatação que o modelo guarda
  só como preservada (tabulações personalizadas, bordas de parágrafo...) não vão para o `.odt`; cada
  caso vira um aviso depois de gravar. Imagem sai sempre ancorada como caractere.
- Abrir: caixas de texto, formas e objetos incorporados (gráficos, fórmulas), imagens vinculadas a
  arquivo externo ou em formato que o EditDoc não lê, comentários, índices e campos não são
  convertidos como no original (comentários e formas somem, índices e campos viram texto fixo,
  imagem ancorada vira imagem na linha); alterações controladas são aceitas; formatação sem
  equivalente no modelo (listada no aviso) não vai para o `.docx`. Macros nunca. Modelos `.ott`,
  planilhas, `.fodt` (XML plano) e arquivos criptografados não abrem.
- A ida e volta `.docx` -> `.odt` -> `.docx` mantém texto e formatação, mas não é idêntica byte a byte:
  o `.odt` expõe bordas por célula e zera o espaçamento dentro de tabela (como o Word), e o
  marcador Symbol do Word vira o "•" do Unicode.

Atualizar a linha **Fora desta versão**: tirar "ODT" de `ODT e macros (nunca)` e deixar
`.doc`, RTF e macros (nunca)`; ODT passa a estar entre os recursos.

## (c) Linhas para o CLAUDE.md

Na lista **Estrutura** (depois de `formato_docx`):

- `editdoc/formato_odt/` (0.1.42): `.odt` sem Qt, só `zipfile` e `lxml`. `escritor.py`
  (`escrever(doc) -> (bytes, avisos)`), `leitor.py` (`ler(origem, limites=None) -> (Documento, avisos)`,
  reaproveita `formato_docx.leitor._parse`, `_validar_nome` e `_bytes_de`), `avisos.py` (códigos
  `ODT_*`, com texto em português), `erros.py` (`ErroOdt(ErroDocx)`: os tratadores de arquivo ruim
  já o pegam), `nomes.py` (espaços de nome do ODF). Janela: `exportar_odt` e `carregar_importado`;
  `gerente.abrir` escolhe o leitor pela extensão.

Na tabela de **armadilhas**:

| `formato_odt/escritor.py` | O `mimetype` é a PRIMEIRA entrada do zip, sem compressão e sem campo extra, com o texto exato `application/vnd.oasis.opendocument.text` (sem quebra de linha); com compressão ou fora do início o LibreOffice abre, mas leitores de tipo de arquivo não reconhecem. O manifesto tem de listar toda parte (menos `mimetype` e o próprio manifesto). Estilo automático é por parte: o do `content.xml` não vale no `styles.xml`, e cabeçalho/rodapé usam os do `styles.xml`. Data fixa (1980-01-01) no zip e `meta:creation-date` injetável: mesma entrada, mesmos bytes. |
| `formato_odt/escritor.py` | Dentro de tabela o padrão de parágrafo do documento não vale (o `docDefaults` do Word também não): a célula recebe espaçamento neutro explícito. O padrão do documento vai para `style:default-style`, nunca para o estilo de cada parágrafo. Espaços seguidos viram `text:s`, `\t` vira `text:tab` e `\n` vira `text:line-break`: texto cru com vários espaços no `text:p` é colapsado na leitura. Caractere de controle inválido em XML 1.0 é removido, com aviso. |
| `formato_odt/leitor.py` | Estilo automático (`P1`, `T1`) é a formatação DIRETA e o `style:parent-style-name` dele é o estilo nomeado, como o `.docx` (campo no modelo = só o direto). Célula coberta (`table:covered-table-cell`) é mescla; contar a cobertura horizontal depois de uma célula mesclada na vertical já quebrou a grade. Teste de verdade de elemento lxml (`a or b`) é falso para elemento sem filho: use `is None` (helper `_achar`). |
| `formato_odt/leitor.py` | Nunca abra o que o arquivo manda abrir: `xlink:href` de imagem só lê o que está DENTRO do pacote (`Pictures/...`, nome validado) ou o base64 do próprio XML; caminho absoluto, `file:`, UNC, `..` e `http` viram aviso `ODT_IMAGEM`. Link fica como dado e a ponte pergunta antes de abrir esquema fora da lista segura. Macros (`Basic/`, `Scripts/`, `office:scripts`) só avisam. |
| `interface/janela_principal.py` | Documento vindo de `.odt` entra por `carregar_importado`: `caminho` é `None`, o nome na barra é "X (importado de .odt)" e o `_original_recuperado` guarda o `.docx` sugerido, para o Salvar como pedir o nome. Nunca passe o caminho do `.odt` a `carregar`: o Salvar sobrescreveria o original com um `.docx`. |
| `interface/dialogos_modais.py` | Abrir usa `FILTRO_ABRIR` (docx e odt); Salvar como continua só `.docx`. `pedir_salvar_odt` é o diálogo de Exportar. |
