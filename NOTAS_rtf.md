# Notas do branch rtf (para o coordenador)

Escrito sobre a 0.1.43. A versão, o CHANGELOG, o README e o CLAUDE.md NÃO foram tocados: o texto
abaixo é para colar lá na hora de fechar a versão.

## A fazer na mescla com a main

- `modelo/protecao.LEITURA` já recebeu `"exportar_rtf"` (exportar não muda o documento). Se a main
  tiver mexido na mesma linha (por exemplo ao acrescentar `exportar_html` e `exportar_md`), basta
  manter os ids dos dois lados.
- `interface/comandos.py` (definição e `ARQUIVO`), `interface/botao_arquivo.py` (laço do submenu
  Exportar), `interface/janela_principal.py` (`ao_arquivo`, `exportar_rtf`, texto de
  `carregar_importado`), `interface/dialogos_modais.py` (`FILTRO_RTF`, `FILTRO_ABRIR`,
  `pedir_salvar_rtf`) e `interface/gerente.py` (extensão `.rtf` e escolha do leitor) levam mudanças
  pequenas e localizadas. O menu Exportar fica: PDF, OpenDocument, Rich Text Format, Texto,
  Página da web, Markdown; `tests/teste_pdf.py` já espera essa ordem.
- A mensagem de extensão recusada do gerente continua com "apenas arquivos .docx e .odt" (os testes
  `teste_documento` e `teste_odt` procuram esse trecho) e acrescenta ", o .rtf e modelos .dotx".
- `tests/rodar_todos.py` ganhou a linha de `teste_rtf.py`, antes de `teste_exportar_web.py`.
- `carregar_importado` agora serve ao `.odt` e ao `.rtf`: o título da janela usa a extensão da origem
  ("nome (importado de .rtf)").
- A comparação de documentos (`comparar_janela.py`, `dialogo_comparar.py`) NÃO foi mexida: continua
  só com `.docx` e `.odt`.

## (a) Parágrafo para o CHANGELOG

### Rich Text Format (.rtf)

- **Exportar**: Arquivo > Exportar > Rich Text Format (.rtf) grava o documento como RTF 1.9, em ASCII
  puro (todo caractere fora do ASCII vai como `\uN?`), com tabela de fontes e de cores, folha de
  estilos, parágrafos (alinhamento, recuos, espaçamento antes, depois e entre linhas, quebra de
  página antes), negrito, itálico, sublinhado, tachado, sobrescrito, subscrito, cor, fonte e tamanho,
  listas de marcadores e de numeração (vários níveis, reinício), tabelas (`\trowd`, `\cellx`, mescla
  horizontal e vertical, bordas, fundo, altura de linha, linha de cabeçalho), imagens PNG e JPEG
  (`\pict` com hexadecimal), hiperlinks como campo HYPERLINK, marcadores, PAGE e NUMPAGES como
  campos, cabeçalho e rodapé (padrão, primeira página e páginas pares), papel, orientação e margens,
  título, autor e datas. O que o RTF não leva (comentários, notas de rodapé e de fim, alterações
  controladas, caixas de texto, formas, gráficos, equações, imagens flutuantes, campos além de
  PAGE e NUMPAGES, seções, colunas, tabela dentro de tabela) vem num aviso depois de gravar. O
  arquivo é lido de volta antes de substituir um já existente, como no `.odt`.
- **Abrir**: Arquivo > Abrir aceita `.rtf`. O leitor é próprio, sem dependência nova, e trata o
  arquivo como dado hostil: grupos aninhados com limite de profundidade (64), número de grupos,
  tamanho de palavra de controle, de parâmetro numérico e de imagem limitados, tempo linear e
  nenhuma recursão profunda em Python. `\'hh` pela página de códigos do arquivo (`\ansicpg` e o
  conjunto de cada fonte), `\uN` respeitando `\ucN`, destinos `\*` desconhecidos ignorados,
  tabelas de fontes e de cores, estilos (`\s`, `\cs`, `\sbasedon`), `\pard` e `\plain`, tabelas com
  mesclas, `\listtable` e `\listoverridetable`, `\pict` PNG e JPEG, campos `HYPERLINK`, PAGE e
  NUMPAGES, marcadores, informações, cabeçalho, rodapé, papel e margens. O documento abre sem
  caminho, como o `.odt`: Salvar pergunta onde gravar o `.docx`, e o `.rtf` nunca é alterado.
  Objetos incorporados (`\objdata`), modelo (`\*\template`), fonte de dados (`\*\datastore`) e
  links nunca são abertos, lidos nem executados: viram aviso.
- Pacote novo `editdoc/formato_rtf/` (`escritor.py`, `leitor.py`, `avisos.py`, `erros.py`).
  Prova: `tests/teste_rtf.py` (266 verificações: ida e volta, RTF montado à mão no estilo do Word,
  do WordPad e do LibreOffice, entrada hostil, fuzz com semente fixa, janela).

## (b) Texto para o README

Recursos:

- **Rich Text Format** (versão sugerida 0.1.44): Arquivo > Exportar > Rich Text Format (.rtf) e Arquivo > Abrir aceita
  `.rtf` (convertido e sem nome: Salvar grava um `.docx` novo; o `.rtf` não é alterado). Texto,
  formatação de caractere e de parágrafo, listas, tabelas com mesclas, imagens PNG e JPEG, links,
  cabeçalho, rodapé, papel e margens vão e voltam.

Limites:

- Rich Text Format (0.1.44): exportar não leva comentários, notas de rodapé e de fim, alterações
  controladas (saem como aceitas), caixas de texto, formas, gráficos, equações, imagens flutuantes,
  campos além do número de página e do total de páginas, seções (viram quebras de página), colunas e
  tabela dentro de tabela (vira parágrafos na célula de fora); cada caso vira aviso depois de
  gravar. Abrir não converte objetos incorporados, formas e desenhos, imagens que não são PNG nem
  JPEG (EMF, WMF), comentários, notas, campos além de HYPERLINK, PAGE e NUMPAGES (viram o texto que
  mostravam), colunas, seções (viram quebras de página) e tabela dentro de tabela (vira
  parágrafos); alterações controladas são aceitas; tudo isso vira aviso. Modelo, fonte de dados e
  objetos do arquivo nunca são abertos nem executados. O arquivo precisa começar por `{\rtf`;
  aninhamento acima de 64 grupos, mais de 1 milhão de grupos e arquivo acima de 128 MB são
  recusados. A ida e volta `.docx` -> `.rtf` -> `.docx` mantém texto e formatação, não os bytes
  (o padrão do documento passa para o estilo Normal do RTF; a tabela dentro de tabela e o que
  consta dos avisos se perdem). A saída nunca foi aberta no Word nem no WordPad: foi conferida só pelo
  leitor do próprio EditDoc e por RTF montado à mão no estilo desses programas.
- Atualizar "Fora desta versão": tirar "RTF" da lista (`.doc` e macros continuam de fora; RTF agora
  abre e exporta, com os limites acima). Texto novo: "Fora desta versão: revisão com controle de
  alterações, editar equações e formas (...), seção contínua com colunas na tela (preservada no
  arquivo), `.doc` e macros (nunca)."

## (c) Linhas para o CLAUDE.md

Tabela de armadilhas (colar no fim da tabela):

| `formato_rtf/escritor.py` | A saída é ASCII puro: todo caractere fora de 0x20-0x7E vai como `\uN?` (com sinal, par substituto para o que passa de U+FFFF) e `\`, `{`, `}` são escapados; palavra de controle seguida de texto precisa do espaço delimitador (`_props_car` devolve a lista terminando em espaço). O corpo é montado ANTES das tabelas de fontes, cores, estilos e listas, porque os números só se conhecem ao escrever o texto. |
| `formato_rtf/escritor.py` | Em RTF não há `docDefaults`: o padrão do documento (fonte, tamanho, espaçamento) vai para o estilo Normal (`\s0`) e cada parágrafo declara a formatação EFETIVA. Dentro de tabela o padrão do `.docx` não vale, então a célula declara `\sb0\sa0\sl240` explícito. Tabela dentro de tabela é achatada em parágrafos, com aviso. |
| `formato_rtf/leitor.py` | O leitor tira da formatação direta o que o estilo (cadeia `\sbasedon`, Normal e `\deff`/12 pt) já dá; por isso False e None valem o mesmo na volta e o teste compara formatação EFETIVA. O Word omite o `\s0` do Normal: um estilo sem `\s` nem `\cs` é o Normal. O padrão de caractere (fonte `\deff`, 12 pt) só é fixado depois da tabela de fontes, no primeiro uso. |
| `formato_rtf/leitor.py` | `\leveltext` começa com um byte de tamanho (`\'01`) que não é texto; o marcador Symbol (`\'b7` numa fonte de `\fcharset2`) vira U+F0B7, como no `.docx`. `\cell` é o fim do último parágrafo da célula: `b\par\cell` são dois parágrafos. `\uN` pula `\ucN` caracteres de reserva, inclusive `\'hh`. `\listtext` e `\pntext` só se descartam quando o parágrafo tem lista convertida. |
| `formato_rtf/leitor.py` | RTF é dado hostil: tokenização por expressão regular sobre bytes e pilha explícita de grupos (sem recursão), destino ignorado (`\*` desconhecido, `\objdata`, `\template`, `\datastore`) pulado sem decodificar, `\bin N` pulado pelo tamanho, profundidade máxima 64, imagem lida só do hexadecimal do próprio arquivo (nunca de caminho), `HYPERLINK`/`INCLUDEPICTURE` ficam como dado. Palavra nova que abre destino precisa entrar em `_p_destino`/`_PULAR`, senão o texto dela vaza para o corpo. |
| cabeçalho e rodapé no RTF | `{\headerr ...}` e companhia ficam no corpo (destino `doc`) com história própria (`_Faixa`); fechar o grupo guarda a história, e quem testa o destino no fechamento (`dest == "faixa"`) nunca dispara: o teste é por `isinstance(abre, _Faixa)`. |

Linha para a lista "Estrutura":

- RTF (0.1.44): `editdoc/formato_rtf/` sem Qt e sem dependência: `escritor.py`
  (`escrever(doc, agora=None) -> (bytes ASCII, avisos)`), `leitor.py` (`ler(origem, limites=None)`,
  tokenizador por expressão regular e pilha explícita de grupos, reaproveita `formato_docx.leitor`
  para limites e leitura de bytes), `avisos.py` (códigos `RTF_*` ao abrir e `RTF_EXP_*` ao exportar),
  `erros.py` (`ErroRtf(ErroDocx)`); janela: `exportar_rtf`, `carregar_importado` serve ao `.odt` e
  ao `.rtf`; `gerente.abrir` escolhe o leitor pela extensão; testes em `tests/teste_rtf.py`.

## Estado dos testes (branch, sobre a 0.1.43)

teste_rtf 266, base 25, higiene 11, odt 168, docx_pacote 9, gravacao 38, janela 9, pdf 91 (a lista do
submenu Exportar foi atualizada), cli 35, associacao 32, documento 117, protecao 192. A suíte inteira
e os testes de desempenho não foram rodados, como pedido.

## Fora do escopo e dúvidas

- Não conferi a saída no Word nem no WordPad: não há como neste ambiente. A conferência é a ida e
  volta pelo próprio leitor e RTF montado à mão no estilo desses programas.
- A comparação de documentos e a associação de arquivo (`.rtf` no Windows) ficaram de fora.
