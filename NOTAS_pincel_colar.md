# Notas do branch pincel_colar (para o coordenador)

Escrito sobre a v0.1.42; a main ja esta na v0.1.43. Versao, CHANGELOG, README e CLAUDE.md
NAO foram tocados: o texto abaixo e' para colar la' na hora de fechar a versao.

## A fazer na mescla com a main (0.1.43, protecao)

- `modelo/protecao.LEITURA`: acrescentar `"exportar_html"` e `"exportar_md"` (exportar nao muda o
  documento, como `exportar_odt`). Os ids novos que EDITAM (`colar_manter`, `colar_mesclar`,
  `colar_texto`, `colar_especial`, `pincel`, `pincel_fixo`) ja nascem travados, como deve ser:
  nao entrar na lista.
- `Comandos.permite` so' guarda comando. O Ctrl+V e o menu de contexto do painel chamam
  `painel.paste()` / `colar_como()` direto: se a main bloqueia o colar no painel (somente leitura),
  `colar_como` herda a guarda do `paste`; conferir que o novo "Colar somente o texto" do menu de
  contexto fica desabilitado nos mesmos casos que o "Colar".
- `tests/teste_protecao.py` confere que todo id citado nas listas existe em `DEFINICOES`: os dois ids
  de exportar existem.

## (a) Paragrafo para o CHANGELOG

### 0.1.43x - Pincel de formatacao, Colar especial e exportar para a web (sugestao: proxima versao)

- Pincel de formatacao (Pagina Inicial > Area de transferencia, Ctrl+Shift+C): um clique copia a
  formatacao do cursor ou da selecao (caractere e, com o cursor sem selecao ou com o paragrafo
  inteiro selecionado, tambem o paragrafo) e a aplica na proxima selecao ou na palavra clicada;
  duplo clique no botao (ou o item "Pincel de formatacao (varios trechos)" do menu Transf.) deixa
  ligado ate' o Esc. O cursor do mouse vira um pincel. A formatacao preservada do arquivo (realce,
  maiusculas, espacamento, bordas, sombreamento, tabulacoes) vai junto. Substitui, nao soma: o que a
  amostra nao tem sai do destino. Links, imagens, marcas e itens de lista (numero e recuo) ficam. Um
  passo de desfazer; com o controle de alteracoes ligado vira alteracao de formato.
- Colar especial: Ctrl+Alt+V (e a seta do botao Colar) escolhe "Manter a formatacao de origem",
  "Mesclar a formatacao" (fonte, tamanho e cor do lugar, mantendo negrito, italico, links, listas e
  tabelas) ou "Manter somente o texto" (tambem no Ctrl+Shift+V e no menu de contexto). Arquivo >
  Opcoes > Colar escolhe o modo do Ctrl+V. O HTML de outro programa (navegador, e-mail, Word) e'
  tratado como dado hostil: `edicao/colar.limpar_html` le a pagina e escreve de novo so' negrito,
  italico, sublinhado, tachado, sobrescrito, subscrito, titulos, listas, tabelas simples, citacao,
  texto pre-formatado e links http, https, mailto e tel; script, estilo, imagem, quadro, evento,
  `javascript:`, cor, fonte e CSS nunca passam, e pagina funda ou grande demais cola o texto puro. O que
  foi copiado no proprio EditDoc (marca `application/x-editdoc-origem`) segue o caminho de sempre.
- Exportar > Pagina da web (.html): um arquivo so', imagens em data:URI, estilos minimos, tudo
  escapado, sem script, com Content-Security-Policy que proibe rede; titulos, listas, tabelas
  (mescla incluida), links, notas no fim. Exportar > Markdown (.md): titulos, enfase, listas, tabelas
  simples, links, notas; imagem vira `![texto]()` e o aviso diz que foi omitida. Os dois mostram,
  como o ODT, o que nao exportam (comentarios, revisoes, campos, cabecalho e rodape, colunas, cor,
  fonte, tamanho, objetos). Pacote novo `formato_web/`.

## (b) Texto para o README

Recursos:

- **Pincel de formatacao**: copia a formatacao de um trecho e aplica a outro. Um clique = um uso;
  duplo clique = vale ate' apertar Esc. Leva fonte, tamanho, cor, negrito, italico, sublinhado,
  tachado, sobrescrito/subscrito, estilo, alinhamento, recuos, espacos, entrelinha e a formatacao
  preservada do arquivo.
- **Colar especial**: manter a formatacao de origem, mesclar com a do lugar ou colar so' o texto. O
  HTML vindo de navegador vira texto com negrito, italico, links, listas e tabelas simples, sem
  script, imagem de fora nem estilo. Arquivo > Opcoes define o que o Ctrl+V faz.
- **Exportar para a web**: Arquivo > Exportar > Pagina da web (.html) e Markdown (.md), com a lista
  do que nao vai no arquivo.

Atalhos: Pincel Ctrl+Shift+C (duplo clique no botao: varios trechos; Esc desliga); Colar especial
Ctrl+Alt+V; Colar somente o texto Ctrl+Shift+V.

Limites:

- O pincel copia o primeiro caractere da selecao (formatacao mista nao e' combinada) e, de uma selecao
  parcial, so' a formatacao de caractere. Em item de lista o recuo continua o da lista. Nao copia
  borda ou sombreamento de celula, formato de tabela, nem estilo de caractere quando o destino e'
  link (o link guarda a cor e o sublinhado dele).
- Mesclar mantem a cor do link. Nenhum modo leva cor, fonte ou tamanho do HTML de fora (so' enfase,
  titulos, listas, tabelas e links). Imagem de pagina web nao e' colada (so' a imagem copiada como
  imagem). Os paragrafos novos de um colar de texto entram no estilo Normal.
- HTML exportado: sem cabecalho e rodape, comentarios, revisoes, campos, colunas, cor, fonte e
  tamanho (so' o essencial). Numeracao em letras ou romanos vira decimal no Markdown. Tabela com
  celula mesclada sai com a celula coberta vazia no Markdown.

## (c) Linhas para o CLAUDE.md

Tabela de armadilhas (colar no fim da tabela):

| `application/x-editdoc-origem` | Marca que `PainelDocumento.copy` poe na area de transferencia. So' o HTML com a marca e' de confianca (caminho de sempre); o de fora passa por `edicao/colar.limpar_html` (lista branca de tags, sem rede, sem CSS). Novo lugar que grave na area de transferencia precisa por a marca, senao o HTML perde fonte, tamanho e cor ao colar. |
| Colar: modos | `PainelDocumento.paste()` = `colar_como(modo_colar_padrao)`; "texto" ignora os MIME do EditDoc (listas, notas, extras) e "mesclar" ignora so' os extras. O destino da formatacao e' lido DEPOIS de apagar a selecao. A aplicacao do destino (`colar.aplicar_destino`) fica dentro do mesmo `joinPreviousEditBlock`: um Ctrl+Z. |
| Pincel | A amostra e' um QTextCharFormat so' com `PROPS_DO_CARACTERE` (nunca copiar o formato inteiro: levaria link, marca e revisao). `aplicar` troca o formato fragmento a fragmento; `registrando_formatacao(editor)` le a selecao DO EDITOR, entao o alvo e' posto com `setTextCursor` antes. O cursor do mouse e' reposto em `_cursor_do_mouse` (senao o Qt volta ao normal ao mexer o mouse). Esc e' tratado antes do Esc do objeto flutuante. |
| botao com duplo clique | `BotaoPincel.mouseDoubleClickEvent` nao chama o pai: o segundo clique do duplo clique desligaria o que o primeiro ligou. |
| HTML exportado | `formato_web/escritor_html.py`: tudo por `html.escape`, links so' http/https/mailto/tel, CSP por `<meta>`, cor so' hexadecimal, fonte so' letras, digitos, espaco e hifen. Atributo ou tag nova no escritor precisa passar no `verificar_html` de `tests/teste_exportar_web.py`. |

Linha para a lista "Estrutura":

- Pincel, colar especial e exportar para a web (0.1.43x): `edicao/pincel.py`, `edicao/colar.py`,
  `interface/cursor_pincel.py`, `formato_web/` (`comum.py`, `escritor_html.py`, `escritor_md.py`,
  `avisos.py`); testes em `tests/teste_pincel_colar.py` e `tests/teste_exportar_web.py`.

## Estado dos testes (branch, sobre a 0.1.42)

teste_pincel_colar 255, teste_exportar_web 211, base 25, higiene 11, formatacao 28,
formatacao_preservada 70, janela 9, faixa 24, atalhos 19, acessibilidade 101, galeria 74, pdf 91 (a
lista do submenu Exportar foi atualizada), documento 117; tambem preferencias 74, tabelas 149,
listas 100, odt 168, revisoes 222, notas 123, imagens 85. Suite inteira e testes de desempenho nao
rodados, como pedido.
