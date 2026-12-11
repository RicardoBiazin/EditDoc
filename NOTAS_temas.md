# NOTAS_temas: aba Design (Temas, Cores, Fontes, Cor da página)

Texto para o coordenador colar nos arquivos compartilhados. Nada de versão, CHANGELOG, README ou
CLAUDE.md foi alterado neste branch. O número "0.1.48" que aparece em comentários e na descrição das
suítes é provisório: troque pelo número da versão que sair.

## (a) Parágrafo para o CHANGELOG

- **Aba Design** (entre Inserir e Layout, letra de dica G). Em **Formatação do Documento**: **Temas**
  (8 prontos), **Cores** (10 esquemas) e **Fontes** (10 pares de título e corpo), galerias com amostras
  (quadradinhos de cor, "Aa" na fonte do par). Aplicar troca o `a:clrScheme` e/ou o `a:fontScheme` do
  `word/theme/theme1.xml` e atualiza os estilos que citam o tema (`themeColor`, `themeTint`,
  `themeShade`, `asciiTheme`, inclusive as cores em cache do `styles.xml`); texto com cor ou fonte
  literal não muda. É um passo de desfazer (cores e fontes juntas no Tema), a tela se atualiza na hora e
  o arquivo sai com o tema novo. Documento sem tema ganha um `theme1.xml` mínimo (com relação e tipo de
  conteúdo) sem perder nenhuma outra parte; tema com imagem ligada é preservado como veio e não é
  trocado (o programa avisa). Em **Plano de Fundo da Página**: **Cor da Página** (cores do tema, cores
  padrão, mais cores, sem cor; a cor do tema acompanha o esquema de cores quando ele muda), **Marca
  d'água** e **Bordas da Página** (os mesmos comandos da aba Layout). A cor da página grava
  `w:background` e `w:displayBackgroundShape`, aparece na tela e **nunca** no PDF nem na impressão (como
  o Word, com "imprimir cores de fundo" desligado). Gradiente, textura e imagem de fundo são
  preservados intactos (c14n) e o programa avisa antes de trocá-los por uma cor lisa.
- Provas: `tests/teste_temas.py` (212 verificações) e `tests/teste_cor_pagina.py` (97).

## (b) Texto para o README

### Design: temas, cores, fontes e cor da página

A aba **Design** (Alt+G) tem:

- **Temas, Cores e Fontes**: galerias prontas. Trocam as 12 cores e/ou o par de fontes de título e
  corpo do tema do documento. Os estilos (Título 1, Normal, etc.) que usam o tema mudam; o texto que tem
  cor ou fonte escolhida à mão não muda. Um passo de desfazer por aplicação.
- **Cor da Página**: cor de fundo das páginas na tela. Não é impressa nem vai para o PDF.
- **Marca d'água** e **Bordas da Página**: atalhos para os mesmos comandos da aba Layout.

Limites:

- Não há prévia ao passar o mouse sobre uma galeria; as amostras do menu são a prévia.
- O EditDoc não cria nem edita esquemas personalizados de cores ou fontes (só os das galerias) nem
  "Definir como padrão".
- Só as fontes latinas do tema são trocadas (`a:latin`); as fontes de outros alfabetos do tema ficam como
  estão.
- Tema com imagem ou outra parte ligada (relação própria do `theme1.xml`) é mantido como veio e não é
  trocado.
- A cor de estilos que citam o tema com `themeTint`/`themeShade` é recalculada pela conta do Word; um
  estilo que só tem a cor em cache, sem `themeColor`, não acompanha o tema (é cor literal).
- Cor da página: só cor lisa (do tema ou RRGGBB). Gradiente, textura, padrão e imagem de fundo ficam
  intactos no arquivo e aparecem como página branca no EditDoc; trocar por uma cor pede confirmação.
- A cor da página nunca é impressa nem vai para o PDF.

## (c) Linhas para o CLAUDE.md

### Estrutura (acrescentar)

- Aba Design (0.1.48): `modelo/temas.py` (galerias de 10 esquemas de cores, 10 pares de fontes e 8
  temas; conta de tint/shade do Word; sem Qt), `formato_docx/tema.py` (ler, montar e trocar
  `theme1.xml`; `tema_padrao`; `sincronizar_estilos`/`sincronizar_extras`/`sincronizar_fundo`),
  `formato_docx/tema_catalogo.py` (aplica o tema novo ao catálogo de estilos: ligados ao tema e
  legados), `formato_docx/fundo_pagina.py` (o `w:background` em forma canônica; `ler`, `criar`,
  `problemas`), `ponte_qt/fundo_pagina.py` (o fundo na propriedade do quadro raiz, no mesmo desfazer),
  `edicao/temas.py` (`atual`, `aplicar`: um passo), `edicao/cor_pagina.py`,
  `interface/design_acoes.py` (ids, definições, ganchos), `interface/design_janela.py` (`Design`, os
  `_pedir_cor`/`_confirmar`/`_avisar` que os testes trocam), `interface/faixa_design.py` (a aba, as
  galerias, o `QProxyStyle` das amostras); testes em `tests/teste_temas.py` e
  `tests/teste_cor_pagina.py`. Comandos: `tema_<chave>`, `cores_<chave>`, `fontes_<chave>`,
  `cor_pagina_tema_<slot>`, `cor_pagina_<hex>`, `cor_pagina_mais`, `cor_pagina_nenhuma`; nenhum entra
  em `modelo/protecao.LEITURA`.
- Arquivos compartilhados tocados pela aba Design, de forma mínima: `faixa.py` (`ABA_DESIGN`, `ABAS`,
  `_montar_design`), `comandos.py` (definições e `design_acoes.registrar`), `janela_principal.py` (sete
  ganchos `ao_inserir` e `self.design`), `dicas_teclas.py` (`"Design": "G"`), `vista_paginas.py` (cor da
  folha), `para_qt.py`/`de_qt.py` (fundo), `leitor.py`/`escritor.py`/`pacote.py`/`ordem.py`/`avisos.py`
  (fundo e tema), `modelo/estilos.py` (campo `tema_trocado`), `modelo/documento.py` (campo `fundo`),
  `ponte_qt/flutuantes.py` (chave do cache de tema).

### Armadilhas (acrescentar)

- `QMenu` não tem `setIconSize` no PySide6: o tamanho do ícone vem do estilo (`PM_SmallIconSize`).
  `faixa_design._tamanho_do_icone` põe um `QProxyStyle`; o Qt não adota o estilo passado a `setStyle`, e
  por isso as instâncias ficam num dicionário do módulo.
- Tint do Word: `themeTint="66"` é "mais claro 60%" (accent1 vira B4C7E7); 8FAADC é o `99`. Confira a
  conta contra uma cor conhecida, não contra a intuição.
- A cor do tema nos estilos é recalculada a partir do `themeColor`/`themeTint`/`themeShade`; o valor em
  cache (`w:val`) do arquivo pode não bater com o tema (o Word 2024 grava 0F4761 para accent1 156082).
  Fixture de teste com cor em cache coerente: `tests/teste_temas.py::ESTILOS`.
- O desfazer do tema cabe em UM passo porque o catálogo JSON, as propriedades dos blocos e o fundo da
  página ficam num único `beginEditBlock` (cabeçalhos e rodapés, que são outros `QTextDocument`, têm o
  deles). Mexer no catálogo fora desse bloco quebra o desfazer.
- Tema opaco (o `theme1.xml` tem relação própria, como imagem de preenchimento) é parte preservada do
  pacote e `estilos.tema_original` fica `None`: aplicar criaria um segundo `theme1.xml`. `Design._tema_opaco`
  recusa e avisa. Tema que o leitor perde (`PARTE_PERDIDA`) deixa de existir no arquivo; aí o EditDoc cria
  um tema novo.
- Validação do tema na gravação é frouxa (`tema.problemas(..., estrito=False)`: só o XML abrir): um tema
  esquisito de outro programa não pode impedir o salvar. O estrito vale só para o que o EditDoc monta.
  XML que não abre, ou com DOCTYPE, já é recusado na abertura (`ErroDocx`).
- `w:background` vem ANTES do `w:body` e só aparece no Word com `w:displayBackgroundShape` no
  `settings.xml` (o `GravadorPacote.configuracoes` o põe na ordem do `CT_Settings`).
- Os tiles do `vista_paginas` guardam o fundo da folha: trocar a cor da página limpa o cache
  (`_cor_fundo_pagina` no `paintEvent`). A cor só é pintada em `_tile`, `_repintar_partes` e no
  `paintEvent`; `desenhar_folha`/`impressao.pintar_pagina` (PDF e impressão) nunca a pintam. Não passe a
  cor para eles.
- `ponte_qt/flutuantes._TEMAS` guarda o tema por conteúdo (os bytes), não por `id()`: um tema trocado ou
  desfeito pode reaproveitar o endereço do anterior e devolver cores velhas.
- Teste que grava um documento feito com `fx.ESTILOS_DO_WORD` abre o diálogo de perda ("1 formatação não
  é preservada"): troque `dialogos_modais.pedir_perda`, senão o modal trava a suíte.
- Aba nova: atualizar `ABAS` em `tests/teste_galeria.py` e a lista de letras de dica em
  `tests/teste_acessibilidade.py` (a letra G entrou).
