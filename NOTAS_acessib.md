# Notas da frente "acessib" (para o merge; apagar depois de usar)

A frente nasceu de main 0.1.44. Nao altera versao, CHANGELOG, README nem CLAUDE.md: os textos abaixo
sao para o coordenador colar. Ao mesclar com a main 0.1.46, conferir `faixa.py` (os grupos novos
"Acessibilidade" na aba Revisao e "Estrutura" na aba Exibir usam o `_duas_linhas` antigo; se o grupo
nao puder recolher, usar `compacto=True`).

## (a) Paragrafo para o CHANGELOG

### 0.1.45 (ajustar o numero ao do merge) — Verificar acessibilidade, texto alternativo e estrutura de topicos

- **Revisao > Verificar acessibilidade.** Painel lateral (como o do Word) com a lista de problemas por
  gravidade (Erro, Aviso, Dica); cada item leva ao ponto do documento e mostra como corrigir. Confere:
  imagem, forma ou caixa sem texto alternativo; tabela sem texto alternativo, sem linha de cabecalho
  ou com celulas mescladas/divididas; tres ou mais paragrafos vazios seguidos; titulo que pula nivel
  (Titulo 1 para Titulo 3); documento sem titulo (propriedades); texto de baixo contraste (razao
  WCAG menor que 4,5, so' quando a cor do texto e o fundo sao explicitos); hiperlink "clique aqui" ou
  com o endereco cru; fonte menor que 9 pt; idioma do documento nao definido; texto em cabecalho ou
  rodape (dica). A verificacao anda em fatias de 10 ms, com barra de progresso, e tem teto por tipo
  (300) e total (1500): documento grande nao trava a tela. O botao "Adicionar texto alternativo..."
  abre o dialogo para o item escolhido (imagem, forma, caixa ou tabela), com "Marcar como decorativa".
- **Texto alternativo** no menu de contexto (imagem e forma) e na faixa (Revisao > Acessibilidade):
  dialogo editavel, um passo de desfazer, gravado como o Word grava (`descr` do `wp:docPr`; na tabela,
  `w:tblCaption` e `w:tblDescription`). "Marcar como decorativa" grava `descr` vazio e a extensao
  `adec:decorative` ({C183D7F6-B498-43B3-948B-1728B52AA6E4}); a marca volta ao reabrir o arquivo.
- **Estrutura de topicos** (Exibir > Estrutura). Decisao: o recolher e expandir NAO usa
  `QTextBlock.setVisible`, porque o layout paginado mede cada bloco e um bloco escondido some da conta
  das paginas, notas e flutuantes. Tudo acontece no painel de navegacao: Recolher tudo, Expandir tudo
  (so' a arvore; o estado sobrevive a refazer a lista), Promover e Rebaixar titulo (com os subtitulos;
  Alt+Shift+Esquerda/Direita), Subir e Descer secao (Alt+Shift+Cima/Baixo) e arrastar a secao para
  outro ponto da lista. Mover e' um passo de desfazer e leva texto, formatacao, listas e imagens.
- Estilos Titulo 4 a Titulo 9 passam a existir ao serem usados (antes so' o 1 a 3 eram internos).
- Testes: `teste_acessibilidade_doc.py` (201 verificacoes) e `teste_estrutura.py` (108).

## (b) Texto para o README

**Verificar acessibilidade (Revisao).** Lista os problemas de acessibilidade do documento por
gravidade, clicavel, com "como corrigir". Adicione texto alternativo a imagens, formas, caixas e
tabelas pelo proprio painel, ou marque-as como decorativas.

**Estrutura de topicos (Exibir).** O painel de navegacao recolhe/expande por titulo, promove e
rebaixa titulos, e sobe, desce ou arrasta secoes inteiras.

Limites:

- O idioma conta como "nao definido" so' quando o styles.xml nao tem `w:lang` padrao nem por estilo;
  um documento novo do EditDoc e' acusado (o programa ainda nao tem dialogo de idioma).
- Cabecalho e rodape: so' uma dica por parte; objetos dentro de cabecalho, rodape, notas e caixas de
  texto nao sao verificados.
- Contraste usa os formatos resolvidos na tela: cor de texto explicita contra fundo explicito do
  caractere, do paragrafo ou da celula.
- "Decorativa" existe para imagens e objetos, nao para tabelas.
- Mover secao recusa, com o motivo, secao que tem tabela, objeto preservado (caixa, forma, grafico),
  nota, comentario, alteracao controlada ou quebra de secao, e tambem com o controle de alteracoes
  ligado. Promover/rebaixar so' valem para titulos com estilo Titulo 1 a Titulo 9.
- O recolhido na arvore nao aparece no corpo do documento nem vai para o arquivo.

## (c) Linhas para o CLAUDE.md

Tabela de armadilhas:

| Armadilha | Regra |
|---|---|
| Esconder titulo recolhido com `QTextBlock.setVisible` | Nao fazer: o `LayoutPaginado` mede cada bloco. O recolher e' so' da arvore do painel de navegacao (`PainelNavegacao`), a chave do item e' (nivel, texto, ocorrencia). |
| Texto alternativo e decorativa | `descr` no `wp:docPr` (Choice) e `alt` no VML; decorativa = `descr` vazio + `adec:decorative` na `a:extLst` (`formato_docx/texto_alternativo.py`). No Qt a imagem usa `PROP_DECORATIVA = UserProperty + 701`; `Imagem.decorativa` no modelo. Objeto opaco: trocar o XML por `edicao/objetos.trocar` (um passo). |
| `texto_alternativo` na `LEITURA` de `modelo/protecao.py` | Nao entra: edita. `verificar_acessibilidade` e `estrutura_topicos` so' leem e entram. |
| Testar "um passo de desfazer" por `availableUndoSteps` | Nao confiavel. Marcar uma edicao antes, fazer a acao, um `undo()`: a marca tem de continuar e a acao sumir (`_marcar` e `_um_desfazer` em `teste_acessibilidade_doc.py`; `_um_undo_basta` em `teste_estrutura.py`). |
| Mover secao inserindo fragmento no inicio do documento | O Qt perde o formato do bloco; `_mover_blocos` regrava os formatos guardados dos blocos movidos e vizinhos. Nao simplificar. |
| `aplicar_estilo("heading N")` com N maior que 3 | So' funciona porque `estilos_latentes()` agora cria Titulo 4 a 9; sem isso devolve None em silencio (`_mudar_nivel` confere antes e recusa). |
| Verificacao de acessibilidade sincrona | Nunca: gerador `Verificacao.passo(orcamento_s)` em fatias de 10 ms (`AcessibilidadeDoDocumento`), com tetos 300 por codigo e 1500 no total. |

Lista de Estrutura (uma linha por modulo):

- `modelo/acessibilidade_doc.py` (problemas, catalogo, contraste WCAG; sem Qt), `formato_docx/texto_alternativo.py` (descr, decorativa; sem Qt),
  `edicao/acessibilidade_doc.py` (verificacao em fatias), `edicao/texto_alternativo.py` (alvo e gravacao),
  `edicao/estrutura.py` (promover, rebaixar, mover secao), `interface/painel_acessibilidade.py`,
  `interface/acessibilidade_janela.py`, `interface/dialogo_texto_alternativo.py`.
