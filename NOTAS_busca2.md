# Notas da branch busca2 (para quem for integrar)

Nada de versao, CHANGELOG, README ou CLAUDE.md foi alterado nesta branch; os textos abaixo ficam
prontos para colar na hora de versionar.

## (a) Paragrafo para o CHANGELOG

Localizar e substituir ampliado: expressoes regulares (modulo `re`, com limites contra o
backtracking catastrofico e mensagem em portugues para regex invalida), grupos `\1` no
substituto, caracteres especiais do Word nos dois campos (`^p`, `^t`, `^l`, `^^`, `^#`, `^$`),
"Destacar todas" na tela com contador "n de N" (nunca no arquivo, no PDF nem na impressao),
"Substituir tudo" em um unico passo de desfazer com contagem, busca "Em todo o documento"
(corpo, cabecalhos, rodapes e notas). Novo "Ir para" (Ctrl+G): pagina, paragrafo, linha, titulo,
nota de rodape, nota de fim, comentario, marcador e tabela. Novo "Contar palavras" (aba Revisao
e barra de status clicavel): paginas, palavras, caracteres com e sem espacos, paragrafos e
linhas, com opcao de incluir notas e caixas de texto e leitura da selecao.

## (b) Texto para o README

Funcoes e limites:

- Expressoes regulares do Python. Padrao de ate 500 caracteres; repeticao `{n,m}` ate 1000;
  repeticoes ilimitadas aninhadas e alternativas que comecam igual dentro de uma repeticao
  ilimitada sao recusadas com mensagem. E' um filtro do que e' conhecido, nao uma prova: o
  modulo `re` nao se interrompe no meio de uma chamada. A busca anda em janelas e tem prazo
  (2 s ao localizar, 6 s ao substituir tudo); estourado o prazo, avisa e nada e' trocado.
- Substituto: `\1`..`\99`, `\g<nome>`, `\0`, `\n`, `\t`, `\\` (so no modo regex) e `^p ^t ^l ^^`
  (nos dois modos). Grupo inexistente vira mensagem.
- `^p` nao atravessa celula nem tabela. Casamentos que contem marcas, objetos ou ancoras de
  comentario sao ignorados.
- Busca para tras nao encontra casamentos sobrepostos. Casamento que passe de uns 4 blocos na
  borda de uma janela de busca pode ser truncado.
- Substituir tudo: ate 20.000 trocas; acima disso nada e' trocado. Um unico desfazer por
  documento; em "Em todo o documento" cada parte (corpo, cabecalho, rodape, nota) tem o seu
  proprio desfazer. Com revisoes ligadas, o `^p` no substituto depende do `insertBlock`.
- Destacar todas: so' na tela. O destaque aparece quando a varredura termina (nao enquanto roda).
- Ir para: nota de rodape leva a referencia no corpo (selecionada); linha vem do layout.
- Contar palavras: nao inclui cabecalho nem rodape; notas e caixas de texto por opcao.

## (c) Linhas para o CLAUDE.md

Estrutura:

- `modelo/busca_texto.py` (sem Qt): compila o padrao (modo simples e regex), filtro contra
  backtracking, substituto, busca em janelas com prazo. `edicao/busca.py` aplica no documento;
  `interface/realce_busca.py` pinta o destaque; `interface/ir_para.py` e `edicao/estatisticas.py`
  fazem o Ir para e a contagem.

Atalhos: `Ctrl+G` Ir para.

Armadilhas:

| Armadilha | Regra |
|---|---|
| `QTextDocument.find` | nao serve mais: a busca e' propria, sobre os blocos, com `\n` entre paragrafos e `\x00` em fim de celula/tabela. As posicoes das celulas sao contiguas no Qt, entao a fronteira vem de `currentTable().cellAt`, nao das posicoes |
| Regex do usuario | passa por `bt.compilar` (filtro + prazo); nunca chamar `re.compile` direto no que o usuario digitou |
| Substituir tudo | coleta tudo antes, aplica do fim para o comeco em um `beginEditBlock`; nunca em laco de buscar+trocar (`a`->`aa` nao termina) |
| Destaque da busca | so' com `tela=True` (mesmo gancho do sublinhado da ortografia); impressao e PDF nunca o recebem |
| Cache de blocos | `doc._busca_blocos`, invalidado em `contentsChange` (nao por `revision()`, que diminui no desfazer) |
| Ir para | mora em `interface/` porque usa `interface.navegacao`; `edicao/` nao importa `interface/` |
