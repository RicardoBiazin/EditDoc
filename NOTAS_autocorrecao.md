# Notas da frente AutoCorreção + Partes Rápidas

Texto pronto para o coordenador colar em CHANGELOG, README e CLAUDE.md.
Nenhum desses arquivos nem a versão foram tocados nesta branch.

## (a) Parágrafo para o CHANGELOG

**AutoCorreção ao digitar e Partes Rápidas.** Arquivo > Opções > Revisão ganhou o
interruptor "AutoCorreção ao digitar" e o botão "Opções de AutoCorreção...", com
lista editável de "substituir por" ((c) vira ©, (r) vira ®, (tm) vira ™, ... vira …,
-- vira travessão, :) opcional e outras), aspas retas trocadas por aspas e apóstrofo
tipográficos, maiúscula no início da frase, correção de DUas MAiúsculas, dias da
semana com inicial maiúscula (opcional) e listas de exceções. A troca acontece ao
digitar espaço, pontuação ou Enter, e um Ctrl+Z desfaz só a correção. Nunca age
dentro de campo, de hiperlink, em URL ou e-mail, com seleção, em documento
protegido ou somente leitura, nem com controle de alterações ligado. A lista e as
opções ficam na configuração do usuário. Inserir > Partes Rápidas guarda a seleção
(texto com formatação direta) numa galeria, insere, exclui e expande pelo nome com
F3. A galeria é um JSON na pasta de configuração do aplicativo, com limites de
tamanho e leitura tolerante a arquivo hostil (sem pickle, eval ou exec). Novas
suítes: teste_autocorrecao (162 verificações) e teste_autotexto (99).

## (b) Texto para o README

### AutoCorreção

Em Arquivo > Opções > Revisão. Liga e desliga tudo, e o botão "Opções de
AutoCorreção..." abre o diálogo com:

- substituições (editáveis, com "Restaurar o padrão"), incluindo (c), (r), (tm),
  reticências, travessão, frações, setas e :) / :( ;
- aspas retas para aspas e apóstrofo tipográficos em português do Brasil;
- maiúscula no início da frase (com lista de exceções para abreviações);
- correção de duas maiúsculas seguidas no começo da palavra;
- dias da semana com inicial maiúscula (desligado por padrão, pois em português
  escrevem-se em minúsculas);
- lista de exceções de maiúsculas.

A troca ocorre ao digitar espaço, pontuação ou Enter. Ctrl+Z desfaz apenas a
correção; o segundo Ctrl+Z desfaz a digitação.

Limites:

- Não age com controle de alterações ligado, com texto selecionado, em documento
  somente leitura ou protegido, dentro de campo (no mesmo parágrafo), dentro de
  hiperlink ou sobre URL e e-mail.
- Campo que atravessa parágrafos (como um sumário) não é detectado.
- Entrada por IME com vários caracteres de uma vez não passa pelo gancho.
- Palavras com mais de 255 caracteres, ou além da janela de 400 caracteres antes do
  cursor, não são corrigidas.
- A correção troca a palavra inteira e usa o formato do último caractere dela.
- Limites da lista: 1000 pares, chave de até 31 caracteres sem espaço, valor de até
  255, 500 exceções.

### Partes Rápidas

Em Inserir > Texto e Símbolos > Partes Rápidas: "Salvar seleção na galeria",
inserir, excluir e expandir. Digitar o nome da parte e apertar F3 troca o nome pelo
conteúdo.

Limites:

- Só texto: imagens, tabelas, campos e notas não entram.
- Só a formatação direta é guardada; estilos entram pelo nome.
- "Salvar seleção" fica bloqueado em documento protegido.
- Até 200 partes, 100 parágrafos e 500 trechos por parte, 50.000 caracteres, nome
  de até 64 caracteres, arquivo de até 2 MB.
- Não há importar nem exportar. A galeria é relida do disco a cada abertura do menu.
- Inserção testada no corpo do documento; em cabeçalho e rodapé o cursor é o mesmo,
  mas não há teste.

## (c) Linhas para o CLAUDE.md

Estrutura:

- `modelo/autocorrecao.py`: regras puras (sem Qt). `corrigir(antes, gatilho, opcoes,
  inicio_de_paragrafo)` devolve `Correcao(inicio, fim, novo, motivo)` com posições
  relativas a `antes + gatilho`. Limites e listas válidas (`lista_valida`,
  `excecoes_validas`) também aqui.
- `interface/autocorrecao.py`: `AutoCorrecao(painel)`, criada em `PainelDocumento`
  (`painel.autocorrecao`). Ganchos: `depois_de_digitar(texto)` após `_inserir` e
  `antes_do_enter()` antes de `_quebrar`, ambos em `_tecla`. Tecla que não é gatilho
  custa só uma checagem de conjunto.
- `interface/dialogo_autocorrecao.py`: diálogo da lista; aberto pelo `dialogo_opcoes`.
- `configuracao.py`: nove chaves `autocorrecao_*`; `validar` limpa as listas.
- `modelo/autotexto.py`: partes rápidas (sem Qt), `lista_de_json` tolerante a
  arquivo hostil. `armazenamento/partes_rapidas.py`: `partes_rapidas.json` em
  `log_interno.pasta()`, gravação atômica (`.novo` + `os.replace`).
- `edicao/autotexto.py`: `capturar`, `inserir` (um bloco de edição), `expandir`.
  `interface/partes_rapidas.py`: `PartesRapidas` (`painel.partes_rapidas`), menu e
  `pedir_nome` (QInputDialog, trocado nos testes).
- Comandos `partes_salvar` e `partes_expandir` (F3) em `comandos.py`; ficam FORA de
  `protecao.LEITURA`, então são bloqueados em documento protegido.

Armadilhas:

- Um passo de desfazer por correção: a tecla digitada entra primeiro, e a correção
  roda depois em `beginEditBlock/endEditBlock` próprio. Não unir os dois.
- `EDITDOC_AUTOCORRECAO=0` desliga a AutoCorreção; `tests/ajudantes.preparar_qt` faz
  `setdefault` para 0 nas suítes antigas. As suítes novas definem a variável antes
  de chamar `preparar_qt()`.
- Campo é `MarcaCampo` (U+FFFC, código no JSON da marca), não texto; hiperlink é a
  propriedade `PROP_LINK` (`pq_links.link_em`). A checagem usa os dois.
- `QTextCursor.charFormat()` usa a posição anterior ao cursor.
- Testar teclas com `QTest.keyClick`, não chamando o método interno.
- Nunca rodar `python -` sem arquivo de script (abre REPL em laço); patches são
  arquivos .py com `< /dev/null`.
