# Notas do branch `modelos` (para quem fizer o merge)

Nada de versão, CHANGELOG, README nem CLAUDE.md foi tocado: os textos abaixo são para colar.

## (a) Parágrafo para o CHANGELOG

**Modelos, propriedades e proteção.** O EditDoc abre `.dotx` como documento NOVO, sem caminho:
Salvar pede um `.docx`, o arquivo de origem nunca é gravado e ele não entra nos recentes. `.dotm` e
macros continuam recusados. Novos comandos em Arquivo: **Novo a partir de modelo...** (modelos
prontos gerados por código, de conteúdo original: em branco, carta, relatório com capa e sumário,
currículo simples e ata; mais os `.dotx` da pasta do usuário, `Modelos` na pasta de dados do
aplicativo, configurável em Opções), **Salvar como modelo (.dotx)...** (grava uma cópia sem a marca
de final nem a proteção), **Informações...** (título, assunto, autor, palavras-chave, comentários,
categoria e empresa; datas só para leitura; só o que o usuário mudou é gravado, o resto de
`docProps` fica como estava) e **Marcar como final** (propriedade `_MarkAsFinal` em
`docProps/custom.xml`, como o Word). Proteção de edição: o `w:documentProtection` do
`settings.xml` passa a ser respeitado. Faixa "Documento protegido contra edição: <modo>" com o botão
"Editar mesmo assim"; somente leitura trava o texto (teclado, colar, recortar, desfazer, formatação,
substituir, faixa de opções), comentários só deixa comentar, alterações controladas liga o controle
e não deixa desligar nem aceitar/rejeitar, preenchimento de formulário abre como somente leitura.
O EditDoc não verifica a senha, e proteção do Word não é criptografia; sem "Editar mesmo assim", o
elemento (e o hash da senha) volta intacto ao salvar. Com ele, a proteção sai ao salvar. Testes:
`tests/teste_modelos.py` e `tests/teste_protecao.py`.

## (b) Texto para o README

Recursos:

- Abre modelos `.dotx` como documento novo; Arquivo > Novo a partir de modelo (modelos do EditDoc e
  da sua pasta de modelos, definida em Opções); Arquivo > Salvar como modelo (.dotx).
- Arquivo > Informações: título, assunto, autor, palavras-chave, comentários, categoria, empresa.
- Respeita a proteção contra edição do Word (somente leitura, comentários, alterações controladas,
  formulário) e marca o documento como final.

Limites:

- `.dotm` e macros são recusados.
- O EditDoc não verifica a senha da proteção: "Editar mesmo assim" remove a proteção ao salvar,
  depois de confirmar. Proteção do Word não é criptografia e não impede que outro programa leia ou
  mude o arquivo. Se o usuário não remover a proteção, o hash da senha é preservado.
- Preenchimento de formulário é tratado como somente leitura (não há campos de formulário
  editáveis). A restrição de formatação (`w:edit="none"` com `w:formatting`) é ignorada.
- Marcar como final salva o arquivo na hora, como o Word; é aviso, não segurança.
- As datas de criação e modificação aparecem, mas não são editáveis.
- O sumário do modelo "Relatório" é montado pela janela (precisa do layout); modelos `.dotx` de
  terceiros seguem os mesmos limites de tamanho e de leitura segura do `.docx`.
- Nada disto foi conferido no Word real.

## (c) Linhas para a tabela de armadilhas do CLAUDE.md

| `Comandos.permite` | Único ponto de bloqueio dos comandos: botão, menu e atalho passam por `Comandos._executar`. `ControleDeProtecao` põe o filtro; comando fora de `modelo/protecao.LEITURA` nasce travado. Todo id citado nas listas tem de existir em `DEFINICOES` (o teste confere). |
| `QAction.changed` | O atualizador reabilita ações a cada movimento do cursor; `ControleDeProtecao._religar` ouve `changed` e desabilita de novo o que a proteção travou. Sem isso, o botão volta sozinho. |
| `PainelDocumento.somente_leitura` | Painel não é `QTextEdit`: não há `setReadOnly`. Todo método que muda o texto leva `@_editavel`, e `_tecla` passa por `_tecla_so_leitura`. Método novo que mexe no texto precisa do decorador. |
| painéis que não passam por `Comandos` | Painel de comentários, painel de revisões e Substituir da barra de busca chamam a janela direto: cada um tem a sua guarda (`protecao.permite` ou `_pode`). Botão novo nesses painéis precisa da sua. |
| `w:documentProtection` | A senha nunca é verificada. O `settings.xml` é preservado e o elemento só sai com `Documento.sem_protecao` (ao "Editar mesmo assim"). Fora isso o hash volta intacto. `edit="none"`, valor desconhecido e enforcement desligado não travam. |
| `_MarkAsFinal` | Vive em `docProps/custom.xml` (parte nova com Override e relação se faltar). `marcar_como_final` salva na hora; se o salvar falhar ou for cancelado, o pacote e o "alterado" voltam ao que eram. |
| `.dotx` | Abre como documento novo sem caminho (`carregar_de_modelo`): sem `registrar_recente`, não suja, Salvar pede `.docx`. Só o `[Content_Types].xml` muda entre `escrever` e `escrever_modelo`. |
| `metadados.aplicar` | Título e autor saem de `Documento` (o escritor os sobrescreve); os outros campos vão por `aplicar` no pacote. Chave fora de `CAMPOS` dá `KeyError`. Valor vazio remove o elemento. |
| teste: bytes de `escrever` | `escrever` grava a data de modificação de agora: comparar dois `escrever` byte a byte falha por data. Compare as partes, não o zip. |
| teste: `pedir_perda` | Documento com aviso `perde_ao_salvar` abre diálogo modal ao salvar e trava a suíte: substitua `dialogos_modais.pedir_perda`. |
| `configuracao.pasta_de_modelos` | Padrão é `log_interno.pasta()/"Modelos"`; a pasta pode não existir (listar devolve `[]`) e é criada só ao Salvar como modelo. |

## Linha para a lista Estrutura do CLAUDE.md

- `modelo/modelos_prontos.py`, `armazenamento/modelos.py`, `formato_docx/metadados.py`,
  `formato_docx/protecao.py`, `modelo/protecao.py`, `interface/protecao_janela.py`,
  `interface/barra_protecao.py`, `interface/dialogo_modelos.py` e `interface/dialogo_informacoes.py`:
  modelos `.dotx`, propriedades do documento, proteção de edição e Marcar como final (0.1.43).
