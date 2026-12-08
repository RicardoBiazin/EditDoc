# Notas do branch ortografia2 (corretor nas partes editadas no lugar)

Texto pronto para quem for fechar a versao. Nada daqui foi aplicado ao CHANGELOG.md, ao README.md
nem ao CLAUDE.md, e a versao nao foi mexida. Apagar este arquivo ao incorporar.

## (a) Paragrafo para o CHANGELOG

**Corretor ortografico no cabecalho, no rodape, nas notas e nas caixas de texto.** Ate' a 0.1.40 so'
o corpo era verificado. Agora o texto editado no lugar de **cabecalho e rodape** e de **notas de
rodape e de fim** tem o mesmo sublinhado ondulado vermelho (so' na tela: impressao e PDF nao o levam,
e nada vai para o arquivo), e o botao direito na palavra errada, durante a edicao da parte, abre o
menu com as sugestoes, **Ignorar**, **Ignorar tudo** e **Adicionar ao dicionario**; trocar e' um
passo de desfazer da parte. O texto da **caixa de texto** (o dialogo de edicao e' um
`PainelDocumento`) herda do painel de onde veio o corretor, a opcao de ligar, o idioma e as
palavras ignoradas, tem o sublinhado e o menu, e ganhou o botao **Ortografia** (F7). **F7 percorre
tudo**: o corpo, os cabecalhos, os rodapes e as notas, nessa ordem, a partir da parte em edicao e
dando a volta; a edicao entra na parte onde esta' o erro e, ao concluir, volta ao ponto de partida
(com Esc ela fica no erro que se estava vendo). Os limites da 0.1.36 continuam: sem dicionario
embutido, so' ortografia, paragrafo com mais de 30 mil caracteres nao e' verificado (agora tambem
nas partes), e o idioma e' o do `w:lang` de cada trecho (o do cabecalho tambem) com `w:noProof`
respeitado. Sem a API de verificacao do Windows, ou com o idioma ausente, tudo continua desligado,
sem erro. A verificacao nao trava a digitacao: continua o `QTimer` ocioso e a varredura em fatias
(`FATIA_S`), que agora anda pelo corpo e, depois dele, pelas partes (`Ortografia._fase`); o
resultado e' guardado pelo texto do bloco, o mesmo para qualquer documento. Texto de caixa de texto
no corpo (ainda nao aberto no dialogo) e a caixa so' de leitura nao sao verificados, e o F7 do corpo
nao entra nas caixas: so' o F7 do proprio dialogo da caixa. Prova: `tests/teste_ortografia_partes.py`
(corretor falso, cada regra com contraprova).

## (b) Texto para o README, secao "Ortografia"

Substituir, no item "Corretor ortografico" da lista de recursos, a frase sobre o F7 por:

> A aba **Revisao > Ortografia** (**F7**) vai ao proximo erro do **corpo, dos cabecalhos, dos
> rodapes e das notas** (nessa ordem, a partir de onde voce esta' e dando a volta), seleciona a
> palavra, mostra o menu e segue para o seguinte ate o menu ser fechado (Esc); a edicao passa para
> o cabecalho, o rodape ou a nota onde esta' o erro e, ao terminar, volta ao ponto de partida. O
> sublinhado e o menu de sugestoes valem tambem enquanto voce edita o **cabecalho, o rodape, uma
> nota de rodape ou de fim** e no dialogo de **Editar texto da caixa** (que tem o botao
> **Ortografia**, F7, para os erros da caixa).

Substituir o item de limites "Ortografia (0.1.36): so' o corpo do documento..." por:

> - Ortografia: sao verificados o corpo, o cabecalho, o rodape, as notas e o texto de uma caixa
>   de texto aberta para edicao; o texto de uma caixa de texto que nao esta' aberta e a caixa so'
>   de leitura nao sao verificados (o F7 do corpo nao entra nas caixas), e so' a ortografia: nao ha'
>   gramatica. O corretor e' o do Windows: sem os idiomas instalados em Configuracoes > Hora e
>   idioma, o idioma do documento nao tem sugestao. O idioma do texto vem do que o arquivo marca
>   (o `w:lang` de cada trecho, tambem no cabecalho); um arquivo em portugues que marca `en-US`
>   mostra quase tudo sublinhado (o Word faz o mesmo, a menos que detecte o idioma sozinho):
>   escolha o idioma em Arquivo > Opcoes. Um paragrafo com mais de 30 mil caracteres nao e'
>   verificado, em nenhuma parte. O cabecalho e o rodape que nao aparecem em folha nenhuma (a
>   variante de primeira pagina sem "primeira pagina diferente", por exemplo) tem o texto
>   verificado, mas o F7 nao os alcanca (nao se edita o que nao se ve).

(Respeitar os acentos do README ao colar; este arquivo esta' sem acento por ser nota de trabalho.)

## (c) Linhas para a tabela de armadilhas do CLAUDE.md

Tambem acrescentar a `Estrutura` (item "Corretor ortografico"): `Ortografia.partes()` (o corpo, os
cabecalhos e rodapes que aparecem em alguma folha, as notas), `_registrar` (liga o `contentsChange`
de cada parte; `doc._ortografia` e' o que `desenhar` procura), `Ortografia.herdar` (a caixa de
texto) e os testes em `tests/teste_ortografia_partes.py`.

```
| corretor nas partes (ortografia2) | Cada parte (cabecalho, rodape, nota) e' um QTextDocument proprio; o corretor so' os alcanca por `Ortografia._registrar(doc)` (poe `doc._ortografia = self` e liga o `contentsChange` por `weakref`: a ligacao nao pode prender o documento de um arquivo ja' fechado). A varredura e' o corpo (`_FASE_CORPO`) e depois as partes (`_FASE_PARTES`); `_pos` fica fora de None enquanto faltam partes (os testes esperam `_pos is None` para "varredura inteira"). O resultado vale por TEXTO de bloco, em qualquer documento. Quem pinta: `desenhar_faixas` e `desenhar_notas` chamam `ui_ortografia.desenhar` so' com `tela=True`; o cabecalho e o rodape ficam num pixmap por folha (`_faixas_pintadas`), que `_invalidar` limpa quando o resultado muda. |
| editar nota nao e' digitar no corpo (ortografia2) | Editar uma nota troca o catalogo no quadro raiz do corpo e dispara o `contentsChange` do corpo: `Ortografia._mudou` so' anota `_editou_em` se `painel._no_corpo()`; a palavra do caret e' por documento (`_editou_doc`). Sem isso a palavra recem-digitada na nota apareceria sublinhada (ou a do corpo sumiria). |
| F7 entre partes (ortografia2) | `percorrer` muda a edicao do painel (`sair_da_faixa`, `entrar_na_faixa(onde, folha)`, `entrar_na_nota`): de nota para cabecalho tem de passar por `sair_da_faixa` (o `entrar_na_faixa` nao limpa `_nota_ed`). A folha de cada cabecalho/rodape vem de `faixa_da_folha(onde, n)` (a primeira onde aparece; so' as que aparecem em alguma folha entram no F7). Ao concluir sem Esc a edicao volta ao ponto de partida (`_origem`/`_voltar`). `proximo_erro(desde)` continua devolvendo `(ini, fim)` so' da parte em edicao; `proximo()` e' o que atravessa as partes. |
| ortografia na caixa de texto (ortografia2) | O dialogo da caixa e' um `PainelDocumento` com a `Ortografia` dele, que nasce com o corretor do Windows e as preferencias do arquivo de configuracao: `herdar(pai.ortografia)` (corretor, ligada, idioma e o MESMO conjunto de palavras ignoradas) e `ao_carregar(documento_novo=False)` (le os estilos e o idioma, sem limpar o conjunto compartilhado). O texto da caixa fora do dialogo e' composto em outro documento so' para a pintura (`pq_opacos._documento_da_caixa`) e nao e' verificado. |
| teste das partes (ortografia2) | Em `teste_ortografia_partes.py` o rodape so' aparece com a janela alta (o corpo da folha passa de 1 000 px): `altura=1400`. Numa parte, `QTest.keyClicks` digita no caret, que ao entrar na faixa fica no INICIO: posicionar no fim antes. Offscreen sem `usar_fonte_windows()` pinta o texto como caixinhas (a onda vermelha continua); a caixa de texto precisa da fonte e de `verticalScrollBar().setValue(0)` para o sublinhado cair no recorte. A varredura com `FATIA_S = 0.0` verifica um bloco por fatia (prova o incremental) e nao pode conferir o relogio no ultimo bloco, senao nunca termina. |
```
