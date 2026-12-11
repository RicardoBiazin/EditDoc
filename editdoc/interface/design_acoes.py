"""Os comandos da aba Design (0.1.48): temas, cores, fontes e cor da pagina.

So' as definicoes (id, texto, dica) e a ligacao com os ganchos da janela; `comandos.py` as junta
ao registro. A logica esta' em `edicao/temas.py` e `edicao/cor_pagina.py`, e os dialogos em
`interface/design_janela.py`. Marca d'agua e Bordas da Pagina, que a aba Design tambem mostra, sao
os comandos que ja' existiam (`marca_dagua`, `marca_dagua_remover`, `bordas_pagina`): atalhos,
nenhuma logica repetida.

Nenhum destes comandos entra em `modelo/protecao.LEITURA`: todos editam o documento.
"""

from __future__ import annotations

from collections.abc import Callable

from editdoc.modelo import temas as mod

#: Cores padrao do menu Cor da Pagina (nome, "RRGGBB"), as do Word.
CORES_PADRAO = (("Vermelho escuro", "C00000"), ("Vermelho", "FF0000"), ("Laranja", "FFC000"),
                ("Amarelo", "FFFF00"), ("Verde claro", "92D050"), ("Verde", "00B050"),
                ("Azul claro", "00B0F0"), ("Azul", "0070C0"), ("Azul escuro", "002060"),
                ("Roxo", "7030A0"))
#: Os slots do tema que o menu oferece, na ordem do Word.
SLOTS_DO_MENU = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4",
                 "accent5", "accent6")

TEMA_DAS_ACOES = {f"tema_{t.chave}": t.chave for t in mod.TEMAS}
CORES_DAS_ACOES = {f"cores_{e.chave}": e.chave for e in mod.ESQUEMAS_DE_CORES}
FONTES_DAS_ACOES = {f"fontes_{p.chave}": p.chave for p in mod.PARES_DE_FONTES}
COR_PAGINA_TEMA_DAS_ACOES = {f"cor_pagina_tema_{s}": s for s in SLOTS_DO_MENU}
COR_PAGINA_PADRAO_DAS_ACOES = {f"cor_pagina_{hex_.lower()}": hex_ for _n, hex_ in CORES_PADRAO}


def definicoes() -> list[tuple[str, str, str]]:
    """(id, texto, dica) de cada comando da aba."""
    saida: list[tuple[str, str, str]] = []
    for t in mod.TEMAS:
        e, p = mod.esquema_de_cores(t.cores), mod.par_de_fontes(t.fontes)
        saida.append((f"tema_{t.chave}", t.nome,
                      f"Tema {t.nome}: cores {e.nome}, fontes {p.titulo} e {p.corpo}"))
    for e in mod.ESQUEMAS_DE_CORES:
        saida.append((f"cores_{e.chave}", e.nome, f"Esquema de cores {e.nome}: muda a cor dos "
                      "estilos e do texto que usam o tema; cor escolhida direto não muda"))
    for p in mod.PARES_DE_FONTES:
        saida.append((f"fontes_{p.chave}", p.nome, f"Fontes {p.nome}: títulos em {p.titulo} e "
                      f"corpo em {p.corpo}; fonte escolhida pelo nome não muda"))
    for slot in SLOTS_DO_MENU:
        nome = mod.NOMES_DOS_SLOTS[slot]
        saida.append((f"cor_pagina_tema_{slot}", nome,
                      f"Cor da página: {nome}, uma cor do tema (acompanha o esquema de cores)"))
    for nome, hex_ in CORES_PADRAO:
        saida.append((f"cor_pagina_{hex_.lower()}", nome, f"Cor da página: {nome}"))
    saida.append(("cor_pagina_mais", "Mais cores...",
                  "Cor da página: escolher qualquer cor"))
    saida.append(("cor_pagina_nenhuma", "Sem cor",
                  "Cor da página: tirar a cor de fundo das páginas"))
    return saida


def registrar(executores: dict, chamar: Callable) -> None:
    """Liga cada comando ao gancho da janela. `chamar(gancho, *args)` ignora gancho ausente."""
    for id_, chave in TEMA_DAS_ACOES.items():
        executores[id_] = lambda c=chave: chamar("tema", c)
    for id_, chave in CORES_DAS_ACOES.items():
        executores[id_] = lambda c=chave: chamar("tema_cores", c)
    for id_, chave in FONTES_DAS_ACOES.items():
        executores[id_] = lambda c=chave: chamar("tema_fontes", c)
    for id_, slot in COR_PAGINA_TEMA_DAS_ACOES.items():
        executores[id_] = lambda s=slot: chamar("cor_pagina_tema", s)
    for id_, hex_ in COR_PAGINA_PADRAO_DAS_ACOES.items():
        executores[id_] = lambda h=hex_: chamar("cor_pagina", h)
    executores["cor_pagina_mais"] = lambda: chamar("cor_pagina_dialogo")
    executores["cor_pagina_nenhuma"] = lambda: chamar("cor_pagina_nenhuma")
