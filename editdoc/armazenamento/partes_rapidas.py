"""A galeria de Partes Rapidas do usuario (0.1.48): `partes_rapidas.json` na pasta de dados do
aplicativo (a do `config.json`). Sem Qt.

Ler: arquivo que nao existe, nao e' arquivo comum, passa de `LIMITE_ARQUIVO` ou nao e' JSON valido
da forma esperada e' uma galeria vazia (com aviso no log), nunca um erro. Gravar: arquivo novo e,
so' depois, a troca (queda de energia no meio nao deixa a galeria pela metade), como o config.
"""

from __future__ import annotations

import os
import pathlib

from editdoc import log_interno
from editdoc.modelo import autotexto

log = log_interno.obter(__name__)

NOME_DO_ARQUIVO = "partes_rapidas.json"


def caminho() -> pathlib.Path:
    return log_interno.pasta() / NOME_DO_ARQUIVO


def carregar() -> list[autotexto.Parte]:
    alvo = caminho()
    try:
        if not alvo.is_file():
            return []
        if alvo.stat().st_size > autotexto.LIMITE_ARQUIVO:
            log.warning("%s grande demais (%d bytes): galeria vazia", alvo.name, alvo.stat().st_size)
            return []
        dados = alvo.read_bytes()
    except OSError as erro:
        log.warning("%s ilegivel (%s): galeria vazia", alvo.name, erro)
        return []
    return autotexto.lista_de_json(dados)


def gravar(partes: list[autotexto.Parte]) -> None:
    """Grava a galeria inteira. Levanta OSError se nao der (quem chama avisa o usuario)."""
    texto = autotexto.json_da_lista(partes)
    if len(texto.encode("utf-8")) > autotexto.LIMITE_ARQUIVO:
        raise OSError("A galeria de Partes Rápidas ficaria grande demais.")
    alvo = caminho()
    novo = alvo.with_name(alvo.name + ".novo")
    novo.write_bytes(texto.encode("utf-8"))
    os.replace(novo, alvo)
