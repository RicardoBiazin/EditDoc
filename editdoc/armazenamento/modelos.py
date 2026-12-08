"""A pasta de modelos do usuario (0.1.43). Sem Qt.

Lista os `.dotx` de uma pasta para o dialogo "Novo a partir de modelo". So' olha nomes e
tamanhos: o conteudo de cada arquivo so' e' lido quando o usuario escolhe, pelo leitor de .docx
(com os limites da 0.1.39), como qualquer arquivo de terceiros. A pasta e' dado, nao confianca:

- so' arquivos comuns com a extensao `.dotx` (nao segue atalho de pasta nem dispositivo);
- no maximo `LIMITE_MODELOS` itens e `LIMITE_BYTES` por arquivo (um modelo gigante nao entra);
- nome com caractere de controle ou comprido demais fica de fora;
- pasta que nao existe, ou que nao da' para ler, e' uma lista vazia, nunca um erro.
"""

from __future__ import annotations

import os
import pathlib
from dataclasses import dataclass

EXTENSAO = ".dotx"
#: Quantos modelos do usuario o dialogo mostra, no maximo.
LIMITE_MODELOS = 200
#: Maior .dotx listado; o mesmo teto do "arquivo grande" do gerente.
LIMITE_BYTES = 20 * 1024 * 1024
NOME_MAXIMO = 200


@dataclass(frozen=True)
class ModeloDoUsuario:
    nome: str
    caminho: pathlib.Path
    tamanho: int


def listar(pasta) -> list[ModeloDoUsuario]:
    """Os .dotx de `pasta` (sem subpastas), em ordem alfabetica sem diferenca de caixa."""
    itens: list[ModeloDoUsuario] = []
    try:
        with os.scandir(pasta) as entradas:
            for entrada in entradas:
                if len(itens) >= LIMITE_MODELOS * 4:
                    break  # pasta enorme: nao percorre tudo so' para ordenar
                try:
                    nome = entrada.name
                    if not nome.lower().endswith(EXTENSAO) or len(nome) > NOME_MAXIMO or \
                            any(ord(c) < 32 for c in nome) or nome.startswith("~$"):
                        continue
                    if not entrada.is_file(follow_symlinks=False):
                        continue
                    tamanho = entrada.stat(follow_symlinks=False).st_size
                except OSError:
                    continue
                if tamanho <= 0 or tamanho > LIMITE_BYTES:
                    continue
                itens.append(ModeloDoUsuario(nome[:-len(EXTENSAO)], pathlib.Path(entrada.path),
                                             tamanho))
    except (OSError, ValueError):
        return []
    itens.sort(key=lambda m: (m.nome.lower(), m.nome))
    return itens[:LIMITE_MODELOS]
