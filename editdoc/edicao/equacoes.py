"""Inserir e editar equacoes (0.1.49): do texto linear ao objeto, e do objeto de volta ao texto.

A equacao e' um objeto opaco do tipo "equacao" (`modelo/documento.ObjetoOpaco`): o XML do `m:oMath`
(ou `m:oMathPara`) guardado como veio. Aqui estao as contas que nao dependem da tela:

- `objeto_do_texto`: o texto do dialogo (UnicodeMath/LaTeX simples) vira o objeto, com o OMML que
  o Word le (`formato_docx/omml.gerar`). Erro de escrita sobe como `EquacaoRecusada`, com a
  mensagem para o usuario.
- `estado_em`: a equacao do caractere e o que se pode fazer com ela. So' e' editavel a que a
  leitura estrita entende e cujo texto linear volta na mesma arvore (`modelo/equacao.editavel`):
  nada se perde sem avisar. A outra continua no documento como veio, e o motivo vai para o dialogo.
- `trocar`: o objeto do caractere pelo novo, num passo de desfazer, so' quando ja' esta' tudo
  decidido (modo, revisoes). Quem decide o que fazer com paragrafo e revisao e' o painel.

Sem Qt aqui alem do que `edicao/objetos` ja' usa.
"""

from __future__ import annotations

from dataclasses import dataclass

from editdoc.edicao import objetos as ed_objetos
from editdoc.formato_docx import omml
from editdoc.modelo import equacao as eq
from editdoc.modelo.documento import ObjetoOpaco

TIPO = "equacao"


class EquacaoRecusada(ValueError):
    """O texto nao vira equacao; a mensagem e' para o usuario."""


@dataclass(frozen=True)
class Estado:
    """O que se sabe da equacao de um caractere."""
    editavel: bool
    linear: str | None      # o texto linear (so' se editavel)
    bloco: bool             # em bloco (m:oMathPara)?
    jc: str                 # alinhamento do bloco
    motivo: str | None      # por que nao e' editavel


def eh_equacao(obj) -> bool:
    return obj is not None and getattr(obj, "tipo", None) == TIPO


def equacao_em(doc, pos: int) -> ObjetoOpaco | None:
    """O objeto de equacao do caractere em `pos`, ou None. Barato: so' olha o formato."""
    obj = ed_objetos.objeto_em(doc, pos)
    return obj if eh_equacao(obj) else None


def estado_de(obj: ObjetoOpaco) -> Estado:
    """O estado de edicao de uma equacao (a leitura vem do cache por XML)."""
    arvore, linear, motivo = omml.para_editar(obj)
    if arvore is None:
        a = omml.da_tela(obj)
        bloco = a.bloco if a is not None else obj.xml.lstrip().startswith(b"<m:oMathPara")
        return Estado(False, None, bloco, a.jc if a is not None else "center",
                      motivo or "a equação não pôde ser lida")
    return Estado(linear is not None, linear, arvore.bloco, arvore.jc, motivo)


def estado_em(doc, pos: int) -> Estado | None:
    obj = equacao_em(doc, pos)
    return estado_de(obj) if obj is not None else None


def objeto_do_texto(texto: str, bloco: bool = False, jc: str = "center") -> ObjetoOpaco:
    """O objeto de equacao do texto linear. `EquacaoRecusada` se o texto nao e' uma equacao ou se
    passa dos limites."""
    if not texto or not texto.strip():
        raise EquacaoRecusada("Escreva a equação.")
    try:
        corpo = eq.analisar(texto)
        return omml.novo_objeto(eq.Equacao(corpo, bool(bloco), jc if jc in
                                           ("left", "center", "right") else "center"))
    except eq.ErroLinear as e:
        raise EquacaoRecusada(str(e)) from None
    except omml.ErroEquacao as e:
        raise EquacaoRecusada(str(e)) from None


def previa_do_texto(texto: str, bloco: bool = False,
                    jc: str = "center") -> tuple[ObjetoOpaco | None, str | None]:
    """(objeto, None) ou (None, mensagem de erro): o que o dialogo mostra enquanto se digita."""
    try:
        return objeto_do_texto(texto, bloco, jc), None
    except EquacaoRecusada as e:
        return None, str(e)


def trocar(doc, pos: int, novo: ObjetoOpaco, juntar: bool = False) -> int:
    """Poe `novo` no lugar da equacao em `pos` (um passo de desfazer); devolve a posicao."""
    return ed_objetos.trocar(doc, pos, novo, juntar=juntar)


def texto_para_copiar(obj: ObjetoOpaco) -> str:
    """O texto da equacao para o .txt, o Markdown e a area de transferencia de texto."""
    return omml.texto_do_objeto(obj)


__all__ = ["TIPO", "EquacaoRecusada", "Estado", "eh_equacao", "equacao_em", "estado_de",
           "estado_em", "objeto_do_texto", "previa_do_texto", "trocar", "texto_para_copiar"]
