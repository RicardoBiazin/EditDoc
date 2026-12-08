"""Avisos do .odt: o que nao foi convertido, ao abrir, e o que nao foi exportado. Sem Qt.

Regra de sempre: nada se perde em silencio. O que o leitor ou o escritor nao entende vira aviso,
com a contagem. Usa o `Aviso` do leitor de .docx, entao a faixa amarela, a lista de objetos
preservados e a recuperacao funcionam sem mudanca.

Ao ABRIR um .odt, `perde_ao_salvar` diz que aquilo nao esta' no documento aberto e portanto nao
vai para o .docx que o Salvar grava. Ao EXPORTAR, o mesmo campo diz que o .odt gravado nao tem
aquilo (a janela mostra a lista depois de gravar).
"""

from __future__ import annotations

from editdoc.formato_docx import avisos as av_docx
from editdoc.formato_docx.avisos import Aviso


def _p(n: int, singular: str, plural: str) -> str:
    return singular if n == 1 else plural


#: codigo -> (funcao (n, detalhe) -> texto, perde). Texto em pt-BR, com acentos.
CATALOGO: dict[str, tuple] = {
    # -- ao abrir ----------------------------------------------------------------------------
    "ODT_IMPORTADO": (
        lambda n, d: "Este documento veio de um arquivo OpenDocument (.odt) e foi convertido. Ao "
                     "salvar, o EditDoc grava um arquivo .docx novo; o .odt original não é "
                     "alterado.",
        False),
    "ODT_FORMATACAO": (
        lambda n, d: "Formatação do .odt que o EditDoc não converte e que não vai para o .docx: "
                     f"{d}.",
        True),
    "ODT_CAIXAS": (
        lambda n, d: f"{n} {_p(n, 'caixa de texto ou quadro do .odt não foi convertido', 'caixas de texto ou quadros do .odt não foram convertidos')}, "
                     "e o texto de dentro não aparece.",
        True),
    "ODT_FORMAS": (
        lambda n, d: f"{n} {_p(n, 'forma, desenho ou objeto incorporado (gráfico, fórmula...) do .odt não foi convertido', 'formas, desenhos ou objetos incorporados (gráficos, fórmulas...) do .odt não foram convertidos')}.",
        True),
    "ODT_IMAGEM": (
        lambda n, d: f"{n} {_p(n, 'imagem do .odt não pôde ser carregada', 'imagens do .odt não puderam ser carregadas')} "
                     "(vinculada a arquivo externo, ausente, danificada, em formato que o EditDoc "
                     "não lê ou acima dos limites).",
        True),
    "ODT_IMAGEM_ANCORADA": (
        lambda n, d: f"{n} {_p(n, 'imagem ancorada à página ou ao parágrafo virou imagem na linha do texto', 'imagens ancoradas à página ou ao parágrafo viraram imagens na linha do texto')}; "
                     "a posição original se perde.",
        True),
    "ODT_CAMPOS": (
        lambda n, d: f"{n} {_p(n, 'campo do .odt (data, título, referência...) virou texto fixo', 'campos do .odt (data, título, referência...) viraram texto fixo')}.",
        True),
    "ODT_COMENTARIOS": (
        lambda n, d: f"{n} {_p(n, 'comentário do .odt não foi convertido', 'comentários do .odt não foram convertidos')}.",
        True),
    "ODT_REVISOES": (
        lambda n, d: f"O .odt tinha {n} {_p(n, 'alteração controlada', 'alterações controladas')}: "
                     "todas foram aceitas, e o texto excluído não aparece.",
        True),
    "ODT_INDICE": (
        lambda n, d: f"{n} {_p(n, 'índice ou sumário do .odt virou texto comum', 'índices ou sumários do .odt viraram texto comum')}, "
                     "sem atualização automática.",
        True),
    "ODT_NOTAS": (
        lambda n, d: f"{n} {_p(n, 'nota de rodapé ou de fim do .odt não pôde ser convertida', 'notas de rodapé ou de fim do .odt não puderam ser convertidas')} "
                     "(dentro de cabeçalho, rodapé ou de outra nota, ou acima dos limites).",
        True),
    "ODT_MACROS": (
        lambda n, d: "O arquivo tem macros ou scripts. Eles nunca são executados e não são copiados.",
        True),
    "ODT_LISTA": (
        lambda n, d: f"{n} {_p(n, 'nível de lista usa um formato de numeração que o EditDoc aproxima', 'níveis de lista usam formatos de numeração que o EditDoc aproxima')}.",
        True),
    "ODT_ELEMENTOS": (
        lambda n, d: f"{n} {_p(n, 'elemento do .odt não reconhecido foi ignorado', 'elementos do .odt não reconhecidos foram ignorados')}.",
        True),
    "ODT_PAPEL": (
        lambda n, d: "O papel ou as margens do .odt não cabem numa página útil. O documento fica "
                     "com o papel A4 e as margens padrão.",
        True),
    # -- ao exportar -------------------------------------------------------------------------
    "ODT_EXP_OBJETOS": (
        lambda n, d: f"{n} {_p(n, 'objeto (caixa de texto, forma, gráfico, equação ou imagem flutuante) não foi exportado', 'objetos (caixas de texto, formas, gráficos, equações ou imagens flutuantes) não foram exportados')}.",
        True),
    "ODT_EXP_COMENTARIOS": (
        lambda n, d: f"{n} {_p(n, 'comentário não foi exportado', 'comentários não foram exportados')}.",
        True),
    "ODT_EXP_REVISOES": (
        lambda n, d: f"{n} {_p(n, 'trecho com alteração controlada foi exportado', 'trechos com alterações controladas foram exportados')} "
                     "como se todas as alterações tivessem sido aceitas: o texto excluído fica de fora.",
        True),
    "ODT_EXP_CAMPOS": (
        lambda n, d: f"{n} {_p(n, 'campo (sumário, data, referência...) virou texto fixo', 'campos (sumário, data, referência...) viraram texto fixo')}; "
                     "o número de página continua automático.",
        True),
    "ODT_EXP_SECOES": (
        lambda n, d: f"{n} {_p(n, 'quebra de seção virou quebra de página', 'quebras de seção viraram quebras de página')}: o papel, as "
                     "margens e os cabeçalhos da última seção valem para o documento inteiro.",
        True),
    "ODT_EXP_COLUNAS": (
        lambda n, d: "O texto em colunas não foi exportado: o .odt sai com uma coluna só.",
        True),
    "ODT_EXP_FORMATACAO": (
        lambda n, d: f"Formatação do documento que o .odt exportado não leva: {d}.",
        True),
    "ODT_EXP_LISTA": (
        lambda n, d: f"{n} {_p(n, 'nível de lista usa um formato de numeração que o .odt aproxima', 'níveis de lista usam formatos de numeração que o .odt aproxima')}.",
        True),
    "ODT_EXP_CONTROLE": (
        lambda n, d: f"{n} {_p(n, 'caractere de controle inválido foi removido', 'caracteres de controle inválidos foram removidos')} do texto.",
        True),
    "ODT_EXP_NOTAS": (
        lambda n, d: f"{n} {_p(n, 'nota de rodapé ou de fim não foi exportada', 'notas de rodapé ou de fim não foram exportadas')} "
                     "(a referência está fora do corpo do texto).",
        True),
}


def construir(codigo: str, contagem: int, detalhe: str = "") -> Aviso:
    if codigo in CATALOGO:
        modelo, perde = CATALOGO[codigo]
        return Aviso(codigo=codigo, texto=modelo(contagem, detalhe), contagem=contagem,
                     perde_ao_salvar=perde)
    return av_docx.construir(codigo, contagem)


class Coletor:
    """Soma as ocorrencias por codigo, na ordem em que apareceram. Os codigos do leitor de .docx
    (TABELA, HIPERLINK...) tambem valem. `kinds`: o que `ODT_FORMATACAO` lista (sem repeticao)."""

    def __init__(self) -> None:
        self._contagens: dict[str, int] = {}
        self._tipos: dict[str, list[str]] = {}

    def somar(self, codigo: str, n: int = 1) -> None:
        if codigo not in CATALOGO and codigo not in av_docx.CATALOGO:
            raise KeyError(f"aviso sem texto no catalogo: {codigo}")
        self._contagens[codigo] = self._contagens.get(codigo, 0) + n

    def tipo(self, codigo: str, rotulo: str) -> None:
        """Registra um tipo de formatacao nao convertida (aparece uma vez na lista)."""
        lista = self._tipos.setdefault(codigo, [])
        if rotulo not in lista:
            lista.append(rotulo)
            self._contagens[codigo] = len(lista)

    def contagem(self, codigo: str) -> int:
        return self._contagens.get(codigo, 0)

    def avisos(self) -> list[Aviso]:
        saida = []
        for codigo, n in self._contagens.items():
            if n <= 0:
                continue
            detalhe = ", ".join(self._tipos.get(codigo, []))
            saida.append(construir(codigo, n, detalhe))
        return saida
