"""Avisos do .rtf: o que nao foi convertido, ao abrir, e o que nao foi exportado. Sem Qt.

Regra de sempre: nada se perde em silencio. O que o leitor ou o escritor nao entende vira aviso,
com a contagem. Usa o `Aviso` do leitor de .docx, entao a faixa amarela, a lista de objetos
preservados e a recuperacao funcionam sem mudanca.

Ao ABRIR um .rtf, `perde_ao_salvar` diz que aquilo nao esta' no documento aberto e portanto nao
vai para o .docx que o Salvar grava. Ao EXPORTAR, o mesmo campo diz que o .rtf gravado nao tem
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
    "RTF_IMPORTADO": (
        lambda n, d: "Este documento veio de um arquivo Rich Text Format (.rtf) e foi convertido. "
                     "Ao salvar, o EditDoc grava um arquivo .docx novo; o .rtf original não é "
                     "alterado.",
        False),
    "RTF_FORMATACAO": (
        lambda n, d: "Formatação do .rtf que o EditDoc não converte e que não vai para o .docx: "
                     f"{d}.",
        True),
    "RTF_OBJETOS": (
        lambda n, d: f"{n} {_p(n, 'objeto incorporado, forma ou desenho do .rtf não foi convertido', 'objetos incorporados, formas ou desenhos do .rtf não foram convertidos')}. "
                     "Objetos incorporados (OLE) nunca são executados nem abertos.",
        True),
    "RTF_IMAGEM": (
        lambda n, d: f"{n} {_p(n, 'imagem do .rtf não pôde ser convertida', 'imagens do .rtf não puderam ser convertidas')} "
                     "(formato que o EditDoc não lê, como EMF, WMF ou bitmap do Windows, "
                     "danificada ou acima dos limites).",
        True),
    "RTF_NOTAS": (
        lambda n, d: f"{n} {_p(n, 'nota de rodapé ou de fim do .rtf não foi convertida', 'notas de rodapé ou de fim do .rtf não foram convertidas')}, "
                     "e o texto delas não aparece.",
        True),
    "RTF_COMENTARIOS": (
        lambda n, d: f"{n} {_p(n, 'comentário do .rtf não foi convertido', 'comentários do .rtf não foram convertidos')}.",
        True),
    "RTF_REVISOES": (
        lambda n, d: f"O .rtf tinha {n} {_p(n, 'trecho excluído com o controle de alterações', 'trechos excluídos com o controle de alterações')}: "
                     "os trechos excluídos não aparecem, e o resto foi lido como se todas as "
                     "alterações tivessem sido aceitas.",
        True),
    "RTF_CAMPOS": (
        lambda n, d: f"{n} {_p(n, 'campo do .rtf (data, referência, sumário...) virou texto fixo', 'campos do .rtf (data, referência, sumário...) viraram texto fixo')}.",
        True),
    "RTF_SECOES": (
        lambda n, d: f"O .rtf tem {n} {_p(n, 'quebra de seção', 'quebras de seção')}: "
                     "elas viraram quebras de página, e o papel, as margens e os cabeçalhos da "
                     "última seção valem para o documento inteiro.",
        True),
    "RTF_COLUNAS": (
        lambda n, d: "O texto em colunas do .rtf foi aberto em uma coluna só.",
        True),
    "RTF_TABELA_ANINHADA": (
        lambda n, d: f"{n} {_p(n, 'tabela dentro de tabela do .rtf virou parágrafos', 'tabelas dentro de tabelas do .rtf viraram parágrafos')} "
                     "na célula de fora.",
        True),
    "RTF_LISTA": (
        lambda n, d: f"{n} {_p(n, 'nível de lista usa um formato de numeração que o EditDoc aproxima', 'níveis de lista usam formatos de numeração que o EditDoc aproxima')}.",
        True),
    "RTF_EXTERNO": (
        lambda n, d: "O .rtf aponta para um modelo, uma fonte de dados ou um arquivo externo. A "
                     "referência foi ignorada: o EditDoc nunca abre o que o arquivo manda abrir.",
        True),
    "RTF_PAPEL": (
        lambda n, d: "O papel ou as margens do .rtf não cabem numa página útil. O documento fica "
                     "com o papel A4 e as margens padrão.",
        True),
    "RTF_TRUNCADO": (
        lambda n, d: "O arquivo .rtf termina antes do fim (há grupos sem fechar, ou fechos a "
                     "mais). Foi lido o que deu: o final do documento pode estar faltando.",
        True),
    "RTF_CODIFICACAO": (
        lambda n, d: f"{n} {_p(n, 'caractere do .rtf está numa codificação que o EditDoc não conhece e foi trocado por \"?\"', 'caracteres do .rtf estão numa codificação que o EditDoc não conhece e foram trocados por \"?\"')}.",
        True),
    "RTF_ELEMENTOS": (
        lambda n, d: f"{n} {_p(n, 'elemento do .rtf fora dos limites (palavra de controle ou número grande demais) foi ignorado', 'elementos do .rtf fora dos limites (palavras de controle ou números grandes demais) foram ignorados')}.",
        True),
    # -- ao exportar -------------------------------------------------------------------------
    "RTF_EXP_OBJETOS": (
        lambda n, d: f"{n} {_p(n, 'objeto (caixa de texto, forma, gráfico, equação ou imagem flutuante) não foi exportado', 'objetos (caixas de texto, formas, gráficos, equações ou imagens flutuantes) não foram exportados')}.",
        True),
    "RTF_EXP_IMAGENS": (
        lambda n, d: f"{n} {_p(n, 'imagem não foi exportada', 'imagens não foram exportadas')}: o .rtf leva só imagens PNG e JPEG, e "
                     "a imagem está em outro formato.",
        True),
    "RTF_EXP_COMENTARIOS": (
        lambda n, d: f"{n} {_p(n, 'comentário não foi exportado', 'comentários não foram exportados')}.",
        True),
    "RTF_EXP_REVISOES": (
        lambda n, d: f"{n} {_p(n, 'trecho com alteração controlada foi exportado', 'trechos com alterações controladas foram exportados')} "
                     "como se todas as alterações tivessem sido aceitas: o texto excluído fica de fora.",
        True),
    "RTF_EXP_CAMPOS": (
        lambda n, d: f"{n} {_p(n, 'campo (sumário, data, referência...) virou texto fixo', 'campos (sumário, data, referência...) viraram texto fixo')}; "
                     "o número de página continua automático.",
        True),
    "RTF_EXP_NOTAS": (
        lambda n, d: f"{n} {_p(n, 'nota de rodapé ou de fim não foi exportada', 'notas de rodapé ou de fim não foram exportadas')}: "
                     "o texto delas não aparece no .rtf.",
        True),
    "RTF_EXP_SECOES": (
        lambda n, d: f"{n} {_p(n, 'quebra de seção virou quebra de página', 'quebras de seção viraram quebras de página')}: o papel, as "
                     "margens e os cabeçalhos da última seção valem para o documento inteiro.",
        True),
    "RTF_EXP_COLUNAS": (
        lambda n, d: "O texto em colunas não foi exportado: o .rtf sai com uma coluna só.",
        True),
    "RTF_EXP_TABELA_ANINHADA": (
        lambda n, d: f"{n} {_p(n, 'tabela dentro de tabela virou parágrafos', 'tabelas dentro de tabelas viraram parágrafos')} "
                     "na célula de fora.",
        True),
    "RTF_EXP_FORMATACAO": (
        lambda n, d: f"Formatação do documento que o .rtf exportado não leva: {d}.",
        True),
    "RTF_EXP_LISTA": (
        lambda n, d: f"{n} {_p(n, 'nível de lista usa um formato de numeração que o .rtf aproxima', 'níveis de lista usam formatos de numeração que o .rtf aproxima')}.",
        True),
    "RTF_EXP_CONTROLE": (
        lambda n, d: f"{n} {_p(n, 'caractere de controle inválido foi removido', 'caracteres de controle inválidos foram removidos')} do texto.",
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
    (TABELA, IMAGEM_GRANDE...) tambem valem. `tipo`: o que `RTF_FORMATACAO` e `RTF_EXP_FORMATACAO`
    listam (sem repeticao)."""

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
