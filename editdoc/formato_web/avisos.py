"""Avisos da exportacao para HTML e Markdown: o que o arquivo gerado nao leva. Sem Qt.

Mesma regra do .odt: nada se perde em silencio. Usa o `Aviso` do leitor de .docx, entao a lista que
a janela mostra depois de gravar e' a mesma dos outros formatos de exportacao.
"""

from __future__ import annotations

from editdoc.formato_docx.avisos import Aviso


def _p(n: int, singular: str, plural: str) -> str:
    return singular if n == 1 else plural


#: codigo -> funcao (n, detalhe) -> texto, em pt-BR com acentos. Todos perdem algo.
CATALOGO: dict[str, object] = {
    # -- os dois formatos --------------------------------------------------------------------
    "WEB_OBJETOS": lambda n, d: (
        f"{n} {_p(n, 'objeto (caixa de texto, forma, gráfico, equação ou imagem flutuante) não foi exportado', 'objetos (caixas de texto, formas, gráficos, equações ou imagens flutuantes) não foram exportados')}."),
    "WEB_COMENTARIOS": lambda n, d: (
        f"{n} {_p(n, 'comentário não foi exportado', 'comentários não foram exportados')}."),
    "WEB_REVISOES": lambda n, d: (
        f"{n} {_p(n, 'trecho excluído com o controle de alterações ficou de fora', 'trechos excluídos com o controle de alterações ficaram de fora')}; "
        "o resto foi exportado como se todas as alterações tivessem sido aceitas."),
    "WEB_CAMPOS": lambda n, d: (
        f"{n} {_p(n, 'campo (sumário, data, referência...) virou texto fixo', 'campos (sumário, data, referência...) viraram texto fixo')}."),
    "WEB_CABECALHO": lambda n, d: (
        "O cabeçalho e o rodapé do documento não foram exportados."),
    "WEB_PAGINAS": lambda n, d: (
        f"{n} {_p(n, 'quebra de página ou de seção não existe', 'quebras de página ou de seção não existem')} "
        "no formato e foi ignorada: a página, o papel e as margens não são exportados."),
    "WEB_COLUNAS": lambda n, d: (
        "O texto em colunas foi exportado em uma coluna só."),
    "WEB_FORMATACAO": lambda n, d: (
        f"Formatação do documento que o arquivo exportado não leva: {d}."),
    "WEB_CONTROLE": lambda n, d: (
        f"{n} {_p(n, 'caractere de controle inválido foi removido', 'caracteres de controle inválidos foram removidos')} do texto."),
    "WEB_LINKS": lambda n, d: (
        f"{n} {_p(n, 'link foi exportado só como texto', 'links foram exportados só como texto')}: o endereço não é "
        "http, https, e-mail ou telefone, e um endereço desconhecido pode abrir um arquivo ou "
        "rodar código."),
    "WEB_LISTA": lambda n, d: (
        f"{n} {_p(n, 'nível de lista usa um formato de numeração que o arquivo aproxima', 'níveis de lista usam formatos de numeração que o arquivo aproxima')} "
        "(numeração em letras, romanos, vários níveis ou texto próprio)."),
    # -- so' o Markdown ------------------------------------------------------------------------
    "MD_IMAGENS": lambda n, d: (
        f"{n} {_p(n, 'imagem não foi exportada', 'imagens não foram exportadas')}: o Markdown não leva a imagem. "
        "No lugar ficou ![descrição]() com o texto alternativo, para marcar onde ela estava. "
        "Para levar as imagens, use Exportar > Página da web."),
    "MD_TABELAS": lambda n, d: (
        f"{n} {_p(n, 'tabela foi simplificada', 'tabelas foram simplificadas')}: o Markdown não tem células mescladas nem tabela dentro de tabela. "
        "A primeira linha virou o cabeçalho."),
    "MD_LINKS_INTERNOS": lambda n, d: (
        f"{n} {_p(n, 'link para outro ponto do documento virou texto', 'links para outros pontos do documento viraram texto')}."),
    "MD_FORMATACAO": lambda n, d: (
        f"Formatação que o Markdown não leva e que ficou de fora: {d}."),
}


def construir(codigo: str, contagem: int, detalhe: str = "") -> Aviso:
    return Aviso(codigo=codigo, texto=CATALOGO[codigo](contagem, detalhe), contagem=contagem,
                 perde_ao_salvar=True)


class Coletor:
    """Soma as ocorrencias por codigo, na ordem em que apareceram. `tipo` registra o nome de uma
    formatacao perdida (aparece uma vez na lista)."""

    def __init__(self) -> None:
        self._contagens: dict[str, int] = {}
        self._tipos: dict[str, list[str]] = {}

    def somar(self, codigo: str, n: int = 1) -> None:
        if codigo not in CATALOGO:
            raise KeyError(f"aviso sem texto no catalogo: {codigo}")
        self._contagens[codigo] = self._contagens.get(codigo, 0) + n

    def tipo(self, codigo: str, rotulo: str) -> None:
        lista = self._tipos.setdefault(codigo, [])
        if rotulo not in lista:
            lista.append(rotulo)
            self._contagens[codigo] = len(lista)

    def contagem(self, codigo: str) -> int:
        return self._contagens.get(codigo, 0)

    def avisos(self) -> list[Aviso]:
        saida = []
        for codigo, n in self._contagens.items():
            if n > 0:
                saida.append(construir(codigo, n, ", ".join(self._tipos.get(codigo, []))))
        return saida
