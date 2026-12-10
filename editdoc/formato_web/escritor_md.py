"""Documento -> .md (Markdown, com tabelas e riscado do GitHub). Sem Qt.

Vai: titulos (#), negrito, italico, riscado, listas de marcadores e de numeracao (varios niveis),
tabelas simples (a primeira linha e' o cabecalho), links externos, notas (`[^n]`). Imagens NAO vao:
o Markdown nao leva os bytes, e `![descricao]()` fica no lugar, com o texto alternativo, para
marcar onde a imagem estava (e o aviso diz). Sublinhado, cor, fonte, tamanho, alinhamento,
sobrescrito e subscrito nao existem no Markdown e viram aviso.

Todo texto do documento e' escapado (`\\*`, `\\_`, `\\[`, `\\<`...): o que o autor digitou nao vira
formatacao nem HTML. Sem HTML nenhum, so' `<br>` dentro da celula de tabela.
"""

from __future__ import annotations

import re
from urllib.parse import quote

from editdoc.formato_web import comum
from editdoc.formato_web.comum import NoNota, NoParagrafo, NoTabela, Resultado, Trecho

_ESPECIAIS = re.compile(r"([\\`*_\[\]<>|~&])")
_INICIO_NUMERO = re.compile(r"^(\s*\d+)([.)])")
_ESPACO_NAS_PONTAS = re.compile(r"^(\s*)(.*?)(\s*)$", re.DOTALL)
_RECUO = "    "


def _esc(texto: str) -> str:
    return _ESPECIAIS.sub(r"\\\1", texto)


def _proteger_inicio(linha: str) -> str:
    """O que, no comeco da linha, viraria titulo, lista, citacao ou linha horizontal."""
    m = _INICIO_NUMERO.match(linha)
    if m:
        return m.group(1) + "\\" + linha[m.end(1):]
    solto = linha.lstrip()
    if solto[:1] in ("#", "-", "+", "="):
        recuo = linha[:len(linha) - len(solto)]
        return recuo + "\\" + solto
    return linha


def _destino(url: str) -> str:
    return quote(url, safe="/:?#@!$&'*+,;=%-._~")


class _Escritor:
    def __init__(self, resultado: Resultado) -> None:
        self.r = resultado
        self.coletor = resultado.coletor

    # -- trechos ---------------------------------------------------------------------------
    def _marcas(self, t: Trecho) -> tuple:
        return (t.negrito, t.italico, t.tachado, t.link)

    def _perdas(self, t: Trecho) -> None:
        if t.sublinhado:
            self.coletor.tipo("MD_FORMATACAO", "sublinhado")
        if t.cor:
            self.coletor.tipo("MD_FORMATACAO", "cor do texto")
        if t.fonte or t.tamanho_pt:
            self.coletor.tipo("MD_FORMATACAO", "fonte e tamanho")
        if t.subscrito or t.sobrescrito:
            self.coletor.tipo("MD_FORMATACAO", "sobrescrito e subscrito")

    def _texto_marcado(self, texto: str, t: Trecho) -> str:
        if not texto.strip():
            return texto
        m = _ESPACO_NAS_PONTAS.match(texto)
        antes, nucleo, depois = m.group(1), m.group(2), m.group(3)
        nucleo = _esc(nucleo)
        if t.tachado:
            nucleo = f"~~{nucleo}~~"
        if t.negrito and t.italico:
            nucleo = f"***{nucleo}***"
        elif t.negrito:
            nucleo = f"**{nucleo}**"
        elif t.italico:
            nucleo = f"*{nucleo}*"
        return antes + nucleo + depois

    def _inline(self, trechos: list[Trecho], na_celula: bool = False, no_titulo: bool = False) -> str:
        # trechos vizinhos que o Markdown nao distingue (so' sublinhado ou cor mudam) se juntam
        junto: list[Trecho] = []
        for t in trechos:
            if t.so_texto() and t.texto.strip():
                self._perdas(t)
            if junto and t.so_texto() and junto[-1].so_texto() \
                    and self._marcas(junto[-1]) == self._marcas(t):
                ant = junto[-1]
                junto[-1] = Trecho(texto=ant.texto + t.texto, negrito=ant.negrito,
                                   italico=ant.italico, tachado=ant.tachado, link=ant.link)
            else:
                junto.append(t)
        partes: list[str] = []
        for t in junto:
            if t.ancora is not None:
                continue
            if t.nota is not None:
                partes.append(f"[^{t.nota[0]}]")
                continue
            if t.imagem is not None:
                self.coletor.somar("MD_IMAGENS")
                alt = _esc((t.imagem.descricao or "").replace("\n", " ").strip())
                partes.append(f"![{alt}]()")
                continue
            texto = t.texto.replace("\t", _RECUO)
            separado = texto.split("\n")
            pedacos = [self._texto_marcado(s, t) for s in separado]
            quebra = "<br>" if na_celula else (" " if no_titulo else "\n")
            saida = quebra.join(pedacos)
            if t.link:
                if t.link.startswith("#"):
                    self.coletor.somar("MD_LINKS_INTERNOS")
                elif saida.strip():
                    saida = f"[{saida}]({_destino(t.link)})"
            partes.append(saida)
        return "".join(partes)

    def _linhas_do_paragrafo(self, no: NoParagrafo, na_celula: bool = False) -> str:
        if no.alinhamento:
            self.coletor.tipo("MD_FORMATACAO", "alinhamento do parágrafo")
        return self._inline(no.trechos, na_celula, no.titulo is not None)

    def _avisar_numeracao(self, it) -> None:
        """O Markdown numera so' com 1. 2. 3.: letras e romanos viram numeros (um aviso por nivel)."""
        chave = (it.num, it.ilvl)
        if it.ordenada and it.formato != "decimal" and chave not in self.r.niveis_avisados:
            self.r.niveis_avisados.add(chave)
            self.coletor.somar("WEB_LISTA")

    # -- blocos ----------------------------------------------------------------------------
    def blocos(self, blocos: list) -> str:
        saida: list[str] = []
        lista: list[str] = []
        pilha: list[int] = []
        raiz: list[int] = []  # o numId da lista de fora: lista nova, bloco novo

        def fecha() -> None:
            if lista:
                saida.append("\n".join(lista))
                lista.clear()
            pilha.clear()
            raiz.clear()

        for no in blocos:
            if isinstance(no, NoParagrafo) and no.item is not None:
                it = no.item
                if pilha and it.ilvl <= pilha[0] and raiz and raiz[0] != it.num:
                    fecha()
                while pilha and pilha[-1] > it.ilvl:
                    pilha.pop()
                if not pilha or pilha[-1] < it.ilvl:
                    pilha.append(it.ilvl)
                if not raiz:
                    raiz.append(it.num)
                recuo = _RECUO * (len(pilha) - 1)
                self._avisar_numeracao(it)
                marca =f"{max(int(it.valor), 0)}. " if it.ordenada else "- "
                texto = self._linhas_do_paragrafo(no)
                linhas = [_proteger_inicio(x.rstrip()) for x in texto.split("\n")]
                # a quebra de linha manual dentro do item: barra invertida no fim da linha
                linhas = [x + "\\" for x in linhas[:-1]] + linhas[-1:]
                lista.append(recuo + marca + linhas[0])
                lista.extend(recuo + " " * len(marca) + x for x in linhas[1:])
                continue
            fecha()
            if isinstance(no, NoTabela):
                saida.append(self._tabela(no))
                continue
            texto = self._linhas_do_paragrafo(no)
            if no.titulo:
                texto = re.sub(r"(#+)$", r"\\\1", texto.strip())
                saida.append("#" * no.titulo + " " + texto)
            else:
                linhas = [_proteger_inicio(x.rstrip()) for x in texto.split("\n")]
                saida.append("\\\n".join(linhas))
        fecha()
        return "\n\n".join(saida)

    # -- tabelas ---------------------------------------------------------------------------
    def _celula(self, blocos: list) -> str:
        pedacos: list[str] = []
        for b in blocos:
            if isinstance(b, NoTabela):
                for linha in b.linhas:
                    for c in linha:
                        pedacos.append(self._celula(c.blocos))
            else:
                pedacos.append(self._linhas_do_paragrafo(b, na_celula=True))
        texto = "<br>".join(p for p in pedacos if p.strip())
        return texto.replace("\n", " ").strip()

    def _tabela(self, t: NoTabela) -> str:
        if t.complexa:
            self.coletor.somar("MD_TABELAS")
        n = max(t.colunas, max((len(x) for x in t.linhas), default=0), 1)
        linhas: list[list[str]] = []
        for celulas in t.linhas:
            texto = [""] * n
            for c in celulas:  # cada celula na coluna dela: a coberta por mescla fica vazia
                if c.coluna < n:
                    texto[c.coluna] = self._celula(c.blocos)
            linhas.append(texto)
        if not linhas:
            return ""
        saida = ["| " + " | ".join(linhas[0]) + " |", "| " + " | ".join(["---"] * n) + " |"]
        saida += ["| " + " | ".join(x) + " |" for x in linhas[1:]]
        return "\n".join(saida)

    # -- notas -----------------------------------------------------------------------------
    def notas(self, notas: list[NoNota]) -> str:
        saida: list[str] = []
        for n in notas:
            textos = [self._linhas_do_paragrafo(b) for b in n.blocos if isinstance(b, NoParagrafo)]
            texto = " ".join(x.replace("\n", " ").strip() for x in textos if x.strip())
            saida.append(f"[^{n.ordem}]: {texto}".rstrip())
        return "\n".join(saida)

    def montar(self) -> str:
        partes = [self.blocos(self.r.blocos)]
        notas = self.notas(self.r.notas)
        if notas:
            partes.append(notas)
        return "\n\n".join(p for p in partes if p) + "\n"


def escrever(doc) -> tuple[bytes, list]:
    """Devolve (bytes do .md em UTF-8, avisos da exportacao). O documento nao e' alterado."""
    resultado = comum.converter(doc)
    texto = _Escritor(resultado).montar()
    return texto.encode("utf-8"), resultado.coletor.avisos()
