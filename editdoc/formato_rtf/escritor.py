"""Documento -> bytes de .rtf (Rich Text Format 1.9). Sem Qt, sem lxml.

A saida e' ASCII puro: tudo que nao e' ASCII visivel vai como `\\uN?` (Unicode, com `?` de reserva
para os leitores antigos), `\\`, `{` e `}` sao escapados, e a tabulacao e a quebra de linha sao
`\\tab` e `\\line`. Estrutura: `{\\rtf1\\ansi...` com a tabela de fontes, a de cores, a folha de estilos,
as listas (`\\listtable` e `\\listoverridetable`), `\\info`, o papel e as margens, cabecalho e rodape
(`\\header`, `\\headerf`, `\\headerl`, `\\footer`...), e o corpo.

O que vai: paragrafos (estilo, alinhamento, recuos, espacamento antes, depois e entre linhas, quebra
de pagina antes, nivel de estrutura), negrito, italico, sublinhado, tachado, sobrescrito, subscrito,
cor, fonte e tamanho (sempre a formatacao EFETIVA, a do estilo mais a direta, como o Word faz),
listas de marcadores e de numeracao (varios niveis, reinicio), tabelas (grade, mescla horizontal e
vertical, bordas, fundo, alinhamento vertical, altura de linha, linha de cabecalho), imagens PNG e
JPEG, hiperlinks (campo HYPERLINK), marcadores, PAGE e NUMPAGES como campos, quebra de pagina,
cabecalho e rodape (padrao, primeira pagina e paginas pares), papel e margens, titulo, autor e datas.

O que NAO vai fica nos avisos devolvidos junto (`avisos.py`), nunca em silencio: objetos opacos
(caixa de texto, forma, grafico, equacao, imagem flutuante), imagens que nao sao PNG nem JPEG,
comentarios, notas de rodape e de fim, alteracoes controladas (vao aceitas), campos alem de PAGE e
NUMPAGES (viram o texto que mostravam), secoes (viram quebras de pagina), colunas, tabela dentro de
tabela (vira paragrafos na celula de fora) e a formatacao avancada que o modelo guarda so' como XML
do Word.
"""

from __future__ import annotations

import datetime as _dt
import re
from dataclasses import replace

from editdoc import VERSAO
from editdoc.formato_docx.escritor import texto_gravavel
from editdoc.formato_odt.escritor import _EXTRAS_PAR, _EXTRAS_RUN, _NOME_ELEMENTO
from editdoc.formato_rtf import avisos as av
from editdoc.modelo import notas as mod_notas
from editdoc.modelo import numeracao as mod_numeracao
from editdoc.modelo.documento import (Bloco, CARACTERE_OBJETO, Celula, Documento, Imagem,
                                      MarcaCampo, MarcaComentario, MarcaConteudo, Marcador,
                                      MarcaMovimento, MarcaNota, MarcaQuebra, Paragrafo, Run,
                                      Tabela, bordas_padrao, normalizar)
from editdoc.modelo.estilos import (CAMPOS_PARAGRAFO, Estilo, Estilos, catalogo_sem_catalogo,
                                    nivel_de_titulo)
from editdoc.modelo.numeracao import NIVEIS, Nivel, lista_efetiva, recuos_do_nivel
from editdoc.modelo.pagina import Pagina
from editdoc.modelo.texto_plano import run_da_equacao

_PADRAO_PAGINA = Pagina()
_HEX6 = re.compile(r"[0-9A-Fa-f]{6}")
_ESPECIAL = re.compile(r"[\\{}\x00-\x1f\x7f-\U0010ffff]")
_FORMATO_NUMERO = {"decimal": 0, "upperRoman": 1, "lowerRoman": 2, "upperLetter": 3,
                   "lowerLetter": 4, "ordinal": 5, "cardinalText": 6, "ordinalText": 7,
                   "decimalFullWidth": 14, "decimalEnclosedCircle": 18, "decimalZero": 22,
                   "bullet": 23, "none": 255}
_ALINHAMENTO = {"esquerda": "\\ql", "centro": "\\qc", "direita": "\\qr", "justificado": "\\qj"}
_ESTILO_BORDA = {"simples": "\\brdrs", "dupla": "\\brdrdb", "pontilhada": "\\brdrdot",
                 "tracejada": "\\brdrdash", "nenhuma": "\\brdrnil"}
_VALIGN = {"topo": "\\clvertalt", "centro": "\\clvertalc", "base": "\\clvertalb"}
#: Nome de fonte que e' de simbolos: o Word grava `\fcharset2` para elas.
_FONTES_DE_SIMBOLO = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings"}
#: Tamanhos que o RTF aceita sem estourar (meio-ponto) e margens em twips.
_FS_MAXIMO = 3276
_NOME_MARCADOR = re.compile(r"[^A-Za-z0-9_]")


def _sinal16(o: int) -> int:
    return o - 65536 if o > 32767 else o


def _troca(m: re.Match) -> str:
    c = m.group()
    if c in "\\{}":
        return "\\" + c
    if c == "\t":
        return "\\tab "
    if c in "\n\u2028":
        return "\\line "
    if c == "\u00a0":
        return "\\~"
    if c == "\u00ad":
        return "\\-"
    if c == "\u2011":
        return "\\_"
    o = ord(c)
    if o < 0x20 or o == 0x7F:
        return ""
    if o <= 0xFFFF:
        return f"\\u{_sinal16(o)}?"
    o -= 0x10000  # par substituto: duas palavras \\u, cada uma com o seu `?`
    return f"\\u{_sinal16(0xD800 + (o >> 10))}?\\u{_sinal16(0xDC00 + (o & 0x3FF))}?"


def esc(texto: str) -> str:
    """Texto -> trecho de RTF em ASCII. Tudo que nao e' ASCII visivel vira `\\uN?`."""
    return _ESPECIAL.sub(_troca, texto)


def _nome_limpo(nome: str) -> str:
    """Nome de fonte ou de estilo: sem `;`, chaves, barra e controles (o `;` termina o nome)."""
    limpo = re.sub(r"[;{}\\\x00-\x1f\x7f]", "", nome).strip()[:80]
    return limpo


class _Escritor:
    def __init__(self, doc: Documento, agora: str) -> None:
        self.doc = doc
        self.agora = agora
        self.estilos: Estilos = doc.estilos if doc.estilos is not None else catalogo_sem_catalogo()
        self.numeracao = doc.numeracao
        self.coletor = av.Coletor()
        self.rotulos = mod_numeracao.rotulos_do_documento(doc)
        self.fontes: dict[str, int] = {}
        self.cores: dict[str, int] = {}
        padrao = self.estilos.padrao_caractere.get("fonte") or "Times New Roman"
        self._fonte(padrao)
        self.fonte_padrao = _nome_limpo(padrao) or "Times New Roman"
        self.tam_padrao = self.estilos.padrao_caractere.get("tamanho_meio_pt") or 20
        self.estilos_par: dict[str, int] = {}
        self.estilos_car: dict[str, int] = {}
        self._ordem_estilos: list[tuple[str, str]] = []  # (tipo, sid)
        self.nomes_marcador: dict[str, str] = {}
        self.em_tabela = False
        self.quebra_pendente = False
        self.no_corpo = True
        self.listas: dict[int, int] = {}  # numId -> numero do \ls
        self.abstratas: dict[int, int] = {}  # id da abstrata -> \listid
        self.instancias_usadas: list[int] = []
        self.imagens = 0
        self._bases: dict = {}

    # -- tabelas de fontes, de cores e de estilos --------------------------------------------
    def _fonte(self, nome: str) -> int:
        limpo = _nome_limpo(nome) or "Times New Roman"
        if limpo not in self.fontes:
            self.fontes[limpo] = len(self.fontes)
        return self.fontes[limpo]

    def _cor(self, hex_: str | None) -> int:
        """Indice na tabela de cores (1 em diante; 0 e' a automatica). Cor invalida: 0."""
        if not hex_ or not _HEX6.fullmatch(hex_):
            return 0
        chave = hex_.upper()
        if chave not in self.cores:
            self.cores[chave] = len(self.cores) + 1
        return self.cores[chave]

    def _numero_do_estilo(self, sid: str | None, tipo: str) -> int | None:
        """Numero do estilo na folha de estilos, ou None (estilo padrao, ausente ou de outro tipo)."""
        if sid is None:
            return None
        e = self.estilos.itens.get(sid)
        if e is None or e.tipo != tipo or e.virtual:
            return None
        if tipo == "paragrafo" and sid == self.estilos.id_padrao():
            return None
        tabela = self.estilos_par if tipo == "paragrafo" else self.estilos_car
        padrao = self.estilos.id_padrao() if tipo == "paragrafo" else None
        # A cadeia do proprio estilo para a raiz; a raiz entra primeiro na folha de estilos.
        for x in reversed(self.estilos.cadeia(sid)):
            if x.tipo != tipo or x.virtual or x.id == padrao or x.id in tabela:
                continue
            tabela[x.id] = len(self.estilos_par) + len(self.estilos_car) + 1
            self._ordem_estilos.append((tipo, x.id))
        return tabela.get(sid)

    # -- formatacao efetiva ---------------------------------------------------------------------
    def _base_car(self, sid_par: str | None, sid_car: str | None) -> dict:
        chave = (sid_par, sid_car)
        if chave not in self._bases:
            base = dict(self.estilos.padrao_caractere)
            base.update(self.estilos.base_de_caractere(sid_par or self.estilos.id_padrao(), sid_car))
            self._bases[chave] = base
        return dict(self._bases[chave])

    def _props_car(self, ef: dict, base: dict | None) -> str:
        """Palavras de controle da formatacao de caractere `ef` (efetiva). Com `base`, so' o que
        difere dela (o resto vem do paragrafo); sem `base`, tudo (o que o paragrafo declara).
        Termina em espaco quando ha' alguma, para o texto nao colar na ultima palavra."""
        s: list[str] = []

        def liga(chave: str, ligar: str, desligar: str) -> None:
            v = bool(ef.get(chave))
            if base is None:
                if v:
                    s.append(ligar)
            elif v != bool(base.get(chave)):
                s.append(ligar if v else desligar)
        liga("negrito", "\\b", "\\b0")
        liga("italico", "\\i", "\\i0")
        liga("sublinhado", "\\ul", "\\ulnone")
        liga("tachado", "\\strike", "\\strike0")
        pos = "super" if ef.get("sobrescrito") else "sub" if ef.get("subscrito") else None
        pos_base = None if base is None else (
            "super" if base.get("sobrescrito") else "sub" if base.get("subscrito") else None)
        if pos != pos_base and (base is not None or pos is not None):
            if pos is None:
                s.append("\\nosupersub")
            else:
                if pos_base is not None:
                    s.append("\\nosupersub")
                s.append("\\" + pos)
        fonte = ef.get("fonte") or self.fonte_padrao
        fonte_base = (base.get("fonte") or self.fonte_padrao) if base is not None else None
        if base is None or fonte != fonte_base:
            s.append(f"\\f{self._fonte(fonte)}")
        tam = ef.get("tamanho_meio_pt") or self.tam_padrao
        tam_base = (base.get("tamanho_meio_pt") or self.tam_padrao) if base is not None else None
        if base is None or tam != tam_base:
            s.append(f"\\fs{min(max(int(tam), 1), _FS_MAXIMO)}")
        cor = (ef.get("cor_hex") or "").upper() or None
        cor_base = ((base.get("cor_hex") or "").upper() or None) if base is not None else None
        if cor != cor_base or (base is None and cor):
            s.append(f"\\cf{self._cor(cor)}")
        return "".join(s) + (" " if s else "")

    def _props_par(self, d: dict, com_nivel: bool) -> str:
        s: list[str] = []
        s.append(_ALINHAMENTO.get(d.get("alinhamento") or "esquerda", "\\ql"))
        for chave, palavra in (("recuo_esquerdo_tw", "\\li"), ("recuo_direito_tw", "\\ri"),
                               ("recuo_primeira_linha_tw", "\\fi"), ("espaco_antes_tw", "\\sb"),
                               ("espaco_depois_tw", "\\sa")):
            v = d.get(chave)
            if v is not None:
                s.append(f"{palavra}{int(v)}")
        pct = d.get("espacamento_linha_pct")
        if pct is not None:
            s.append(f"\\sl{round(int(pct) * 240 / 100)}\\slmult1")
        if d.get("quebra_antes"):
            s.append("\\pagebb")
        if com_nivel and d.get("nivel") is not None and d["nivel"] < 9:
            s.append(f"\\outlinelevel{int(d['nivel'])}")
        return "".join(s)

    # -- extras do Word que o .rtf nao leva -----------------------------------------------------
    def _avisar_extras(self, xml: str | None, tabela: dict) -> None:
        if not xml:
            return
        for nome in _NOME_ELEMENTO.findall(xml):
            rotulo = tabela.get(nome)
            if rotulo:
                self.coletor.tipo("RTF_EXP_FORMATACAO", rotulo)

    # -- listas -----------------------------------------------------------------------------------
    def _numero_da_lista(self, num: int) -> int:
        if num not in self.listas:
            self.listas[num] = num
            self.instancias_usadas.append(num)
        return self.listas[num]

    def _nivel_lista(self, n: Nivel, k: int) -> str:
        nfc = _FORMATO_NUMERO.get(n.formato)
        if nfc is None:
            self.coletor.somar("RTF_EXP_LISTA")
            nfc = 0
        marcador = n.eh_marcador()
        if marcador:
            nfc = 23
        texto = n.texto if n.texto is not None else ("" if nfc != 23 else "\u2022")
        saida: list[str] = []
        posicoes: list[int] = []
        contagem = 0
        i = 0
        if marcador:
            texto = texto[:1] or "\u2022"
        while i < len(texto):
            c = texto[i]
            if c == "%" and i + 1 < len(texto) and "1" <= texto[i + 1] <= "9" and not marcador:
                contagem += 1
                posicoes.append(contagem)
                saida.append(f"\\'0{int(texto[i + 1]) - 1}")
                i += 2
                continue
            contagem += 2 if ord(c) > 0xFFFF else 1
            saida.append("\\'3b" if c == ";" else esc(c))
            i += 1
        follow = {"tab": 0, "space": 1, "nothing": 2}.get(n.sufixo, 0)
        jc = {"left": 0, "center": 1, "right": 2}.get(n.alinhamento, 0)
        partes = [f"{{\\listlevel\\levelnfc{nfc}\\levelnfcn{nfc}\\leveljc{jc}\\leveljcn{jc}"
                  f"\\levelfollow{follow}\\levelstartat{max(int(n.inicio or 0), 0)}"]
        if n.legal:
            partes.append("\\levellegal1")
        partes.append("{\\leveltext\\'" + format(min(contagem, 255), "02x") + "".join(saida) + ";}")
        partes.append("{\\levelnumbers" + "".join(f"\\'{p:02x}" for p in posicoes) + ";}")
        simbolo = n.simbolo()
        if simbolo.get("fonte"):
            partes.append(f"\\f{self._fonte(simbolo['fonte'])}")
        if simbolo.get("tamanho_meio_pt"):
            partes.append(f"\\fs{int(simbolo['tamanho_meio_pt'])}")
        if simbolo.get("negrito"):
            partes.append("\\b")
        if simbolo.get("italico"):
            partes.append("\\i")
        if simbolo.get("cor_hex"):
            partes.append(f"\\cf{self._cor(simbolo['cor_hex'])}")
        if n.recuo_primeira_linha_tw is not None:
            partes.append(f"\\fi{int(n.recuo_primeira_linha_tw)}")
        if n.recuo_esquerdo_tw is not None:
            partes.append(f"\\li{int(n.recuo_esquerdo_tw)}")
        partes.append("}")
        return "".join(partes)

    def _tabela_de_listas(self) -> str:
        """`\\listtable` e `\\listoverridetable` das listas que o documento usa."""
        cat = self.numeracao
        if cat is None or not self.instancias_usadas:
            return ""
        usadas: list[int] = []
        for num in self.instancias_usadas:
            abstrata = cat.abstrata_de(num, self.estilos)
            if abstrata is not None and abstrata.id not in self.abstratas:
                self.abstratas[abstrata.id] = len(self.abstratas) + 1000
                usadas.append(abstrata.id)
        saida = ["{\\*\\listtable"]
        for aid in usadas:
            abstrata = cat.abstratas[aid]
            saida.append(f"{{\\list\\listtemplateid{self.abstratas[aid]}")
            for k in range(NIVEIS):
                n = abstrata.nivel(k) or Nivel(ilvl=k, inicio=1, formato="decimal",
                                               texto=f"%{k + 1}.",
                                               recuo_esquerdo_tw=720 * (k + 1),
                                               recuo_primeira_linha_tw=-360)
                saida.append(self._nivel_lista(n, k))
            saida.append(f"\\listid{self.abstratas[aid]}}}")
        saida.append("}{\\*\\listoverridetable")
        for num in self.instancias_usadas:
            abstrata = cat.abstrata_de(num, self.estilos)
            if abstrata is None:
                continue
            inst = cat.instancias[num]
            ls = self.listas[num]
            if not inst.sobrescritas:
                saida.append(f"{{\\listoverride\\listid{self.abstratas[abstrata.id]}"
                             f"\\listoverridecount0\\ls{ls}}}")
                continue
            saida.append(f"{{\\listoverride\\listid{self.abstratas[abstrata.id]}"
                         f"\\listoverridecount{NIVEIS}")
            for k in range(NIVEIS):
                sob = inst.sobrescrita(k)
                if sob is not None and sob.nivel is not None:
                    saida.append("{\\lfolevel\\listoverrideformat" + self._nivel_lista(sob.nivel, k) + "}")
                else:
                    base = abstrata.nivel(k)
                    inicio = sob.inicio if sob is not None and sob.inicio is not None else (
                        base.inicio if base is not None else 1)
                    saida.append(f"{{\\lfolevel\\listoverridestartat\\levelstartat{int(inicio)}}}")
            saida.append(f"\\ls{ls}}}")
        saida.append("}")
        return "".join(saida)

    # -- corpo -------------------------------------------------------------------------------------
    def _planos(self, blocos: list[Bloco]):
        """Os paragrafos de uma celula na ordem, com a tabela de dentro virando paragrafos."""
        for bloco in blocos:
            if isinstance(bloco, Tabela):
                self.coletor.somar("RTF_EXP_TABELA_ANINHADA")
                for linha in bloco.linhas:
                    for celula in linha.celulas:
                        if celula.mescla_vertical == "continua":
                            continue
                        yield from self._planos(celula.blocos)
            else:
                yield bloco

    def blocos(self, saida: list[str], blocos: list[Bloco]) -> None:
        anterior_tabela = False
        for bloco in blocos:
            if isinstance(bloco, Tabela):
                if anterior_tabela:
                    saida.append("\\pard\\plain\\par\n")  # duas tabelas coladas virariam uma
                self._tabela(saida, bloco)
                anterior_tabela = True
                continue
            anterior_tabela = False
            self._paragrafo(saida, bloco, "\\par\n")

    def _paragrafo(self, saida: list[str], p: Paragrafo, fim: str) -> None:
        sid = p.estilo or self.estilos.id_padrao()
        par = dict(self.estilos.resolver_paragrafo(sid, com_padrao=not self.em_tabela)[0])
        efetiva = lista_efetiva(p.lista, p.lista_nivel, p.estilo, self.estilos, self.numeracao)
        rotulo = self.rotulos.get(id(p)) if efetiva is not None else None
        if efetiva is not None:
            par.update(recuos_do_nivel(self.numeracao.nivel_de(*efetiva, self.estilos)))
        for chave in CAMPOS_PARAGRAFO:
            v = getattr(p, chave)
            if v is not None:
                par[chave] = v
        if p.nivel is not None:
            par["nivel"] = p.nivel if p.nivel < 9 else None
        if self.quebra_pendente and self.no_corpo and not self.em_tabela:
            par["quebra_antes"] = True
            self.quebra_pendente = False
        if p.quebra_antes and not self.em_tabela:
            par["quebra_antes"] = True
        if self.em_tabela:
            # Fora das tabelas o espacamento padrao vale; dentro, nao: o Normal do .rtf leva o
            # padrao, entao a celula declara o seu (zero e entrelinha simples, se nada mais).
            par.setdefault("espaco_antes_tw", 0)
            par.setdefault("espaco_depois_tw", 0)
            par.setdefault("espacamento_linha_pct", 100)
        com_nivel = self.no_corpo and not self.em_tabela
        self._avisar_extras(p.extras, _EXTRAS_PAR)
        n_estilo = self._numero_do_estilo(p.estilo, "paragrafo")
        cabeca = ["\\pard\\plain"]
        if self.em_tabela:
            cabeca.append("\\intbl")
        if n_estilo is not None:
            cabeca.append(f"\\s{n_estilo}")
        cabeca.append(self._props_par(par, com_nivel))
        if efetiva is not None and self.numeracao is not None:
            cabeca.append(f"\\ls{self._numero_da_lista(efetiva[0])}\\ilvl{efetiva[1]}")
        base = self._base_car(sid, None)
        cabeca.append(self._props_car(base, None))
        saida.append("".join(cabeca))
        if rotulo is not None:
            saida.append(self._listtext(rotulo))
        self._runs(saida, p, sid, base)
        saida.append(fim)
        if p.secao is not None:
            self.coletor.somar("RTF_EXP_SECOES")
            if p.secao.tipo != "continuous":
                self.quebra_pendente = True

    def _listtext(self, rotulo) -> str:
        """O numero ou marcador escrito como texto, para o leitor que nao entende `\\listtable`
        (o Word o grava assim; quem entende a lista ignora o grupo)."""
        texto = mod_numeracao.texto_visivel(rotulo.texto or "")
        if rotulo.nivel.eh_marcador() or not texto.strip():
            texto = "\u2022"
        sufixo = {"tab": "\\tab ", "space": " "}.get(rotulo.nivel.sufixo, "")
        return "{\\listtext " + esc(texto) + sufixo + "}"

    def _marcador(self, nome: str) -> str:
        if nome not in self.nomes_marcador:
            limpo = _NOME_MARCADOR.sub("_", nome)[:40] or "_"
            if limpo[0].isdigit():
                limpo = "_" + limpo
            self.nomes_marcador[nome] = limpo
        return self.nomes_marcador[nome]

    def _runs(self, saida: list[str], p: Paragrafo, sid_par: str | None, base_par: dict) -> None:
        link_atual = None
        for r in p.runs:
            if r.exclusao is not None:
                self.coletor.somar("RTF_EXP_REVISOES")
                continue
            if r.link != link_atual:
                if link_atual is not None:
                    saida.append("}}")
                link_atual = r.link
                if link_atual is not None:
                    saida.append(self._abre_link(link_atual))
            if r.marca is not None:
                self._marca(saida, r.marca)
                continue
            self._avisar_extras(r.extras, _EXTRAS_RUN)
            r = run_da_equacao(r)  # 0.1.49: a equacao sai como texto linear
            if r.objeto is not None:
                self.coletor.somar("RTF_EXP_OBJETOS")
                continue
            if r.imagem is not None:
                self._imagem(saida, r.imagem)
                continue
            ef = self._base_car(sid_par, r.estilo)
            for campo in ("negrito", "italico", "sublinhado", "tachado", "subscrito",
                          "sobrescrito", "tamanho_meio_pt", "fonte", "cor_hex"):
                v = getattr(r, campo)
                if v is not None:
                    ef[campo] = v
            props = self._props_car(ef, base_par)
            n_car = self._numero_do_estilo(r.estilo, "caractere")
            if n_car is not None:
                props = f"\\cs{n_car}" + (props if props else " ")
            if r.campo is not None:
                tipo = r.campo.split()[0].upper() if r.campo.split() else ""
                resultado = esc(texto_gravavel(r.texto)[0] or "1")
                if tipo not in ("PAGE", "NUMPAGES"):
                    tipo = "PAGE"
                saida.append(f"{{\\field{{\\*\\fldinst {tipo} }}{{\\fldrslt {{{props}{resultado}}}}}}}")
                continue
            limpo, removidos = texto_gravavel(r.texto)
            if removidos:
                self.coletor.somar("RTF_EXP_CONTROLE", removidos)
            texto = esc(limpo.replace(CARACTERE_OBJETO, ""))
            if not texto:
                continue
            saida.append("{" + props + texto + "}" if props else texto)
        if link_atual is not None:
            saida.append("}}")

    def _abre_link(self, link) -> str:
        if link.interno():
            instrucao = f'HYPERLINK \\\\l "{self._marcador(link.ancora or "")}"'
        else:
            url = link.href().replace('"', "%22")
            instrucao = f'HYPERLINK "{esc(url)}"'
        return "{\\field{\\*\\fldinst " + instrucao + " }{\\fldrslt "

    def _marca(self, saida: list[str], m) -> None:
        if isinstance(m, Marcador):
            nome = self._marcador(m.nome)
            saida.append(("{\\*\\bkmkstart " if m.tipo == "inicio" else "{\\*\\bkmkend ") + nome + "}")
        elif isinstance(m, MarcaNota):
            if not m.propria:
                self.coletor.somar("RTF_EXP_NOTAS")
        elif isinstance(m, MarcaComentario):
            if m.tipo == "referencia":
                self.coletor.somar("RTF_EXP_COMENTARIOS")
        elif isinstance(m, MarcaCampo):
            if m.tipo == "inicio" and m.campo is not None:
                self.coletor.somar("RTF_EXP_CAMPOS")
        elif isinstance(m, MarcaQuebra):
            self.coletor.tipo("RTF_EXP_FORMATACAO", "quebra de coluna")
        elif isinstance(m, (MarcaConteudo, MarcaMovimento)):
            pass

    # -- imagens ---------------------------------------------------------------------------------
    def _imagem(self, saida: list[str], im: Imagem) -> None:
        if im.formato not in ("png", "jpeg"):
            self.coletor.somar("RTF_EXP_IMAGENS")
            return
        self.imagens += 1
        cx = max(1, round(im.largura_emu / 635))
        cy = max(1, round(im.altura_emu / 635))
        cabeca = "{\\pict"
        if im.descricao:
            cabeca += ("{\\*\\picprop{\\sp{\\sn wzDescription}{\\sv "
                       + esc(texto_gravavel(im.descricao)[0]) + "}}}")
        cabeca += ("\\pngblip" if im.formato == "png" else "\\jpegblip")
        cabeca += (f"\\picw{max(1, round(im.largura_emu / 360))}"
                   f"\\pich{max(1, round(im.altura_emu / 360))}\\picwgoal{cx}\\pichgoal{cy}"
                   "\\picscalex100\\picscaley100\n")
        if im.recorte and any(im.recorte):
            self.coletor.tipo("RTF_EXP_FORMATACAO", "recorte de imagem")
        hexa = im.dados.hex()
        linhas = "\n".join(hexa[i:i + 128] for i in range(0, len(hexa), 128))
        saida.append(cabeca + linhas + "\n}")

    # -- tabelas ---------------------------------------------------------------------------------
    def _borda(self, lado: str, b) -> str:
        if b is None or b.estilo == "nenhuma":
            return f"\\clbrdr{lado}\\brdrnil"
        tw = min(75, max(5, round(max(b.oitavos_pt, 2) * 20 / 8)))
        estilo = _ESTILO_BORDA.get(b.estilo, "\\brdrs")
        return f"\\clbrdr{lado}{estilo}\\brdrw{tw}\\brdrcf{self._cor(b.cor_hex or '000000')}"

    def _tabela(self, saida: list[str], t: Tabela) -> None:
        linhas = t.linhas
        ncols = max([sum(max(1, c.colunas) for c in ln.celulas) for ln in linhas]
                    + [len(t.colunas_tw), 1])
        larguras = list(t.colunas_tw[:ncols])
        corpo_tw = max(1, self.doc.pagina.corpo_largura_tw())
        while len(larguras) < ncols:
            falta = ncols - len(larguras)
            sobra = max(corpo_tw - sum(larguras), 720 * falta)
            larguras.append(max(360, sobra // falta))
        margens = t.margens_celula_tw or (0, 108, 0, 108)
        gaph = max(0, min(int(margens[1]), 1000))
        esquerda = (t.recuo_tw or 0) - gaph
        bordas = t.bordas if t.bordas is not None else bordas_padrao()
        grade: dict = {}
        for r, ln in enumerate(linhas):
            col = 0
            for c in ln.celulas:
                span = max(1, c.colunas)
                grade[(r, col)] = (c, span)
                col += span
        antes = self.em_tabela
        self.em_tabela = True
        try:
            for r, ln in enumerate(linhas):
                definicao = [f"\\trowd\\trgaph{gaph}\\trleft{esquerda}"]
                if t.alinhamento == "centro":
                    definicao.append("\\trqc")
                elif t.alinhamento == "direita":
                    definicao.append("\\trqr")
                if ln.cabecalho:
                    definicao.append("\\trhdr")
                if ln.altura_tw and not ln.altura_auto:
                    definicao.append(f"\\trrh{-ln.altura_tw if ln.altura_exata else ln.altura_tw}")
                celulas: list[str] = []
                col = 0
                for c in ln.celulas:
                    span = max(1, c.colunas)
                    linhas_span = 1
                    if c.mescla_vertical == "inicio":
                        while grade.get((r + linhas_span, col), (None,))[0] is not None and \
                                grade[(r + linhas_span, col)][0].mescla_vertical == "continua":
                            linhas_span += 1
                    propria = c.bordas
                    lados = {
                        "t": (propria.sup if propria else None) or (
                            bordas.sup if r == 0 else bordas.horizontal),
                        "l": (propria.esq if propria else None) or (
                            bordas.esq if col == 0 else bordas.vertical),
                        "b": (propria.inf if propria else None) or (
                            bordas.inf if r + linhas_span >= len(linhas) else bordas.horizontal),
                        "r": (propria.dir if propria else None) or (
                            bordas.dir if col + span >= ncols else bordas.vertical),
                    }
                    fundo = c.sombreamento_hex or c.fundo_estilo
                    for k in range(span):
                        marcas = ""
                        if span > 1:
                            marcas += "\\clmgf" if k == 0 else "\\clmrg"
                        if c.mescla_vertical == "inicio":
                            marcas += "\\clvmgf"
                        elif c.mescla_vertical == "continua":
                            marcas += "\\clvmrg"
                        borda_k = "".join(self._borda(lado, b) for lado, b in lados.items())
                        valor = _VALIGN.get(c.alinhamento_vertical or "topo", "\\clvertalt")
                        cor = f"\\clcbpat{self._cor(fundo)}" if fundo and self._cor(fundo) else ""
                        borda_i = marcas + valor + borda_k + cor
                        definicao.append(
                            borda_i + f"\\cellx{esquerda + sum(larguras[:col + k + 1])}")
                    if c.mescla_vertical == "continua":
                        celulas.append("\\pard\\plain\\intbl\\cell\n" * span)
                    else:
                        interno: list[str] = []
                        planos = list(self._planos(c.blocos or [Paragrafo()]))
                        if not planos:
                            planos = [Paragrafo()]
                        for i, p in enumerate(planos):
                            self._paragrafo(interno, p, "\\cell\n" if i == len(planos) - 1
                                            else "\\par\n")
                        celulas.append("".join(interno))
                        if span > 1:
                            celulas.append("\\pard\\plain\\intbl\\cell\n" * (span - 1))
                    col += span
                saida.append("".join(definicao) + "\n" + "".join(celulas) + "\\row\n")
        finally:
            self.em_tabela = antes

    # -- pagina, cabecalho e rodape -------------------------------------------------------------
    def _faixa(self, saida: list[str], palavra: str, blocos: list[Bloco]) -> None:
        interno: list[str] = []
        self.no_corpo = False
        try:
            self.blocos(interno, blocos or [Paragrafo()])
        finally:
            self.no_corpo = True
        saida.append("{\\" + palavra + " " + "".join(interno) + "}\n")

    def _pagina(self) -> str:
        doc = self.doc
        pg = doc.pagina if doc.pagina.valida() else _PADRAO_PAGINA
        partes = [f"\\paperw{pg.largura_tw}\\paperh{pg.altura_tw}\\margl{pg.margem_esq_tw}"
                  f"\\margr{pg.margem_dir_tw}\\margt{pg.margem_sup_tw}\\margb{pg.margem_inf_tw}"
                  f"\\headery{pg.cabecalho_tw}\\footery{pg.rodape_tw}"]
        if pg.medianiz_tw:
            partes.append(f"\\gutter{pg.medianiz_tw}")
        if pg.paisagem:
            partes.append("\\landscape")
        if pg.pares_impares:
            partes.append("\\facingp")
        if pg.primeira_diferente:
            partes.append("\\titlepg")
        if pg.numero_inicial is not None:
            partes.append(f"\\pgnstart{int(pg.numero_inicial)}")
        return "".join(partes) + "\n"

    def _cabecalhos(self, saida: list[str]) -> None:
        doc = self.doc
        pg = doc.pagina if doc.pagina.valida() else _PADRAO_PAGINA
        for lado, faixas in (("header", doc.cabecalhos), ("footer", doc.rodapes)):
            if not faixas:
                continue
            if "padrao" in faixas:
                self._faixa(saida, lado + ("r" if pg.pares_impares else ""), faixas["padrao"])
            if pg.pares_impares and "par" in faixas:
                self._faixa(saida, lado + "l", faixas["par"])
            if pg.primeira_diferente:
                self._faixa(saida, lado + "f", faixas.get("primeira", []))

    # -- partes do arquivo ----------------------------------------------------------------------
    def _estilos_texto(self) -> str:
        saida = ["{\\stylesheet"]
        padrao = self.estilos.itens.get(self.estilos.id_padrao() or "")
        # O Normal leva o docDefaults (fonte, tamanho e espacamento): em RTF nao ha' outro lugar
        # para ele, e o leitor compara o que cada paragrafo declara contra o Normal.
        if padrao is not None:
            padrao = replace(padrao,
                             caractere={**self.estilos.padrao_caractere,
                                        **{k: v for k, v in padrao.caractere.items()
                                           if v is not None}},
                             paragrafo={**{k: v for k, v in self.estilos.padrao_paragrafo.items()
                                           if k in CAMPOS_PARAGRAFO and v is not None},
                                        **{k: v for k, v in padrao.paragrafo.items()
                                           if v is not None}})
        saida.append("{\\s0\\snext0 " + (self._props_estilo(padrao) if padrao else "")
                     + "Normal;}")
        i = 0
        while i < len(self._ordem_estilos):  # `_props_estilo` pode acrescentar pais
            tipo, sid = self._ordem_estilos[i]
            i += 1
            e = self.estilos.itens[sid]
            nome = _nome_limpo(e.nome) or "estilo"
            if tipo == "paragrafo":
                pai = self._numero_do_estilo(e.baseado_em, "paragrafo")
                pai_txt = f"\\sbasedon{pai if pai is not None else 0}"
                saida.append(f"{{\\s{self.estilos_par[sid]}{pai_txt}\\snext{self.estilos_par[sid]} "
                             f"{self._props_estilo(e)}{esc(nome)};}}")
            else:
                saida.append(f"{{\\*\\cs{self.estilos_car[sid]}\\additive "
                             f"{self._props_estilo(e)}{esc(nome)};}}")
        saida.append("}")
        return "".join(saida)

    def _props_estilo(self, e: Estilo) -> str:
        """So' o que o proprio estilo define (a heranca vem do `\\sbasedon`)."""
        s: list[str] = []
        par = {k: v for k, v in e.paragrafo.items() if v is not None}
        if e.tipo == "paragrafo":
            if par.get("alinhamento"):
                s.append(_ALINHAMENTO.get(par["alinhamento"], "\\ql"))
            for chave, palavra in (("recuo_esquerdo_tw", "\\li"), ("recuo_direito_tw", "\\ri"),
                                   ("recuo_primeira_linha_tw", "\\fi"),
                                   ("espaco_antes_tw", "\\sb"), ("espaco_depois_tw", "\\sa")):
                if par.get(chave) is not None:
                    s.append(f"{palavra}{int(par[chave])}")
            if par.get("espacamento_linha_pct") is not None:
                s.append(f"\\sl{round(int(par['espacamento_linha_pct']) * 240 / 100)}\\slmult1")
            if e.nivel is not None and e.nivel < 9:
                s.append(f"\\outlinelevel{e.nivel}")
        car = {k: v for k, v in e.caractere.items() if v is not None}
        if car.get("negrito"):
            s.append("\\b")
        if car.get("italico"):
            s.append("\\i")
        if car.get("sublinhado"):
            s.append("\\ul")
        if car.get("tachado"):
            s.append("\\strike")
        if car.get("sobrescrito"):
            s.append("\\super")
        elif car.get("subscrito"):
            s.append("\\sub")
        if car.get("fonte"):
            s.append(f"\\f{self._fonte(car['fonte'])}")
        if car.get("tamanho_meio_pt"):
            s.append(f"\\fs{min(int(car['tamanho_meio_pt']), _FS_MAXIMO)}")
        if car.get("cor_hex") and self._cor(car["cor_hex"]):
            s.append(f"\\cf{self._cor(car['cor_hex'])}")
        return "".join(s) + (" " if s else "")

    def _tabela_de_fontes(self) -> str:
        itens = []
        for nome, i in self.fontes.items():
            charset = 2 if nome.lower() in _FONTES_DE_SIMBOLO else 0
            itens.append(f"{{\\f{i}\\fnil\\fcharset{charset} {esc(nome)};}}")
        return "{\\fonttbl" + "".join(itens) + "}"

    def _tabela_de_cores(self) -> str:
        itens = []
        for hex_, _i in sorted(self.cores.items(), key=lambda x: x[1]):
            itens.append(f"\\red{int(hex_[0:2], 16)}\\green{int(hex_[2:4], 16)}"
                         f"\\blue{int(hex_[4:6], 16)};")
        return "{\\colortbl;" + "".join(itens) + "}"

    @staticmethod
    def _data(texto: str | None) -> str:
        if not texto:
            return ""
        try:
            d = _dt.datetime.strptime(texto[:19], "%Y-%m-%dT%H:%M:%S")
        except ValueError:
            return ""
        return (f"\\yr{d.year}\\mo{d.month}\\dy{d.day}\\hr{d.hour}\\min{d.minute}"
                f"\\sec{d.second}")

    def _info(self) -> str:
        doc = self.doc
        partes = ["{\\info"]
        if doc.titulo:
            partes.append("{\\title " + esc(texto_gravavel(doc.titulo)[0]) + "}")
        if doc.autor:
            partes.append("{\\author " + esc(texto_gravavel(doc.autor)[0]) + "}")
        criado = self._data(doc.criado_em or self.agora)
        if criado:
            partes.append("{\\creatim" + criado + "}")
        modificado = self._data(doc.modificado_em or self.agora)
        if modificado:
            partes.append("{\\revtim" + modificado + "}")
        partes.append("}")
        return "".join(partes)

    def montar(self) -> str:
        doc = self.doc
        corpo: list[str] = []
        # Os numeros das listas e dos estilos so' se conhecem ao escrever o texto: o corpo vem antes.
        self.blocos(corpo, doc.paragrafos)
        faixas: list[str] = []
        self._cabecalhos(faixas)
        if doc.secao.colunas[0] > 1:
            self.coletor.somar("RTF_EXP_COLUNAS")
        if doc.pagina.valida() is False:
            self.coletor.tipo("RTF_EXP_FORMATACAO", "papel e margens inválidos (saiu A4)")
        cabeca = ["{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0\\deflang1046\\widowctrl\n"]
        listas = self._tabela_de_listas()  # antes das fontes e cores: o nivel usa as duas
        estilos = self._estilos_texto()
        cabeca.append(self._tabela_de_fontes() + "\n")
        cabeca.append(self._tabela_de_cores() + "\n")
        cabeca.append(estilos + "\n")
        if listas:
            cabeca.append(listas + "\n")
        cabeca.append("{\\*\\generator EditDoc " + VERSAO + ";}")
        cabeca.append(self._info() + "\n")
        cabeca.append(self._pagina())
        return "".join(cabeca) + "".join(faixas) + "".join(corpo) + "}\n"


def escrever(doc: Documento, agora: str | None = None) -> tuple[bytes, list]:
    """Devolve (bytes do .rtf, avisos da exportacao). O documento dado nao e' alterado."""
    if agora is None:
        agora = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).strftime(
            "%Y-%m-%dT%H:%M:%SZ")
    doc = normalizar(mod_notas.preparar(doc))
    esc_ = _Escritor(doc, agora)
    texto = esc_.montar()
    return texto.encode("ascii"), esc_.coletor.avisos()
