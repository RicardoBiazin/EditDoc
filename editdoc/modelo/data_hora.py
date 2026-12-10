"""Campos de data e hora e campos simples (Inserir > Data e Hora, Inserir > Campo). Sem Qt.

O campo e' o do Word: `DATE \\@ "dd/MM/yyyy"`, `TIME \\@ "HH:mm"`, `NUMWORDS`, `FILENAME`,
`AUTHOR`, `TITLE` (e `PAGE` e `NUMPAGES`, que ja' tinham o mecanismo proprio, `modelo/campos.py`).
O arquivo leva a instrucao e o ULTIMO RESULTADO, que o EditDoc calcula na hora de inserir (e no F9,
`edicao/referencias`); o Word recalcula ao abrir.

`formatar` entende a imagem de data e hora do Word (a opcao `\\@`) em portugues do Brasil:
yyyy yy MMMM MMM MM M dddd ddd dd d HH H hh h mm m ss s am/pm AM/PM A/P e texto entre aspas
simples (`'de'`, e '' para o proprio apostrofo). M maiusculo e' mes, m minusculo e' minuto, como no
Word.
"""

from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass

MESES = ("janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro")
MESES_CURTOS = ("jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez")
DIAS = ("segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado",
        "domingo")
DIAS_CURTOS = ("seg", "ter", "qua", "qui", "sex", "sáb", "dom")

#: As imagens de data e hora que o dialogo oferece (a lista do Word em portugues do Brasil).
FORMATOS_DATA_HORA = (
    "dd/MM/yyyy",
    "dddd, d' de 'MMMM' de 'yyyy",
    "d' de 'MMMM' de 'yyyy",
    "dd/MM/yy",
    "yyyy-MM-dd",
    "d-MMM-yy",
    "d' de 'MMMM",
    "MMMM' de 'yyyy",
    "dd/MM/yyyy HH:mm",
    "dd/MM/yyyy HH:mm:ss",
    "HH:mm",
    "HH:mm:ss",
    "h:mm am/pm",
    "h:mm:ss am/pm",
)
FORMATO_PADRAO_DATA = "dd/MM/yyyy"
FORMATO_PADRAO_HORA = "HH:mm"
#: Imagem mais longa aceita (o campo guarda a instrucao inteira: limite de 255 em `modelo/campos`).
IMAGEM_MAXIMA = 120

_SEQUENCIA = re.compile(r"(y+|M+|d+|H+|h+|m+|s+|[aA]/[pP]|[aA][mM]/[pP][mM])")


def formatar(agora: _dt.datetime, imagem: str) -> str:
    """`agora` na imagem de data e hora do Word, em portugues."""
    saida: list[str] = []
    i = 0
    imagem = imagem[:IMAGEM_MAXIMA]
    while i < len(imagem):
        c = imagem[i]
        if c == "'":
            j = i + 1
            trecho = []
            while j < len(imagem):
                if imagem[j] == "'":
                    if j + 1 < len(imagem) and imagem[j + 1] == "'":
                        trecho.append("'")
                        j += 2
                        continue
                    break
                trecho.append(imagem[j])
                j += 1
            saida.append("".join(trecho))
            i = j + 1
            continue
        m = _SEQUENCIA.match(imagem, i)
        if m is None:
            saida.append(c)
            i += 1
            continue
        t = m.group(0)
        i = m.end()
        saida.append(_valor(agora, t))
    return "".join(saida)


def _valor(agora: _dt.datetime, t: str) -> str:
    letra = t[0]
    n = len(t)
    if letra == "y":
        return f"{agora.year % 100:02d}" if n <= 2 else f"{agora.year:04d}"
    if letra == "M":
        if n == 1:
            return str(agora.month)
        if n == 2:
            return f"{agora.month:02d}"
        return (MESES_CURTOS if n == 3 else MESES)[agora.month - 1]
    if letra == "d":
        if n == 1:
            return str(agora.day)
        if n == 2:
            return f"{agora.day:02d}"
        return (DIAS_CURTOS if n == 3 else DIAS)[agora.weekday()]
    if letra == "H":
        return f"{agora.hour:02d}" if n >= 2 else str(agora.hour)
    if letra == "h":
        h = agora.hour % 12 or 12
        return f"{h:02d}" if n >= 2 else str(h)
    if letra == "m":
        return f"{agora.minute:02d}" if n >= 2 else str(agora.minute)
    if letra == "s":
        return f"{agora.second:02d}" if n >= 2 else str(agora.second)
    # am/pm, AM/PM, a/p, A/P: maiusculas ou minusculas como foi escrito
    pm = agora.hour >= 12
    curto = len(t) == 3
    texto = ("p" if pm else "a") if curto else ("pm" if pm else "am")
    return texto.upper() if t[0].isupper() else texto


# -- a instrucao -----------------------------------------------------------------------------------

#: Campos que o dialogo "Campo" oferece: tipo -> rotulo. PAGE e NUMPAGES seguem o mecanismo proprio.
CAMPOS_SIMPLES = {
    "DATE": "Data (DATE)",
    "TIME": "Hora (TIME)",
    "PAGE": "Número da página (PAGE)",
    "NUMPAGES": "Total de páginas (NUMPAGES)",
    "NUMWORDS": "Total de palavras (NUMWORDS)",
    "FILENAME": "Nome do arquivo (FILENAME)",
    "AUTHOR": "Autor (AUTHOR)",
    "TITLE": "Título (TITLE)",
}
#: Opcao `\\*` que muda a caixa do texto do resultado: opcao -> rotulo.
FORMATOS_DE_TEXTO = {"": "(nenhum)", "Upper": "MAIÚSCULAS", "Lower": "minúsculas",
                     "FirstCap": "Primeira letra maiúscula", "Caps": "Cada Palavra Maiúscula"}
TIPOS_DE_DATA_HORA = ("DATE", "TIME")
TIPOS_DE_TEXTO = ("FILENAME", "AUTHOR", "TITLE")


def instrucao(tipo: str, imagem: str | None = None, formato_texto: str = "") -> str:
    """A instrucao do campo, com os espacos de cada ponta como o Word grava (` DATE \\@ "..." `).
    `imagem`: a opcao `\\@` (so' DATE e TIME); `formato_texto`: a opcao `\\*` ("Upper"...)."""
    tipo = tipo.upper()
    partes = [tipo]
    if tipo in TIPOS_DE_DATA_HORA:
        imagem = (imagem or (FORMATO_PADRAO_DATA if tipo == "DATE" else FORMATO_PADRAO_HORA))
        imagem = imagem.replace('"', "").replace("\\", "")[:IMAGEM_MAXIMA]
        partes.append('\\@ "%s"' % imagem)
    if formato_texto in FORMATOS_DE_TEXTO and formato_texto:
        partes.append("\\* " + formato_texto)
    return " " + " ".join(partes) + " "


@dataclass(frozen=True)
class PedidoDeCampo:
    tipo: str
    imagem: str | None = None
    formato_texto: str = ""


_ASPAS = re.compile(r'\\@\s*(?:"([^"]*)"|(\S+))')
_OPCAO_TEXTO = re.compile(r"\\\*\s*(Upper|Lower|FirstCap|Caps)\b", re.IGNORECASE)


def ler_instrucao(texto: str) -> PedidoDeCampo | None:
    """O campo que a instrucao pede, ou None se nao e' um dos que o EditDoc calcula."""
    palavras = (texto or "").split()
    if not palavras:
        return None
    tipo = palavras[0].upper()
    if tipo not in CAMPOS_SIMPLES:
        return None
    imagem = None
    m = _ASPAS.search(texto)
    if m is not None:
        imagem = m.group(1) if m.group(1) is not None else m.group(2)
    texto_fmt = ""
    m = _OPCAO_TEXTO.search(texto)
    if m is not None:
        texto_fmt = next(k for k in FORMATOS_DE_TEXTO if k and k.lower() == m.group(1).lower())
    return PedidoDeCampo(tipo, imagem, texto_fmt)


@dataclass(frozen=True)
class ContextoDeResultado:
    """O que os campos calculam: o instante, e o que so' a janela sabe (arquivo, autor, titulo,
    palavras)."""
    agora: _dt.datetime
    arquivo: str = ""
    autor: str = ""
    titulo: str = ""
    palavras: int = 0


def _caixa(texto: str, formato: str) -> str:
    if formato == "Upper":
        return texto.upper()
    if formato == "Lower":
        return texto.lower()
    if formato == "FirstCap":
        return texto[:1].upper() + texto[1:].lower()
    if formato == "Caps":
        return " ".join(p[:1].upper() + p[1:].lower() for p in texto.split(" "))
    return texto


def resultado(pedido: PedidoDeCampo, ctx: ContextoDeResultado) -> str:
    """O resultado do campo agora. PAGE e NUMPAGES nao passam por aqui (valem por pagina)."""
    tipo = pedido.tipo
    if tipo == "DATE":
        texto = formatar(ctx.agora, pedido.imagem or FORMATO_PADRAO_DATA)
    elif tipo == "TIME":
        texto = formatar(ctx.agora, pedido.imagem or FORMATO_PADRAO_HORA)
    elif tipo == "NUMWORDS":
        texto = str(max(0, ctx.palavras))
    elif tipo == "FILENAME":
        texto = ctx.arquivo
    elif tipo == "AUTHOR":
        texto = ctx.autor
    elif tipo == "TITLE":
        texto = ctx.titulo
    else:
        texto = ""
    return _caixa(texto, pedido.formato_texto)


def exemplo(imagem: str, agora: _dt.datetime | None = None) -> str:
    """Como a imagem fica agora (a amostra do dialogo)."""
    return formatar(agora or _dt.datetime.now(), imagem)
