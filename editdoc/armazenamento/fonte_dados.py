"""Le a fonte de dados da mala direta: CSV e a primeira planilha de um .xlsx.

A fonte e' DADO. Nada aqui executa nem avalia coisa alguma: formula de planilha so' tem o ultimo
resultado guardado lido (o `<v>`), macro nem e' aberta (`.xlsm` e `.xls` sao recusados), conexao
externa e' ignorada. O .xlsx e' lido com `zipfile` e `lxml` (sem dependencia nova), com os mesmos
cuidados do leitor de .docx: entidades nao resolvidas, DOCTYPE recusado, tamanho de cada parte
conferido ao ler (bomba de compressao), caminho da planilha validado.

CSV: UTF-8 com ou sem BOM, UTF-16 com BOM e cp1252 (o que o Excel brasileiro grava); o separador
(`;`, `,`, tabulacao ou `|`) e' o mais frequente fora das aspas na primeira linha, ou o da linha
`sep=;` que o Excel as vezes poe no comeco. A primeira linha e' o cabecalho.

XLSX: so' a primeira planilha, so' valores. Numero sai como esta' guardado (sem moeda nem
porcentagem); data (pelo formato da celula) sai como dd/mm/aaaa, com hora se tiver.

Os limites estao em `modelo/mala_direta.py`; qualquer problema vira `ErroDeDados` com mensagem em
portugues. Nunca levanta outra excecao por causa do conteudo do arquivo.
"""

from __future__ import annotations

import csv
import datetime as _dt
import io
import os
import posixpath
import re
import zipfile

from lxml import etree

from editdoc.modelo.mala_direta import (LIMITE_ARQUIVO_BYTES, LIMITE_CAMPOS, LIMITE_CELULA,
                                        ErroDeDados, Fonte, montar_fonte)

EXTENSOES_CSV = (".csv", ".txt", ".tsv")
EXTENSAO_XLSX = ".xlsx"
FILTRO = "Fontes de dados (*.csv *.txt *.tsv *.xlsx);;Todos os arquivos (*.*)"
#: Cada parte do .xlsx que se le (planilha, textos, estilos) e a razao de compressao aceita.
PARTE_MAXIMA_BYTES = 256 * 1024 * 1024
RAZAO_MAXIMA = 300
PARTES_MAXIMAS = 20000
TEXTOS_COMPARTILHADOS_MAXIMOS = 2_000_000

_NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_SEPARADORES = (";", ",", "\t", "|")
_ASSINATURA_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_MENSAGEM_XLSX = ("O arquivo não é um .xlsx válido. Se ele tem senha, salve uma cópia sem senha; "
                  "se é .xls, salve como .xlsx ou como CSV.")


def ler_fonte(caminho: str) -> Fonte:
    """Le o arquivo da fonte de dados. `ErroDeDados` se nao pode ser usado."""
    from editdoc.cli import e_dispositivo
    if (not isinstance(caminho, str) or not caminho.strip() or len(caminho) > 32767
            or any(ord(c) < 32 for c in caminho) or e_dispositivo(caminho)):
        raise ErroDeDados("O caminho do arquivo de dados não é válido.")
    nome = os.path.basename(caminho.rstrip("\\/"))
    extensao = os.path.splitext(nome)[1].lower()
    if extensao in (".xls", ".xlsm", ".xlsb", ".ods"):
        raise ErroDeDados(f"Arquivos {extensao} não são lidos (podem ter macros). Salve a "
                          "planilha como .xlsx ou como CSV.")
    if extensao not in EXTENSOES_CSV + (EXTENSAO_XLSX,):
        raise ErroDeDados("Use um arquivo CSV (.csv, .txt) ou uma planilha .xlsx.")
    try:
        if not os.path.isfile(caminho):
            raise ErroDeDados("O arquivo de dados não foi encontrado.")
        tamanho = os.path.getsize(caminho)
        if tamanho > LIMITE_ARQUIVO_BYTES:
            raise ErroDeDados(f"O arquivo de dados tem {tamanho // (1024 * 1024)} MB; o limite é "
                              f"{LIMITE_ARQUIVO_BYTES // (1024 * 1024)} MB.")
        with open(caminho, "rb") as f:
            dados = f.read(LIMITE_ARQUIVO_BYTES + 1)
    except OSError:
        raise ErroDeDados("Não foi possível ler o arquivo de dados. Verifique se ele não está "
                          "aberto em outro programa.") from None
    if len(dados) > LIMITE_ARQUIVO_BYTES:
        raise ErroDeDados(f"O arquivo de dados passa de {LIMITE_ARQUIVO_BYTES // (1024 * 1024)} MB.")
    if extensao == EXTENSAO_XLSX:
        return ler_xlsx_bytes(dados, nome)
    return ler_csv_bytes(dados, nome)


# -- CSV --------------------------------------------------------------------------------------------

def decodificar(dados: bytes) -> str:
    """O texto do CSV: pelo BOM; senao UTF-8 estrito, senao cp1252 (o do Excel brasileiro)."""
    if dados.startswith(b"\xef\xbb\xbf"):
        return dados[3:].decode("utf-8", errors="replace")
    if dados.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            return dados.decode("utf-16")
        except UnicodeDecodeError:
            raise ErroDeDados("O arquivo UTF-16 está truncado ou corrompido.") from None
    try:
        return dados.decode("utf-8")
    except UnicodeDecodeError:
        pass
    try:
        return dados.decode("cp1252")
    except UnicodeDecodeError:
        return dados.decode("latin-1")  # nunca falha


def separador_de(texto: str) -> tuple[str, int]:
    """(separador, quantas linhas pular): o da linha `sep=;`, ou o mais frequente da primeira linha
    fora das aspas."""
    primeira = texto.split("\n", 1)[0].strip("\r")
    m = re.fullmatch(r"sep=(.)", primeira, flags=re.IGNORECASE)
    if m and m.group(1) in _SEPARADORES:
        return m.group(1), 1
    for linha in texto.split("\n", 8)[:8]:
        if linha.strip():
            primeira = linha.rstrip("\r")
            break
    contagem = {s: 0 for s in _SEPARADORES}
    dentro = False
    for c in primeira:
        if c == '"':
            dentro = not dentro
        elif not dentro and c in contagem:
            contagem[c] += 1
    melhor = max(_SEPARADORES, key=lambda s: contagem[s])
    return (melhor if contagem[melhor] else ","), 0


def ler_csv_bytes(dados: bytes, origem: str = "") -> Fonte:
    """A fonte de um CSV (bytes). `ErroDeDados` se vazio, binario ou grande demais."""
    if not dados.strip():
        raise ErroDeDados("O arquivo está vazio: a primeira linha precisa ter os nomes dos campos.")
    texto = decodificar(dados)
    if "\x00" in texto:
        raise ErroDeDados("O arquivo não parece ser um CSV de texto (tem bytes nulos). Se é uma "
                          "planilha, salve como .xlsx ou como CSV.")
    separador, pular = separador_de(texto)
    if pular:
        texto = texto.split("\n", 1)[1] if "\n" in texto else ""
    anterior = csv.field_size_limit(LIMITE_CELULA + 1)
    try:
        leitor = csv.reader(io.StringIO(texto, newline=""), delimiter=separador, quotechar='"',
                            strict=False)
        return montar_fonte(leitor, origem)
    except csv.Error as erro:
        if "field larger" in str(erro):
            raise ErroDeDados("Uma célula passa do limite de 1 MB de texto.") from None
        raise ErroDeDados("O arquivo CSV está malformado (aspas sem fechar ou linha inválida).") \
            from None
    finally:
        csv.field_size_limit(anterior)


# -- XLSX -------------------------------------------------------------------------------------------

def _ler_parte(zf: zipfile.ZipFile, nome: str, opcional: bool = False) -> bytes | None:
    """Os bytes de uma parte, conferidos ao ler (nao so' pelo tamanho que o zip declara)."""
    try:
        info = zf.getinfo(nome)
    except KeyError:
        if opcional:
            return None
        raise ErroDeDados(_MENSAGEM_XLSX) from None
    if info.file_size > PARTE_MAXIMA_BYTES or (
            info.compress_size and info.file_size > 10 * 1024 * 1024
            and info.file_size / info.compress_size > RAZAO_MAXIMA):
        raise ErroDeDados("O arquivo .xlsx tem uma parte grande demais ou compactada de forma "
                          "suspeita e foi recusado.")
    try:
        with zf.open(info) as f:
            dados = f.read(PARTE_MAXIMA_BYTES + 1)
    except (zipfile.BadZipFile, RuntimeError, OSError, NotImplementedError, EOFError, ValueError):
        raise ErroDeDados(_MENSAGEM_XLSX) from None
    if len(dados) > PARTE_MAXIMA_BYTES:
        raise ErroDeDados("O arquivo .xlsx tem uma parte grande demais e foi recusado.")
    if b"<!ENTITY" in dados[:100000] or b"<!DOCTYPE" in dados[:2000]:
        raise ErroDeDados("O arquivo .xlsx tem declarações que não são aceitas e foi recusado.")
    return dados


def _iterar(dados: bytes, tag: str):
    try:
        yield from etree.iterparse(io.BytesIO(dados), events=("end",), tag=tag,
                                   resolve_entities=False, no_network=True, load_dtd=False,
                                   huge_tree=False)
    except (etree.LxmlError, ValueError):
        raise ErroDeDados("O conteúdo da planilha está malformado.") from None


def _raiz(dados: bytes):
    try:
        return etree.fromstring(dados, etree.XMLParser(
            resolve_entities=False, no_network=True, load_dtd=False, huge_tree=False))
    except (etree.LxmlError, ValueError):
        raise ErroDeDados("O conteúdo da planilha está malformado.") from None


def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _alvo(base: str, destino: str) -> str:
    """O nome da parte no zip: o alvo da relacao (relativo a `base`, ou absoluto), sem `..`."""
    if destino.startswith("/"):
        caminho = destino.lstrip("/")
    else:
        caminho = posixpath.join(posixpath.dirname(base), destino)
    caminho = posixpath.normpath(caminho)
    if caminho.startswith("..") or caminho.startswith("/"):
        raise ErroDeDados(_MENSAGEM_XLSX)
    return caminho


def _relacoes(zf: zipfile.ZipFile, parte: str) -> dict[str, str]:
    nome = posixpath.join(posixpath.dirname(parte), "_rels", posixpath.basename(parte) + ".rels")
    dados = _ler_parte(zf, nome, opcional=True)
    if dados is None:
        return {}
    saida = {}
    for el in _raiz(dados):
        if _local(el) == "Relationship" and el.get("Target") and el.get("TargetMode") != "External":
            saida[el.get("Id", "")] = el.get("Target")
    return saida


def _textos_compartilhados(zf: zipfile.ZipFile, parte: str | None) -> list[str]:
    if parte is None:
        return []
    dados = _ler_parte(zf, parte, opcional=True)
    if dados is None:
        return []
    saida: list[str] = []
    for _ev, si in _iterar(dados, "{*}si"):
        pedacos = []
        for t in si.iter("{*}t"):
            pai = t.getparent()
            if pai is not None and _local(pai) == "rPh":
                continue  # leitura fonetica (furigana): fora do texto
            pedacos.append(t.text or "")
        texto = "".join(pedacos)
        if len(texto) > LIMITE_CELULA:
            raise ErroDeDados("Uma célula passa do limite de 1 MB de texto.")
        saida.append(texto)
        si.clear()
        if len(saida) > TEXTOS_COMPARTILHADOS_MAXIMOS:
            raise ErroDeDados("A planilha tem textos demais e foi recusada.")
    return saida


_FORMATOS_DE_DATA = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(
    range(50, 59))


def _formato_de_data(codigo: str) -> bool:
    limpo = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.', "", codigo)
    return bool(re.search(r"[ydhms]", limpo, re.IGNORECASE)) and not re.search(r"[0#?]", limpo)


def _estilos_de_data(zf: zipfile.ZipFile, parte: str | None) -> set[int]:
    """Os indices de estilo de celula (`s=`) cujo formato e' de data ou hora."""
    if parte is None:
        return set()
    dados = _ler_parte(zf, parte, opcional=True)
    if dados is None:
        return set()
    raiz = _raiz(dados)
    codigos: dict[int, str] = {}
    for el in raiz.iter("{*}numFmt"):
        try:
            codigos[int(el.get("numFmtId", ""))] = el.get("formatCode", "")
        except ValueError:
            continue
    saida: set[int] = set()
    for xfs in raiz.iter("{*}cellXfs"):
        for i, xf in enumerate(xfs):
            try:
                idf = int(xf.get("numFmtId", "0"))
            except ValueError:
                continue
            if idf in codigos:
                if _formato_de_data(codigos[idf]):
                    saida.add(i)
            elif idf in _FORMATOS_DE_DATA:
                saida.add(i)
    return saida


def _data(serie: float, base1904: bool) -> str | None:
    if not (-1 < serie < 2958466):
        return None
    inicio = _dt.datetime(1904, 1, 1) if base1904 else _dt.datetime(1899, 12, 30)
    try:
        d = inicio + _dt.timedelta(days=serie)
    except (OverflowError, ValueError):
        return None
    d = d.replace(microsecond=0) + _dt.timedelta(seconds=round((serie * 86400) % 1))
    if serie < 1 and not base1904:
        return d.strftime("%H:%M")
    if abs(serie - round(serie)) < 1e-9:
        return d.strftime("%d/%m/%Y")
    segundos = d.second != 0
    return d.strftime("%d/%m/%Y %H:%M:%S" if segundos else "%d/%m/%Y %H:%M")


def _numero(texto: str) -> str:
    try:
        n = float(texto)
    except ValueError:
        return texto
    if n != n or n in (float("inf"), float("-inf")):
        return texto
    if n == int(n) and abs(n) < 1e15:
        return str(int(n))
    return format(n, ".15g")


def _coluna(ref: str) -> int | None:
    m = re.match(r"([A-Za-z]{1,3})", ref or "")
    if not m:
        return None
    n = 0
    for c in m.group(1).upper():
        n = n * 26 + ord(c) - 64
    return n - 1


def _valor(c, compartilhados: list[str], datas: set[int], base1904: bool) -> str:
    tipo = c.get("t", "n")
    if tipo == "inlineStr":
        return "".join(t.text or "" for t in c.iter("{*}t")
                       if t.getparent() is not None and _local(t.getparent()) != "rPh")
    v = c.find("{*}v")
    texto = v.text if v is not None and v.text is not None else ""
    if tipo == "s":
        try:
            return compartilhados[int(texto)]
        except (ValueError, IndexError):
            return ""
    if tipo == "b":
        return "VERDADEIRO" if texto.strip() == "1" else "FALSO"
    if tipo == "e":
        return ""
    if tipo == "d":
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?", texto)
        if m:
            data = f"{m.group(3)}/{m.group(2)}/{m.group(1)}"
            return data + (f" {m.group(4)}:{m.group(5)}" if m.group(4) else "")
        return texto
    if tipo == "str":
        return texto
    if texto == "":
        return ""
    try:
        estilo = int(c.get("s", "-1"))
    except ValueError:
        estilo = -1
    if estilo in datas:
        try:
            data = _data(float(texto), base1904)
        except ValueError:
            data = None
        if data is not None:
            return data
    return _numero(texto)


def _linhas_da_planilha(dados: bytes, compartilhados: list[str], datas: set[int], base1904: bool):
    """As linhas da planilha como listas de texto (celulas vazias no meio viram "")."""
    for _ev, linha in _iterar(dados, "{*}row"):
        valores: list[str] = []
        proxima = 0
        for c in linha.iterchildren("{*}c"):
            coluna = _coluna(c.get("r", ""))
            if coluna is None:
                coluna = proxima
            valor = _valor(c, compartilhados, datas, base1904)
            if coluna >= LIMITE_CAMPOS:
                if valor.strip():
                    raise ErroDeDados(f"A planilha usa mais de {LIMITE_CAMPOS} colunas; o limite é "
                                      f"{LIMITE_CAMPOS}.")
                proxima = coluna + 1
                continue
            if coluna >= len(valores):
                valores.extend([""] * (coluna - len(valores) + 1))
            valores[coluna] = valor
            proxima = coluna + 1
        linha.clear()
        while linha.getprevious() is not None:
            del linha.getparent()[0]
        yield valores


def ler_xlsx_bytes(dados: bytes, origem: str = "") -> Fonte:
    """A fonte da primeira planilha de um .xlsx (bytes): so' valores. `ErroDeDados` se nao e'
    um .xlsx, tem senha ou passa dos limites."""
    if dados.startswith(_ASSINATURA_OLE):
        raise ErroDeDados(_MENSAGEM_XLSX)
    try:
        zf = zipfile.ZipFile(io.BytesIO(dados))
    except (zipfile.BadZipFile, OSError, ValueError):
        raise ErroDeDados(_MENSAGEM_XLSX) from None
    with zf:
        if len(zf.infolist()) > PARTES_MAXIMAS:
            raise ErroDeDados("O arquivo .xlsx tem partes demais e foi recusado.")
        if any(i.filename.startswith(("/", "..")) or ".." in i.filename.split("/")
               for i in zf.infolist()):
            raise ErroDeDados(_MENSAGEM_XLSX)
        principal = "xl/workbook.xml"
        raiz_rels = _ler_parte(zf, "_rels/.rels", opcional=True)
        if raiz_rels is not None:
            for el in _raiz(raiz_rels):
                if _local(el) == "Relationship" and el.get("Type", "").endswith("/officeDocument") \
                        and el.get("Target"):
                    principal = _alvo("", el.get("Target"))
                    break
        livro = _raiz(_ler_parte(zf, principal))
        base1904 = False
        primeira = None
        for el in livro.iter():
            nome = _local(el)
            if nome == "workbookPr" and el.get("date1904", "").lower() in ("1", "true"):
                base1904 = True
            elif nome == "sheet" and primeira is None:
                primeira = el
        if primeira is None:
            raise ErroDeDados("O arquivo .xlsx não tem planilha.")
        relacoes = _relacoes(zf, principal)
        destino = relacoes.get(primeira.get(_NS_REL + "id", ""))
        if destino is None:
            raise ErroDeDados(_MENSAGEM_XLSX)
        planilha = _alvo(principal, destino)
        textos = next((_alvo(principal, d) for d in relacoes.values()
                       if d.endswith("sharedStrings.xml")), None)
        estilos = next((_alvo(principal, d) for d in relacoes.values()
                        if d.endswith("styles.xml")), None)
        compartilhados = _textos_compartilhados(zf, textos)
        datas = _estilos_de_data(zf, estilos)
        corpo = _ler_parte(zf, planilha)
        return montar_fonte(_linhas_da_planilha(corpo, compartilhados, datas, base1904), origem)
