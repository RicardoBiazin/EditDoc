"""Modelos de documento embutidos (0.1.43), gerados por codigo. Sem Qt.

Arquivo > Novo a partir de modelo oferece, alem dos .dotx da pasta do usuario, alguns modelos
que o proprio EditDoc monta: em branco, carta, relatorio (capa e sumario), curriculo e ata. O
conteudo e' proprio (texto de exemplo entre colchetes, para o usuario trocar) e nao copia
material de terceiros. Nenhum arquivo vai no pacote: `montar` devolve um `Documento`.

O sumario do relatorio e' um campo que depende das paginas, entao o modelo so' marca onde ele
entra (`ModeloPronto.sumario_em`, o indice do paragrafo vazio); quem tem janela o insere com
`edicao/sumario.inserir`.
"""

from __future__ import annotations

from dataclasses import dataclass

from editdoc.modelo.documento import (Borda, BordasTabela, Celula, Documento, Linha, Paragrafo,
                                      Run, Tabela)
from editdoc.modelo.estilos import catalogo_de_documento_novo
from editdoc.modelo.pagina import Pagina


@dataclass(frozen=True)
class Descricao:
    id: str
    nome: str
    texto: str


#: Os modelos embutidos, na ordem em que o dialogo os mostra.
MODELOS = (
    Descricao("em_branco", "Documento em branco", "Uma página em branco, como o Novo."),
    Descricao("carta", "Carta", "Remetente, destinatário, assunto, corpo e despedida."),
    Descricao("relatorio", "Relatório com capa e sumário",
              "Capa, sumário gerado dos títulos e seções para preencher."),
    Descricao("curriculo", "Currículo simples",
              "Dados de contato, objetivo, experiência, formação e habilidades."),
    Descricao("ata", "Ata de reunião",
              "Data, participantes, pauta, deliberações e quadro de encaminhamentos."),
)


@dataclass
class ModeloPronto:
    documento: Documento
    #: Indice (em `documento.paragrafos`) do paragrafo vazio onde o sumario entra; None = sem.
    sumario_em: int | None = None


def _p(texto: str = "", estilo: str | None = None, **formato) -> Paragrafo:
    """Paragrafo de um run so'. `formato`: campos de `Paragrafo` (alinhamento...) e, no dicionario
    `run`, os de `Run`."""
    run = formato.pop("run", {})
    return Paragrafo(runs=[Run(texto, **run)] if texto else [], estilo=estilo, **formato)


def _rotulo(rotulo: str, valor: str) -> Paragrafo:
    return Paragrafo(runs=[Run(rotulo, negrito=True), Run(valor)])


def _marcador(texto: str) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)], numeracao="marcadores")


def _numerado(texto: str) -> Paragrafo:
    return Paragrafo(runs=[Run(texto)], numeracao="numeracao")


def _celula(texto: str = "", cabecalho: bool = False) -> Celula:
    runs = [Run(texto, negrito=True if cabecalho else None)] if texto else []
    return Celula(blocos=[Paragrafo(runs=runs, espaco_depois_tw=0)],
                  sombreamento_hex="D9E2F3" if cabecalho else None)


def _tabela(titulos: tuple[str, ...], linhas_vazias: int) -> Tabela:
    n = len(titulos)
    largura = 9000 // n
    linhas = [Linha(cabecalho=True, celulas=[_celula(t, True) for t in titulos])]
    linhas += [Linha(celulas=[_celula() for _ in titulos]) for _ in range(linhas_vazias)]
    borda = Borda()
    return Tabela(linhas=linhas, colunas_tw=[largura] * n,
                  bordas=BordasTabela(sup=borda, inf=borda, esq=borda, dir=borda,
                                      horizontal=borda, vertical=borda))


def _em_branco() -> ModeloPronto:
    return ModeloPronto(Documento(paragrafos=[Paragrafo()]))


def _carta() -> ModeloPronto:
    return ModeloPronto(Documento(titulo="Carta", paragrafos=[
        _p("[Seu nome]", alinhamento="direita", espaco_depois_tw=0, run={"negrito": True}),
        _p("[Seu endereço]", alinhamento="direita", espaco_depois_tw=0),
        _p("[Cidade], [data]", alinhamento="direita", espaco_depois_tw=480),
        _p("[Nome do destinatário]", espaco_depois_tw=0, run={"negrito": True}),
        _p("[Cargo ou empresa]", espaco_depois_tw=0),
        _p("[Endereço do destinatário]", espaco_depois_tw=360),
        Paragrafo(runs=[Run("Assunto: ", negrito=True), Run("[assunto da carta]")],
                  espaco_depois_tw=360),
        _p("Prezado(a) [nome],"),
        _p("[Primeiro parágrafo: apresente o motivo da carta em poucas linhas.]",
           alinhamento="justificado"),
        _p("[Segundo parágrafo: dê os detalhes, os prazos e o que você espera do destinatário.]",
           alinhamento="justificado"),
        _p("[Último parágrafo: agradeça e deixe um contato para resposta.]",
           alinhamento="justificado", espaco_depois_tw=360),
        _p("Atenciosamente,", espaco_depois_tw=720),
        _p("[Seu nome]", espaco_depois_tw=0, run={"negrito": True}),
        _p("[Seu telefone ou e-mail]"),
    ]))


def _relatorio() -> ModeloPronto:
    capa = [
        _p("", espaco_antes_tw=2400),
        _p("[Título do relatório]", "Title", alinhamento="centro"),
        _p("[Subtítulo ou assunto]", "Subtitle", alinhamento="centro", espaco_depois_tw=1200),
        _p("[Autor ou equipe]", alinhamento="centro", espaco_depois_tw=0),
        _p("[Instituição ou empresa]", alinhamento="centro", espaco_depois_tw=0),
        _p("[Cidade], [mês e ano]", alinhamento="centro"),
    ]
    corpo = [
        _p("Introdução", "Heading1", quebra_antes=True),
        _p("[Apresente o contexto, o objetivo e o alcance do relatório.]"),
        _p("Desenvolvimento", "Heading1"),
        _p("Primeira seção", "Heading2"),
        _p("[Descreva o primeiro assunto, com os dados e as fontes.]"),
        _p("Segunda seção", "Heading2"),
        _p("[Descreva o segundo assunto.]"),
        _p("Resultados", "Heading1"),
        _p("[Mostre o que foi encontrado, com tabelas ou gráficos se precisar.]"),
        _p("Conclusão", "Heading1"),
        _p("[Resuma as conclusões e os próximos passos.]"),
        _p("Referências", "Heading1"),
        _p("[Liste as fontes consultadas.]"),
    ]
    # A capa fecha com o paragrafo do sumario: ele comeca numa pagina nova, e a Introducao
    # tambem (quebra_antes).
    sumario = [_p("")]
    paragrafos = capa + sumario + corpo
    return ModeloPronto(Documento(titulo="Relatório", paragrafos=paragrafos),
                        sumario_em=len(capa))


def _curriculo() -> ModeloPronto:
    return ModeloPronto(Documento(titulo="Currículo", paragrafos=[
        _p("[Seu nome completo]", "Title", espaco_depois_tw=60),
        _p("[Cidade] · [telefone] · [e-mail]", espaco_depois_tw=240),
        _p("Objetivo", "Heading2"),
        _p("[Uma ou duas frases sobre a vaga ou a área que você procura.]"),
        _p("Experiência profissional", "Heading2"),
        _rotulo("[Cargo], ", "[Empresa] ([mês/ano] a [mês/ano])"),
        _marcador("[O que você fez e o resultado que alcançou.]"),
        _marcador("[Outra responsabilidade ou conquista.]"),
        _rotulo("[Cargo anterior], ", "[Empresa] ([mês/ano] a [mês/ano])"),
        _marcador("[O que você fez e o resultado que alcançou.]"),
        _p("Formação", "Heading2"),
        _rotulo("[Curso], ", "[Instituição] ([ano de conclusão])"),
        _p("Habilidades", "Heading2"),
        _marcador("[Habilidade ou ferramenta]"),
        _marcador("[Habilidade ou ferramenta]"),
        _p("Idiomas", "Heading2"),
        _marcador("[Idioma e nível]"),
    ]))


def _ata() -> ModeloPronto:
    return ModeloPronto(Documento(titulo="Ata de reunião", paragrafos=[
        _p("Ata da reunião de [assunto]", "Title", espaco_depois_tw=240),
        _rotulo("Data: ", "[dia/mês/ano]"),
        _rotulo("Horário: ", "[início] às [fim]"),
        _rotulo("Local: ", "[local ou link da reunião]"),
        _rotulo("Redigida por: ", "[nome]"),
        _p("Participantes", "Heading2"),
        _marcador("[Nome e cargo]"),
        _marcador("[Nome e cargo]"),
        _p("Pauta", "Heading2"),
        _numerado("[Primeiro assunto]"),
        _numerado("[Segundo assunto]"),
        _p("Deliberações", "Heading2"),
        _p("[Registre o que foi discutido e decidido em cada assunto da pauta.]"),
        _p("Encaminhamentos", "Heading2"),
        _tabela(("Responsável", "Ação", "Prazo"), 3),
        _p("", espaco_antes_tw=0),
        _p("Nada mais havendo a tratar, a reunião foi encerrada às [horário]. "
           "Esta ata vai assinada por quem a redigiu e pelos presentes.", espaco_antes_tw=240),
    ]))


_MONTADORES = {"em_branco": _em_branco, "carta": _carta, "relatorio": _relatorio,
               "curriculo": _curriculo, "ata": _ata}


def ids() -> tuple[str, ...]:
    return tuple(d.id for d in MODELOS)


def montar(id_: str, fonte: str = "Calibri", tamanho_pt: float = 11,
           papel: str = "A4") -> ModeloPronto:
    """O modelo `id_` com a fonte e o papel das preferencias. KeyError se o id nao existe."""
    pronto = _MONTADORES[id_]()
    doc = pronto.documento
    doc.estilos = catalogo_de_documento_novo(fonte, tamanho_pt)
    if papel != "A4":
        doc.pagina = Pagina().com_papel(papel)
    return pronto
