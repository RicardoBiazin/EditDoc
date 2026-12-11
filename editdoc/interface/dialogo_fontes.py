"""Referencias > Citacoes e Bibliografia: os dialogos de fonte, de gerenciar fontes e de citacao.

Os dialogos so' perguntam. A fonte nova e a editada entram no `Catalogo` (`modelo/citacoes.py`); quem
insere o campo no texto, num passo de desfazer, e' `edicao/citacoes.py`.

- `DialogoFonte`: o formulario de uma fonte (livro, artigo de periodico, capitulo de livro, site,
  relatorio, tese). Os campos que o tipo nao usa ficam escondidos; os autores vao numa tabela
  (sobrenome, nome ou instituicao). Nao fecha com erro: o motivo aparece no proprio dialogo.
- `DialogoFontes`: a lista das fontes do documento, com Nova, Editar e Excluir, como o Gerenciador de
  Fontes do Word. As mudancas valem na hora (so' Fechar).
- `DialogoCitacao`: a fonte (ou varias) da citacao, a pagina, omitir autor e ano, prefixo e sufixo, e
  a previa do texto no estilo do documento.
"""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QAbstractButton, QAbstractItemView, QCheckBox, QComboBox, QDialog,
                               QDialogButtonBox, QFormLayout, QHBoxLayout, QHeaderView, QLabel,
                               QLineEdit, QListWidget, QListWidgetItem, QPushButton, QTableWidget,
                               QTableWidgetItem, QVBoxLayout)

from editdoc.formato_docx.citacoes import novo_guid
from editdoc.interface import dialogos_modais
from editdoc.modelo import citacoes as mod

#: Campos de cada tipo (o resto fica escondido).
_CAMPOS_DO_TIPO = {
    "livro": ("titulo", "ano", "edicao", "cidade", "editora"),
    "artigo": ("titulo", "ano", "periodico", "volume", "numero", "paginas", "cidade", "url",
               "acesso"),
    "capitulo": ("titulo", "ano", "titulo_obra", "autores_obra", "edicao", "cidade", "editora",
                 "paginas"),
    "site": ("titulo", "ano", "titulo_site", "url", "acesso"),
    "relatorio": ("titulo", "ano", "cidade", "instituicao"),
    "tese": ("titulo", "ano", "cidade", "instituicao", "tipo_trabalho"),
    "outro": ("titulo", "ano", "edicao", "cidade", "editora", "url"),
}
#: Rotulo e dica de cada campo de texto.
_ROTULOS = {
    "titulo": ("&Título:", "Título"), "ano": ("&Ano:", "Ano"), "edicao": ("&Edição:", "Edição"),
    "cidade": ("&Cidade:", "Cidade"), "editora": ("Edi&tora:", "Editora"),
    "periodico": ("&Periódico:", "Nome do periódico"), "volume": ("&Volume:", "Volume"),
    "numero": ("&Número:", "Número"), "paginas": ("Pá&ginas:", "Páginas"),
    "url": ("&URL:", "Endereço (URL)"), "titulo_obra": ("Título da &obra:", "Título da obra"),
    "titulo_site": ("Nome do &site:", "Nome do site"),
    "instituicao": ("&Instituição:", "Instituição"),
    "tipo_trabalho": ("Tipo do &trabalho:", "Tipo do trabalho"),
}
_DICAS = {
    "edicao": "Um número (2) vira \"2. ed.\".",
    "paginas": "Do artigo ou do capítulo, por exemplo 10-20.",
    "tipo_trabalho": "Por exemplo: Tese (Doutorado em Física), Dissertação (Mestrado em Direito).",
}


def _botoes(dialogo: QDialog, ok: str, cancelar: str = "Cancelar") -> QDialogButtonBox:
    botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                              QDialogButtonBox.StandardButton.Cancel)
    botoes.button(QDialogButtonBox.StandardButton.Ok).setText(ok)
    botoes.button(QDialogButtonBox.StandardButton.Cancel).setText(cancelar)
    botoes.accepted.connect(dialogo.accept)
    botoes.rejected.connect(dialogo.reject)
    return botoes


def _autores_da_tabela(tabela: QTableWidget) -> tuple:
    saida = []
    for linha in range(tabela.rowCount()):
        celulas = [(tabela.item(linha, c).text() if tabela.item(linha, c) else "") for c in range(3)]
        autor = mod.Autor(*(mod.limpar(t, 400) for t in celulas))
        if not autor.vazio():
            saida.append(autor)
    return tuple(saida)


def _autores_do_texto(texto: str) -> tuple:
    """"Sobrenome, Nome; Instituto X" -> autores. Sem virgula e' instituicao."""
    saida = []
    for parte in texto.split(";"):
        parte = mod.limpar(parte, 400)
        if not parte:
            continue
        if "," in parte:
            sobrenome, _v, nome = parte.partition(",")
            saida.append(mod.Autor(mod.limpar(sobrenome, 200), mod.limpar(nome, 200)))
        else:
            saida.append(mod.Autor(entidade=parte))
    return tuple(saida)


def _texto_dos_autores(autores: tuple) -> str:
    return "; ".join(a.entidade or (f"{a.sobrenome}, {a.nome}" if a.nome else a.sobrenome)
                     for a in autores)


class DialogoFonte(QDialog):
    """O formulario de uma fonte. `fonte`: a que se edita (None = nova)."""

    def __init__(self, pai, catalogo: mod.Catalogo, fonte: mod.Fonte | None = None) -> None:
        super().__init__(pai)
        self.catalogo = catalogo
        self._editando = fonte
        self.setWindowTitle("Editar fonte" if fonte else "Criar fonte")
        self.setMinimumWidth(520)
        base = fonte or mod.Fonte(tag="")
        self._guid = base.guid
        self._tipo_word, self._bruto = base.tipo_word, base.bruto
        layout = QVBoxLayout(self)
        self.form = QFormLayout()
        self.tipo = QComboBox()
        self.tipo.setAccessibleName("Tipo de fonte")
        tipos = list(mod.TIPOS)
        if base.tipo == "outro":
            tipos.append("outro")
        for t in tipos:
            self.tipo.addItem(mod.NOMES_DE_TIPO[t], t)
        self.tipo.setCurrentIndex(max(0, tipos.index(base.tipo) if base.tipo in tipos else 0))
        self.form.addRow("Tipo de &fonte:", self.tipo)
        self.tag = QLineEdit(base.tag)
        self.tag.setAccessibleName("Etiqueta da fonte")
        self.tag.setMaxLength(mod.TAG_MAXIMA)
        self.tag.setPlaceholderText("gerada do autor e do ano")
        self.tag.setToolTip("O nome curto da fonte no campo de citação (CITATION). Sem espaços.")
        if fonte is not None:
            self.tag.setReadOnly(True)
        self.form.addRow("&Etiqueta (tag):", self.tag)
        layout.addLayout(self.form)
        # Autores: sobrenome, nome ou instituicao, um por linha.
        self.autores = self._tabela(base.autores, "Autores")
        self._autores_rotulo = QLabel("&Autores:")
        self._autores_rotulo.setBuddy(self.autores)
        layout.addWidget(self._autores_rotulo)
        layout.addWidget(self.autores)
        layout.addLayout(self._botoes_da_tabela(self.autores, "autor"))
        self._rotulos: dict[str, QLabel] = {}
        self._campos: dict[str, QLineEdit] = {}
        self.form2 = QFormLayout()
        for chave, (rotulo, nome) in _ROTULOS.items():
            campo = QLineEdit(getattr(base, chave))
            campo.setAccessibleName(nome)
            campo.setMaxLength(mod.TEXTO_MAXIMO)
            if chave in _DICAS:
                campo.setToolTip(_DICAS[chave])
            self._campos[chave] = campo
            self.form2.addRow(rotulo, campo)
            self._rotulos[chave] = self.form2.labelForField(campo)
            if chave == "titulo_obra":
                self.autores_obra = QLineEdit(_texto_dos_autores(base.autores_obra))
                self.autores_obra.setAccessibleName("Autores da obra")
                self.autores_obra.setToolTip("Sobrenome, Nome; outro autor. Sem vírgula, "
                                             "é uma instituição.")
                self.form2.addRow("Autores da o&bra:", self.autores_obra)
                self._rotulos["autores_obra"] = self.form2.labelForField(self.autores_obra)
                self._campos["autores_obra"] = self.autores_obra
        self.acesso_dia = QLineEdit(base.acesso_dia)
        self.acesso_mes = QLineEdit(base.acesso_mes)
        self.acesso_ano = QLineEdit(base.acesso_ano)
        for campo, nome in ((self.acesso_dia, "Dia do acesso"), (self.acesso_mes, "Mês do acesso"),
                            (self.acesso_ano, "Ano do acesso")):
            campo.setAccessibleName(nome)
            campo.setMaximumWidth(80)
        self.acesso_dia.setPlaceholderText("dia")
        self.acesso_mes.setPlaceholderText("mês")
        self.acesso_ano.setPlaceholderText("ano")
        linha = QHBoxLayout()
        for campo in (self.acesso_dia, self.acesso_mes, self.acesso_ano):
            linha.addWidget(campo)
        linha.addStretch(1)
        self.form2.addRow("Data do a&cesso:", linha)
        self._rotulos["acesso"] = self.form2.labelForField(linha)
        layout.addLayout(self.form2)
        self.erro = QLabel()
        self.erro.setAccessibleName("Problema na fonte")
        self.erro.setWordWrap(True)
        self.erro.setStyleSheet("color: #B00020;")
        layout.addWidget(self.erro)
        layout.addWidget(_botoes(self, "OK"))
        self.tipo.currentIndexChanged.connect(self._mostrar_campos)
        self._mostrar_campos()

    @staticmethod
    def _tabela(autores: tuple, nome: str) -> QTableWidget:
        tabela = QTableWidget(0, 3)
        tabela.setAccessibleName(nome)
        tabela.setHorizontalHeaderLabels(["Sobrenome", "Nome", "Instituição"])
        tabela.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        tabela.setMaximumHeight(130)
        tabela.setCornerButtonEnabled(False)
        canto = tabela.findChild(QAbstractButton)  # o botao do canto da grade nao tem nome
        if canto is not None:
            canto.setAccessibleName("Selecionar todos os autores")
        tabela.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        for a in autores:
            DialogoFonte._linha(tabela, a)
        return tabela

    @staticmethod
    def _linha(tabela: QTableWidget, autor: mod.Autor | None = None) -> None:
        autor = autor or mod.Autor()
        n = tabela.rowCount()
        tabela.insertRow(n)
        for c, texto in enumerate((autor.sobrenome, autor.nome, autor.entidade)):
            tabela.setItem(n, c, QTableWidgetItem(texto))

    def _botoes_da_tabela(self, tabela: QTableWidget, nome: str) -> QHBoxLayout:
        linha = QHBoxLayout()
        mais = QPushButton("Adicionar autor")
        mais.setAccessibleName("Adicionar autor")
        mais.clicked.connect(lambda: (self._linha(tabela), tabela.setCurrentCell(
            tabela.rowCount() - 1, 0), tabela.editItem(tabela.item(tabela.rowCount() - 1, 0))))
        menos = QPushButton("Remover autor")
        menos.setAccessibleName("Remover autor")
        menos.clicked.connect(lambda: tabela.removeRow(tabela.currentRow())
                              if tabela.currentRow() >= 0 else None)
        linha.addWidget(mais)
        linha.addWidget(menos)
        linha.addStretch(1)
        return linha

    def _mostrar_campos(self, *_args) -> None:
        tipo = self.tipo.currentData()
        usados = _CAMPOS_DO_TIPO.get(tipo, ())
        for chave, rotulo in self._rotulos.items():
            visivel = chave in usados
            rotulo.setVisible(visivel)
            campo = self._campos.get(chave)
            if campo is not None:
                campo.setVisible(visivel)
        mostrar = "acesso" in usados
        for campo in (self.acesso_dia, self.acesso_mes, self.acesso_ano):
            campo.setVisible(mostrar)

    def fonte(self) -> mod.Fonte:
        """A fonte do formulario (limpa; a tag vazia e' gerada). Pode nao ser valida: `problemas`."""
        tipo = self.tipo.currentData()
        usados = _CAMPOS_DO_TIPO.get(tipo, ())
        texto = {c: (self._campos[c].text() if c in usados else "") for c in _ROTULOS}
        f = mod.Fonte(
            tag=self.tag.text(), tipo=tipo, autores=_autores_da_tabela(self.autores),
            autores_obra=_autores_do_texto(self.autores_obra.text()) if "autores_obra" in usados
            else (), acesso_dia=self.acesso_dia.text() if "acesso" in usados else "",
            acesso_mes=self.acesso_mes.text() if "acesso" in usados else "",
            acesso_ano=self.acesso_ano.text() if "acesso" in usados else "", guid=self._guid,
            tipo_word=self._tipo_word, bruto=self._bruto, **texto)
        f = mod.limpar_fonte(f)
        if not f.tag and self._editando is None:
            outras = [x.tag for x in self.catalogo.fontes]
            f = f.com(tag=mod.gerar_tag(f, outras))
        return f

    def accept(self) -> None:
        f = self.fonte()
        problemas = mod.problemas(f, self.catalogo, nova=self._editando is None)
        if problemas:
            self.erro.setText("\n".join(problemas))
            return
        self._resultado = f
        super().accept()

    def resultado(self) -> mod.Fonte:
        return self._resultado


def pedir_fonte(pai, catalogo: mod.Catalogo, fonte: mod.Fonte | None = None) -> mod.Fonte | None:
    dialogo = DialogoFonte(pai, catalogo, fonte)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.resultado()
    finally:
        dialogo.deleteLater()


def fonte_nova(pai, catalogo: mod.Catalogo, pedir=None) -> mod.Fonte | None:
    """Pede e cadastra uma fonte nova no catalogo. Devolve a fonte, ou None se cancelou."""
    f = (pedir or pedir_fonte)(pai, catalogo, None)
    if f is None:
        return None
    if not mod.guid_valido(f.guid):
        f = f.com(guid=novo_guid())
    catalogo.adicionar(f)
    return f


class DialogoFontes(QDialog):
    """O gerenciador de fontes: a lista do documento com Nova, Editar e Excluir."""

    def __init__(self, pai, catalogo: mod.Catalogo) -> None:
        super().__init__(pai)
        self.catalogo = catalogo
        self.setWindowTitle("Gerenciar fontes")
        self.setMinimumWidth(560)
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Fontes deste documento:"))
        self.lista = QListWidget()
        self.lista.setAccessibleName("Fontes do documento")
        layout.addWidget(self.lista)
        linha = QHBoxLayout()
        self.botao_nova = QPushButton("&Nova...")
        self.botao_editar = QPushButton("&Editar...")
        self.botao_excluir = QPushButton("E&xcluir")
        for b, nome in ((self.botao_nova, "Nova fonte"), (self.botao_editar, "Editar fonte"),
                        (self.botao_excluir, "Excluir fonte")):
            b.setAccessibleName(nome)
            linha.addWidget(b)
        linha.addStretch(1)
        layout.addLayout(linha)
        self.aviso = QLabel()
        self.aviso.setAccessibleName("Situação do catálogo")
        self.aviso.setWordWrap(True)
        layout.addWidget(self.aviso)
        botoes = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        botoes.button(QDialogButtonBox.StandardButton.Close).setText("Fechar")
        botoes.rejected.connect(self.accept)
        botoes.accepted.connect(self.accept)
        layout.addWidget(botoes)
        self.botao_nova.clicked.connect(self.nova)
        self.botao_editar.clicked.connect(self.editar)
        self.botao_excluir.clicked.connect(self.excluir)
        self.lista.itemDoubleClicked.connect(lambda _i: self.editar())
        self.lista.currentRowChanged.connect(lambda _r: self._habilitar())
        self._preencher()

    # Trocaveis nos testes: um dialogo modal travaria a suite.
    def _pedir_fonte(self, fonte: mod.Fonte | None) -> mod.Fonte | None:
        return pedir_fonte(self, self.catalogo, fonte)

    def _confirmar_exclusao(self, fonte: mod.Fonte) -> bool:
        return dialogos_modais.confirmar(
            self, "Excluir fonte",
            f"Excluir a fonte \"{fonte.tag}\"? As citações dela no texto continuam, mas o EditDoc "
            "não consegue mais atualizá-las nem listá-la na bibliografia.")

    def _preencher(self, tag: str | None = None) -> None:
        self.lista.clear()
        for f in self.catalogo.fontes:
            item = QListWidgetItem(f"{f.descricao()}  [{f.tag}]")
            item.setData(Qt.ItemDataRole.UserRole, f.tag)
            self.lista.addItem(item)
            if f.tag == tag:
                self.lista.setCurrentItem(item)
        if self.lista.currentRow() < 0 and self.lista.count():
            self.lista.setCurrentRow(0)
        self._habilitar()

    def _atual(self) -> mod.Fonte | None:
        item = self.lista.currentItem()
        return self.catalogo.por_tag(item.data(Qt.ItemDataRole.UserRole)) if item else None

    def _habilitar(self) -> None:
        livre = not self.catalogo.bloqueio
        tem = self._atual() is not None
        self.botao_nova.setEnabled(livre)
        self.botao_editar.setEnabled(livre and tem)
        self.botao_excluir.setEnabled(livre and tem)
        quantas = len(self.catalogo.fontes)
        self.aviso.setText(self.catalogo.bloqueio or (
            f"{quantas} {'fonte' if quantas == 1 else 'fontes'}. Estilo de citação: "
            + (mod.NOMES_DE_ESTILO.get(self.catalogo.estilo, "outro (o EditDoc não o formata)"))
            + "."))

    def nova(self) -> None:
        f = fonte_nova(self, self.catalogo, lambda _p, c, x: self._pedir_fonte(x))
        if f is not None:
            self._preencher(f.tag)

    def editar(self) -> None:
        atual = self._atual()
        if atual is None:
            return
        f = self._pedir_fonte(atual)
        if f is not None and f != atual:
            if not mod.guid_valido(f.guid):
                f = f.com(guid=novo_guid())
            self.catalogo.substituir(atual.tag, f)
        self._preencher(atual.tag)

    def excluir(self) -> None:
        atual = self._atual()
        if atual is None or not self._confirmar_exclusao(atual):
            return
        self.catalogo.remover(atual.tag)
        self._preencher()


def pedir_gerenciar(pai, catalogo: mod.Catalogo) -> None:
    dialogo = DialogoFontes(pai, catalogo)
    try:
        dialogo.exec()
    finally:
        dialogo.deleteLater()


class DialogoCitacao(QDialog):
    """Escolher a(s) fonte(s) da citacao, a pagina e as opcoes. `inicial`: a citacao que se edita."""

    def __init__(self, pai, catalogo: mod.Catalogo, inicial: mod.Citacao | None = None) -> None:
        super().__init__(pai)
        self.catalogo = catalogo
        self.setWindowTitle("Editar citação" if inicial else "Inserir citação")
        self.setMinimumWidth(540)
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("&Fonte (Ctrl ou Shift para escolher mais de uma):"))
        self.lista = QListWidget()
        self.lista.setAccessibleName("Fonte da citação")
        self.lista.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        layout.addWidget(self.lista)
        linha = QHBoxLayout()
        self.botao_nova = QPushButton("&Nova fonte...")
        self.botao_nova.setAccessibleName("Nova fonte")
        self.botao_nova.setEnabled(not catalogo.bloqueio)
        self.botao_nova.clicked.connect(self.nova_fonte)
        linha.addWidget(self.botao_nova)
        linha.addStretch(1)
        layout.addLayout(linha)
        form = QFormLayout()
        self.pagina = QLineEdit(inicial.pagina if inicial else "")
        self.pagina.setAccessibleName("Páginas")
        self.pagina.setToolTip("Por exemplo 10 ou 10-12. Só vale para uma fonte.")
        form.addRow("&Páginas:", self.pagina)
        self.prefixo = QLineEdit(inicial.prefixo if inicial else "")
        self.prefixo.setAccessibleName("Prefixo")
        self.prefixo.setToolTip("Texto antes do autor, por exemplo: ver")
        form.addRow("P&refixo:", self.prefixo)
        self.sufixo = QLineEdit(inicial.sufixo if inicial else "")
        self.sufixo.setAccessibleName("Sufixo")
        self.sufixo.setToolTip("Texto depois do ano ou da página, por exemplo: passim")
        form.addRow("&Sufixo:", self.sufixo)
        layout.addLayout(form)
        self.sem_autor = QCheckBox("Omitir o &autor")
        self.sem_autor.setAccessibleName("Omitir o autor")
        self.sem_autor.setChecked(bool(inicial and inicial.sem_autor))
        self.sem_ano = QCheckBox("Omitir o a&no")
        self.sem_ano.setAccessibleName("Omitir o ano")
        self.sem_ano.setChecked(bool(inicial and inicial.sem_ano))
        layout.addWidget(self.sem_autor)
        layout.addWidget(self.sem_ano)
        self.previa = QLabel()
        self.previa.setAccessibleName("Prévia da citação")
        self.previa.setWordWrap(True)
        layout.addWidget(self.previa)
        botoes = _botoes(self, "OK")
        self._ok = botoes.button(QDialogButtonBox.StandardButton.Ok)
        layout.addWidget(botoes)
        self._preencher(inicial.tags if inicial else ())
        self.lista.itemSelectionChanged.connect(self._atualizar)
        for c in (self.pagina, self.prefixo, self.sufixo):
            c.textChanged.connect(self._atualizar)
        self.sem_autor.toggled.connect(self._atualizar)
        self.sem_ano.toggled.connect(self._atualizar)
        self._atualizar()

    def _pedir_fonte(self) -> mod.Fonte | None:
        return pedir_fonte(self, self.catalogo, None)

    def _preencher(self, escolhidas=()) -> None:
        self.lista.clear()
        alvo = {t.casefold() for t in escolhidas}
        for f in self.catalogo.fontes:
            item = QListWidgetItem(f"{f.descricao()}  [{f.tag}]")
            item.setData(Qt.ItemDataRole.UserRole, f.tag)
            self.lista.addItem(item)
            if f.tag.casefold() in alvo:
                item.setSelected(True)
        if not alvo and self.lista.count():
            self.lista.setCurrentRow(0)
            self.lista.item(0).setSelected(True)

    def nova_fonte(self) -> None:
        f = fonte_nova(self, self.catalogo, lambda _p, c, x: self._pedir_fonte())
        if f is not None:
            self._preencher([f.tag])
            self._atualizar()

    def tags(self) -> list[str]:
        return [i.data(Qt.ItemDataRole.UserRole) for i in self.lista.selectedItems()]

    def citacao(self) -> mod.Citacao | None:
        tags = self.tags()
        if not tags:
            return None
        unica = len(tags) == 1
        return mod.Citacao(tuple(tags), mod.limpar(self.pagina.text(), 200) if unica else "",
                           self.sem_autor.isChecked(), self.sem_ano.isChecked(), False,
                           mod.limpar(self.prefixo.text(), 200), mod.limpar(self.sufixo.text(), 200))

    def _atualizar(self, *_args) -> None:
        cit = self.citacao()
        self._ok.setEnabled(cit is not None)
        self.pagina.setEnabled(len(self.tags()) <= 1)
        if cit is None:
            self.previa.setText("Escolha uma fonte.")
            return
        numeros = {f.tag: i for i, f in enumerate(self.catalogo.fontes, 1)}
        texto = mod.texto_da_citacao(cit, self.catalogo.mapa(), self.catalogo.estilo, numeros)
        self.previa.setText("Prévia: " + (texto or "(o estilo do documento não é formatado pelo "
                                           "EditDoc)"))

    def escolha(self) -> dict:
        cit = self.citacao()
        return {"tags": list(cit.tags), "pagina": cit.pagina, "sem_autor": cit.sem_autor,
                "sem_ano": cit.sem_ano, "prefixo": cit.prefixo, "sufixo": cit.sufixo}


def pedir_citacao(pai, catalogo: mod.Catalogo, inicial: mod.Citacao | None = None) -> dict | None:
    dialogo = DialogoCitacao(pai, catalogo, inicial)
    try:
        if dialogo.exec() != QDialog.DialogCode.Accepted:
            return None
        return dialogo.escolha()
    finally:
        dialogo.deleteLater()
