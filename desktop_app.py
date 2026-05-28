import sqlite3
import sys
import unicodedata
import webbrowser
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from PySide6.QtCore import QDate, QTimer, Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDateEdit,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)


APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DB_PATH = APP_DIR / "cnds.db"

TIPOS_CND = ["Municipal", "Federal", "Trabalhista", "FGTS", "Estadual"]
UFS = [
    "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS",
    "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC",
    "SP", "SE", "TO",
]


def conectar():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def inicializar_banco():
    with conectar() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS cnds (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cnpj TEXT NOT NULL,
                razao_social TEXT NOT NULL,
                uf TEXT NOT NULL,
                tipo_cnd TEXT NOT NULL,
                emissao TEXT NOT NULL,
                vencimento TEXT NOT NULL,
                link TEXT,
                responsavel TEXT NOT NULL,
                criado_em TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )


def qdate_para_iso(valor):
    return valor.toPython().isoformat()


def iso_para_br(valor):
    return datetime.strptime(valor, "%Y-%m-%d").strftime("%d/%m/%Y")


def iso_para_qdate(valor):
    data = datetime.strptime(valor, "%Y-%m-%d").date()
    return QDate(data.year, data.month, data.day)


def calcular_status(vencimento_iso):
    dias = (datetime.strptime(vencimento_iso, "%Y-%m-%d").date() - date.today()).days
    if dias < 0:
        return "Vencida", dias
    if dias <= 30:
        return "Alerta", dias
    return "Regular", dias


def normalizar_texto(valor):
    texto = str(valor or "").strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    return "".join(char for char in texto if not unicodedata.combining(char))


def normalizar_link(link):
    link = str(link or "").strip()
    if link and not link.lower().startswith(("http://", "https://")):
        return f"https://{link}"
    return link


def data_excel_para_iso(valor):
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    if isinstance(valor, date):
        return valor.isoformat()

    texto = str(valor or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, formato).date().isoformat()
        except ValueError:
            pass
    raise ValueError("data inválida")


def ordenar_registros(registros):
    prioridade = {"Vencida": 0, "Alerta": 1, "Regular": 2}

    def chave(row):
        status, _dias = calcular_status(row["vencimento"])
        return prioridade[status], row["vencimento"], normalizar_texto(row["razao_social"])

    return sorted(registros, key=chave)


def montar_linha_relatorio(row):
    status, dias = calcular_status(row["vencimento"])
    return [
        row["cnpj"],
        row["razao_social"],
        row["uf"],
        row["tipo_cnd"],
        iso_para_br(row["emissao"]),
        iso_para_br(row["vencimento"]),
        status,
        dias,
        row["responsavel"],
        row["link"] or "",
    ]


class ControleCND(QMainWindow):
    def __init__(self):
        super().__init__()
        inicializar_banco()
        self.registro_id = None
        self.alerta_inicial_exibido = False
        self.ultimo_contadores = {"total": 0, "vencidas": 0, "alerta": 0, "regulares": 0}

        self.setWindowTitle("Controle de CNDs")
        self.resize(1220, 720)
        self.setMinimumSize(1040, 620)

        self._montar_tela()
        self.carregar_tabela()

    def showEvent(self, event):
        super().showEvent(event)
        if not self.alerta_inicial_exibido:
            self.alerta_inicial_exibido = True
            QTimer.singleShot(300, self.mostrar_alerta_inicial)

    def _montar_tela(self):
        raiz = QWidget()
        raiz.setObjectName("raiz")
        self.setCentralWidget(raiz)

        principal = QVBoxLayout(raiz)
        principal.setContentsMargins(18, 18, 18, 18)
        principal.setSpacing(14)

        topo = QHBoxLayout()
        titulo = QLabel("Controle de CNDs")
        titulo.setObjectName("titulo")
        topo.addWidget(titulo)
        topo.addStretch()

        btn_importar = QPushButton("Importar Excel")
        btn_importar.clicked.connect(self.importar_excel)
        topo.addWidget(btn_importar)

        btn_exportar = QPushButton("Exportar Excel")
        btn_exportar.clicked.connect(self.exportar_excel)
        topo.addWidget(btn_exportar)
        principal.addLayout(topo)

        self.metricas = {}
        grid_metricas = QGridLayout()
        for indice, (chave, texto) in enumerate(
            [("total", "Total"), ("vencidas", "Vencidas"), ("alerta", "Alerta"), ("regulares", "Regulares")]
        ):
            card = QWidget()
            card.setObjectName("card")
            layout = QVBoxLayout(card)
            layout.setContentsMargins(14, 12, 14, 12)
            label = QLabel(texto)
            valor = QLabel("0")
            valor.setObjectName("metrica")
            layout.addWidget(label)
            layout.addWidget(valor)
            self.metricas[chave] = valor
            grid_metricas.addWidget(card, 0, indice)
        principal.addLayout(grid_metricas)

        conteudo = QHBoxLayout()
        conteudo.setSpacing(14)
        principal.addLayout(conteudo, stretch=1)

        conteudo.addWidget(self._criar_formulario(), stretch=1)
        conteudo.addWidget(self._criar_painel_lista(), stretch=3)

        self.setStyleSheet(
            """
            QWidget#raiz { background: #f5f7fb; color: #1f2937; font-family: Segoe UI; font-size: 12px; }
            QLabel#titulo { font-size: 24px; font-weight: 700; }
            QWidget#card, QWidget#formulario, QWidget#lista { background: white; border: 1px solid #e5e7eb; border-radius: 6px; }
            QLabel#metrica { font-size: 24px; font-weight: 700; }
            QLineEdit, QComboBox, QDateEdit { padding: 7px; border: 1px solid #d1d5db; border-radius: 4px; background: white; }
            QPushButton { padding: 8px 12px; border-radius: 4px; border: 1px solid #2563eb; background: #2563eb; color: white; font-weight: 600; }
            QPushButton:hover { background: #1d4ed8; }
            QTableWidget { background: white; border: 1px solid #e5e7eb; gridline-color: #eef2f7; }
            QHeaderView::section { background: #f8fafc; padding: 6px; border: 1px solid #e5e7eb; font-weight: 700; }
            """
        )

    def _criar_formulario(self):
        painel = QWidget()
        painel.setObjectName("formulario")
        layout = QVBoxLayout(painel)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        subtitulo = QLabel("Cadastro")
        subtitulo.setStyleSheet("font-size: 16px; font-weight: 700;")
        layout.addWidget(subtitulo)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignLeft)

        self.cnpj = QLineEdit()
        self.razao_social = QLineEdit()
        self.uf = QComboBox()
        self.uf.addItems(UFS)
        self.uf.setCurrentText("SP")
        self.tipo_cnd = QComboBox()
        self.tipo_cnd.addItems(TIPOS_CND)
        self.emissao = QDateEdit(QDate.currentDate())
        self.emissao.setCalendarPopup(True)
        self.emissao.setDisplayFormat("dd/MM/yyyy")
        self.vencimento = QDateEdit(QDate.currentDate().addDays(30))
        self.vencimento.setCalendarPopup(True)
        self.vencimento.setDisplayFormat("dd/MM/yyyy")
        self.link = QLineEdit()
        self.responsavel = QLineEdit()

        form.addRow("CNPJ", self.cnpj)
        form.addRow("Razão Social", self.razao_social)
        form.addRow("UF", self.uf)
        form.addRow("Tipo de CND", self.tipo_cnd)
        form.addRow("Emissão", self.emissao)
        form.addRow("Vencimento", self.vencimento)
        form.addRow("Link", self.link)
        form.addRow("Responsável", self.responsavel)
        layout.addLayout(form)

        botoes = QHBoxLayout()
        btn_salvar = QPushButton("Salvar")
        btn_salvar.clicked.connect(self.salvar)
        btn_limpar = QPushButton("Limpar")
        btn_limpar.clicked.connect(self.limpar_formulario)
        botoes.addWidget(btn_salvar)
        botoes.addWidget(btn_limpar)
        layout.addLayout(botoes)

        btn_excluir = QPushButton("Excluir selecionado")
        btn_excluir.clicked.connect(self.excluir)
        layout.addWidget(btn_excluir)
        layout.addStretch()
        return painel

    def _criar_painel_lista(self):
        painel = QWidget()
        painel.setObjectName("lista")
        layout = QVBoxLayout(painel)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(10)

        filtros = QHBoxLayout()
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar por CNPJ ou Razão Social")
        self.filtro_responsavel = QLineEdit()
        self.filtro_responsavel.setPlaceholderText("Responsável")
        self.filtro_tipo = QComboBox()
        self.filtro_tipo.addItems(["Todos"] + TIPOS_CND)
        btn_filtrar = QPushButton("Filtrar")
        btn_filtrar.clicked.connect(self.carregar_tabela)
        filtros.addWidget(self.busca, stretch=2)
        filtros.addWidget(self.filtro_responsavel, stretch=1)
        filtros.addWidget(self.filtro_tipo, stretch=1)
        filtros.addWidget(btn_filtrar)
        layout.addLayout(filtros)

        self.tabela = QTableWidget(0, 11)
        self.tabela.setHorizontalHeaderLabels(
            ["ID", "CNPJ", "Razão Social", "UF", "Tipo", "Emissão", "Vencimento", "Status", "Dias", "Responsável", "Link"]
        )
        self.tabela.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.tabela.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tabela.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabela.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabela.itemSelectionChanged.connect(self.preencher_formulario)
        self.tabela.cellClicked.connect(self.abrir_link_clicado)
        layout.addWidget(self.tabela)
        return painel

    def buscar_registros(self):
        query = "SELECT * FROM cnds WHERE 1=1"
        params = []

        busca = self.busca.text().strip()
        responsavel = self.filtro_responsavel.text().strip()
        tipo = self.filtro_tipo.currentText()

        if busca:
            query += " AND (cnpj LIKE ? OR razao_social LIKE ?)"
            params.extend([f"%{busca}%", f"%{busca}%"])
        if responsavel:
            query += " AND responsavel LIKE ?"
            params.append(f"%{responsavel}%")
        if tipo != "Todos":
            query += " AND tipo_cnd = ?"
            params.append(tipo)

        with conectar() as conn:
            return ordenar_registros(conn.execute(query, params).fetchall())

    def carregar_tabela(self):
        registros = self.buscar_registros()
        self.tabela.setRowCount(0)

        contadores = {"total": 0, "vencidas": 0, "alerta": 0, "regulares": 0}
        cores = {
            "Vencida": QColor("#fee2e2"),
            "Alerta": QColor("#fef3c7"),
            "Regular": QColor("#dcfce7"),
        }

        for row in registros:
            status, dias = calcular_status(row["vencimento"])
            contadores["total"] += 1
            contadores["vencidas" if status == "Vencida" else "alerta" if status == "Alerta" else "regulares"] += 1

            valores = [
                row["id"], row["cnpj"], row["razao_social"], row["uf"], row["tipo_cnd"],
                iso_para_br(row["emissao"]), iso_para_br(row["vencimento"]),
                status, dias, row["responsavel"], row["link"] or "",
            ]

            linha = self.tabela.rowCount()
            self.tabela.insertRow(linha)
            for coluna, valor in enumerate(valores):
                item = QTableWidgetItem(str(valor))
                item.setBackground(cores[status])
                if coluna in (0, 8):
                    item.setTextAlignment(Qt.AlignCenter)
                if coluna == 10 and valor:
                    fonte = QFont()
                    fonte.setUnderline(True)
                    item.setFont(fonte)
                    item.setForeground(QColor("#2563eb"))
                    item.setToolTip("Clique para abrir o link")
                self.tabela.setItem(linha, coluna, item)

        self.ultimo_contadores = contadores
        for chave, valor in contadores.items():
            self.metricas[chave].setText(str(valor))
        self.tabela.resizeColumnsToContents()
        self.tabela.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)

    def mostrar_alerta_inicial(self):
        vencidas = self.ultimo_contadores["vencidas"]
        alerta = self.ultimo_contadores["alerta"]
        mensagens = []
        if vencidas:
            mensagens.append(f"Existem {vencidas} CNDs vencidas.")
        if alerta:
            mensagens.append(f"Existem {alerta} CNDs vencendo em até 30 dias.")
        if mensagens:
            QMessageBox.warning(self, "Atenção às CNDs", "\n".join(mensagens))

    def abrir_link_clicado(self, linha, coluna):
        if coluna != 10:
            return

        item = self.tabela.item(linha, coluna)
        if not item or not item.text().strip():
            return

        webbrowser.open(normalizar_link(item.text()))

    def salvar(self):
        dados = {
            "cnpj": self.cnpj.text().strip(),
            "razao_social": self.razao_social.text().strip(),
            "uf": self.uf.currentText(),
            "tipo_cnd": self.tipo_cnd.currentText(),
            "emissao": qdate_para_iso(self.emissao.date()),
            "vencimento": qdate_para_iso(self.vencimento.date()),
            "link": self.link.text().strip(),
            "responsavel": self.responsavel.text().strip(),
        }

        if not all([dados["cnpj"], dados["razao_social"], dados["responsavel"]]):
            QMessageBox.warning(self, "Campos obrigatórios", "Preencha CNPJ, Razão Social e Responsável.")
            return

        with conectar() as conn:
            if self.registro_id:
                conn.execute(
                    """
                    UPDATE cnds
                    SET cnpj = ?, razao_social = ?, uf = ?, tipo_cnd = ?,
                        emissao = ?, vencimento = ?, link = ?, responsavel = ?
                    WHERE id = ?
                    """,
                    (
                        dados["cnpj"], dados["razao_social"], dados["uf"], dados["tipo_cnd"],
                        dados["emissao"], dados["vencimento"], dados["link"], dados["responsavel"],
                        self.registro_id,
                    ),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO cnds
                    (cnpj, razao_social, uf, tipo_cnd, emissao, vencimento, link, responsavel)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        dados["cnpj"], dados["razao_social"], dados["uf"], dados["tipo_cnd"],
                        dados["emissao"], dados["vencimento"], dados["link"], dados["responsavel"],
                    ),
                )

        self.limpar_formulario()
        self.carregar_tabela()

    def preencher_formulario(self):
        itens = self.tabela.selectedItems()
        if not itens:
            return

        linha = itens[0].row()
        self.registro_id = self.tabela.item(linha, 0).text()
        self.cnpj.setText(self.tabela.item(linha, 1).text())
        self.razao_social.setText(self.tabela.item(linha, 2).text())
        self.uf.setCurrentText(self.tabela.item(linha, 3).text())
        self.tipo_cnd.setCurrentText(self.tabela.item(linha, 4).text())
        self.responsavel.setText(self.tabela.item(linha, 9).text())
        self.link.setText(self.tabela.item(linha, 10).text())

        with conectar() as conn:
            row = conn.execute("SELECT emissao, vencimento FROM cnds WHERE id = ?", (self.registro_id,)).fetchone()
        if row:
            self.emissao.setDate(iso_para_qdate(row["emissao"]))
            self.vencimento.setDate(iso_para_qdate(row["vencimento"]))

    def limpar_formulario(self):
        self.registro_id = None
        self.cnpj.clear()
        self.razao_social.clear()
        self.uf.setCurrentText("SP")
        self.tipo_cnd.setCurrentText("Federal")
        self.emissao.setDate(QDate.currentDate())
        self.vencimento.setDate(QDate.currentDate().addDays(30))
        self.link.clear()
        self.responsavel.clear()
        self.tabela.clearSelection()

    def excluir(self):
        if not self.registro_id:
            QMessageBox.information(self, "Selecione um registro", "Selecione uma CND para excluir.")
            return

        resposta = QMessageBox.question(self, "Confirmar exclusão", "Deseja excluir a CND selecionada?")
        if resposta != QMessageBox.Yes:
            return

        with conectar() as conn:
            conn.execute("DELETE FROM cnds WHERE id = ?", (self.registro_id,))
        self.limpar_formulario()
        self.carregar_tabela()

    def importar_excel(self):
        caminho, _ = QFileDialog.getOpenFileName(self, "Importar planilha", "", "Excel (*.xlsx)")
        if not caminho:
            return

        try:
            workbook = load_workbook(caminho, data_only=True)
            sheet = workbook.active
            linhas = list(sheet.iter_rows(values_only=True))
            if not linhas:
                QMessageBox.warning(self, "Planilha vazia", "A planilha não possui dados para importar.")
                return

            cabecalhos = {normalizar_texto(nome): indice for indice, nome in enumerate(linhas[0])}
            aliases = {
                "cnpj": ["cnpj"],
                "razao_social": ["razao social", "razao", "empresa"],
                "uf": ["uf", "estado"],
                "tipo_cnd": ["tipo de cnd", "tipo cnd", "tipo"],
                "emissao": ["emissao", "data emissao"],
                "vencimento": ["vencimento", "data vencimento", "validade"],
                "link": ["link", "url"],
                "responsavel": ["responsavel"],
            }

            indices = {}
            for campo, nomes in aliases.items():
                for nome in nomes:
                    if nome in cabecalhos:
                        indices[campo] = cabecalhos[nome]
                        break

            obrigatorios = ["cnpj", "razao_social", "uf", "tipo_cnd", "emissao", "vencimento", "responsavel"]
            faltando = [campo for campo in obrigatorios if campo not in indices]
            if faltando:
                QMessageBox.warning(
                    self,
                    "Colunas obrigatórias",
                    "A planilha precisa ter as colunas: CNPJ, Razão Social, UF, Tipo de CND, Emissão, Vencimento e Responsável.",
                )
                return

            inseridos = 0
            ignorados = 0
            with conectar() as conn:
                for numero_linha, valores in enumerate(linhas[1:], start=2):
                    if not valores or all(valor in (None, "") for valor in valores):
                        continue

                    try:
                        dados = {}
                        for campo, indice in indices.items():
                            dados[campo] = valores[indice] if indice < len(valores) else ""

                        cnpj = str(dados["cnpj"] or "").strip()
                        razao_social = str(dados["razao_social"] or "").strip()
                        uf = str(dados["uf"] or "").strip().upper()
                        tipo_cnd = str(dados["tipo_cnd"] or "").strip()
                        responsavel = str(dados["responsavel"] or "").strip()

                        if not all([cnpj, razao_social, uf, tipo_cnd, responsavel]):
                            raise ValueError("campos obrigatórios vazios")

                        conn.execute(
                            """
                            INSERT INTO cnds
                            (cnpj, razao_social, uf, tipo_cnd, emissao, vencimento, link, responsavel)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                cnpj,
                                razao_social,
                                uf,
                                tipo_cnd,
                                data_excel_para_iso(dados["emissao"]),
                                data_excel_para_iso(dados["vencimento"]),
                                str(dados.get("link") or "").strip(),
                                responsavel,
                            ),
                        )
                        inseridos += 1
                    except Exception:
                        ignorados += 1
                        print(f"Linha {numero_linha} ignorada na importação.")

            self.carregar_tabela()
            QMessageBox.information(
                self,
                "Importação concluída",
                f"{inseridos} registros importados.\n{ignorados} linhas ignoradas.",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Erro ao importar", f"Não foi possível importar a planilha.\n\n{exc}")

    def exportar_excel(self):
        registros = self.buscar_registros()
        if not registros:
            QMessageBox.information(self, "Sem dados", "Não há registros para exportar.")
            return

        caminho, _ = QFileDialog.getSaveFileName(self, "Salvar relatório", "relatorio_cnds.xlsx", "Excel (*.xlsx)")
        if not caminho:
            return

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "CNDs"
        sheet.append(["CNPJ", "Razão Social", "UF", "Tipo de CND", "Emissão", "Vencimento", "Status", "Dias", "Responsável", "Link"])
        for row in registros:
            sheet.append(montar_linha_relatorio(row))

        for coluna in sheet.columns:
            largura = max(len(str(celula.value or "")) for celula in coluna) + 2
            sheet.column_dimensions[coluna[0].column_letter].width = min(largura, 45)

        workbook.save(caminho)
        QMessageBox.information(self, "Exportação concluída", "Relatório exportado com sucesso.")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    janela = ControleCND()
    janela.show()
    sys.exit(app.exec())
