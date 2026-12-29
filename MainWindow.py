from PySide6 import QtWidgets
from PySide6.QtWidgets import QHBoxLayout, QVBoxLayout
import Window
import ExcelManager


class MainWindow(QtWidgets.QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("SistemaExcel")
        self.showMaximized()

        self.excel_manager = ExcelManager.ExcelManager()
        self.abas = []  # Lista de dicionários: {"nome": str, "arquivo": str, "widget": Window}

        # ---------- Menu superior ----------
        menu = QHBoxLayout()
        menu.setContentsMargins(0, 10, 0, 0)
        menu.setSpacing(5)

        self.btn_nova_aba = QtWidgets.QPushButton("+ Nova Aba")
        self.btn_nova_aba.setMaximumWidth(120)
        self.btn_nova_aba.setStyleSheet("""
                QPushButton {
                    background-color: #7ad154;
                    color: white;
                    border: none;
                    padding: 10px 20px;
                    border-radius: 5px;
                }
                QPushButton:hover {
                    background-color: #82c963;
                }
            """)
        self.btn_nova_aba.clicked.connect(self.criar_nova_aba_dialog)

        self.btn_salvar_abas = QtWidgets.QPushButton("Salvar Abas")
        self.btn_salvar_abas.setMaximumWidth(110)
        self.btn_salvar_abas.setStyleSheet("""
                QPushButton {
                    background-color: #2d3748;
                    color: white;
                    border: none;
                    padding: 10px 20px;
                    border-radius: 5px;
                }
                QPushButton:hover {
                    background-color: #4a5568;
                }
            """)
        self.btn_salvar_abas.clicked.connect(self.salvar_config_abas)

        menu.addSpacing(20)
        menu.addWidget(self.btn_nova_aba)
        menu.addSpacing(20)
        menu.addWidget(self.btn_salvar_abas)
        menu.addStretch()

        # ---------- QTabWidget para abas dinâmicas ----------
        self.tab_widget = QtWidgets.QTabWidget()
        self.tab_widget.setSizePolicy(QtWidgets.QSizePolicy.Expanding, QtWidgets.QSizePolicy.Expanding)
        # O X de fechar é adicionado manualmente por aba (com cor branca e sem fundo)
        self.tab_widget.setStyleSheet("""
            QTabBar::tab {
                background: #2d3748;
                color: white;
                padding: 8px 24px;
                margin: 6px;
                border-top-left-radius: 4px;
                border-top-right-radius: 4px;
                font-size: 14px;
                min-width: 100px;
            }
            QTabBar::tab:selected {
                background: #4a5568;
            }
            QTabBar::tab:hover {
                background: #4a5568;
            }
        """)

        # Carrega abas salvas no JSON ou cria abas padrão
        abas_salvas = ExcelManager.ExcelManager.carregar_config_abas()
        if abas_salvas:
            for aba in abas_salvas:
                self.adicionar_aba(aba["nome"], aba["arquivo"])
        else:
            # Abas padrão se não houver configuração salva
            self.adicionar_aba("Login", ".\\Planilhas\\login.xlsx")
            self.adicionar_aba("Voucher", ".\\Planilhas\\voucher.xlsx")
            self.adicionar_aba("Reposições", ".\\Planilhas\\reposicao.xlsx")
            self.adicionar_aba("Experimental", ".\\Planilhas\\experimental.xlsx")

        self.layout = QVBoxLayout()
        self.layout.setContentsMargins(0, 0, 0, 0)
        self.layout.setSpacing(0)
        self.layout.addLayout(menu, stretch=0)
        self.layout.addSpacing(8)
        self.layout.addWidget(self.tab_widget, stretch=1)
        self.setLayout(self.layout)

    # ------------------------------------------------------------------
    # Gerenciamento de abas dinâmicas
    # ------------------------------------------------------------------

    def adicionar_aba(self, nome, arquivo):
        """Cria e adiciona uma nova aba com o Window correspondente."""
        # Garante que o arquivo Excel exista
        ExcelManager.ExcelManager.criar_arquivo_exemplo(arquivo)

        widget = Window.Window(self.tab_widget, arquivo, tab_name=nome)
        idx = self.tab_widget.addTab(widget, nome)
        self.tab_widget.setCurrentIndex(idx)

        # Botão X de fechar customizado (branco, sem fundo)
        btn_fechar = QtWidgets.QPushButton("×")
        btn_fechar.setFixedSize(24, 24)
        btn_fechar.setStyleSheet("""
            QPushButton {
                color: white;
                background: transparent;
                border: none;
                font-size: 20px;
                margin-right: 8px;
            }
        """)
        btn_fechar.clicked.connect(lambda checked, index=idx: self.fechar_aba(index))
        self.tab_widget.tabBar().setTabButton(
            idx, QtWidgets.QTabBar.RightSide, btn_fechar
        )

        self.abas.append({
            "nome": nome,
            "arquivo": arquivo,
            "widget": widget,
        })

    def criar_nova_aba_dialog(self):
        """Abre diálogo para criar uma nova aba."""
        nome, ok1 = QtWidgets.QInputDialog.getText(
            self, "Nova Aba", "Nome da aba:"
        )
        if not ok1 or not nome.strip():
            return

        nome = nome.strip()

        # Verifica se já existe aba com esse nome
        for aba in self.abas:
            if aba["nome"] == nome:
                QtWidgets.QMessageBox.warning(
                    self, "Aviso", f"Já existe uma aba chamada '{nome}'."
                )
                return

        arquivo, ok2 = QtWidgets.QFileDialog.getOpenFileName(
            self, "Selecione o arquivo Excel", "", "Excel Files (*.xlsx *.xls)"
        )
        if not ok2 or not arquivo:
            return

        # Cria arquivo exemplo se não existir
        ExcelManager.ExcelManager.criar_arquivo_exemplo(arquivo)

        self.adicionar_aba(nome, arquivo)
        self.salvar_config_abas()

    def fechar_aba(self, index):
        """Remove a aba pelo índice."""
        if index < 0 or index >= len(self.abas):
            return

        resposta = QtWidgets.QMessageBox.question(
            self,
            "Fechar Aba",
            f"Deseja realmente fechar a aba '{self.abas[index]['nome']}'?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
        )
        if resposta == QtWidgets.QMessageBox.Yes:
            self.tab_widget.removeTab(index)
            del self.abas[index]
            self.salvar_config_abas()

    def salvar_config_abas(self):
        """Salva a configuração atual das abas no arquivo JSON."""
        abas_salvas = [
            {"nome": aba["nome"], "arquivo": aba["arquivo"]}
            for aba in self.abas
        ]
        if ExcelManager.ExcelManager.salvar_config_abas(abas_salvas):
            QtWidgets.QMessageBox.information(
                self, "Sucesso", "Configuração de abas salva com sucesso!"
            )
        else:
            QtWidgets.QMessageBox.critical(
                self, "Erro", "Falha ao salvar configuração de abas."
            )
