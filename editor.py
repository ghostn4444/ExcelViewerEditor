#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Visualizador/Editor de arquivos Excel (.xlsx) para Linux
Requisitos: PyQt5, openpyxl
Instalação: pip install PyQt5 openpyxl
"""

import sys
import os
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QFileDialog, QTableWidget, QTableWidgetItem,
    QMessageBox, QLabel, QComboBox, QSpinBox, QHeaderView,
    QAction, QMenuBar, QMenu, QToolBar, QStatusBar, QLineEdit,
    QGroupBox, QFormLayout, QDialog, QDialogButtonBox
)
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import QIcon, QKeySequence
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Border, Side


class FindReplaceDialog(QDialog):
    """Diálogo para localizar e substituir texto"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Localizar e Substituir")
        self.setModal(False)
        
        layout = QFormLayout(self)
        
        self.find_input = QLineEdit()
        self.replace_input = QLineEdit()
        
        layout.addRow("Localizar:", self.find_input)
        layout.addRow("Substituir por:", self.replace_input)
        
        buttons = QDialogButtonBox(
            QDialogButtonBox.Ok | QDialogButtonBox.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addRow(buttons)
    
    def get_values(self):
        return self.find_input.text(), self.replace_input.text()


class ExcelViewer(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.workbook = None
        self.current_sheet = None
        self.sheet_names = []
        self.data = []
        self.unsaved_changes = False
        self.find_dialog = None
        
        self.init_ui()
        self.setup_menu()
        self.setup_toolbar()
        self.setup_statusbar()
        
        # Timer para verificar alterações não salvas
        self.save_timer = QTimer()
        self.save_timer.timeout.connect(self.check_unsaved)
        self.save_timer.start(1000)
    
    def init_ui(self):
        """Inicializa a interface do usuário"""
        self.setWindowTitle("Excel Viewer/Editor - Linux")
        self.setGeometry(100, 100, 1000, 700)
        
        # Widget central
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # Layout principal
        main_layout = QVBoxLayout()
        central_widget.setLayout(main_layout)
        
        # Barra de controle superior
        control_layout = QHBoxLayout()
        
        # Botão Abrir
        self.open_btn = QPushButton("📂 Abrir")
        self.open_btn.clicked.connect(self.open_file)
        control_layout.addWidget(self.open_btn)
        
        # Botão Salvar
        self.save_btn = QPushButton("💾 Salvar")
        self.save_btn.clicked.connect(self.save_file)
        self.save_btn.setEnabled(False)
        control_layout.addWidget(self.save_btn)
        
        # Botão Salvar Como
        self.save_as_btn = QPushButton("📁 Salvar Como")
        self.save_as_btn.clicked.connect(self.save_file_as)
        self.save_as_btn.setEnabled(False)
        control_layout.addWidget(self.save_as_btn)
        
        # Separador
        control_layout.addStretch()
        
        # Seleção de planilha
        control_layout.addWidget(QLabel("Planilha:"))
        self.sheet_combo = QComboBox()
        self.sheet_combo.currentIndexChanged.connect(self.change_sheet)
        self.sheet_combo.setMinimumWidth(150)
        control_layout.addWidget(self.sheet_combo)
        
        # Botão Nova Planilha
        self.new_sheet_btn = QPushButton("➕ Nova")
        self.new_sheet_btn.clicked.connect(self.add_sheet)
        self.new_sheet_btn.setEnabled(False)
        control_layout.addWidget(self.new_sheet_btn)
        
        # Botão Renomear Planilha
        self.rename_sheet_btn = QPushButton("✏️ Renomear")
        self.rename_sheet_btn.clicked.connect(self.rename_sheet)
        self.rename_sheet_btn.setEnabled(False)
        control_layout.addWidget(self.rename_sheet_btn)
        
        # Botão Excluir Planilha
        self.delete_sheet_btn = QPushButton("❌ Excluir")
        self.delete_sheet_btn.clicked.connect(self.delete_sheet)
        self.delete_sheet_btn.setEnabled(False)
        control_layout.addWidget(self.delete_sheet_btn)
        
        main_layout.addLayout(control_layout)
        
        # Grupo de informações
        info_layout = QHBoxLayout()
        self.file_label = QLabel("Nenhum arquivo aberto")
        info_layout.addWidget(self.file_label)
        info_layout.addStretch()
        self.cell_info = QLabel("")
        info_layout.addWidget(self.cell_info)
        main_layout.addLayout(info_layout)
        
        # Tabela
        self.table = QTableWidget()
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        self.table.cellChanged.connect(self.cell_changed)
        self.table.currentCellChanged.connect(self.cell_selected)
        main_layout.addWidget(self.table)
    
    def setup_menu(self):
        """Configura o menu da aplicação"""
        menubar = self.menuBar()
        
        # Menu Arquivo
        file_menu = menubar.addMenu("&Arquivo")
        
        open_action = QAction("&Abrir", self)
        open_action.setShortcut(QKeySequence.Open)
        open_action.triggered.connect(self.open_file)
        file_menu.addAction(open_action)
        
        save_action = QAction("&Salvar", self)
        save_action.setShortcut(QKeySequence.Save)
        save_action.triggered.connect(self.save_file)
        file_menu.addAction(save_action)
        
        save_as_action = QAction("Salvar &Como...", self)
        save_as_action.setShortcut(QKeySequence.SaveAs)
        save_as_action.triggered.connect(self.save_file_as)
        file_menu.addAction(save_as_action)
        
        file_menu.addSeparator()
        
        close_action = QAction("&Fechar", self)
        close_action.setShortcut(QKeySequence.Close)
        close_action.triggered.connect(self.close_file)
        file_menu.addAction(close_action)
        
        file_menu.addSeparator()
        
        exit_action = QAction("&Sair", self)
        exit_action.setShortcut(QKeySequence.Quit)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        # Menu Editar
        edit_menu = menubar.addMenu("&Editar")
        
        find_action = QAction("&Localizar", self)
        find_action.setShortcut(QKeySequence.Find)
        find_action.triggered.connect(self.show_find_dialog)
        edit_menu.addAction(find_action)
        
        # Menu Planilha
        sheet_menu = menubar.addMenu("&Planilha")
        
        add_sheet_action = QAction("&Nova Planilha", self)
        add_sheet_action.triggered.connect(self.add_sheet)
        sheet_menu.addAction(add_sheet_action)
        
        rename_sheet_action = QAction("&Renomear Planilha", self)
        rename_sheet_action.triggered.connect(self.rename_sheet)
        sheet_menu.addAction(rename_sheet_action)
        
        delete_sheet_action = QAction("&Excluir Planilha", self)
        delete_sheet_action.triggered.connect(self.delete_sheet)
        sheet_menu.addAction(delete_sheet_action)
    
    def setup_toolbar(self):
        """Configura a barra de ferramentas"""
        toolbar = self.addToolBar("Ferramentas")
        toolbar.setMovable(False)
        
        # Botão Abrir
        open_action = QAction("📂", self)
        open_action.setToolTip("Abrir arquivo")
        open_action.triggered.connect(self.open_file)
        toolbar.addAction(open_action)
        
        # Botão Salvar
        save_action = QAction("💾", self)
        save_action.setToolTip("Salvar")
        save_action.triggered.connect(self.save_file)
        toolbar.addAction(save_action)
        
        toolbar.addSeparator()
        
        # Botão Localizar
        find_action = QAction("🔍", self)
        find_action.setToolTip("Localizar")
        find_action.triggered.connect(self.show_find_dialog)
        toolbar.addAction(find_action)
    
    def setup_statusbar(self):
        """Configura a barra de status"""
        self.statusBar().showMessage("Pronto")
    
    def open_file(self):
        """Abre um arquivo Excel"""
        if self.unsaved_changes:
            if not self.confirm_discard_changes():
                return
        
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Abrir arquivo Excel",
            "",
            "Arquivos Excel (*.xlsx *.xlsm);;Todos os arquivos (*)"
        )
        
        if file_path:
            try:
                self.load_file(file_path)
            except Exception as e:
                QMessageBox.critical(self, "Erro", f"Erro ao abrir arquivo:\n{str(e)}")
    
    def load_file(self, file_path):
        """Carrega um arquivo Excel"""
        self.current_file = file_path
        self.workbook = openpyxl.load_workbook(file_path, data_only=False)
        self.sheet_names = self.workbook.sheetnames
        
        # Atualiza o combobox de planilhas
        self.sheet_combo.clear()
        self.sheet_combo.addItems(self.sheet_names)
        self.sheet_combo.setCurrentIndex(0)
        
        # Carrega a primeira planilha
        self.current_sheet = self.workbook.active
        self.load_sheet_data()
        
        # Atualiza a interface
        self.setWindowTitle(f"Excel Viewer/Editor - {os.path.basename(file_path)}")
        self.file_label.setText(f"Arquivo: {os.path.basename(file_path)}")
        self.save_btn.setEnabled(True)
        self.save_as_btn.setEnabled(True)
        self.new_sheet_btn.setEnabled(True)
        self.rename_sheet_btn.setEnabled(True)
        self.delete_sheet_btn.setEnabled(True)
        self.unsaved_changes = False
        self.statusBar().showMessage(f"Arquivo carregado: {os.path.basename(file_path)}")
    
    def load_sheet_data(self):
        """Carrega os dados da planilha atual na tabela"""
        if not self.current_sheet:
            return
        
        # Desconecta o sinal para evitar loops
        self.table.cellChanged.disconnect()
        
        # Obtém dados da planilha
        rows = list(self.current_sheet.iter_rows(values_only=True))
        
        if rows:
            # Configura dimensões da tabela
            self.table.setRowCount(len(rows))
            self.table.setColumnCount(max(len(row) for row in rows) if rows else 0)
            
            # Preenche dados
            for i, row in enumerate(rows):
                for j, value in enumerate(row):
                    if value is not None:
                        item = QTableWidgetItem(str(value))
                        self.table.setItem(i, j, item)
            
            # Ajusta cabeçalhos
            self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        else:
            self.table.setRowCount(0)
            self.table.setColumnCount(0)
        
        # Reconecta o sinal
        self.table.cellChanged.connect(self.cell_changed)
        self.statusBar().showMessage(f"Planilha: {self.current_sheet.title} - {self.table.rowCount()} linhas carregadas")
    
    def save_file(self):
        """Salva o arquivo atual"""
        if not self.current_file:
            return self.save_file_as()
        
        try:
            self.save_data_to_workbook()
            self.workbook.save(self.current_file)
            self.unsaved_changes = False
            self.statusBar().showMessage(f"Arquivo salvo: {os.path.basename(self.current_file)}")
            QMessageBox.information(self, "Sucesso", "Arquivo salvo com sucesso!")
            return True
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Erro ao salvar arquivo:\n{str(e)}")
            return False
    
    def save_file_as(self):
        """Salva o arquivo com um novo nome"""
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Salvar arquivo Excel",
            "",
            "Arquivos Excel (*.xlsx);;Todos os arquivos (*)"
        )
        
        if file_path:
            # Adiciona extensão se não tiver
            if not file_path.endswith(('.xlsx', '.xlsm')):
                file_path += '.xlsx'
            
            self.current_file = file_path
            return self.save_file()
        return False
    
    def save_data_to_workbook(self):
        """Salva os dados da tabela no workbook"""
        if not self.current_sheet:
            return
        
        # Limpa a planilha atual
        self.current_sheet.delete_rows(1, self.current_sheet.max_row)
        self.current_sheet.delete_cols(1, self.current_sheet.max_column)
        
        # Escreve os dados da tabela
        for i in range(self.table.rowCount()):
            for j in range(self.table.columnCount()):
                item = self.table.item(i, j)
                if item is not None:
                    value = item.text()
                    # Tenta converter para número
                    try:
                        if '.' in value:
                            value = float(value)
                        else:
                            value = int(value)
                    except ValueError:
                        pass
                    self.current_sheet.cell(row=i+1, column=j+1, value=value)
    
    def close_file(self):
        """Fecha o arquivo atual"""
        if self.unsaved_changes:
            if not self.confirm_discard_changes():
                return
        
        self.current_file = None
        self.workbook = None
        self.current_sheet = None
        self.sheet_names = []
        self.sheet_combo.clear()
        self.table.setRowCount(0)
        self.table.setColumnCount(0)
        self.setWindowTitle("Excel Viewer/Editor - Linux")
        self.file_label.setText("Nenhum arquivo aberto")
        self.save_btn.setEnabled(False)
        self.save_as_btn.setEnabled(False)
        self.new_sheet_btn.setEnabled(False)
        self.rename_sheet_btn.setEnabled(False)
        self.delete_sheet_btn.setEnabled(False)
        self.unsaved_changes = False
        self.statusBar().showMessage("Arquivo fechado")
    
    def change_sheet(self, index):
        """Muda para a planilha selecionada"""
        if index < 0 or not self.workbook:
            return
        
        if self.unsaved_changes:
            if not self.confirm_discard_changes():
                self.sheet_combo.setCurrentIndex(self.sheet_names.index(self.current_sheet.title))
                return
        
        sheet_name = self.sheet_combo.currentText()
        self.current_sheet = self.workbook[sheet_name]
        self.load_sheet_data()
        self.unsaved_changes = False
    
    def add_sheet(self):
        """Adiciona uma nova planilha"""
        if not self.workbook:
            return
        
        sheet_name = f"Planilha{len(self.workbook.sheetnames) + 1}"
        self.workbook.create_sheet(sheet_name)
        self.sheet_names = self.workbook.sheetnames
        self.sheet_combo.addItem(sheet_name)
        self.sheet_combo.setCurrentIndex(len(self.sheet_names) - 1)
        self.unsaved_changes = True
        self.statusBar().showMessage(f"Nova planilha criada: {sheet_name}")
    
    def rename_sheet(self):
        """Renomeia a planilha atual"""
        if not self.current_sheet:
            return
        
        from PyQt5.QtWidgets import QInputDialog
        
        new_name, ok = QInputDialog.getText(
            self,
            "Renomear Planilha",
            "Novo nome:",
            text=self.current_sheet.title
        )
        
        if ok and new_name:
            if new_name in self.sheet_names and new_name != self.current_sheet.title:
                QMessageBox.warning(self, "Aviso", "Já existe uma planilha com este nome!")
                return
            
            old_name = self.current_sheet.title
            self.current_sheet.title = new_name
            self.sheet_names = self.workbook.sheetnames
            
            # Atualiza o combobox
            index = self.sheet_combo.currentIndex()
            self.sheet_combo.setItemText(index, new_name)
            
            self.unsaved_changes = True
            self.statusBar().showMessage(f"Planilha renomeada: {old_name} → {new_name}")
    
    def delete_sheet(self):
        """Exclui a planilha atual"""
        if not self.current_sheet:
            return
        
        if len(self.workbook.sheetnames) <= 1:
            QMessageBox.warning(self, "Aviso", "Não é possível excluir a última planilha!")
            return
        
        reply = QMessageBox.question(
            self,
            "Confirmar Exclusão",
            f"Tem certeza que deseja excluir a planilha '{self.current_sheet.title}'?",
            QMessageBox.Yes | QMessageBox.No
        )
        
        if reply == QMessageBox.Yes:
            self.workbook.remove(self.current_sheet)
            self.sheet_names = self.workbook.sheetnames
            
            # Atualiza o combobox
            index = self.sheet_combo.currentIndex()
            self.sheet_combo.removeItem(index)
            
            if index >= len(self.sheet_names):
                index = len(self.sheet_names) - 1
            
            self.sheet_combo.setCurrentIndex(index)
            self.current_sheet = self.workbook[self.sheet_names[index]]
            self.load_sheet_data()
            self.unsaved_changes = True
            self.statusBar().showMessage("Planilha excluída")
    
    def cell_changed(self, row, col):
        """Marcar alterações quando uma célula é modificada"""
        self.unsaved_changes = True
        self.statusBar().showMessage("Alterações não salvas")
    
    def cell_selected(self, current_row, current_col, previous_row, previous_col):
        """Atualiza informações da célula selecionada"""
        if current_row >= 0 and current_col >= 0:
            col_letter = get_column_letter(current_col + 1)
            self.cell_info.setText(f"Célula: {col_letter}{current_row + 1}")
    
    def show_find_dialog(self):
        """Mostra o diálogo de localizar e substituir"""
        if not self.current_sheet:
            QMessageBox.warning(self, "Aviso", "Nenhum arquivo aberto!")
            return
        
        if self.find_dialog is None:
            self.find_dialog = FindReplaceDialog(self)
            self.find_dialog.accepted.connect(self.find_and_replace)
        
        self.find_dialog.show()
        self.find_dialog.raise_()
        self.find_dialog.activateWindow()
    
    def find_and_replace(self):
        """Localiza e substitui texto na planilha"""
        if not self.find_dialog:
            return
        
        find_text, replace_text = self.find_dialog.get_values()
        
        if not find_text:
            QMessageBox.warning(self, "Aviso", "Digite o texto a ser localizado!")
            return
        
        count = 0
        for i in range(self.table.rowCount()):
            for j in range(self.table.columnCount()):
                item = self.table.item(i, j)
                if item and find_text in item.text():
                    if replace_text:
                        new_text = item.text().replace(find_text, replace_text)
                        item.setText(new_text)
                        count += 1
        
        if count > 0:
            self.unsaved_changes = True
            QMessageBox.information(self, "Concluído", f"{count} ocorrência(s) substituída(s)")
        else:
            QMessageBox.information(self, "Concluído", "Nenhuma ocorrência encontrada")
    
    def confirm_discard_changes(self):
        """Pergunta se deseja descartar alterações"""
        reply = QMessageBox.question(
            self,
            "Alterações não salvas",
            "Existem alterações não salvas. Deseja descartá-las?",
            QMessageBox.Yes | QMessageBox.No
        )
        return reply == QMessageBox.Yes
    
    def check_unsaved(self):
        """Verifica se há alterações não salvas e atualiza a barra de título"""
        if self.unsaved_changes:
            title = self.windowTitle()
            if not title.startswith("* "):
                self.setWindowTitle(f"* {title}")
        else:
            title = self.windowTitle()
            if title.startswith("* "):
                self.setWindowTitle(title[2:])
    
    def closeEvent(self, event):
        """Evento de fechamento da janela"""
        if self.unsaved_changes:
            if not self.confirm_discard_changes():
                event.ignore()
                return
        
        event.accept()


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Excel Viewer/Editor")
    
    # Estilo
    app.setStyle('Fusion')
    
    # Tema escuro (opcional)
    dark_style = """
    QMainWindow {
        background-color: #2b2b2b;
    }
    QWidget {
        background-color: #2b2b2b;
        color: #ffffff;
    }
    QTableWidget {
        background-color: #3c3c3c;
        alternate-background-color: #2b2b2b;
        gridline-color: #555555;
    }
    QHeaderView::section {
        background-color: #3c3c3c;
        padding: 5px;
        border: 1px solid #555555;
    }
    QPushButton {
        background-color: #4a4a4a;
        border: 1px solid #555555;
        padding: 5px 10px;
        border-radius: 3px;
    }
    QPushButton:hover {
        background-color: #5a5a5a;
    }
    QPushButton:pressed {
        background-color: #3a3a3a;
    }
    QComboBox {
        background-color: #4a4a4a;
        border: 1px solid #555555;
        padding: 5px;
        border-radius: 3px;
    }
    QLineEdit {
        background-color: #4a4a4a;
        border: 1px solid #555555;
        padding: 5px;
        border-radius: 3px;
    }
    QMenuBar {
        background-color: #3c3c3c;
        color: #ffffff;
    }
    QMenuBar::item:selected {
        background-color: #4a4a4a;
    }
    QMenu {
        background-color: #3c3c3c;
        color: #ffffff;
    }
    QMenu::item:selected {
        background-color: #4a4a4a;
    }
    QStatusBar {
        background-color: #3c3c3c;
        color: #ffffff;
    }
    QDialog {
        background-color: #2b2b2b;
        color: #ffffff;
    }
    QLabel {
        color: #ffffff;
    }
    QGroupBox {
        border: 1px solid #555555;
        border-radius: 5px;
        margin-top: 10px;
        color: #ffffff;
    }
    """
    
    # Descomente a linha abaixo para usar tema escuro
    # app.setStyleSheet(dark_style)
    
    window = ExcelViewer()
    window.show()
    
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
