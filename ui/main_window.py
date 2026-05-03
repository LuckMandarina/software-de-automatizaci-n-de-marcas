from PySide6.QtWidgets import (
    QMainWindow, QPushButton, QFileDialog, QVBoxLayout,
    QWidget, QLabel, QMessageBox, QTableWidget, QTableWidgetItem
)
import pandas as pd
from logica.proccessor import procesar_excel


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("AsisPro - Control de Asistencia")
        self.setMinimumSize(800, 600)

        self.label = QLabel("Selecciona un archivo Excel")
        self.btn_cargar = QPushButton("Cargar Excel")
        self.btn_exportar = QPushButton("Exportar Reporte")
        self.tabla = QTableWidget()

        self.btn_cargar.clicked.connect(self.cargar_archivo)
        self.btn_exportar.clicked.connect(self.exportar)

        layout = QVBoxLayout()
        layout.addWidget(self.label)
        layout.addWidget(self.btn_cargar)
        layout.addWidget(self.tabla)
        layout.addWidget(self.btn_exportar)

        container = QWidget()
        container.setLayout(layout)
        self.setCentralWidget(container)

        self.df = None

    def cargar_archivo(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Seleccionar Excel", "", "Excel (*.xlsx)")
        if ruta:
            self.df = procesar_excel(ruta)
            self.mostrar_tabla(self.df)
            self.label.setText("Archivo procesado")

    def mostrar_tabla(self, df):
        self.tabla.setRowCount(len(df))
        self.tabla.setColumnCount(len(df.columns))
        self.tabla.setHorizontalHeaderLabels(df.columns)

        for i in range(len(df)):
            for j in range(len(df.columns)):
                self.tabla.setItem(i, j, QTableWidgetItem(str(df.iloc[i, j])))

    def exportar(self):
        if self.df is not None:
            ruta, _ = QFileDialog.getSaveFileName(self, "Guardar reporte", "reporte.xlsx", "Excel (*.xlsx)")
            if ruta:
                self.df.to_excel(ruta, index=False)
                QMessageBox.information(self, "Éxito", "Reporte exportado")