import os
import openpyxl
from PySide6.QtWidgets import QWidget
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from PySide6.QtWidgets import QApplication
import sys


class mainWindow(QWidget):

    def __init__(self):
        super().__init__()

        self.excel_path = "datos.xlsx"

        if not os.path.exists(self.excel_path):
            self.crear_excel()

    def crear_excel(self):
        wb = openpyxl.Workbook()

        meses = [
            "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
            "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
        ]

        encabezados = [
            "Nombre",
            "Tipo de documento",
            "Documento de identidad",
            "Correo",
            "Visitas",
            "Fecha",
            "Numero tel",
            "Ambiente",
            "Numero de ficha"
        ]

        for i, mes in enumerate(meses):
            ws = wb.active if i == 0 else wb.create_sheet(title=mes)
            ws.title = mes

            for col, titulo in enumerate(encabezados, start=1):
                cell = ws.cell(row=1, column=col, value=titulo)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center")
                cell.fill = PatternFill(
                    start_color="D9D9D9",
                    end_color="D9D9D9",
                    fill_type="solid"
                )
                ws.column_dimensions[get_column_letter(col)].width = 22

        wb.save(self.excel_path)
        print("Excel creado correctamente")

app = QApplication(sys.argv)
window = mainWindow()   # ← ESTO ES OBLIGATORIO
window.show()
sys.exit(app.exec())
