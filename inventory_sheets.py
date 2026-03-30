"""
Módulo de inventario usando Google Sheets como base de datos.
Reemplaza a inventory.py — usa gspread para leer/escribir en la hoja.
"""

import os
import json
from datetime import datetime
from typing import Optional

import gspread
from google.oauth2.service_account import Credentials

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

HEADERS = ["Código", "Nombre", "Descripción", "Ubicación / Área", "Fecha de Registro"]


class InventoryManager:
    def __init__(self):
        self._ws = None
        self._connect()

    # ── Conexión ──────────────────────────────────────────────────────────────

    def _connect(self):
        """Conecta con Google Sheets usando las credenciales del entorno."""
        creds_json = os.getenv("GOOGLE_CREDENTIALS_JSON")
        spreadsheet_id = os.getenv("SPREADSHEET_ID")

        if not creds_json:
            raise ValueError("❌ Define la variable GOOGLE_CREDENTIALS_JSON")
        if not spreadsheet_id:
            raise ValueError("❌ Define la variable SPREADSHEET_ID")

        creds_dict = json.loads(creds_json)
        creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
        client = gspread.authorize(creds)

        spreadsheet = client.open_by_key(spreadsheet_id)

        # Usa la primera hoja o créala si no existe
        try:
            self._ws = spreadsheet.sheet1
        except Exception:
            self._ws = spreadsheet.add_worksheet(title="Inventario", rows=1000, cols=10)

        # Asegura que los encabezados existan
        self._inicializar_encabezados()

    def _inicializar_encabezados(self):
        """Escribe los encabezados si la hoja está vacía."""
        primera_fila = self._ws.row_values(1)
        if not primera_fila:
            self._ws.append_row(HEADERS)

    # ── CRUD ──────────────────────────────────────────────────────────────────

    def agregar(self, codigo: str, nombre: str, descripcion: str, ubicacion: str) -> dict:
        """Agrega una fila nueva al final de la hoja."""
        bien = {
            "codigo": codigo.strip(),
            "nombre": nombre.strip(),
            "descripcion": descripcion.strip(),
            "ubicacion": ubicacion.strip(),
            "fecha_registro": datetime.now().strftime("%Y-%m-%d %H:%M"),
        }
        self._ws.append_row([
            bien["codigo"],
            bien["nombre"],
            bien["descripcion"],
            bien["ubicacion"],
            bien["fecha_registro"],
        ])
        return bien

    def listar_todos(self) -> list[dict]:
        """Retorna todos los bienes (omite la fila de encabezados)."""
        return self._filas_a_dicts(self._ws.get_all_values()[1:])

    def buscar_por_codigo(self, codigo: str) -> Optional[dict]:
        """Busca exactamente por código."""
        codigo = codigo.strip().lower()
        for fila in self._ws.get_all_values()[1:]:
            if fila and fila[0].lower() == codigo:
                return self._fila_a_dict(fila)
        return None

    def buscar(self, query: str) -> list[dict]:
        """Búsqueda parcial por código o nombre."""
        query = query.strip().lower()
        resultados = []
        for fila in self._ws.get_all_values()[1:]:
            if not fila:
                continue
            codigo = fila[0].lower() if len(fila) > 0 else ""
            nombre = fila[1].lower() if len(fila) > 1 else ""
            if query in codigo or query in nombre:
                resultados.append(self._fila_a_dict(fila))
        return resultados

    def eliminar(self, codigo: str) -> bool:
        """Elimina la fila que coincide con el código."""
        codigo = codigo.strip().lower()
        filas = self._ws.get_all_values()
        for idx, fila in enumerate(filas[1:], start=2):
            if fila and fila[0].lower() == codigo:
                self._ws.delete_rows(idx)
                return True
        return False

    # ── Exportar Excel ────────────────────────────────────────────────────────

    def exportar_excel(self, output_path: str = "inventario_export.xlsx") -> Optional[str]:
        """Genera un Excel formateado con los datos actuales de la hoja."""
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter
            from collections import Counter

            bienes = self.listar_todos()
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Inventario"

            # Encabezados
            header_fill = PatternFill("solid", fgColor="1F4E79")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            thin = Side(style="thin", color="CCCCCC")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            headers = ["Código", "Nombre", "Descripción", "Ubicación / Área", "Fecha de Registro"]

            for col_idx, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border
            ws.row_dimensions[1].height = 20

            # Datos
            alt_fill = PatternFill("solid", fgColor="DCE6F1")
            normal_font = Font(size=10)
            for row_idx, bien in enumerate(bienes, 2):
                values = [
                    bien.get("codigo", ""),
                    bien.get("nombre", ""),
                    bien.get("descripcion", ""),
                    bien.get("ubicacion", ""),
                    bien.get("fecha_registro", ""),
                ]
                fill = alt_fill if row_idx % 2 == 0 else None
                for col_idx, value in enumerate(values, 1):
                    cell = ws.cell(row=row_idx, column=col_idx, value=value)
                    cell.font = normal_font
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
                    cell.border = border
                    if fill:
                        cell.fill = fill

            col_widths = [18, 28, 35, 22, 20]
            for i, width in enumerate(col_widths, 1):
                ws.column_dimensions[get_column_letter(i)].width = width
            ws.freeze_panes = "A2"

            # Hoja resumen
            ws2 = wb.create_sheet("Resumen")
            ws2["A1"] = "Total de bienes"
            ws2["B1"] = len(bienes)
            ws2["A1"].font = Font(bold=True)
            conteo = Counter(b.get("ubicacion", "") for b in bienes)
            ws2["A3"] = "Ubicación"
            ws2["B3"] = "Cantidad"
            ws2["A3"].font = Font(bold=True, color="FFFFFF")
            ws2["B3"].font = Font(bold=True, color="FFFFFF")
            ws2["A3"].fill = PatternFill("solid", fgColor="1F4E79")
            ws2["B3"].fill = PatternFill("solid", fgColor="1F4E79")
            for i, (ubicacion, cantidad) in enumerate(conteo.most_common(), 4):
                ws2.cell(row=i, column=1, value=ubicacion)
                ws2.cell(row=i, column=2, value=cantidad)
            ws2.column_dimensions["A"].width = 25
            ws2.column_dimensions["B"].width = 12

            wb.save(output_path)
            return output_path

        except Exception as e:
            print(f"Error al exportar Excel: {e}")
            return None

    # ── Helpers ───────────────────────────────────────────────────────────────

    def _fila_a_dict(self, fila: list) -> dict:
        while len(fila) < 5:
            fila.append("")
        return {
            "codigo": fila[0],
            "nombre": fila[1],
            "descripcion": fila[2],
            "ubicacion": fila[3],
            "fecha_registro": fila[4],
        }

    def _filas_a_dicts(self, filas: list) -> list[dict]:
        return [self._fila_a_dict(f) for f in filas if any(f)]
