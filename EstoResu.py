import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import os

# File path
file_path = '/mnt/data/Estado_de_Resultados_Contador_Dollys.xlsx'

# Create workbook
wb = Workbook()
ws = wb.active
ws.title = "Hoja de Contador"

# Data for the Income Statement (Hoja de Contador layout)
# Structure: Concepto | Col 1 (Detalle) | Col 2 (Subtotal) | Col 3 (Total)
data = [
    ["DOLLY'S MARTINEZ", "", "", ""],
    ["Estado de Resultados", "", "", ""],
    ["Del 1 de enero al 31 de diciembre de 2025", "", "", ""],
    ["(Cifras en pesos mexicanos)", "", "", ""],
    ["", "", "", ""],
    ["CONCEPTO", "1", "2", "3"],
    ["INGRESOS NETOS", "", "", 400000],
    ["   Ventas de Dollys (Fabricación propia)", "", 300000, ""],
    ["   Ingresos por Renta de Dollys", "", 100000, ""],
    ["", "", "", ""],
    ["COSTO DE VENTAS", "", "", ""],
    ["   Materia Prima (Placa de 1/2\", pintura)", 120000, "", ""],
    ["   Maquila Externa (Dobleces de placa)", 20000, "", ""],
    ["   Mano de Obra (Soldadura, armado, pulido)", 60000, "", ""],
    ["   Total Costo de Ventas", "", 200000, -200000],
    ["", "", "", ""],
    ["UTILIDAD BRUTA", "", "", 200000],
    ["", "", "", ""],
    ["GASTOS DE OPERACIÓN", "", "", ""],
    ["   Gastos de Administración y Ventas", 40000, "", ""],
    ["   Mantenimiento y Depreciación", 10000, "", ""],
    ["   Total Gastos de Operación", "", 50000, -50000],
    ["", "", "", ""],
    ["UTILIDAD DE OPERACIÓN", "", "", 150000],
    ["", "", "", ""],
    ["   Impuestos (Estimación ISR)", "", 45000, -45000],
    ["", "", "", ""],
    ["UTILIDAD NETA", "", "", 105000]
]

# Append data
for row in data:
    ws.append(row)

# Styling definitions
# Using Guinda (maroon) and minimalist style per user instruction
guinda_fill = PatternFill(start_color="680016", end_color="680016", fill_type="solid")
light_guinda_fill = PatternFill(start_color="F2E6E8", end_color="F2E6E8", fill_type="solid")
white_font_bold = Font(color="FFFFFF", bold=True)
guinda_font_title = Font(color="680016", size=14, bold=True)
bold_font = Font(bold=True)
accounting_format = '_-$* #,##0.00_-;-$* #,##0.00_-;_-$* "-"??_-;_-@_-'

# Borders for the accounting tabular look
thin_border = Side(style='thin', color='A0A0A0')
double_border = Side(style='double', color='680016')
guinda_border_bottom = Border(bottom=Side(style='medium', color='680016'))

vertical_borders = Border(left=thin_border, right=thin_border)
tabular_header_border = Border(top=thin_border, bottom=thin_border, left=thin_border, right=thin_border)

# Apply Title styling
for r in range(1, 5):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    cell = ws.cell(row=r, column=1)
    cell.alignment = Alignment(horizontal="center")
    if r == 1:
        cell.font = guinda_font_title
    else:
        cell.font = Font(size=11, italic=True, color="555555")

# Header for columns (Row 6)
for c in range(1, 5):
    cell = ws.cell(row=6, column=c)
    cell.fill = guinda_fill
    cell.font = white_font_bold
    cell.alignment = Alignment(horizontal="center")
    cell.border = tabular_header_border

# Apply tabular formats
for r in range(7, len(data) + 1):
    cell_concepto = ws.cell(row=r, column=1)
    cell_col1 = ws.cell(row=r, column=2)
    cell_col2 = ws.cell(row=r, column=3)
    cell_col3 = ws.cell(row=r, column=4)
    
    # Indent sub-items
    if cell_concepto.value and str(cell_concepto.value).startswith("   "):
        cell_concepto.font = Font(italic=True, color="333333")
    elif cell_concepto.value and cell_concepto.value.isupper():
        cell_concepto.font = bold_font
    
    # Set borders to simulate "hoja tabular"
    cell_col1.border = vertical_borders
    cell_col2.border = vertical_borders
    cell_col3.border = vertical_borders

    # Format numbers
    for col_idx, cell in enumerate([cell_col1, cell_col2, cell_col3]):
        if isinstance(cell.value, (int, float)):
            cell.number_format = accounting_format
            
    # Draw summation lines in accounting style
    if r in [14, 22, 26]: # Totales de rubros (Costo, Gastos, ISR)
        ws.cell(row=r-1, column=2 if r==14 else (2 if r==22 else 3)).border = Border(left=thin_border, right=thin_border, bottom=Side(style='thin', color='000000'))
    
    if r in [17, 24]: # Utilidad Bruta, Operación
        for c in range(1, 5):
            ws.cell(row=r, column=c).fill = light_guinda_fill
        cell_col3.border = Border(top=Side(style='thin', color='000000'), left=thin_border, right=thin_border)
        
    if r == 28: # Utilidad Neta (Corte de caja)
        cell_concepto.font = bold_font
        for c in range(1, 5):
            ws.cell(row=r, column=c).fill = light_guinda_fill
            if c == 4:
                ws.cell(row=r, column=c).border = Border(top=Side(style='thin', color='000000'), bottom=double_border, left=thin_border, right=thin_border)

# Adjust column widths
ws.column_dimensions['A'].width = 50
ws.column_dimensions['B'].width = 18
ws.column_dimensions['C'].width = 18
ws.column_dimensions['D'].width = 18

wb.save(file_path)
print(f"File created at {file_path}")