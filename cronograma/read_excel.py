import openpyxl
import sys

# Cargar el archivo Excel
wb = openpyxl.load_workbook(r'd:\PROGRAMACION\#TESIS-LATEX-AG\cronograma\Cronograma tesis.xlsx')

print("=" * 80)
print("HOJAS DISPONIBLES:")
print("=" * 80)
for sheet_name in wb.sheetnames:
    print(f"  - {sheet_name}")

print("\n" + "=" * 80)
print("CONTENIDO DE LA HOJA ACTIVA:")
print("=" * 80)

ws = wb.active
print(f"Hoja: {ws.title}")
print(f"Dimensiones: {ws.dimensions}")
print()

# Leer todas las celdas con datos
for row_idx, row in enumerate(ws.iter_rows(max_row=100), 1):
    row_data = []
    has_data = False
    for cell in row:
        if cell.value is not None:
            has_data = True
            row_data.append(f"{cell.column_letter}{cell.row}: {cell.value}")
    
    if has_data:
        print(f"Fila {row_idx}:")
        for item in row_data:
            print(f"  {item}")
        print()

wb.close()
