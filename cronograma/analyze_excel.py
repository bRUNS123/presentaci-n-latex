import openpyxl

# Cargar el archivo Excel
wb = openpyxl.load_workbook(r'd:\PROGRAMACION\#TESIS-LATEX-AG\cronograma\Cronograma tesis.xlsx')

with open('cronograma_analysis.txt', 'w', encoding='utf-8') as f:
    f.write("=" * 100 + "\n")
    f.write("ANÁLISIS DEL CRONOGRAMA EXISTENTE\n")
    f.write("=" * 100 + "\n\n")
    
    f.write("HOJAS DISPONIBLES:\n")
    f.write("-" * 100 + "\n")
    for sheet_name in wb.sheetnames:
        f.write(f"  - {sheet_name}\n")
    
    f.write("\n" + "=" * 100 + "\n")
    f.write("CONTENIDO DETALLADO\n")
    f.write("=" * 100 + "\n\n")
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        f.write(f"\nHOJA: {sheet_name}\n")
        f.write(f"Dimensiones: {ws.dimensions}\n")
        f.write("-" * 100 + "\n\n")
        
        # Leer todas las celdas con datos (primeras 100 filas)
        for row_idx, row in enumerate(ws.iter_rows(max_row=100), 1):
            row_data = []
            has_data = False
            for cell in row:
                if cell.value is not None:
                    has_data = True
                    row_data.append(f"{cell.column_letter}: {cell.value}")
            
            if has_data:
                f.write(f"Fila {row_idx}:\n")
                for item in row_data:
                    f.write(f"  {item}\n")
                f.write("\n")

wb.close()
print("Análisis guardado en cronograma_analysis.txt")
