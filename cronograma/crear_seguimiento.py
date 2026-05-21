from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Crear nuevo libro de Excel para seguimiento
wb = Workbook()
ws = wb.active
ws.title = "Seguimiento de Actividades"

# Configurar estilos
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=11)
phase_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
phase_font = Font(color="FFFFFF", bold=True, size=10)
activity_fill = PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid")
checkbox_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
bruno_fill = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")
cristofer_fill = PatternFill(start_color="9BC2E6", end_color="9BC2E6", fill_type="solid")
conjunto_fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
hito_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
hito_font = Font(bold=True, size=10)
border_thin = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Datos de las actividades
activities = [
    # Fase 1 - Levantamiento
    ("FASE 1 - LEVANTAMIENTO", "", "", "", "", "", True, False),
    (1, "Recopilación de planos estructurales", "Reunir planos originales del galpón", "□", "□", "□", False, False),
    (2, "Recopilación memoria de cálculo original", "Obtener memoria original", "□", "□", "□", False, False),
    (3, "Identificación normativa original", "Normas sísmicas, viento y acero usadas", "□", "□", "□", False, False),
    (4, "Definición ubicación y condiciones del sitio", "Zona sísmica y viento", "□", "□", "□", False, False),
    (5, "Visita a terreno", "Inspección visual", "□", "□", "□", False, False),
    (6, "Identificación sistema estructural", "Marcos, arriostres, diafragmas", "□", "□", "□", False, False),
    (7, "Identificación sistema de uniones", "Uniones típicas del galpón", "□", "□", "□", False, False),
    
    # Fase 2 - Marco Normativo
    ("FASE 2 - MARCO NORMATIVO", "", "", "", "", "", True, False),
    (8, "Estudio NCh2369 antigua (2003)", "Análisis sísmico original, filosofía de la norma", "□", "□", "□", False, False),
    (9, "Estudio normativa viento antigua (1971)", "NCh432 original - filosofía y aplicación", "□", "□", "□", False, False),
    (10, "Estudio normativa acero original", "Norma usada originalmente", "□", "□", "□", False, False),
    (11, "Estudio NCh2369 versión 2025", "Cambios sísmicos y nuevas filosofías", "□", "□", "□", False, False),
    (12, "Estudio normativa viento 2025", "Nueva norma viento - qué cambió y por qué", "□", "□", "□", False, False),
    (13, "Estudio NCh 427/2", "Acero conformado en frío", "□", "□", "□", False, False),
    (14, "Estudio NCh 427/1", "Disposiciones generales", "□", "□", "□", False, False),
    (15, "Comparación sismo antiguo vs nuevo", "Diferencias normativas NCh2369", "□", "□", "□", False, False),
    (16, "Comparación viento antiguo vs nuevo", "Diferencias normativas viento 1971 vs 2025", "□", "□", "□", False, False),
    
    # Hito académico
    ("", "HITO ACADÉMICO: Presentación de tesis ante la comisión", "", "", "", "", False, True),
    
    # Fase 3 - Cargas
    ("FASE 3 - CARGAS", "", "", "", "", "", True, False),
    (17, "Definición cargas permanentes", "Peso propio", "□", "□", "□", False, False),
    (18, "Definición cargas de uso", "Sobrecargas", "□", "□", "□", False, False),
    (19, "Definición acción sísmica antigua", "Según norma original", "□", "□", "□", False, False),
    (20, "Definición acción sísmica nueva", "Según norma 2025", "□", "□", "□", False, False),
    (21, "Definición acción viento antigua", "Norma original", "□", "□", "□", False, False),
    (22, "Definición acción viento nueva", "Norma 2025", "□", "□", "□", False, False),
    (23, "Definición combinaciones antiguas", "Combinaciones originales", "□", "□", "□", False, False),
    (24, "Definición combinaciones nuevas", "Combinaciones actuales", "□", "□", "□", False, False),
    
    # Fase 4 - Modelación
    ("FASE 4 - MODELACIÓN", "", "", "", "", "", True, False),
    (25, "Modelación geométrica", "Modelo estructural", "□", "□", "□", False, False),
    (26, "Definición materiales", "Acero conformado", "□", "□", "□", False, False),
    (27, "Definición secciones", "Perfiles reales", "□", "□", "□", False, False),
    (28, "Definición apoyos", "Condiciones de borde", "□", "□", "□", False, False),
    (29, "Definición masas sísmicas", "Masa dinámica", "□", "□", "□", False, False),
    (30, "Definición diafragmas", "Rigidez techumbre", "□", "□", "□", False, False),
    (31, "Verificación del modelo", "Modos y periodos", "□", "□", "□", False, False),
    
    # Fase 5 - Análisis
    ("FASE 5 - ANÁLISIS", "", "", "", "", "", True, False),
    (32, "Análisis estructural normativa antigua", "Ejecución análisis", "□", "□", "□", False, False),
    (33, "Análisis estructural normativa nueva", "Ejecución análisis", "□", "□", "□", False, False),
    (34, "Extracción resultados sísmicos", "Cortante, derivas", "□", "□", "□", False, False),
    (35, "Extracción resultados viento", "Esfuerzos y desplazamientos", "□", "□", "□", False, False),
    
    # Hito académico 70%
    ("", "HITO ACADÉMICO: ENTREGA 70% TESIS", "", "", "", "", False, True),
    
    # Fase 6 - Análisis de uniones
    ("FASE 6 - ANÁLISIS DE UNIONES", "", "", "", "", "", True, False),
    (36, "Identificación uniones críticas", "Uniones CFS relevantes", "□", "□", "□", False, False),
    (37, "Verificación uniones normativa antigua", "Chequeo original", "□", "□", "□", False, False),
    (38, "Verificación uniones normativa nueva", "Chequeo NCh 427/2", "□", "□", "□", False, False),
    (39, "Comparación comportamiento uniones", "Demanda vs capacidad", "□", "□", "□", False, False),
    
    # Fase 7 - Comparativo
    ("FASE 7 - COMPARATIVO", "", "", "", "", "", True, False),
    (40, "Comparación cortante basal", "Sismo antiguo vs nuevo", "□", "□", "□", False, False),
    (41, "Comparación derivas", "Desplazamientos", "□", "□", "□", False, False),
    (42, "Comparación esfuerzos", "Solicitaciones críticas", "□", "□", "□", False, False),
    (43, "Identificación elementos críticos", "Elementos no conformes", "□", "□", "□", False, False),
    (44, "Discusión técnica global", "Interpretación ingenieril", "□", "□", "□", False, False),
    
    # Fase 8 - Conclusiones
    ("FASE 8 - CONCLUSIONES", "", "", "", "", "", True, False),
    (45, "Elaboración conclusiones", "Conclusiones finales", "□", "□", "□", False, False),
    (46, "Elaboración recomendaciones", "Trabajos futuros", "□", "□", "□", False, False),
    
    # Fase 9 - Entrega final
    ("FASE 9 - ENTREGA FINAL", "", "", "", "", "", True, False),
    (47, "Redacción documento final", "Documento completo", "□", "□", "□", False, False),
    (48, "Preparación presentación", "Diapositivas", "□", "□", "□", False, False),
    (49, "Ensayo defensa", "Preparación oral", "□", "□", "□", False, False),
    (50, "Defensa de tesis", "Presentación final", "□", "□", "□", False, False),
]

# Crear encabezados principales
ws.merge_cells('A1:A2')
ws.merge_cells('B1:B2')
ws.merge_cells('C1:C2')
ws.merge_cells('D1:F1')

ws['A1'] = 'Nº'
ws['B1'] = 'ACTIVIDAD'
ws['C1'] = 'DESCRIPCIÓN'
ws['D1'] = 'SEGUIMIENTO DE REVISIÓN'

# Sub-encabezados para el seguimiento
ws['D2'] = 'Bruno ✓'
ws['E2'] = 'Cristofer ✓'
ws['F2'] = 'Conjunto ✓'

# Aplicar formato a encabezados
for col in range(1, 4):
    cell = ws.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = border_thin

# Encabezado de seguimiento
for col in range(4, 7):
    cell = ws.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = border_thin

# Sub-encabezados con colores diferenciados
ws['D2'].fill = bruno_fill
ws['D2'].font = Font(bold=True, size=10)
ws['D2'].alignment = Alignment(horizontal='center', vertical='center')
ws['D2'].border = border_thin

ws['E2'].fill = cristofer_fill
ws['E2'].font = Font(bold=True, size=10)
ws['E2'].alignment = Alignment(horizontal='center', vertical='center')
ws['E2'].border = border_thin

ws['F2'].fill = conjunto_fill
ws['F2'].font = Font(bold=True, size=10)
ws['F2'].alignment = Alignment(horizontal='center', vertical='center')
ws['F2'].border = border_thin

# Aplicar formato a celdas fusionadas de fila 1
ws['A1'].fill = header_fill
ws['A1'].font = header_font
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws['A1'].border = border_thin

ws['B1'].fill = header_fill
ws['B1'].font = header_font
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
ws['B1'].border = border_thin

ws['C1'].fill = header_fill
ws['C1'].font = header_font
ws['C1'].alignment = Alignment(horizontal='center', vertical='center')
ws['C1'].border = border_thin

# Ajustar anchos de columna
ws.column_dimensions['A'].width = 6
ws.column_dimensions['B'].width = 40
ws.column_dimensions['C'].width = 45
ws.column_dimensions['D'].width = 12
ws.column_dimensions['E'].width = 12
ws.column_dimensions['F'].width = 12

# Insertar datos
current_row = 3

for activity in activities:
    is_phase = activity[6]
    is_hito = activity[7]
    
    if is_phase:
        # Es un encabezado de fase
        ws.merge_cells(f'A{current_row}:F{current_row}')
        cell = ws.cell(row=current_row, column=1)
        cell.value = activity[0]
        cell.fill = phase_fill
        cell.font = phase_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border_thin
        current_row += 1
    elif is_hito:
        # Es un hito académico
        ws.merge_cells(f'A{current_row}:F{current_row}')
        cell = ws.cell(row=current_row, column=1)
        cell.value = activity[1]
        cell.fill = hito_fill
        cell.font = hito_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border_thin
        current_row += 1
    else:
        # Es una actividad normal
        ws.cell(row=current_row, column=1, value=activity[0])
        ws.cell(row=current_row, column=2, value=activity[1])
        ws.cell(row=current_row, column=3, value=activity[2])
        ws.cell(row=current_row, column=4, value=activity[3])
        ws.cell(row=current_row, column=5, value=activity[4])
        ws.cell(row=current_row, column=6, value=activity[5])
        
        # Aplicar formato
        # Columna número
        cell = ws.cell(row=current_row, column=1)
        cell.fill = activity_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border_thin
        
        # Columnas de actividad y descripción
        for col in [2, 3]:
            cell = ws.cell(row=current_row, column=col)
            cell.fill = activity_fill
            cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            cell.border = border_thin
        
        # Checkboxes con colores diferenciados
        cell = ws.cell(row=current_row, column=4)
        cell.fill = bruno_fill
        cell.font = Font(size=14)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border_thin
        
        cell = ws.cell(row=current_row, column=5)
        cell.fill = cristofer_fill
        cell.font = Font(size=14)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border_thin
        
        cell = ws.cell(row=current_row, column=6)
        cell.fill = conjunto_fill
        cell.font = Font(size=14)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border_thin
        
        current_row += 1

# Ajustar altura de filas
ws.row_dimensions[1].height = 25
ws.row_dimensions[2].height = 25
for row in range(3, current_row):
    ws.row_dimensions[row].height = 35

# Agregar instrucciones en una hoja aparte
ws_instrucciones = wb.create_sheet("INSTRUCCIONES")
ws_instrucciones['A1'] = "INSTRUCCIONES DE USO"
ws_instrucciones['A1'].font = Font(bold=True, size=14, color="1F4E78")
ws_instrucciones['A1'].fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

instrucciones = [
    "",
    "Este archivo de seguimiento permite a Bruno y Cristofer llevar un control detallado de todas las actividades de la tesis.",
    "",
    "CÓMO USAR:",
    "",
    "1. Para cada actividad hay 3 checkboxes (columnas):",
    "   • Bruno ✓ (verde): Bruno marca cuando ha revisado esta actividad",
    "   • Cristofer ✓ (azul): Cristofer marca cuando ha revisado esta actividad",
    "   • Conjunto ✓ (amarillo): Ambos marcan cuando han revisado juntos esta actividad",
    "",
    "2. Para marcar una actividad como revisada:",
    "   • Si usas Excel: Haz clic en la celda y escribe una 'X' o '✓'",
    "   • También puedes cambiar el símbolo '□' por '☑' manualmente",
    "",
    "3. Colores de las fases:",
    "   • Azul oscuro: Encabezados de fase",
    "   • Naranja: Hitos académicos importantes",
    "   • Gris claro: Actividades normales",
    "",
    "4. El objetivo es que TODAS las actividades tengan las 3 marcas antes de considerarse completadas.",
    "",
    "5. Este es un documento vivo - actualízalo constantemente según vayan avanzando.",
    "",
    "FASES DE LA TESIS:",
    "",
    "• Fase 1: Levantamiento - Recopilación de información y visita a terreno",
    "• Fase 2: Marco Normativo - Estudio de normas NCh2369 y viento (versiones antiguas vs 2025)",
    "• Fase 3: Cargas - Definición de todas las cargas y combinaciones",
    "• Fase 4: Modelación - Creación del modelo estructural en SAP",
    "• Fase 5: Análisis - Ejecución de análisis y extracción de resultados",
    "• Fase 6: Análisis de Uniones - Verificación de uniones CFS",
    "• Fase 7: Comparativo - Comparación de resultados antiguos vs nuevos",
    "• Fase 8: Conclusiones - Redacción de conclusiones y recomendaciones",
    "• Fase 9: Entrega Final - Documento final, presentación y defensa",
]

for i, texto in enumerate(instrucciones, start=2):
    ws_instrucciones[f'A{i}'] = texto
    ws_instrucciones[f'A{i}'].alignment = Alignment(wrap_text=True, vertical='top')

ws_instrucciones.column_dimensions['A'].width = 100

# Guardar archivo
wb.save(r'd:\PROGRAMACION\#TESIS-LATEX-AG\cronograma\Seguimiento_Actividades.xlsx')
print("✓ Archivo 'Seguimiento_Actividades.xlsx' creado exitosamente")
