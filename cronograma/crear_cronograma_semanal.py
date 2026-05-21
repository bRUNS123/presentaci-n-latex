from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Crear nuevo libro de Excel
wb = Workbook()
ws = wb.active
ws.title = "Cronograma Semanal"

# Configurar estilos
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True, size=11)
phase_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
phase_font = Font(color="FFFFFF", bold=True, size=10)
activity_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
hito_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
hito_font = Font(bold=True, size=10)
border_thin = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Datos de las actividades (basado en el cronograma existente)
activities = [
    # Fase 1 - Levantamiento
    ("FASE 1 - LEVANTAMIENTO", "", "", "", "", True, False),
    (1, "Recopilación de planos estructurales", "Reunir planos originales del galpón", "Planos digitales", "Galpón CFS", False, False),
    (2, "Recopilación memoria de cálculo original", "Obtener memoria original", "Memoria original", "Normativa antigua", False, False),
    (3, "Identificación normativa original", "Normas sísmicas, viento y acero usadas", "Listado normas", "Base comparativa", False, False),
    (4, "Definición ubicación y condiciones del sitio", "Zona sísmica y viento", "Datos del sitio", "Acciones", False, False),
    (5, "Visita a terreno", "Inspección visual", "Registro fotográfico", "Recomendado", False, False),
    (6, "Identificación sistema estructural", "Marcos, arriostres, diafragmas", "Esquema estructural", "Capítulo descriptivo", False, False),
    (7, "Identificación sistema de uniones", "Uniones típicas del galpón", "Esquema uniones", "CFS", False, False),
    
    # Fase 2 - Marco Normativo
    ("FASE 2 - MARCO NORMATIVO", "", "", "", "", True, False),
    (8, "Estudio NCh2369 antigua (2003)", "Análisis sísmico original", "Resumen normativo", "Teórico", False, False),
    (9, "Estudio normativa viento antigua (1971)", "NCh432 u otra", "Resumen normativo", "Teórico", False, False),
    (10, "Estudio normativa acero original", "Norma usada originalmente", "Resumen normativo", "CFS", False, False),
    (11, "Estudio NCh2369 versión 2025", "Cambios sísmicos", "Resumen normativo", "Actual", False, False),
    (12, "Estudio normativa viento 2025", "Nueva norma viento", "Resumen normativo", "Actual", False, False),
    (13, "Estudio NCh 427/2", "Acero conformado en frío", "Resumen normativo", "Obligatorio", False, False),
    (14, "Estudio NCh 427/1", "Disposiciones generales", "Resumen normativo", "Complementaria", False, False),
    (15, "Comparación sismo antiguo vs nuevo", "Diferencias normativas", "Tabla comparativa", "Aporte", False, False),
    (16, "Comparación viento antiguo vs nuevo", "Diferencias normativas", "Tabla comparativa", "Aporte", False, False),
    
    # Hito académico
    ("", "HITO ACADÉMICO: Presentación de tesis ante la comisión", "", "", "", False, True),
    
    # Fase 3 - Cargas
    ("FASE 3 - CARGAS", "", "", "", "", True, False),
    (17, "Definición cargas permanentes", "Peso propio", "Cargas D", "Base", False, False),
    (18, "Definición cargas de uso", "Sobrecargas", "Cargas L", "NCh1537", False, False),
    (19, "Definición acción sísmica antigua", "Según norma original", "Caso sísmico", "SAP", False, False),
    (20, "Definición acción sísmica nueva", "Según norma 2025", "Caso sísmico", "SAP", False, False),
    (21, "Definición acción viento antigua", "Norma original", "Caso viento", "SAP", False, False),
    (22, "Definición acción viento nueva", "Norma 2025", "Caso viento", "SAP", False, False),
    (23, "Definición combinaciones antiguas", "Combinaciones originales", "Comb. antiguas", "SAP", False, False),
    (24, "Definición combinaciones nuevas", "Combinaciones actuales", "Comb. nuevas", "SAP", False, False),
    
    # Fase 4 - Modelación
    ("FASE 4 - MODELACIÓN", "", "", "", "", True, False),
    (25, "Modelación geométrica", "Modelo estructural", "Modelo base", "CFS", False, False),
    (26, "Definición materiales", "Acero conformado", "Materiales", "NCh 427", False, False),
    (27, "Definición secciones", "Perfiles reales", "Secciones", "Esbeltez", False, False),
    (28, "Definición apoyos", "Condiciones de borde", "Apoyos", "Idealización", False, False),
    (29, "Definición masas sísmicas", "Masa dinámica", "Masas", "Sismo", False, False),
    (30, "Definición diafragmas", "Rigidez techumbre", "Diafragmas", "CFS", False, False),
    (31, "Verificación del modelo", "Modos y periodos", "Modelo validado", "Control", False, False),
    
    # Fase 5 - Análisis
    ("FASE 5 - ANÁLISIS", "", "", "", "", True, False),
    (32, "Análisis estructural normativa antigua", "Ejecución análisis", "Resultados antiguos", "SAP", False, False),
    (33, "Análisis estructural normativa nueva", "Ejecución análisis", "Resultados nuevos", "SAP", False, False),
    (34, "Extracción resultados sísmicos", "Cortante, derivas", "Tablas resultados", "Comparables", False, False),
    (35, "Extracción resultados viento", "Esfuerzos y desplazamientos", "Tablas resultados", "Comparables", False, False),
    
    # Hito académico 70%
    ("", "HITO ACADÉMICO: ENTREGA 70% TESIS", "Documento con marco teórico, modelo, cargas y resultados", "", "Análisis completo, sin conclusiones finales", False, True),
    
    # Fase 6 - Análisis de uniones
    ("FASE 6 - ANÁLISIS DE UNIONES", "", "", "", "", True, False),
    (36, "Identificación uniones críticas", "Uniones CFS relevantes", "Listado uniones", "Importante", False, False),
    (37, "Verificación uniones normativa antigua", "Chequeo original", "Resultados uniones", "Comparativo", False, False),
    (38, "Verificación uniones normativa nueva", "Chequeo NCh 427/2", "Resultados uniones", "Comparativo", False, False),
    (39, "Comparación comportamiento uniones", "Demanda vs capacidad", "Tabla comparativa", "Aporte", False, False),
    
    # Fase 7 - Comparativo
    ("FASE 7 - COMPARATIVO", "", "", "", "", True, False),
    (40, "Comparación cortante basal", "Sismo antiguo vs nuevo", "Gráfico", "Aporte", False, False),
    (41, "Comparación derivas", "Desplazamientos", "Gráfico", "Servicio", False, False),
    (42, "Comparación esfuerzos", "Solicitaciones críticas", "Tabla", "Técnica", False, False),
    (43, "Identificación elementos críticos", "Elementos no conformes", "Análisis crítico", "Discusión", False, False),
    (44, "Discusión técnica global", "Interpretación ingenieril", "Capítulo discusión", "Clave", False, False),
    
    # Fase 8 - Conclusiones
    ("FASE 8 - CONCLUSIONES", "", "", "", "", True, False),
    (45, "Elaboración conclusiones", "Conclusiones finales", "Capítulo conclusiones", "Cierre", False, False),
    (46, "Elaboración recomendaciones", "Trabajos futuros", "Recomendaciones", "Cierre", False, False),
    
    # Fase 9 - Entrega final
    ("FASE 9 - ENTREGA FINAL", "", "", "", "", True, False),
    (47, "Redacción documento final", "Documento completo", "Entrega 100%", "Final", False, False),
    (48, "Preparación presentación", "Diapositivas", "PPT defensa", "Síntesis", False, False),
    (49, "Ensayo defensa", "Preparación oral", "Defensa ensayada", "Seguridad", False, False),
    (50, "Defensa de tesis", "Presentación final", "Tesis aprobada", "Fin", False, False),
]

# Crear encabezados
ws['A1'] = 'Nº'
ws['B1'] = 'ACTIVIDAD'
ws['C1'] = 'DESCRIPCIÓN'
ws['D1'] = 'ENTREGABLE'
ws['E1'] = 'OBSERVACIONES'
ws['F1'] = 'SEMANA INICIO'
ws['G1'] = 'SEMANA FIN'
ws['H1'] = 'DURACIÓN (semanas)'

# Aplicar formato a encabezados
for col in range(1, 9):
    cell = ws.cell(row=1, column=col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = border_thin

# Ajustar anchos de columna
ws.column_dimensions['A'].width = 6
ws.column_dimensions['B'].width = 35
ws.column_dimensions['C'].width = 35
ws.column_dimensions['D'].width = 25
ws.column_dimensions['E'].width = 25
ws.column_dimensions['F'].width = 12
ws.column_dimensions['G'].width = 12
ws.column_dimensions['H'].width = 15

# Insertar datos
current_row = 2
current_week = 1

for activity in activities:
    is_phase = activity[5]
    is_hito = activity[6]
    
    if is_phase:
        # Es un encabezado de fase
        ws.merge_cells(f'A{current_row}:H{current_row}')
        cell = ws.cell(row=current_row, column=1)
        cell.value = activity[0]
        cell.fill = phase_fill
        cell.font = phase_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border_thin
        current_row += 1
    elif is_hito:
        # Es un hito académico
        ws.merge_cells(f'A{current_row}:H{current_row}')
        cell = ws.cell(row=current_row, column=1)
        cell.value = f"{activity[1]} - {activity[2]}"
        cell.fill = hito_fill
        cell.font = hito_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border_thin
        current_row += 1
        current_week += 1
    else:
        # Es una actividad normal
        # Determinar duración en semanas (estimado)
        duration = 1
        if activity[0] in [8, 9, 10, 11, 12, 13, 14]:  # Estudios normativos
            duration = 2
        elif activity[0] in [25, 26, 27, 28, 29, 30, 31]:  # Modelación
            duration = 2
        elif activity[0] in [32, 33]:  # Análisis
            duration = 2
        elif activity[0] in [47]:  # Redacción final
            duration = 3
        
        ws.cell(row=current_row, column=1, value=activity[0])
        ws.cell(row=current_row, column=2, value=activity[1])
        ws.cell(row=current_row, column=3, value=activity[2])
        ws.cell(row=current_row, column=4, value=activity[3])
        ws.cell(row=current_row, column=5, value=activity[4])
        ws.cell(row=current_row, column=6, value=current_week)
        ws.cell(row=current_row, column=7, value=current_week + duration - 1)
        ws.cell(row=current_row, column=8, value=duration)
        
        # Aplicar formato
        for col in range(1, 9):
            cell = ws.cell(row=current_row, column=col)
            cell.fill = activity_fill
            cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            cell.border = border_thin
            if col == 1:
                cell.alignment = Alignment(horizontal='center', vertical='center')
            if col in [6, 7, 8]:
                cell.alignment = Alignment(horizontal='center', vertical='center')
        
        current_week += duration
        current_row += 1

# Ajustar altura de filas
for row in range(1, current_row):
    ws.row_dimensions[row].height = 30

# Guardar archivo
wb.save(r'd:\PROGRAMACION\#TESIS-LATEX-AG\cronograma\Cronograma_Semanal_Mejorado.xlsx')
print("✓ Archivo 'Cronograma_Semanal_Mejorado.xlsx' creado exitosamente")
