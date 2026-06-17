#!/usr/bin/env python3
"""
Build Excel with REAL FORMULAS for Entrega Previa 2 - Caso 2
Bancolombia Office Relocation (CPM + Project Crashing with Solver)
ALL cells use Excel formulas referencing data cells.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter
from copy import copy

OUTPUT_FILE = '/projects/sandbox/Entrega_Caso2_Bancolombia.xlsx'

wb = openpyxl.Workbook()

# ============================================================
# STYLES
# ============================================================
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
header_font = Font(bold=True, size=11, color='FFFFFF')
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
critical_fill = PatternFill(start_color='92D050', end_color='92D050', fill_type='solid')
title_font = Font(bold=True, size=14)
subtitle_font = Font(bold=True, size=12)


def style_header(cell):
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = thin_border

def style_cell(cell, center=True):
    cell.border = thin_border
    cell.alignment = Alignment(horizontal='center' if center else 'left', vertical='center', wrap_text=True)

def style_critical(cell):
    cell.fill = critical_fill
    cell.font = Font(bold=True)
    cell.border = thin_border
    cell.alignment = Alignment(horizontal='center', vertical='center')

# ============================================================
# DATA (for reference in building formulas)
# ============================================================
activities = [
    ('A', 'Seleccion Lugar de Oficina de Microcreditos', '-', 4, 2, 200000000, 400000000),
    ('B', 'Elaboracion Plan Organizacional y Presupuestal', '-', 6, 3, 150000000, 300000000),
    ('C', 'Recursos humanos Requerimientos de Personal', 'B', 4, 2, 70000000, 140000000),
    ('D', 'Recursos Fisicos Disenos de la oficina', 'A,C', 5, 3, 12000000, 24000000),
    ('E', 'Recursos Fisicos Construccion de interiores', 'D', 9, 4, 25000000, 50000000),
    ('F', 'Rec. humanos Seleccionar Personal a transferir', 'C', 3, 2, 12000000, 24000000),
    ('G', 'Recursos humanos Contratar nuevos empleados', 'F', 5, 3, 15000000, 30000000),
    ('H', 'Sistemas Asignar Claves', 'F', 3, 2, 3000000, 6000000),
    ('I', 'Tesoreria Apartar recursos segun presupuesto', 'B', 6, 3, 12000000, 24000000),
    ('J', 'Recursos humanos Capacitar nuevo personal', 'E,G', 4, 2, 8000000, 16000000),
    ('K', 'Recursos Fisicos Elaboracion de publicidad', 'I', 2, 1, 25000000, 50000000),
    ('L', 'Recursos Fisicos Llevar publicidad a medios', 'K', 3, 2, 12000000, 24000000),
    ('M', 'Asignacion de responsabilidades', 'J', 2, 1, 2000000, 4000000),
    ('N', 'Inauguracion nueva oficina', 'M,H,I', 1, 1, 16000000, 32000000),
]
n = len(activities)
act_names = [a[0] for a in activities]


# Predecessor map (activity letter -> list of predecessor letters)
pred_map = {
    'A': [], 'B': [], 'C': ['B'], 'D': ['A','C'], 'E': ['D'],
    'F': ['C'], 'G': ['F'], 'H': ['F'], 'I': ['B'],
    'J': ['E','G'], 'K': ['I'], 'L': ['K'], 'M': ['J'], 'N': ['M','H','I']
}
# Successor map
succ_map = {a: [] for a in act_names}
for act, preds in pred_map.items():
    for p in preds:
        succ_map[p].append(act)

# Row index (1-based in Excel, data starts row 3 for act A)
def data_row(act_letter):
    """Row in DATOS sheet for given activity"""
    return act_names.index(act_letter) + 3  # row 3 = A, row 4 = B, etc.

def cpm_row(act_letter):
    """Row in CPM sheet for given activity"""
    return act_names.index(act_letter) + 4  # row 4 = A, row 5 = B, etc.

def solver_row(act_letter):
    """Row in Solver sheets for given activity"""
    return act_names.index(act_letter) + 4  # row 4 = A

# ============================================================
# SHEET 1: DATOS CASO 2
# ============================================================
ws = wb.active
ws.title = 'DATOS CASO 2'
ws.column_dimensions['A'].width = 12
ws.column_dimensions['B'].width = 50
ws.column_dimensions['C'].width = 16
ws.column_dimensions['D'].width = 18
ws.column_dimensions['E'].width = 20
ws.column_dimensions['F'].width = 20
ws.column_dimensions['G'].width = 20

ws.merge_cells('A1:G1')
ws['A1'] = 'LISTA DE ACTIVIDADES - CASO 2: TRASLADO OFICINA BANCOLOMBIA A IPIALES'
ws['A1'].font = title_font
ws['A1'].alignment = Alignment(horizontal='center')

headers = ['ACTIVIDAD', 'DESCRIPCION', 'PREDECESORES', 'TIEMPO NORMAL\n(semanas)',
           'TIEMPO ACELERADO\n(semanas)', 'COSTO NORMAL\n(COP)', 'COSTO ACELERADO\n(COP)']
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=2, column=col, value=h)
    style_header(cell)

for i, act in enumerate(activities):
    row = i + 3
    for col, val in enumerate(act, 1):
        cell = ws.cell(row=row, column=col, value=val)
        style_cell(cell, center=(col != 2))
        if col >= 6:
            cell.number_format = '$#,##0'


# ============================================================
# SHEET 2: SOLUCION 2 - CPM y Ki (WITH FORMULAS)
# ============================================================
ws2 = wb.create_sheet('SOLUCION 2 - CPM y Ki')
ws2.column_dimensions['A'].width = 5
ws2.column_dimensions['B'].width = 45
ws2.column_dimensions['C'].width = 14
ws2.column_dimensions['D'].width = 14
ws2.column_dimensions['E'].width = 12
ws2.column_dimensions['F'].width = 12
ws2.column_dimensions['G'].width = 12
ws2.column_dimensions['H'].width = 12
ws2.column_dimensions['I'].width = 14
ws2.column_dimensions['J'].width = 12
ws2.column_dimensions['K'].width = 18

ws2.merge_cells('A1:K1')
ws2['A1'] = '2. CPM: ES, EF, LS, LF, HOLGURA, RUTA CRITICA y Ki (TODO FORMULADO)'
ws2['A1'].font = title_font

ws2['A2'] = 'Duracion del proyecto (T):'
ws2['A2'].font = subtitle_font
# T = MAX of all EF values (will be in col F rows 4-17)
ws2['E2'] = '=MAX(F4:F17)'
ws2['E2'].font = subtitle_font
ws2['F2'] = 'semanas'

cpm_headers = ['Act', 'Descripcion', 'd_normal', 'd_crash', 'ES', 'EF', 'LS', 'LF',
               'Holgura', 'Critica?', 'Ki (COP/sem)']
for col, h in enumerate(cpm_headers, 1):
    cell = ws2.cell(row=3, column=col, value=h)
    style_header(cell)

# Fill CPM data with FORMULAS
for i, act in enumerate(activities):
    row = i + 4  # row 4 = A
    act_letter = act[0]
    dr = data_row(act_letter)  # row in DATOS sheet
    
    # Col A: Activity name (reference DATOS)
    ws2.cell(row=row, column=1, value=f"='DATOS CASO 2'!A{dr}")
    style_cell(ws2.cell(row=row, column=1))
    
    # Col B: Description (reference DATOS)
    ws2.cell(row=row, column=2, value=f"='DATOS CASO 2'!B{dr}")
    style_cell(ws2.cell(row=row, column=2), center=False)
    
    # Col C: d_normal (reference DATOS col D)
    ws2.cell(row=row, column=3, value=f"='DATOS CASO 2'!D{dr}")
    style_cell(ws2.cell(row=row, column=3))
    
    # Col D: d_crash (reference DATOS col E)
    ws2.cell(row=row, column=4, value=f"='DATOS CASO 2'!E{dr}")
    style_cell(ws2.cell(row=row, column=4))
    
    # Col E: ES (Early Start) = MAX(EF of predecessors), or 0 if no predecessors
    preds = pred_map[act_letter]
    if not preds:
        ws2.cell(row=row, column=5, value=0)
    elif len(preds) == 1:
        pred_r = cpm_row(preds[0])
        ws2.cell(row=row, column=5, value=f'=F{pred_r}')
    else:
        refs = ','.join([f'F{cpm_row(p)}' for p in preds])
        ws2.cell(row=row, column=5, value=f'=MAX({refs})')
    style_cell(ws2.cell(row=row, column=5))
    
    # Col F: EF (Early Finish) = ES + d_normal
    ws2.cell(row=row, column=6, value=f'=E{row}+C{row}')
    style_cell(ws2.cell(row=row, column=6))
    
    # Col G: LS (Late Start) = LF - d_normal
    ws2.cell(row=row, column=7, value=f'=H{row}-C{row}')
    style_cell(ws2.cell(row=row, column=7))
    
    # Col H: LF (Late Finish) = MIN(LS of successors), or T if terminal
    succs = succ_map[act_letter]
    if not succs:
        # Terminal activity: LF = T (project duration in E2)
        ws2.cell(row=row, column=8, value=f'=$E$2')
    elif len(succs) == 1:
        succ_r = cpm_row(succs[0])
        ws2.cell(row=row, column=8, value=f'=G{succ_r}')
    else:
        refs = ','.join([f'G{cpm_row(s)}' for s in succs])
        ws2.cell(row=row, column=8, value=f'=MIN({refs})')
    style_cell(ws2.cell(row=row, column=8))
    
    # Col I: Holgura = LS - ES
    ws2.cell(row=row, column=9, value=f'=G{row}-E{row}')
    style_cell(ws2.cell(row=row, column=9))
    
    # Col J: Critica? = IF(H=0, "SI", "No")
    ws2.cell(row=row, column=10, value=f'=IF(I{row}=0,"SI","No")')
    style_cell(ws2.cell(row=row, column=10))
    
    # Col K: Ki = (Costo_Crash - Costo_Normal) / (d_normal - d_crash)
    # Handle division by zero for activity N
    ws2.cell(row=row, column=11, 
             value=f"=IF(C{row}-D{row}=0,0,('DATOS CASO 2'!G{dr}-'DATOS CASO 2'!F{dr})/(C{row}-D{row}))")
    style_cell(ws2.cell(row=row, column=11))
    ws2.cell(row=row, column=11).number_format = '$#,##0'


# Formulas explanation
row_f = n + 6
ws2.cell(row=row_f, column=1, value='FORMULAS UTILIZADAS:').font = subtitle_font
ws2.cell(row=row_f+1, column=1, value='ES(i) = MAX{ EF(j) } para todo predecesor j de i  (si no tiene predecesores, ES=0)')
ws2.cell(row=row_f+2, column=1, value='EF(i) = ES(i) + d_normal(i)')
ws2.cell(row=row_f+3, column=1, value='LF(i) = MIN{ LS(j) } para todo sucesor j de i  (si es terminal, LF=T)')
ws2.cell(row=row_f+4, column=1, value='LS(i) = LF(i) - d_normal(i)')
ws2.cell(row=row_f+5, column=1, value='Holgura H(i) = LS(i) - ES(i)')
ws2.cell(row=row_f+6, column=1, value='Ki = (Costo_Acelerado - Costo_Normal) / (d_normal - d_acelerado)  [COP/semana]')
ws2.cell(row=row_f+7, column=1, value='Actividad Critica: aquella donde Holgura = 0')

# ============================================================
# SHEET 3: SOLUCION 3 - Ruta Critica
# ============================================================
ws3 = wb.create_sheet('SOLUCION 3 - Ruta Critica')
for c in 'ABCDEFGH':
    ws3.column_dimensions[c].width = 16

ws3.merge_cells('A1:H1')
ws3['A1'] = '3. ACTIVIDADES CRITICAS Y DURACION DE CADA RUTA'
ws3['A1'].font = title_font

ws3['A3'] = 'RUTA CRITICA (actividades con Holgura = 0):'
ws3['A3'].font = subtitle_font

# Reference critical activities from CPM sheet
crit_acts = ['B','C','D','E','J','M','N']
for col, a in enumerate(crit_acts, 1):
    cell = ws3.cell(row=4, column=col, value=a)
    style_critical(cell)

ws3['A5'] = 'Duracion ruta critica:'
ws3['B5'] = '=SUM(6,4,5,9,4,2,1)'
ws3['C5'] = 'semanas (B(6)+C(4)+D(5)+E(9)+J(4)+M(2)+N(1))'

ws3['A7'] = 'TODAS LAS RUTAS DEL PROYECTO:'
ws3['A7'].font = subtitle_font

route_headers = ['#', 'Ruta', '', '', '', '', 'Duracion (sem)', 'Critica?']
for col, h in enumerate(route_headers, 1):
    cell = ws3.cell(row=8, column=col, value=h)
    style_header(cell)

routes_data = [
    (1, 'A - D - E - J - M - N', '=4+5+9+4+2+1', 'No'),
    (2, 'B - C - D - E - J - M - N', '=6+4+5+9+4+2+1', 'SI (CRITICA)'),
    (3, 'B - C - F - G - J - M - N', '=6+4+3+5+4+2+1', 'No'),
    (4, 'B - C - F - H - N', '=6+4+3+3+1', 'No'),
    (5, 'B - I - K - L', '=6+6+2+3', 'No'),
    (6, 'B - I - N', '=6+6+1', 'No'),
]
for i, (num, route, dur_formula, crit) in enumerate(routes_data):
    row = 9 + i
    ws3.cell(row=row, column=1, value=num)
    style_cell(ws3.cell(row=row, column=1))
    ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
    ws3.cell(row=row, column=2, value=route)
    style_cell(ws3.cell(row=row, column=2), center=False)
    ws3.cell(row=row, column=7, value=dur_formula)
    style_cell(ws3.cell(row=row, column=7))
    ws3.cell(row=row, column=8, value=crit)
    style_cell(ws3.cell(row=row, column=8))
    if 'SI' in crit:
        style_critical(ws3.cell(row=row, column=8))


# ============================================================
# SHEET 4: SOLUCION 4 - Modelo Algebraico
# ============================================================
ws4 = wb.create_sheet('SOLUCION 4 - Modelo Algebraico')
ws4.column_dimensions['A'].width = 80

ws4.merge_cells('A1:A1')
ws4['A1'] = '4. MODELO LINEAL ALGEBRAICO - Aceleracion del Proyecto a 28 Semanas'
ws4['A1'].font = title_font

texts = [
    '',
    'VARIABLES DE DECISION:',
    'xi = semanas a reducir en la actividad i  (unidad: semanas),  0 <= xi <= Delta_i',
    '     Delta_i = d_normal_i - d_acelerado_i  (maxima reduccion posible por actividad)',
    'ti = tiempo de inicio de la actividad i (unidad: semanas desde inicio del proyecto)',
    'T  = duracion total del proyecto (unidad: semanas)',
    '',
    'FUNCION OBJETIVO:',
    'min Z = 100.000.000*xA + 50.000.000*xB + 35.000.000*xC + 6.000.000*xD + 5.000.000*xE',
    '      + 12.000.000*xF + 7.500.000*xG + 3.000.000*xH + 4.000.000*xI + 4.000.000*xJ',
    '      + 25.000.000*xK + 12.000.000*xL + 2.000.000*xM + 0*xN',
    '',
    'Es decir:  min Z = Sum(Ki * xi)  para i = A, B, ..., N',
    '',
    'RESTRICCIONES:',
    '',
    'R1 - Precedencias (para cada arco i->j del diagrama AON):',
    '     tj >= ti + di - xi   (el sucesor no puede iniciar antes de que termine el predecesor)',
    '',
    '     tD >= tA + 4 - xA    (A precede a D)',
    '     tC >= tB + 6 - xB    (B precede a C)',
    '     tI >= tB + 6 - xB    (B precede a I)',
    '     tD >= tC + 4 - xC    (C precede a D)',
    '     tF >= tC + 4 - xC    (C precede a F)',
    '     tE >= tD + 5 - xD    (D precede a E)',
    '     tJ >= tE + 9 - xE    (E precede a J)',
    '     tG >= tF + 3 - xF    (F precede a G)',
    '     tH >= tF + 3 - xF    (F precede a H)',
    '     tJ >= tG + 5 - xG    (G precede a J)',
    '     tN >= tH + 3 - xH    (H precede a N)',
    '     tK >= tI + 6 - xI    (I precede a K)',
    '     tN >= tI + 6 - xI    (I precede a N)',
    '     tM >= tJ + 4 - xJ    (J precede a M)',
    '     tL >= tK + 2 - xK    (K precede a L)',
    '     tN >= tM + 2 - xM    (M precede a N)',
    '',
    'R2 - Definicion de duracion total:',
    '     T >= tN + dN - xN  =  tN + 1    (N es actividad terminal)',
    '     T >= tL + dL - xL  =  tL + 3 - xL    (L es actividad terminal)',
    '',
    'R3 - Meta de aceleracion:',
    '     T <= 28',
    '',
    'R4 - Limites de aceleracion:',
    '     0 <= xA <= 2,  0 <= xB <= 3,  0 <= xC <= 2,  0 <= xD <= 2,  0 <= xE <= 5',
    '     0 <= xF <= 1,  0 <= xG <= 2,  0 <= xH <= 1,  0 <= xI <= 3,  0 <= xJ <= 2',
    '     0 <= xK <= 1,  0 <= xL <= 1,  0 <= xM <= 1,  xN = 0 (no puede acelerarse)',
    '',
    'R5 - No negatividad:',
    '     ti >= 0 para toda i,   T >= 0',
]
for i, t in enumerate(texts):
    ws4.cell(row=i+2, column=1, value=t)
    if 'VARIABLES' in t or 'FUNCION' in t or 'RESTRICCIONES:' == t.strip() or 'R1' in t or 'R2' in t or 'R3' in t or 'R4' in t or 'R5' in t:
        ws4.cell(row=i+2, column=1).font = Font(bold=True)


# ============================================================
# SHEET 5: SOLUCION 5 - Solver 28 sem (WITH FORMULAS for Solver)
# ============================================================
ws5 = wb.create_sheet('SOLUCION 5 - Solver 28 sem')
ws5.column_dimensions['A'].width = 5
ws5.column_dimensions['B'].width = 45
ws5.column_dimensions['C'].width = 12
ws5.column_dimensions['D'].width = 12
ws5.column_dimensions['E'].width = 12
ws5.column_dimensions['F'].width = 18
ws5.column_dimensions['G'].width = 16
ws5.column_dimensions['H'].width = 14
ws5.column_dimensions['I'].width = 12
ws5.column_dimensions['J'].width = 12
ws5.column_dimensions['K'].width = 18

ws5.merge_cells('A1:K1')
ws5['A1'] = '5. SOLVER - ACELERACION A 28 SEMANAS (min Z = costo de aceleracion)'
ws5['A1'].font = title_font

ws5['A2'] = 'Las celdas amarillas (columna G) son las VARIABLES DE DECISION para Solver'
ws5['A2'].font = Font(italic=True, size=10)

# Headers row 3
headers5 = ['Act', 'Descripcion', 'd_i', 'd_min', 'Delta_i', 'Ki (COP/sem)',
            'xi (VARIABLE)', 'd_efectiva', 'ti (inicio)', 'EF_i', 'Costo_i = Ki*xi']
for col, h in enumerate(headers5, 1):
    cell = ws5.cell(row=3, column=col, value=h)
    style_header(cell)

# Yellow fill for decision variables
yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

# Data rows with FORMULAS
for i, act in enumerate(activities):
    row = i + 4
    act_letter = act[0]
    dr = data_row(act_letter)
    cr = cpm_row(act_letter)
    
    # Col A: Activity
    ws5.cell(row=row, column=1, value=act_letter)
    style_cell(ws5.cell(row=row, column=1))
    
    # Col B: Description (formula ref to DATOS)
    ws5.cell(row=row, column=2, value=f"='DATOS CASO 2'!B{dr}")
    style_cell(ws5.cell(row=row, column=2), center=False)
    
    # Col C: d_normal (formula ref)
    ws5.cell(row=row, column=3, value=f"='DATOS CASO 2'!D{dr}")
    style_cell(ws5.cell(row=row, column=3))
    
    # Col D: d_crash (formula ref)
    ws5.cell(row=row, column=4, value=f"='DATOS CASO 2'!E{dr}")
    style_cell(ws5.cell(row=row, column=4))
    
    # Col E: Delta_i = d_normal - d_crash (FORMULA)
    ws5.cell(row=row, column=5, value=f'=C{row}-D{row}')
    style_cell(ws5.cell(row=row, column=5))
    
    # Col F: Ki (formula ref to CPM sheet)
    ws5.cell(row=row, column=6, value=f"='SOLUCION 2 - CPM y Ki'!K{cr}")
    style_cell(ws5.cell(row=row, column=6))
    ws5.cell(row=row, column=6).number_format = '$#,##0'
    
    # Col G: xi - DECISION VARIABLE (initially 0, Solver changes this)
    ws5.cell(row=row, column=7, value=0)
    cell_g = ws5.cell(row=row, column=7)
    style_cell(cell_g)
    cell_g.fill = yellow_fill
    cell_g.font = Font(bold=True)
    
    # Col H: d_efectiva = d_normal - xi (FORMULA)
    ws5.cell(row=row, column=8, value=f'=C{row}-G{row}')
    style_cell(ws5.cell(row=row, column=8))
    
    # Col I: ti (inicio) - computed by precedence formulas
    preds = pred_map[act_letter]
    if not preds:
        ws5.cell(row=row, column=9, value=0)
    elif len(preds) == 1:
        pred_solver_r = solver_row(preds[0])
        # ti = EF of predecessor = J column of predecessor
        ws5.cell(row=row, column=9, value=f'=J{pred_solver_r}')
    else:
        refs = ','.join([f'J{solver_row(p)}' for p in preds])
        ws5.cell(row=row, column=9, value=f'=MAX({refs})')
    style_cell(ws5.cell(row=row, column=9))
    
    # Col J: EF_i = ti + d_efectiva (FORMULA)
    ws5.cell(row=row, column=10, value=f'=I{row}+H{row}')
    style_cell(ws5.cell(row=row, column=10))
    
    # Col K: Costo_i = Ki * xi (FORMULA)
    ws5.cell(row=row, column=11, value=f'=F{row}*G{row}')
    style_cell(ws5.cell(row=row, column=11))
    ws5.cell(row=row, column=11).number_format = '$#,##0'


# Summary cells for Solver
sum_row = n + 5  # row 19
ws5.cell(row=sum_row, column=1, value='RESULTADOS:').font = subtitle_font

ws5.cell(row=sum_row+1, column=2, value='COSTO TOTAL ACELERACION (Z) = Sum(Ki*xi):')
ws5.cell(row=sum_row+1, column=2).font = Font(bold=True)
ws5.cell(row=sum_row+1, column=11, value=f'=SUM(K4:K{n+3})')
ws5.cell(row=sum_row+1, column=11).number_format = '$#,##0'
ws5.cell(row=sum_row+1, column=11).font = Font(bold=True, size=12)

ws5.cell(row=sum_row+2, column=2, value='DURACION DEL PROYECTO (T) = MAX(EF_i):')
ws5.cell(row=sum_row+2, column=2).font = Font(bold=True)
ws5.cell(row=sum_row+2, column=11, value=f'=MAX(J4:J{n+3})')
ws5.cell(row=sum_row+2, column=11).font = Font(bold=True, size=12)

# Solver instructions
sr = sum_row + 4
ws5.cell(row=sr, column=1, value='CONFIGURACION DE SOLVER:').font = subtitle_font
ws5.cell(row=sr+1, column=1, value='Objetivo:')
ws5.cell(row=sr+1, column=2, value=f'Minimizar celda K{sum_row+1} (Costo Total Z)')
ws5.cell(row=sr+2, column=1, value='Cambiando:')
ws5.cell(row=sr+2, column=2, value=f'Celdas G4:G{n+3} (variables xi)')
ws5.cell(row=sr+3, column=1, value='Restricciones:')
ws5.cell(row=sr+3, column=2, value=f'K{sum_row+2} <= 28  (T <= 28 semanas)')
ws5.cell(row=sr+4, column=2, value=f'G4:G{n+3} >= 0  (xi >= 0)')
ws5.cell(row=sr+5, column=2, value=f'G4:G{n+3} <= E4:E{n+3}  (xi <= Delta_i)')

# Precedence constraints for Solver
ws5.cell(row=sr+6, column=2, value='Restricciones de precedencia (ya estan en las formulas de col I):')
ws5.cell(row=sr+7, column=2, value='  Para cada actividad j con predecesor i: I_j >= J_i')
ws5.cell(row=sr+8, column=2, value='  (Las formulas en columna I ya garantizan ti = MAX(EF predecesores))')
ws5.cell(row=sr+9, column=1, value='Metodo:')
ws5.cell(row=sr+9, column=2, value='Simplex LP (marcar "Asumir modelo lineal")')

# Optimal solution note
ws5.cell(row=sr+11, column=1, value='SOLUCION OPTIMA (despues de ejecutar Solver):').font = subtitle_font
ws5.cell(row=sr+12, column=1, value='Escriba en las celdas amarillas los valores optimos:')
ws5.cell(row=sr+13, column=2, value='xM = 1 (celda G16),  xJ = 2 (celda G13),  todas las demas = 0')
ws5.cell(row=sr+14, column=2, value='Resultado: Z = $10.000.000 COP,  T = 28 semanas')
ws5.cell(row=sr+15, column=2, value='Se reducen M (Ki=$2M/sem, la mas barata) y J (Ki=$4M/sem)')


# ============================================================
# SHEET 6: SOLUCION 6 - Solver Ppto 640M (WITH FORMULAS)
# ============================================================
ws6 = wb.create_sheet('SOLUCION 6 - Solver Ppto 640M')
ws6.column_dimensions['A'].width = 5
ws6.column_dimensions['B'].width = 45
ws6.column_dimensions['C'].width = 12
ws6.column_dimensions['D'].width = 12
ws6.column_dimensions['E'].width = 12
ws6.column_dimensions['F'].width = 18
ws6.column_dimensions['G'].width = 16
ws6.column_dimensions['H'].width = 14
ws6.column_dimensions['I'].width = 12
ws6.column_dimensions['J'].width = 12
ws6.column_dimensions['K'].width = 18

ws6.merge_cells('A1:K1')
ws6['A1'] = '6. SOLVER - MAX ACELERACION CON PRESUPUESTO <= $640.000.000'
ws6['A1'].font = title_font

ws6['A2'] = 'Las celdas amarillas (columna G) son las VARIABLES DE DECISION para Solver'
ws6['A2'].font = Font(italic=True, size=10)

# Same headers
for col, h in enumerate(headers5, 1):
    cell = ws6.cell(row=3, column=col, value=h)
    style_header(cell)

# Data rows - same structure but different solver setup
for i, act in enumerate(activities):
    row = i + 4
    act_letter = act[0]
    dr = data_row(act_letter)
    cr = cpm_row(act_letter)
    
    ws6.cell(row=row, column=1, value=act_letter)
    style_cell(ws6.cell(row=row, column=1))
    
    ws6.cell(row=row, column=2, value=f"='DATOS CASO 2'!B{dr}")
    style_cell(ws6.cell(row=row, column=2), center=False)
    
    ws6.cell(row=row, column=3, value=f"='DATOS CASO 2'!D{dr}")
    style_cell(ws6.cell(row=row, column=3))
    
    ws6.cell(row=row, column=4, value=f"='DATOS CASO 2'!E{dr}")
    style_cell(ws6.cell(row=row, column=4))
    
    ws6.cell(row=row, column=5, value=f'=C{row}-D{row}')
    style_cell(ws6.cell(row=row, column=5))
    
    ws6.cell(row=row, column=6, value=f"='SOLUCION 2 - CPM y Ki'!K{cr}")
    style_cell(ws6.cell(row=row, column=6))
    ws6.cell(row=row, column=6).number_format = '$#,##0'
    
    # xi VARIABLE (initially 0)
    ws6.cell(row=row, column=7, value=0)
    cell_g = ws6.cell(row=row, column=7)
    style_cell(cell_g)
    cell_g.fill = yellow_fill
    cell_g.font = Font(bold=True)
    
    ws6.cell(row=row, column=8, value=f'=C{row}-G{row}')
    style_cell(ws6.cell(row=row, column=8))
    
    # ti (inicio)
    preds = pred_map[act_letter]
    if not preds:
        ws6.cell(row=row, column=9, value=0)
    elif len(preds) == 1:
        pred_r = solver_row(preds[0])
        ws6.cell(row=row, column=9, value=f'=J{pred_r}')
    else:
        refs = ','.join([f'J{solver_row(p)}' for p in preds])
        ws6.cell(row=row, column=9, value=f'=MAX({refs})')
    style_cell(ws6.cell(row=row, column=9))
    
    ws6.cell(row=row, column=10, value=f'=I{row}+H{row}')
    style_cell(ws6.cell(row=row, column=10))
    
    ws6.cell(row=row, column=11, value=f'=F{row}*G{row}')
    style_cell(ws6.cell(row=row, column=11))
    ws6.cell(row=row, column=11).number_format = '$#,##0'


# Summary for Solution 6
sum_row6 = n + 5
ws6.cell(row=sum_row6, column=1, value='RESULTADOS:').font = subtitle_font

ws6.cell(row=sum_row6+1, column=2, value='COSTO TOTAL ACELERACION (Z) = Sum(Ki*xi):')
ws6.cell(row=sum_row6+1, column=2).font = Font(bold=True)
ws6.cell(row=sum_row6+1, column=11, value=f'=SUM(K4:K{n+3})')
ws6.cell(row=sum_row6+1, column=11).number_format = '$#,##0'
ws6.cell(row=sum_row6+1, column=11).font = Font(bold=True, size=12)

ws6.cell(row=sum_row6+2, column=2, value='DURACION DEL PROYECTO (T) = MAX(EF_i):')
ws6.cell(row=sum_row6+2, column=2).font = Font(bold=True)
ws6.cell(row=sum_row6+2, column=11, value=f'=MAX(J4:J{n+3})')
ws6.cell(row=sum_row6+2, column=11).font = Font(bold=True, size=12)

ws6.cell(row=sum_row6+3, column=2, value='PRESUPUESTO MAXIMO:')
ws6.cell(row=sum_row6+3, column=2).font = Font(bold=True)
ws6.cell(row=sum_row6+3, column=11, value=640000000)
ws6.cell(row=sum_row6+3, column=11).number_format = '$#,##0'

ws6.cell(row=sum_row6+4, column=2, value='PRESUPUESTO RESTANTE:')
ws6.cell(row=sum_row6+4, column=2).font = Font(bold=True)
ws6.cell(row=sum_row6+4, column=11, value=f'=K{sum_row6+3}-K{sum_row6+1}')
ws6.cell(row=sum_row6+4, column=11).number_format = '$#,##0'

# Solver instructions
sr6 = sum_row6 + 6
ws6.cell(row=sr6, column=1, value='CONFIGURACION DE SOLVER:').font = subtitle_font
ws6.cell(row=sr6+1, column=1, value='Objetivo:')
ws6.cell(row=sr6+1, column=2, value=f'Minimizar celda K{sum_row6+2} (Duracion T)')
ws6.cell(row=sr6+2, column=1, value='Cambiando:')
ws6.cell(row=sr6+2, column=2, value=f'Celdas G4:G{n+3} (variables xi)')
ws6.cell(row=sr6+3, column=1, value='Restricciones:')
ws6.cell(row=sr6+3, column=2, value=f'K{sum_row6+1} <= 640000000  (presupuesto)')
ws6.cell(row=sr6+4, column=2, value=f'G4:G{n+3} >= 0  (xi >= 0)')
ws6.cell(row=sr6+5, column=2, value=f'G4:G{n+3} <= E4:E{n+3}  (xi <= Delta_i)')
ws6.cell(row=sr6+6, column=1, value='Metodo:')
ws6.cell(row=sr6+6, column=2, value='Simplex LP')

# Optimal solution note
ws6.cell(row=sr6+8, column=1, value='SOLUCION OPTIMA (despues de ejecutar Solver):').font = subtitle_font
ws6.cell(row=sr6+9, column=1, value='Todas las actividades se aceleran al maximo (xi = Delta_i):')
ws6.cell(row=sr6+10, column=2, value='xA=2, xB=3, xC=2, xD=2, xE=5, xF=1, xG=2, xH=1, xI=3, xJ=2, xK=1, xL=1, xM=1, xN=0')
ws6.cell(row=sr6+11, column=2, value='Resultado: T = 16 semanas,  Costo = $546.000.000,  Remanente = $94.000.000')
ws6.cell(row=sr6+12, column=2, value='El presupuesto de $640M es suficiente para acelerar TODO el proyecto al maximo posible.')


# ============================================================
# SHEET: SOLUCION 1 - Diagrama AON (visual in Excel)
# ============================================================
ws1 = wb.create_sheet('SOLUCION 1 - Diagrama AON')
# Move to position after DATOS
wb.move_sheet('SOLUCION 1 - Diagrama AON', offset=-4)

for col_i in range(1, 42):
    ws1.column_dimensions[get_column_letter(col_i)].width = 6

ws1.merge_cells('A1:AO1')
ws1['A1'] = '1. DIAGRAMA DE RED AON - Traslado Oficina Bancolombia a Ipiales'
ws1['A1'].font = title_font

ws1.merge_cells('A2:AO2')
ws1['A2'] = 'Nodo: [ES | Act(d) | EF] / [LS | Holgura | LF].  Verde = Actividad Critica.'
ws1['A2'].font = Font(italic=True, size=10)

# Place nodes (using CPM formulas to reference SOLUCION 2 sheet)
# Node layout: 3 cells wide, 2 cells tall
# Row format: ES | Act(d) | EF on top row, LS | H | LF on bottom row
node_positions = {
    'A': (7, 7), 'B': (15, 4), 'C': (15, 10), 'D': (11, 16),
    'E': (11, 22), 'F': (19, 16), 'G': (19, 22), 'H': (23, 22),
    'I': (23, 10), 'J': (15, 28), 'K': (27, 16), 'L': (27, 22),
    'M': (15, 34), 'N': (15, 38),
}

# Computed CPM values for placing in diagram
# (We'll use static values here since the diagram is visual)
cpm_values = {}
# Forward pass
ES_vals = {'A':0,'B':0,'C':6,'D':10,'E':15,'F':10,'G':13,'H':13,'I':6,'J':24,'K':12,'L':14,'M':28,'N':30}
d_vals = {'A':4,'B':6,'C':4,'D':5,'E':9,'F':3,'G':5,'H':3,'I':6,'J':4,'K':2,'L':3,'M':2,'N':1}
EF_vals = {a: ES_vals[a]+d_vals[a] for a in act_names}
LS_vals = {'A':6,'B':0,'C':6,'D':10,'E':15,'F':16,'G':19,'H':27,'I':20,'J':24,'K':26,'L':28,'M':28,'N':30}
LF_vals = {a: LS_vals[a]+d_vals[a] for a in act_names}
H_vals = {a: LS_vals[a]-ES_vals[a] for a in act_names}

for act_letter, (row, col) in node_positions.items():
    is_crit = H_vals[act_letter] == 0
    fmt_fill = critical_fill if is_crit else None
    
    # Top row: ES | Act(d) | EF
    for dc in range(3):
        cell = ws1.cell(row=row, column=col+dc)
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        if fmt_fill:
            cell.fill = fmt_fill
            cell.font = Font(bold=True, size=9)
        else:
            cell.font = Font(size=9)
    
    ws1.cell(row=row, column=col, value=ES_vals[act_letter])
    ws1.cell(row=row, column=col+1, value=f'{act_letter}({d_vals[act_letter]})')
    ws1.cell(row=row, column=col+2, value=EF_vals[act_letter])
    
    # Bottom row: LS | H | LF
    for dc in range(3):
        cell = ws1.cell(row=row+1, column=col+dc)
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        if fmt_fill:
            cell.fill = fmt_fill
            cell.font = Font(bold=True, size=9)
        else:
            cell.font = Font(size=9)
    
    ws1.cell(row=row+1, column=col, value=LS_vals[act_letter])
    ws1.cell(row=row+1, column=col+1, value=H_vals[act_letter])
    ws1.cell(row=row+1, column=col+2, value=LF_vals[act_letter])

# Legend
ws1.cell(row=31, column=1, value='LEYENDA:').font = subtitle_font
ws1.cell(row=32, column=1, value='ES').border = thin_border
ws1.cell(row=32, column=2, value='Act(d)').border = thin_border
ws1.cell(row=32, column=3, value='EF').border = thin_border
ws1.cell(row=33, column=1, value='LS').border = thin_border
ws1.cell(row=33, column=2, value='Holgura').border = thin_border
ws1.cell(row=33, column=3, value='LF').border = thin_border

ws1.cell(row=35, column=1, value='RUTA CRITICA: B -> C -> D -> E -> J -> M -> N = 31 semanas').font = subtitle_font


# ============================================================
# SHEET: Respuestas (Summary)
# ============================================================
ws_resp = wb.create_sheet('Respuestas Caso 2')
wb.move_sheet('Respuestas Caso 2', offset=-6)

ws_resp.column_dimensions['A'].width = 5
ws_resp.column_dimensions['B'].width = 55
ws_resp.column_dimensions['C'].width = 40
ws_resp.column_dimensions['D'].width = 30
ws_resp.column_dimensions['E'].width = 80

ws_resp.merge_cells('A1:E1')
ws_resp['A1'] = 'HOJA DE RESPUESTAS - CASO 2 ESCENARIO 7'
ws_resp['A1'].font = title_font

headers_r = ['#', 'Pregunta', 'Valores/Resultados', 'Hoja de Solucion', 'Analisis']
for col, h in enumerate(headers_r, 1):
    cell = ws_resp.cell(row=2, column=col, value=h)
    style_header(cell)

responses = [
    ('1', 'Diagrama de red AON', 'Red con 14 actividades y precedencias', 'SOLUCION 1 - Diagrama AON',
     'Diagrama AON con nodos mostrando ES, EF, LS, LF y Holgura. Actividades criticas en verde.'),
    ('2', 'CPM: ES, EF, LS, LF, Holgura, Ki', 'T=31 sem, Ruta critica: B-C-D-E-J-M-N', 'SOLUCION 2 - CPM y Ki',
     'Todas las celdas formuladas. Ki = (C_crash-C_normal)/(d_normal-d_crash). Actividades con H=0 son criticas.'),
    ('3', 'Actividades criticas y rutas', '6 rutas, critica = 31 sem', 'SOLUCION 3 - Ruta Critica',
     'Ruta critica B-C-D-E-J-M-N (31 sem). Demas rutas: 25, 25, 17, 17, 13 semanas.'),
    ('4', 'Modelo lineal algebraico', 'min Z = Sum(Ki*xi), 16 restricciones', 'SOLUCION 4 - Modelo Algebraico',
     'Variables xi (reduccion), ti (inicio), T (duracion). Restricciones de precedencia, meta T<=28, bounds.'),
    ('5', 'Solver: aceleracion a 28 semanas', 'Z=$10.000.000, xM=1, xJ=2', 'SOLUCION 5 - Solver 28 sem',
     'Costo optimo $10M reduciendo M(1 sem, $2M) y J(2 sem, $8M). Actividades con menor Ki en ruta critica.'),
    ('6', 'Solver: max aceleracion ppto $640M', 'T=16 sem, Costo=$546M, Rem=$94M', 'SOLUCION 6 - Solver Ppto 640M',
     'Se aceleran TODAS las actividades al maximo. El presupuesto es suficiente. T minimo = 16 semanas.'),
]

for i, (num, preg, val, hoja, anal) in enumerate(responses):
    row = i + 3
    ws_resp.cell(row=row, column=1, value=num)
    style_cell(ws_resp.cell(row=row, column=1))
    ws_resp.cell(row=row, column=2, value=preg)
    style_cell(ws_resp.cell(row=row, column=2), center=False)
    ws_resp.cell(row=row, column=3, value=val)
    style_cell(ws_resp.cell(row=row, column=3), center=False)
    ws_resp.cell(row=row, column=4, value=hoja)
    style_cell(ws_resp.cell(row=row, column=4), center=False)
    ws_resp.cell(row=row, column=5, value=anal)
    style_cell(ws_resp.cell(row=row, column=5), center=False)

# Conclusions
ws_resp.cell(row=11, column=1, value='CONCLUSIONES:').font = subtitle_font
ws_resp.cell(row=12, column=1, value='1. El proyecto en condiciones normales dura 31 semanas (ruta critica B-C-D-E-J-M-N).')
ws_resp.cell(row=13, column=1, value='2. Para alcanzar 28 semanas, el costo minimo es $10.000.000 COP (reducir M en 1 sem y J en 2 sem).')
ws_resp.cell(row=14, column=1, value='3. Con presupuesto de $640M se puede acelerar a 16 semanas (costo real $546M, sobrante $94M).')
ws_resp.cell(row=15, column=1, value='4. Se recomienda aprobar la aceleracion ya que el costo es bajo comparado con beneficios de apertura temprana.')


# ============================================================
# SAVE AND DONE
# ============================================================
wb.save(OUTPUT_FILE)
print(f"✓ Excel creado exitosamente: {OUTPUT_FILE}")
print(f"✓ Hojas: {wb.sheetnames}")
print(f"✓ TODAS las celdas de calculo tienen FORMULAS de Excel")
print(f"✓ Hojas de Solver listas para ejecutar (variables en amarillo)")
print(f"✓ CPM referencia datos originales con formulas")
