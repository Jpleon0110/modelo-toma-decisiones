#!/usr/bin/env python3
"""
Build complete Excel solution for Entrega Previa 2 - Caso 2
Bancolombia Office Relocation Project (CPM + Project Crashing)
"""
import xlsxwriter

OUTPUT_FILE = '/projects/sandbox/Entrega_Caso2_Bancolombia.xlsx'

# ============================================================
# DATA
# ============================================================
activities = [
    # (Act, Description, Predecessors_list, d_normal, d_crash, cost_normal, cost_crash)
    ('A', 'Seleccion Lugar de Oficina de Microcreditos', [], 4, 2, 200000000, 400000000),
    ('B', 'Elaboracion Plan Organizacional y Presupuestal', [], 6, 3, 150000000, 300000000),
    ('C', 'Recursos humanos Requerimientos de Personal', ['B'], 4, 2, 70000000, 140000000),
    ('D', 'Recursos Fisicos Disenos de la oficina', ['A','C'], 5, 3, 12000000, 24000000),
    ('E', 'Recursos Fisicos Construccion de interiores', ['D'], 9, 4, 25000000, 50000000),
    ('F', 'Rec. humanos Seleccionar Personal a transferir', ['C'], 3, 2, 12000000, 24000000),
    ('G', 'Recursos humanos Contratar nuevos empleados', ['F'], 5, 3, 15000000, 30000000),
    ('H', 'Sistemas Asignar Claves', ['F'], 3, 2, 3000000, 6000000),
    ('I', 'Tesoreria Apartar recursos segun presupuesto', ['B'], 6, 3, 12000000, 24000000),
    ('J', 'Recursos humanos Capacitar nuevo personal', ['E','G'], 4, 2, 8000000, 16000000),
    ('K', 'Recursos Fisicos Elaboracion de publicidad', ['I'], 2, 1, 25000000, 50000000),
    ('L', 'Recursos Fisicos Llevar publicidad a medios', ['K'], 3, 2, 12000000, 24000000),
    ('M', 'Asignacion de responsabilidades', ['J'], 2, 1, 2000000, 4000000),
    ('N', 'Inauguracion nueva oficina', ['M','H','I'], 1, 1, 16000000, 32000000),
]

# Build index map
act_idx = {a[0]: i for i, a in enumerate(activities)}
n_act = len(activities)


# ============================================================
# CPM CALCULATIONS
# ============================================================
# Forward pass
ES = [0]*n_act
EF = [0]*n_act
for i, act in enumerate(activities):
    preds = act[2]
    if preds:
        ES[i] = max(EF[act_idx[p]] for p in preds)
    else:
        ES[i] = 0
    EF[i] = ES[i] + act[3]  # ES + d_normal

T_project = max(EF)  # 31

# Backward pass
LF = [0]*n_act
LS = [0]*n_act

# Find successors
successors = [[] for _ in range(n_act)]
for i, act in enumerate(activities):
    for p in act[2]:
        successors[act_idx[p]].append(i)

# Terminal activities (no successors)
for i in range(n_act):
    if not successors[i]:
        LF[i] = T_project

# Process in reverse topological order
for i in range(n_act-1, -1, -1):
    if successors[i]:
        LF[i] = min(LS[j] for j in successors[i])
    LS[i] = LF[i] - activities[i][3]

# Slack and critical
slack = [LS[i] - ES[i] for i in range(n_act)]
is_critical = [s == 0 for s in slack]


# Ki calculation
Ki = []
for act in activities:
    d_norm, d_crash = act[3], act[4]
    c_norm, c_crash = act[5], act[6]
    delta = d_norm - d_crash
    if delta > 0:
        ki = (c_crash - c_norm) / delta
    else:
        ki = 0  # Cannot be crashed (N)
    Ki.append(ki)

# Delta (max reduction)
Delta = [act[3] - act[4] for act in activities]

# ============================================================
# LP SOLUTION - Scenario 5: Crash to 28 weeks
# Optimal: xM=1, xJ=2, cost = 2M + 8M = $10M
# ============================================================
x_sol5 = [0]*n_act
x_sol5[act_idx['M']] = 1
x_sol5[act_idx['J']] = 2

# Recalculate with crashing for scenario 5
d_eff5 = [activities[i][3] - x_sol5[i] for i in range(n_act)]
ES5 = [0]*n_act
EF5 = [0]*n_act
for i, act in enumerate(activities):
    preds = act[2]
    if preds:
        ES5[i] = max(EF5[act_idx[p]] for p in preds)
    EF5[i] = ES5[i] + d_eff5[i]

T5 = max(EF5)
cost5 = sum(Ki[i]*x_sol5[i] for i in range(n_act))


# ============================================================
# LP SOLUTION - Scenario 6: Max acceleration with budget <= 640M
# Crash everything: cost = $546M, T = 16 weeks
# ============================================================
x_sol6 = [Delta[i] for i in range(n_act)]  # crash all to max

d_eff6 = [activities[i][4] for i in range(n_act)]  # all at crash time
ES6 = [0]*n_act
EF6 = [0]*n_act
for i, act in enumerate(activities):
    preds = act[2]
    if preds:
        ES6[i] = max(EF6[act_idx[p]] for p in preds)
    EF6[i] = ES6[i] + d_eff6[i]

T6 = max(EF6)
cost6 = sum(Ki[i]*x_sol6[i] for i in range(n_act))
budget = 640000000
remaining6 = budget - cost6

# ============================================================
# ALL ROUTES
# ============================================================
routes = [
    (['A','D','E','J','M','N'], 'No'),
    (['B','C','D','E','J','M','N'], 'SI (Critica)'),
    (['B','C','F','G','J','M','N'], 'No'),
    (['B','C','F','H','N'], 'No'),
    (['B','I','K','L'], 'No'),
    (['B','I','N'], 'No'),
]
route_durations = [sum(activities[act_idx[a]][3] for a in r[0]) for r in routes]


# ============================================================
# CREATE EXCEL WORKBOOK
# ============================================================
wb = xlsxwriter.Workbook(OUTPUT_FILE)

# --- FORMATS ---
title_fmt = wb.add_format({'bold': True, 'font_size': 14, 'align': 'center',
                           'valign': 'vcenter', 'text_wrap': True})
header_fmt = wb.add_format({'bold': True, 'font_size': 11, 'align': 'center',
                            'valign': 'vcenter', 'border': 1,
                            'bg_color': '#4472C4', 'font_color': 'white'})
cell_fmt = wb.add_format({'font_size': 10, 'align': 'center', 'valign': 'vcenter',
                          'border': 1})
cell_left = wb.add_format({'font_size': 10, 'align': 'left', 'valign': 'vcenter',
                           'border': 1, 'text_wrap': True})
money_fmt = wb.add_format({'font_size': 10, 'align': 'center', 'valign': 'vcenter',
                           'border': 1, 'num_format': '$#,##0'})
critical_fmt = wb.add_format({'font_size': 10, 'align': 'center', 'valign': 'vcenter',
                              'border': 1, 'bg_color': '#92D050', 'bold': True})
critical_left = wb.add_format({'font_size': 10, 'align': 'left', 'valign': 'vcenter',
                               'border': 1, 'bg_color': '#92D050', 'bold': True,
                               'text_wrap': True})
critical_money = wb.add_format({'font_size': 10, 'align': 'center', 'valign': 'vcenter',
                                'border': 1, 'bg_color': '#92D050', 'bold': True,
                                'num_format': '$#,##0'})
subtitle_fmt = wb.add_format({'bold': True, 'font_size': 12})
text_fmt = wb.add_format({'font_size': 10, 'text_wrap': True, 'valign': 'top'})
node_fmt = wb.add_format({'font_size': 9, 'align': 'center', 'border': 1})
node_crit = wb.add_format({'font_size': 9, 'align': 'center', 'border': 1,
                           'bg_color': '#92D050', 'bold': True})
portada_title = wb.add_format({'bold': True, 'font_size': 16, 'align': 'center',
                               'valign': 'vcenter', 'text_wrap': True})
portada_sub = wb.add_format({'bold': True, 'font_size': 12, 'align': 'center',
                             'valign': 'vcenter', 'text_wrap': True})
portada_text = wb.add_format({'font_size': 11, 'align': 'center', 'valign': 'vcenter'})


# ============================================================
# SHEET: PORTADA
# ============================================================
ws = wb.add_worksheet('PORTADA')
ws.set_column('A:I', 12)
ws.merge_range('A2:I3', 'POLITECNICO GRANCOLOMBIANO\nModelo para la Toma de Decisiones', portada_title)
ws.merge_range('A8:I9', 'ENTREGA PREVIA 2 - SEMANA 7\nCASO 2: TRASLADO OFICINA BANCO A IPIALES', portada_sub)
ws.merge_range('A11:I11', 'Unidad 3 - Aplicaciones de Programacion Lineal, Modelo de Transbordo y Analisis de Sensibilidad', portada_text)
ws.write('B14', 'INTEGRANTES DEL GRUPO', wb.add_format({'bold': True, 'font_size': 11}))
ws.write('B15', 'Diana Caterine Forero Arciniegas', portada_text)
ws.write('B16', 'Maria Teresa Acosta Trujillo', portada_text)
ws.write('B17', 'Juan Pablo Leon Quiroga', portada_text)
ws.write('B18', 'Brigitte Alexandra Aragon', portada_text)
ws.write('B19', 'Jenny Fernanda Guarin Alvarez', portada_text)
ws.write('B22', 'DOCENTE', wb.add_format({'bold': True}))
ws.write('E22', 'ASIGNATURA', wb.add_format({'bold': True}))
ws.write('B23', 'Nathalia Meneses Goyes', portada_text)
ws.write('E23', 'Modelos de Toma de Decisiones', portada_text)
ws.write('A26', '2025', portada_text)


# ============================================================
# SHEET: Respuestas Caso 2 Escenario 7
# ============================================================
ws = wb.add_worksheet('Respuestas Caso 2 Escenario 7')
ws.set_column('A:A', 5)
ws.set_column('B:B', 60)
ws.set_column('C:C', 40)
ws.set_column('D:D', 35)
ws.set_column('E:E', 80)

ws.merge_range('A1:E1', 'HOJA DE RESPUESTAS - CASO 2 ESCENARIO 7', title_fmt)
headers_r = ['#', 'Pregunta', 'Valores / Resultados', 'Hoja y Celda de Solucion', 'Respuesta - Analisis']
for col, h in enumerate(headers_r):
    ws.write(1, col, h, header_fmt)

resp_data = [
    ('1', 'Diagrama de red AON con relaciones de precedencia',
     'Red AON con 14 actividades A-N',
     'SOLUCION 1 - Diagrama AON',
     'Se construyo el diagrama de red AON con 14 nodos (A a N) y relaciones de precedencia. Los nodos verde claro son actividades criticas (B,C,D,E,J,M,N).'),
    ('2', 'Modelo AON con ES, EF, LS, LF, Holgura, Ruta Critica y Ki',
     f'T = {T_project} sem | Ruta critica: B-C-D-E-J-M-N',
     'SOLUCION 2 - CPM y Ki (A3:K17)',
     f'Se calcularon ES, EF, LS, LF y holgura para las 14 actividades. Actividades con H=0 conforman la ruta critica. Ki indica costo marginal por semana reducida. Proyecto normal dura {T_project} semanas.'),
    ('3', 'Actividades criticas y duracion de cada ruta',
     f'Ruta critica: B-C-D-E-J-M-N = {T_project} sem\n6 rutas identificadas',
     'SOLUCION 3 - Ruta Critica (A3:H14)',
     f'Se identificaron 6 rutas. La ruta critica B-C-D-E-J-M-N tiene {T_project} semanas. Las demas actividades tienen holgura positiva.'),
    ('4', 'Modelo lineal algebraico para aceleracion a <= 28 semanas',
     'min Z = Sum Ki*xi | T <= 28 sem\n14 variables xi + 14 ti + T',
     'SOLUCION 4 - Modelo Algebraico',
     'Se planteo modelo PL con variables xi (sem a reducir), ti (inicio actividad i) y T (duracion total). FO minimiza costo total de aceleracion. Restricciones: precedencias, meta T<=28, bounds.'),
    ('5', 'Solver: acelerar proyecto a 28 semanas',
     f'Z = ${int(cost5):,} COP\nActividades M(-1 sem) y J(-2 sem)',
     'SOLUCION 5 - Solver 28 sem (J19:J20)',
     f'Costo minimo para 28 semanas: ${int(cost5):,} COP. Se reducen M en 1 sem (Ki=$2M/sem) y J en 2 sem (Ki=$4M/sem), las mas economicas de la ruta critica.'),
    ('6', 'Solver: max aceleracion con presupuesto <= $640.000.000',
     f'T_min = {T6} semanas\nCosto = ${int(cost6):,}\nRemanente = ${int(remaining6):,}',
     'SOLUCION 6 - Solver Ppto 640M (J19:J21)',
     f'Con $640M se logra comprimir a {T6} semanas (reduccion de {T_project-T6} sem). Costo real: ${int(cost6):,}. Remanente: ${int(remaining6):,} (todas actividades al maximo de aceleracion).'),
]

for row_i, data in enumerate(resp_data):
    fmt_list = [cell_fmt, cell_left, cell_left, cell_left, cell_left]
    for col_i, val in enumerate(data):
        ws.write(row_i+2, col_i, val, fmt_list[col_i])


# ============================================================
# SHEET: DATOS CASO 2
# ============================================================
ws = wb.add_worksheet('DATOS CASO 2')
ws.set_column('A:A', 10)
ws.set_column('B:B', 50)
ws.set_column('C:C', 15)
ws.set_column('D:G', 18)

ws.merge_range('A1:G1', 'LISTA DE ACTIVIDADES - CASO 2', title_fmt)
data_headers = ['ACTIVIDAD', 'DESCRIPCION', 'PREDECESORES', 'TIEMPO NORMAL (sem)',
                'TIEMPO ACELERADO (sem)', 'COSTO NORMAL (COP)', 'COSTO ACELERADO (COP)']
for col, h in enumerate(data_headers):
    ws.write(1, col, h, header_fmt)

for i, act in enumerate(activities):
    row = i + 2
    ws.write(row, 0, act[0], cell_fmt)
    ws.write(row, 1, act[1], cell_left)
    preds_str = ','.join(act[2]) if act[2] else '-'
    ws.write(row, 2, preds_str, cell_fmt)
    ws.write(row, 3, act[3], cell_fmt)
    ws.write(row, 4, act[4], cell_fmt)
    ws.write(row, 5, act[5], money_fmt)
    ws.write(row, 6, act[6], money_fmt)


# ============================================================
# SHEET: SOLUCION 1 - Diagrama AON
# ============================================================
ws = wb.add_worksheet('SOLUCION 1 - Diagrama AON')
ws.set_column('A:AM', 5)

ws.merge_range('A1:AM1', '1. DIAGRAMA DE RED - METODOLOGIA AON - Traslado Oficina Bancolombia a Ipiales', title_fmt)
ws.merge_range('A2:AM2', 'Cada nodo muestra: ES | Actividad(d) | EF en fila superior y LS | Holgura | LF en fila inferior. Verde = Critica', text_fmt)

# Node positions (row, col) for each activity - arranged to show flow
# Format: 3 cols wide, 2 rows tall per node
# Row 1: ES | Act(d) | EF
# Row 2: LS | H | LF
node_positions = {
    'A': (6, 6),    # Top path
    'B': (14, 3),   # Middle-bottom start
    'C': (14, 9),
    'D': (10, 15),  # Merge point
    'E': (10, 21),
    'F': (18, 15),
    'G': (18, 21),
    'H': (22, 21),
    'I': (22, 9),
    'J': (14, 27),
    'K': (26, 15),
    'L': (26, 21),
    'M': (14, 33),
    'N': (14, 37),
}

for i, act in enumerate(activities):
    name = act[0]
    if name not in node_positions:
        continue
    r, c = node_positions[name]
    fmt = node_crit if is_critical[i] else node_fmt
    # Row 1: ES | Act(d) | EF
    ws.write(r, c, ES[i], fmt)
    ws.write(r, c+1, f'{name}({act[3]})', fmt)
    ws.write(r, c+2, EF[i], fmt)
    # Row 2: LS | H | LF
    ws.write(r+1, c, LS[i], fmt)
    ws.write(r+1, c+1, slack[i], fmt)
    ws.write(r+1, c+2, LF[i], fmt)

# Add legend and critical path info
row_legend = 30
ws.write(row_legend, 0, 'LEYENDA:', subtitle_fmt)
ws.write(row_legend+1, 0, 'ES', node_fmt)
ws.write(row_legend+1, 1, 'Act(d)', node_fmt)
ws.write(row_legend+1, 2, 'EF', node_fmt)
ws.write(row_legend+2, 0, 'LS', node_fmt)
ws.write(row_legend+2, 1, 'Holgura', node_fmt)
ws.write(row_legend+2, 2, 'LF', node_fmt)

ws.write(row_legend+4, 0, 'RUTA CRITICA:', subtitle_fmt)
ws.write(row_legend+5, 0, f'B -> C -> D -> E -> J -> M -> N  ({T_project} semanas)', text_fmt)

ws.write(row_legend+7, 0, 'HOLGURAS:', subtitle_fmt)
for i, act in enumerate(activities):
    ws.write(row_legend+8+i, 0, act[0], cell_fmt)
    ws.write(row_legend+8+i, 1, slack[i], cell_fmt)
    ws.write(row_legend+8+i, 2, 'CRITICA' if is_critical[i] else '', 
             critical_fmt if is_critical[i] else cell_fmt)


# ============================================================
# SHEET: SOLUCION 2 - CPM y Ki
# ============================================================
ws = wb.add_worksheet('SOLUCION 2 - CPM y Ki')
ws.set_column('A:A', 5)
ws.set_column('B:B', 42)
ws.set_column('C:K', 16)

ws.merge_range('A1:K1', '2. MODELO AON: TIEMPOS ES, EF, LS, LF, HOLGURA, RUTA CRITICA y Ki', title_fmt)
ws.write('A2', 'Duracion total del proyecto (T):', subtitle_fmt)
ws.write('E2', f'{T_project} semanas', subtitle_fmt)

cpm_headers = ['Act.', 'Descripcion', 'd (sem)', 'd_min (sem)', 'ES', 'EF', 'LS', 'LF',
               'Holgura (H)', 'Critica?', 'Ki (COP/sem)']
for col, h in enumerate(cpm_headers):
    ws.write(2, col, h, header_fmt)

for i, act in enumerate(activities):
    row = i + 3
    is_c = is_critical[i]
    cf = critical_fmt if is_c else cell_fmt
    cl = critical_left if is_c else cell_left
    cm = critical_money if is_c else money_fmt
    
    ws.write(row, 0, act[0], cf)
    ws.write(row, 1, act[1], cl)
    ws.write(row, 2, act[3], cf)
    ws.write(row, 3, act[4], cf)
    ws.write(row, 4, ES[i], cf)
    ws.write(row, 5, EF[i], cf)
    ws.write(row, 6, LS[i], cf)
    ws.write(row, 7, LF[i], cf)
    ws.write(row, 8, slack[i], cf)
    ws.write(row, 9, 'SI' if is_c else 'No', cf)
    ws.write(row, 10, Ki[i], cm)

# Add formulas explanation
row_f = n_act + 5
ws.write(row_f, 0, 'FORMULAS UTILIZADAS:', subtitle_fmt)
ws.write(row_f+1, 0, 'ES(i) = max{ EF(j) } para todo predecesor j de i', text_fmt)
ws.write(row_f+2, 0, 'EF(i) = ES(i) + d(i)', text_fmt)
ws.write(row_f+3, 0, 'LF(i) = min{ LS(j) } para todo sucesor j de i', text_fmt)
ws.write(row_f+4, 0, 'LS(i) = LF(i) - d(i)', text_fmt)
ws.write(row_f+5, 0, 'Holgura H(i) = LS(i) - ES(i) = LF(i) - EF(i)', text_fmt)
ws.write(row_f+6, 0, 'Ki = (Costo_Acelerado - Costo_Normal) / (d_normal - d_acelerado)', text_fmt)
ws.write(row_f+7, 0, 'Actividad Critica: aquella donde H(i) = 0', text_fmt)


# ============================================================
# SHEET: SOLUCION 3 - Ruta Critica
# ============================================================
ws = wb.add_worksheet('SOLUCION 3 - Ruta Critica')
ws.set_column('A:H', 14)

ws.merge_range('A1:H1', '3. ACTIVIDADES CRITICAS Y DURACION DE CADA RUTA DEL PROYECTO', title_fmt)

ws.write('A3', 'RUTA CRITICA PRINCIPAL (Holgura = 0 en todas las actividades):', subtitle_fmt)
crit_acts = [activities[i][0] for i in range(n_act) if is_critical[i]]
for col, a in enumerate(crit_acts):
    ws.write(3, col, a, critical_fmt)
ws.write(4, 0, f'Duracion total ruta critica: B(6)+C(4)+D(5)+E(9)+J(4)+M(2)+N(1) = {T_project} semanas', text_fmt)

ws.write('A7', 'TODAS LAS RUTAS DEL PROYECTO:', subtitle_fmt)
route_headers = ['N', 'Ruta', '', '', '', '', 'Duracion (sem)', 'Critica?']
for col, h in enumerate(route_headers):
    ws.write(7, col, h, header_fmt)

for i, (route_acts, crit_status) in enumerate(routes):
    row = 8 + i
    ws.write(row, 0, i+1, cell_fmt)
    route_str = ' -> '.join(route_acts)
    ws.merge_range(row, 1, row, 5, route_str, cell_left)
    ws.write(row, 6, route_durations[i], cell_fmt)
    fmt_r = critical_fmt if 'SI' in crit_status else cell_fmt
    ws.write(row, 7, crit_status, fmt_r)

# Explanation
ws.write(15, 0, 'ANALISIS:', subtitle_fmt)
ws.merge_range(16, 0, 16, 7, 
    f'La ruta critica B-C-D-E-J-M-N tiene una duracion de {T_project} semanas y determina la duracion minima del proyecto en condiciones normales.', text_fmt)
ws.merge_range(17, 0, 17, 7,
    'Las actividades A, F, G, H, I, K, L tienen holgura positiva y no son criticas. Pueden retrasarse sin afectar la duracion total.', text_fmt)
ws.merge_range(18, 0, 18, 7,
    'Para reducir la duracion del proyecto se debe actuar sobre las actividades de la ruta critica.', text_fmt)


# ============================================================
# SHEET: SOLUCION 4 - Modelo Algebraico
# ============================================================
ws = wb.add_worksheet('SOLUCION 4 - Modelo Algebraico')
ws.set_column('A:A', 12)
ws.set_column('B:G', 18)

ws.merge_range('A1:G1', '4. MODELO LINEAL ALGEBRAICO - Aceleracion del Proyecto a 28 Semanas', title_fmt)

ws.write('A3', 'VARIABLES DE DECISION', subtitle_fmt)
ws.write('A4', 'xi = semanas a reducir en la actividad i  (unidad: semanas)  -> 0 <= xi <= Delta_i', text_fmt)
ws.write('A5', '     donde Delta_i = d_normal_i - d_acelerado_i (maxima reduccion posible)', text_fmt)
ws.write('A6', 'ti = tiempo de inicio de la actividad i medido en semanas desde el inicio del proyecto', text_fmt)
ws.write('A7', 'T  = duracion total del proyecto (semanas)', text_fmt)

# Parameters table
ws.write('A9', 'PARAMETROS POR ACTIVIDAD', subtitle_fmt)
param_headers = ['Act.', 'd_i (normal)', 'd_min_i (acel.)', 'Delta_i (max red.)',
                 'Ki (COP/sem)', 'Costo Normal', 'Costo Acelerado']
for col, h in enumerate(param_headers):
    ws.write(9, col, h, header_fmt)

for i, act in enumerate(activities):
    row = 10 + i
    ws.write(row, 0, act[0], cell_fmt)
    ws.write(row, 1, act[3], cell_fmt)
    ws.write(row, 2, act[4], cell_fmt)
    ws.write(row, 3, Delta[i], cell_fmt)
    ws.write(row, 4, Ki[i], money_fmt)
    ws.write(row, 5, act[5], money_fmt)
    ws.write(row, 6, act[6], money_fmt)


# Objective function
row_obj = 26
ws.write(row_obj, 0, 'FUNCION OBJETIVO', subtitle_fmt)
fo_str = ('min Z = 100.000.000*xA + 50.000.000*xB + 35.000.000*xC + 6.000.000*xD + '
          '5.000.000*xE + 12.000.000*xF + 7.500.000*xG + 3.000.000*xH + '
          '4.000.000*xI + 4.000.000*xJ + 25.000.000*xK + 12.000.000*xL + '
          '2.000.000*xM + 0*xN')
ws.merge_range(row_obj+1, 0, row_obj+1, 6, fo_str, text_fmt)

# Constraints
row_c = row_obj + 3
ws.write(row_c, 0, 'RESTRICCIONES', subtitle_fmt)

ws.write(row_c+1, 0, 'R1 - Precedencias (para cada arco i->j: tj >= ti + di - xi)', subtitle_fmt)

# List all precedence constraints
prec_constraints = [
    'tD >= tA + 4 - xA    (A->D)',
    'tC >= tB + 6 - xB    (B->C)',
    'tI >= tB + 6 - xB    (B->I)',
    'tD >= tC + 4 - xC    (C->D)',
    'tF >= tC + 4 - xC    (C->F)',
    'tE >= tD + 5 - xD    (D->E)',
    'tJ >= tE + 9 - xE    (E->J)',
    'tG >= tF + 3 - xF    (F->G)',
    'tH >= tF + 3 - xF    (F->H)',
    'tJ >= tG + 5 - xG    (G->J)',
    'tN >= tH + 3 - xH    (H->N)',
    'tK >= tI + 6 - xI    (I->K)',
    'tN >= tI + 6 - xI    (I->N)',
    'tM >= tJ + 4 - xJ    (J->M)',
    'tL >= tK + 2 - xK    (K->L)',
    'tN >= tM + 2 - xM    (M->N)',
]
for idx, c in enumerate(prec_constraints):
    ws.write(row_c+2+idx, 0, c, text_fmt)

row_r2 = row_c + 2 + len(prec_constraints) + 1
ws.write(row_r2, 0, 'R2 - Duracion total: T >= tN + 1 - xN  (actividad terminal N)', text_fmt)
ws.write(row_r2+1, 0, '     Tambien: T >= tL + 3 - xL  (actividad terminal L)', text_fmt)
ws.write(row_r2+2, 0, 'R3 - Meta de aceleracion: T <= 28 semanas', text_fmt)
ws.write(row_r2+3, 0, 'R4 - Limites de aceleracion: 0 <= xi <= Delta_i para toda i', text_fmt)
ws.write(row_r2+4, 0, 'R5 - No negatividad: ti >= 0, T >= 0', text_fmt)


# ============================================================
# SHEET: SOLUCION 5 - Solver 28 sem
# ============================================================
ws = wb.add_worksheet('SOLUCION 5 - Solver 28 sem')
ws.set_column('A:A', 5)
ws.set_column('B:B', 48)
ws.set_column('C:J', 16)

ws.merge_range('A1:J1', '5. SOLVER - ACELERACION DEL PROYECTO A 28 SEMANAS (min Z = costo aceleracion)', title_fmt)

sol5_headers = ['Act.', 'Descripcion', 'd_i', 'd_min', 'Delta_i', 'Ki (COP/sem)',
                'xi (sem reducir)', 'd_efectiva', 'ti (inicio)', 'Costo xi*Ki']
for col, h in enumerate(sol5_headers):
    ws.write(2, col, h, header_fmt)

for i, act in enumerate(activities):
    row = i + 3
    is_c = is_critical[i]
    cf = critical_fmt if is_c else cell_fmt
    cl = critical_left if is_c else cell_left
    cm = critical_money if is_c else money_fmt
    
    ws.write(row, 0, act[0], cf)
    ws.write(row, 1, act[1], cl)
    ws.write(row, 2, act[3], cf)
    ws.write(row, 3, act[4], cf)
    ws.write(row, 4, Delta[i], cf)
    ws.write(row, 5, Ki[i], cm)
    ws.write(row, 6, x_sol5[i], cf)
    ws.write(row, 7, d_eff5[i], cf)
    ws.write(row, 8, ES5[i], cf)
    ws.write(row, 9, Ki[i]*x_sol5[i], cm)

# Summary
row_s = n_act + 4
ws.merge_range(row_s, 0, row_s, 8, 'COSTO TOTAL DE ACELERACION (Z = Sum Ki*xi)', subtitle_fmt)
ws.write(row_s, 9, cost5, money_fmt)
ws.merge_range(row_s+1, 0, row_s+1, 8, 'DURACION DEL PROYECTO CON ACELERACION (T)', subtitle_fmt)
ws.write(row_s+1, 9, T5, cell_fmt)


# Execution profile for Solution 5
row_p = row_s + 3
ws.merge_range(row_p, 0, row_p, 9, 'PERFIL DE EJECUCION DE LA ACELERACION', subtitle_fmt)
prof5_headers = ['Act.', 'Descripcion', '', 'd normal', 'xi reducidas',
                 'd efectiva', 'ES', 'EF', '', 'Costo aceleracion']
for col, h in enumerate(prof5_headers):
    ws.write(row_p+1, col, h, header_fmt)

for i, act in enumerate(activities):
    row = row_p + 2 + i
    cf = critical_fmt if is_critical[i] else cell_fmt
    cl = critical_left if is_critical[i] else cell_left
    cm = critical_money if is_critical[i] else money_fmt
    ws.write(row, 0, act[0], cf)
    ws.merge_range(row, 1, row, 2, act[1], cl)
    ws.write(row, 3, act[3], cf)
    ws.write(row, 4, x_sol5[i], cf)
    ws.write(row, 5, d_eff5[i], cf)
    ws.write(row, 6, ES5[i], cf)
    ws.write(row, 7, EF5[i], cf)
    ws.write(row, 8, '', cf)
    ws.write(row, 9, Ki[i]*x_sol5[i], cm)

# Conclusions
row_conc = row_p + 2 + n_act + 2
ws.merge_range(row_conc, 0, row_conc, 9, 'CONCLUSIONES A LA JUNTA DIRECTIVA DE BANCOLOMBIA', subtitle_fmt)
conclusion5 = (
    f'El proyecto de traslado de la oficina a Ipiales puede completarse en {T5} semanas '
    f'({T_project - T5} semanas antes del tiempo normal de {T_project} semanas) con un sobrecosto '
    f'de aceleracion de ${int(cost5):,} COP. La estrategia optima consiste en reducir '
    f'1 semana en la actividad M (Asignacion de responsabilidades, Ki=$2.000.000/sem) y '
    f'2 semanas en la actividad J (Capacitar nuevo personal, Ki=$4.000.000/sem), '
    f'que son las actividades con menor costo de aceleracion sobre la ruta critica. '
    f'Las demas actividades conservan su duracion normal, minimizando el costo total. '
    f'Esta inversion de ${int(cost5):,} COP es ampliamente justificada dado que adelantar la '
    f'apertura permite capturar ingresos por microcreditos 3 semanas antes.'
)
ws.merge_range(row_conc+1, 0, row_conc+3, 9, conclusion5, text_fmt)


# ============================================================
# SHEET: SOLUCION 6 - Solver Ppto 640M
# ============================================================
ws = wb.add_worksheet('SOLUCION 6 - Solver Ppto 640M')
ws.set_column('A:A', 5)
ws.set_column('B:B', 48)
ws.set_column('C:J', 16)

ws.merge_range('A1:J1', '6. SOLVER - MAXIMA ACELERACION CON PRESUPUESTO <= $640.000.000 COP', title_fmt)

sol6_headers = ['Act.', 'Descripcion', 'd_i', 'd_min', 'Delta_i', 'Ki (COP/sem)',
                'xi (reduccion)', 'd_efectiva', 'ti (inicio)', 'Costo xi*Ki']
for col, h in enumerate(sol6_headers):
    ws.write(2, col, h, header_fmt)

for i, act in enumerate(activities):
    row = i + 3
    cf = critical_fmt if is_critical[i] else cell_fmt
    cl = critical_left if is_critical[i] else cell_left
    cm = critical_money if is_critical[i] else money_fmt
    
    ws.write(row, 0, act[0], cf)
    ws.write(row, 1, act[1], cl)
    ws.write(row, 2, act[3], cf)
    ws.write(row, 3, act[4], cf)
    ws.write(row, 4, Delta[i], cf)
    ws.write(row, 5, Ki[i], cm)
    ws.write(row, 6, x_sol6[i], cf)
    ws.write(row, 7, d_eff6[i], cf)
    ws.write(row, 8, ES6[i], cf)
    ws.write(row, 9, Ki[i]*x_sol6[i], cm)

# Summary
row_s = n_act + 4
ws.merge_range(row_s, 0, row_s, 8, 'COSTO TOTAL DE ACELERACION (Z = Sum Ki*xi)', subtitle_fmt)
ws.write(row_s, 9, cost6, money_fmt)
ws.merge_range(row_s+1, 0, row_s+1, 8, 'DURACION MINIMA DEL PROYECTO (T)', subtitle_fmt)
ws.write(row_s+1, 9, T6, cell_fmt)
ws.merge_range(row_s+2, 0, row_s+2, 8, 'PRESUPUESTO RESTANTE (sin usar)', subtitle_fmt)
ws.write(row_s+2, 9, remaining6, money_fmt)


# Recommendations for Solution 6
row_r = row_s + 4
ws.merge_range(row_r, 0, row_r, 9, 'RECOMENDACIONES A LA JUNTA DIRECTIVA DE BANCOLOMBIA', subtitle_fmt)
conclusion6 = (
    f'Con el presupuesto maximo disponible de $640.000.000 COP, es posible acelerar el proyecto '
    f'de traslado de la oficina a Ipiales hasta completarlo en tan solo {T6} semanas '
    f'(reduccion de {T_project - T6} semanas respecto al tiempo normal de {T_project} semanas). '
    f'El costo total de aceleracion asciende a ${int(cost6):,} COP, quedando un remanente de '
    f'${int(remaining6):,} COP que no puede ser utilizado dado que todas las actividades han '
    f'alcanzado su limite maximo de aceleracion (Delta_i). '
    f'La estrategia optima prioriza actividades con menor Ki sobre la ruta critica: se reducen '
    f'al maximo las actividades M ($2M/sem), J ($4M/sem), E ($5M/sem), D ($6M/sem), C ($35M/sem) '
    f'y B ($50M/sem), logrando comprimir la ruta critica de {T_project} a {T6} semanas. '
    f'Las actividades no criticas tambien se aceleran al maximo para evitar que nuevas rutas '
    f'se vuelvan criticas. Se recomienda a la Junta aprobar la inversion de ${int(cost6):,} COP '
    f'que permite abrir la oficina {T_project - T6} semanas antes, generando mayor retorno '
    f'por captacion temprana de clientes en la region de Ipiales.'
)
ws.merge_range(row_r+1, 0, row_r+4, 9, conclusion6, text_fmt)

# Perfil de ejecucion Solution 6
row_pe = row_r + 6
ws.merge_range(row_pe, 0, row_pe, 9, 'PERFIL DE EJECUCION DE LA ACELERACION', subtitle_fmt)
prof6_headers = ['Act.', 'Descripcion', '', 'd normal', 'xi reducidas',
                 'd efectiva', 'ES', 'EF', '', 'Costo aceleracion']
for col, h in enumerate(prof6_headers):
    ws.write(row_pe+1, col, h, header_fmt)

for i, act in enumerate(activities):
    row = row_pe + 2 + i
    cf = critical_fmt if is_critical[i] else cell_fmt
    cl = critical_left if is_critical[i] else cell_left
    cm = critical_money if is_critical[i] else money_fmt
    ws.write(row, 0, act[0], cf)
    ws.merge_range(row, 1, row, 2, act[1], cl)
    ws.write(row, 3, act[3], cf)
    ws.write(row, 4, x_sol6[i], cf)
    ws.write(row, 5, d_eff6[i], cf)
    ws.write(row, 6, ES6[i], cf)
    ws.write(row, 7, EF6[i], cf)
    ws.write(row, 8, '', cf)
    ws.write(row, 9, Ki[i]*x_sol6[i], cm)


# ============================================================
# SHEET: Solver Setup (for reference on how to configure Solver)
# ============================================================
ws = wb.add_worksheet('CONFIGURACION SOLVER')
ws.set_column('A:A', 5)
ws.set_column('B:B', 60)

ws.merge_range('A1:B1', 'GUIA PARA CONFIGURAR SOLVER EN EXCEL', title_fmt)

ws.write('A3', 'SOLVER ESCENARIO 5 (Aceleracion a 28 semanas):', subtitle_fmt)
ws.write('A4', '  Objetivo: Minimizar celda de Costo Total (Z)', text_fmt)
ws.write('A5', '  Celdas cambiantes: xi para cada actividad (14 variables)', text_fmt)
ws.write('A6', '  Restricciones:', text_fmt)
ws.write('A7', '    - Para cada arco (i->j): celda_tj >= celda_ti + di - celda_xi', text_fmt)
ws.write('A8', '    - T <= 28', text_fmt)
ws.write('A9', '    - 0 <= xi <= Delta_i para toda actividad i', text_fmt)
ws.write('A10', '    - ti >= 0 para toda actividad i', text_fmt)
ws.write('A11', '  Metodo: Simplex LP (modelo lineal)', text_fmt)

ws.write('A13', 'SOLVER ESCENARIO 6 (Max aceleracion con presupuesto):', subtitle_fmt)
ws.write('A14', '  Objetivo: Minimizar celda de T (duracion del proyecto)', text_fmt)
ws.write('A15', '  Celdas cambiantes: xi para cada actividad (14 variables)', text_fmt)
ws.write('A16', '  Restricciones:', text_fmt)
ws.write('A17', '    - Para cada arco (i->j): celda_tj >= celda_ti + di - celda_xi', text_fmt)
ws.write('A18', '    - Sum(Ki*xi) <= 640.000.000 (restriccion presupuestal)', text_fmt)
ws.write('A19', '    - 0 <= xi <= Delta_i para toda actividad i', text_fmt)
ws.write('A20', '    - ti >= 0 para toda actividad i', text_fmt)
ws.write('A21', '  Metodo: Simplex LP (modelo lineal)', text_fmt)

# ============================================================
# CLOSE WORKBOOK
# ============================================================
wb.close()
print(f"Excel file created successfully: {OUTPUT_FILE}")
print(f"Project duration (normal): {T_project} weeks")
print(f"Critical path: B -> C -> D -> E -> J -> M -> N")
print(f"Solution 5 (T<=28): xM=1, xJ=2, Cost=${int(cost5):,}, T={T5}")
print(f"Solution 6 (Budget<=640M): All crashed, Cost=${int(cost6):,}, T={T6}, Remaining=${int(remaining6):,}")
