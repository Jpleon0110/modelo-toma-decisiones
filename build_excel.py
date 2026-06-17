#!/usr/bin/env python3
"""
ENTREGA PREVIA 2 - SEMANA 7 | CASO 2: Traslado Oficina Bancolombia a Ipiales
Metodologia: Modelo de RED / TRANSBORDO (Unidad 3, Escenarios 4-5-6) + CPM/AON
Todas las celdas de calculo usan FORMULAS de Excel.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

OUTPUT_FILE = '/projects/sandbox/Entrega_Caso2_Bancolombia.xlsx'
wb = openpyxl.Workbook()

# ---------- ESTILOS ----------
thin = Side(style='thin')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
hfont = Font(bold=True, size=11, color='FFFFFF')
hfill = PatternFill('solid', fgColor='4472C4')
crit_fill = PatternFill('solid', fgColor='92D050')
var_fill = PatternFill('solid', fgColor='FFFF00')
node_fill = PatternFill('solid', fgColor='D9E1F2')
title_font = Font(bold=True, size=14, color='1F3864')
sub_font = Font(bold=True, size=12, color='1F3864')
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)

def H(cell):
    cell.font = hfont; cell.fill = hfill; cell.alignment = center; cell.border = border

def C(cell, ctr=True):
    cell.border = border
    cell.alignment = center if ctr else left

def CR(cell):
    cell.fill = crit_fill; cell.font = Font(bold=True); cell.border = border; cell.alignment = center


# ---------- DATOS DEL CASO ----------
# (Act, Descripcion, Predecesores_texto, d_normal, d_acelerado, Costo_normal, Costo_acelerado)
activities = [
    ('A', 'Seleccion lugar de oficina de microcreditos', '-', 4, 2, 200000000, 400000000),
    ('B', 'Elaboracion plan organizacional y presupuestal', '-', 6, 3, 150000000, 300000000),
    ('C', 'Recursos humanos: requerimientos de personal', 'B', 4, 2, 70000000, 140000000),
    ('D', 'Recursos fisicos: disenos de la oficina', 'A,C', 5, 3, 12000000, 24000000),
    ('E', 'Recursos fisicos: construccion de interiores', 'D', 9, 4, 25000000, 50000000),
    ('F', 'Recursos humanos: seleccionar personal a transferir', 'C', 3, 2, 12000000, 24000000),
    ('G', 'Recursos humanos: contratar nuevos empleados', 'F', 5, 3, 15000000, 30000000),
    ('H', 'Sistemas: asignar claves', 'F', 3, 2, 3000000, 6000000),
    ('I', 'Tesoreria: apartar recursos segun presupuesto', 'B', 6, 3, 12000000, 24000000),
    ('J', 'Recursos humanos: capacitar nuevo personal', 'E,G', 4, 2, 8000000, 16000000),
    ('K', 'Recursos fisicos: elaboracion de publicidad', 'I', 2, 1, 25000000, 50000000),
    ('L', 'Recursos fisicos: llevar publicidad a medios', 'K', 3, 2, 12000000, 24000000),
    ('M', 'Asignacion de responsabilidades', 'J', 2, 1, 2000000, 4000000),
    ('N', 'Inauguracion nueva oficina', 'M,H,I', 1, 1, 16000000, 32000000),
]
n = len(activities)
names = [a[0] for a in activities]
pred_map = {a[0]: ([] if a[2] == '-' else a[2].split(',')) for a in activities}
succ_map = {x: [] for x in names}
for a, ps in pred_map.items():
    for p in ps:
        succ_map[p].append(a)

def drow(x): return names.index(x) + 3     # fila en DATOS (encabezado fila 2, A en 3)
def crow(x): return names.index(x) + 4     # fila en CPM (encabezado fila 3, A en 4)
def srow(x): return names.index(x) + 4     # fila en Solver (encabezado fila 3, A en 4)


# ============================================================
# HOJA: PORTADA
# ============================================================
wsp = wb.active
wsp.title = 'PORTADA'
for col in 'ABCDEFGHI':
    wsp.column_dimensions[col].width = 13
wsp.merge_cells('A2:I3')
wsp['A2'] = 'POLITECNICO GRANCOLOMBIANO\nModelos para la Toma de Decisiones'
wsp['A2'].font = Font(bold=True, size=16, color='1F3864'); wsp['A2'].alignment = center
wsp.merge_cells('A7:I8')
wsp['A7'] = 'ENTREGA PREVIA 2 - SEMANA 7\nCASO 2: TRASLADO DE OFICINA BANCOLOMBIA A IPIALES'
wsp['A7'].font = Font(bold=True, size=13, color='C00000'); wsp['A7'].alignment = center
wsp.merge_cells('A10:I10')
wsp['A10'] = 'Unidad 3 - Aplicaciones de Programacion Lineal, Modelo de Transbordo y Analisis de Sensibilidad'
wsp['A10'].alignment = center; wsp['A10'].font = Font(italic=True, size=11)
wsp.merge_cells('A12:I12')
wsp['A12'] = 'Metodologia aplicada: Modelo de Red / Transbordo + CPM (AON)'
wsp['A12'].alignment = center; wsp['A12'].font = Font(bold=True, size=11)
wsp['B15'] = 'INTEGRANTES DEL GRUPO'; wsp['B15'].font = sub_font
integrantes = ['Diana Caterine Forero Arciniegas', 'Maria Teresa Acosta Trujillo',
               'Juan Pablo Leon Quiroga', 'Brigitte Alexandra Aragon',
               'Jenny Fernanda Guarin Alvarez']
for i, nm in enumerate(integrantes):
    wsp.cell(row=16+i, column=2, value=nm)
wsp['B23'] = 'DOCENTE'; wsp['B23'].font = sub_font
wsp['B24'] = 'Nathalia Meneses Goyes'
wsp['E23'] = 'ASIGNATURA'; wsp['E23'].font = sub_font
wsp['E24'] = 'Modelos de Toma de Decisiones'
wsp['B27'] = 'ANO: 2025'; wsp['B27'].font = Font(bold=True)


# ============================================================
# HOJA: DATOS CASO 2
# ============================================================
wsd = wb.create_sheet('DATOS CASO 2')
widths = {'A': 11, 'B': 50, 'C': 14, 'D': 16, 'E': 18, 'F': 20, 'G': 20}
for c, w in widths.items():
    wsd.column_dimensions[c].width = w
wsd.merge_cells('A1:G1')
wsd['A1'] = 'LISTA DE ACTIVIDADES - CASO 2: TRASLADO OFICINA BANCOLOMBIA A IPIALES'
wsd['A1'].font = title_font; wsd['A1'].alignment = center
heads = ['ACTIVIDAD', 'DESCRIPCION', 'PREDECESORES', 'TIEMPO NORMAL\n(semanas)',
         'TIEMPO ACELERADO\n(semanas)', 'COSTO NORMAL\n(COP)', 'COSTO ACELERADO\n(COP)']
for i, h in enumerate(heads, 1):
    H(wsd.cell(row=2, column=i, value=h))
for i, act in enumerate(activities):
    r = i + 3
    for j, val in enumerate(act, 1):
        cell = wsd.cell(row=r, column=j, value=val)
        C(cell, ctr=(j != 2))
        if j >= 6:
            cell.number_format = '$#,##0'
# Nota fuente
wsd.cell(row=n+4, column=1, value='Fuente: Archivo "04 Datos Caso 2.xlsx", Hoja DATOS CASO 2.').font = Font(italic=True, size=9)


# ============================================================
# HOJA: RESPUESTAS (resumen)
# ============================================================
wsr = wb.create_sheet('Respuestas Caso 2')
wsr.column_dimensions['A'].width = 5
wsr.column_dimensions['B'].width = 52
wsr.column_dimensions['C'].width = 38
wsr.column_dimensions['D'].width = 28
wsr.column_dimensions['E'].width = 70
wsr.merge_cells('A1:E1')
wsr['A1'] = 'HOJA DE RESPUESTAS - CASO 2 (ESCENARIO 7)'
wsr['A1'].font = title_font; wsr['A1'].alignment = center
for i, h in enumerate(['#', 'Pregunta', 'Resultado', 'Hoja de solucion', 'Analisis'], 1):
    H(wsr.cell(row=2, column=i, value=h))
filas = [
    ('1', 'Diagrama de red AON con relaciones de precedencia', 'Red AON de 14 actividades (A-N)', 'SOLUCION 1 - Diagrama AON',
     'Se construye el diagrama AON. Cada nodo muestra ES, EF, LS, LF y holgura. Las actividades criticas se resaltan en verde.'),
    ('2', 'Modelo de red: ES, EF, LS, LF, holgura, ruta critica y Ki', 'T = 31 semanas (formulado)', 'SOLUCION 2 - CPM y Ki',
     'Todo formulado. Recorrido hacia adelante (ES, EF) y hacia atras (LS, LF). Holgura = LS-ES. Ki = costo marginal de aceleracion por semana.'),
    ('3', 'Actividades criticas y duracion de cada ruta', 'Ruta critica B-C-D-E-J-M-N = 31 sem', 'SOLUCION 3 - Ruta Critica',
     'Actividades criticas: B, C, D, E, J, M, N (holgura 0). Se listan las 6 rutas con su duracion. La critica es la ruta mas larga.'),
    ('4', 'Modelo lineal algebraico (enfoque de red/transbordo) para T<=28', 'min Z = Sum(Ki*xi)', 'SOLUCION 4 - Modelo Transbordo',
     'Se modela el proyecto como una RED de eventos (nodos) y actividades (arcos). Variables: tiempos de evento ti + reducciones xi. Conservacion de flujo y restricciones de arco.'),
    ('5', 'Solver: acelerar el proyecto a 28 semanas', 'Z = $10.000.000 (xM=1, xJ=2)', 'SOLUCION 5 - Solver 28 sem',
     'Costo minimo de aceleracion $10.000.000 para terminar en 28 semanas. Se reducen M (1 sem) y J (2 sem), las de menor Ki en la ruta critica.'),
    ('6', 'Solver: maxima aceleracion con presupuesto <= $640.000.000', 'T=16 sem, costo $546.000.000', 'SOLUCION 6 - Solver Ppto 640M',
     'Con el presupuesto se acelera el proyecto al maximo posible: 16 semanas. Costo $546.000.000, remanente $94.000.000. Se aceleran todas las actividades a su limite.'),
]
for i, f in enumerate(filas):
    r = i + 3
    for j, val in enumerate(f, 1):
        C(wsr.cell(row=r, column=j, value=val), ctr=(j == 1))


# ============================================================
# HOJA: SOLUCION 2 - CPM y Ki  (TODO FORMULADO)
# ============================================================
ws2 = wb.create_sheet('SOLUCION 2 - CPM y Ki')
w2 = {'A': 6, 'B': 46, 'C': 12, 'D': 12, 'E': 9, 'F': 9, 'G': 9, 'H': 9, 'I': 11, 'J': 11, 'K': 18}
for c, w in w2.items():
    ws2.column_dimensions[c].width = w
ws2.merge_cells('A1:K1')
ws2['A1'] = '2. MODELO DE RED CPM/AON: ES, EF, LS, LF, HOLGURA, RUTA CRITICA y Ki'
ws2['A1'].font = title_font; ws2['A1'].alignment = center
ws2['A2'] = 'DURACION DEL PROYECTO (T):'; ws2['A2'].font = sub_font
ws2['D2'] = '=MAX(F4:F17)'; ws2['D2'].font = sub_font; ws2['D2'].alignment = center
ws2['E2'] = 'semanas'
hd = ['Act', 'Descripcion', 'd normal', 'd acel.', 'ES', 'EF', 'LS', 'LF', 'Holgura', 'Critica', 'Ki (COP/sem)']
for i, h in enumerate(hd, 1):
    H(ws2.cell(row=3, column=i, value=h))
for i, act in enumerate(activities):
    r = i + 4
    x = act[0]; dr = drow(x)
    C(ws2.cell(row=r, column=1, value=f"='DATOS CASO 2'!A{dr}"))
    C(ws2.cell(row=r, column=2, value=f"='DATOS CASO 2'!B{dr}"), ctr=False)
    C(ws2.cell(row=r, column=3, value=f"='DATOS CASO 2'!D{dr}"))
    C(ws2.cell(row=r, column=4, value=f"='DATOS CASO 2'!E{dr}"))
    # ES = MAX(EF predecesores) o 0
    ps = pred_map[x]
    if not ps:
        ws2.cell(row=r, column=5, value=0)
    elif len(ps) == 1:
        ws2.cell(row=r, column=5, value=f'=F{crow(ps[0])}')
    else:
        ws2.cell(row=r, column=5, value='=MAX(' + ','.join(f'F{crow(p)}' for p in ps) + ')')
    C(ws2.cell(row=r, column=5))
    C(ws2.cell(row=r, column=6, value=f'=E{r}+C{r}'))            # EF = ES + d
    C(ws2.cell(row=r, column=7, value=f'=H{r}-C{r}'))            # LS = LF - d
    ss = succ_map[x]
    if not ss:
        ws2.cell(row=r, column=8, value='=$D$2')                # LF = T (terminal)
    elif len(ss) == 1:
        ws2.cell(row=r, column=8, value=f'=G{crow(ss[0])}')
    else:
        ws2.cell(row=r, column=8, value='=MIN(' + ','.join(f'G{crow(s)}' for s in ss) + ')')
    C(ws2.cell(row=r, column=8))
    C(ws2.cell(row=r, column=9, value=f'=G{r}-E{r}'))            # Holgura = LS - ES
    C(ws2.cell(row=r, column=10, value=f'=IF(I{r}=0,"SI","No")'))
    # Ki = (Cacel - Cnormal)/(dnormal - dacel)
    ws2.cell(row=r, column=11, value=f"=IF(C{r}-D{r}=0,0,('DATOS CASO 2'!G{dr}-'DATOS CASO 2'!F{dr})/(C{r}-D{r}))")
    C(ws2.cell(row=r, column=11)); ws2.cell(row=r, column=11).number_format = '$#,##0'


# Resaltar criticas con formato condicional (verde) en col A:K
from openpyxl.formatting.rule import FormulaRule
ws2.conditional_formatting.add('A4:K17',
    FormulaRule(formula=['$I4=0'], fill=crit_fill, font=Font(bold=True)))
# Notas de formulas
fr = n + 6
ws2.cell(row=fr, column=1, value='FORMULAS (recorrido de red):').font = sub_font
notas2 = [
    'ES(i) = MAX{ EF(j) } de todos los predecesores j ; si no tiene, ES=0  (recorrido hacia adelante)',
    'EF(i) = ES(i) + d_normal(i)',
    'LF(i) = MIN{ LS(j) } de todos los sucesores j ; si es terminal, LF = T  (recorrido hacia atras)',
    'LS(i) = LF(i) - d_normal(i)',
    'Holgura H(i) = LS(i) - ES(i) = LF(i) - EF(i)',
    'Ki = (Costo_acelerado - Costo_normal) / (d_normal - d_acelerado)  [COP por semana reducida]',
    'Actividad CRITICA: holgura = 0. La ruta critica es la ruta mas larga de la red.',
]
for i, t in enumerate(notas2):
    ws2.cell(row=fr+1+i, column=1, value=t)


# ============================================================
# HOJA: SOLUCION 1 - Diagrama AON
# ============================================================
ws1 = wb.create_sheet('SOLUCION 1 - Diagrama AON')
for col_i in range(1, 46):
    ws1.column_dimensions[get_column_letter(col_i)].width = 5.5
ws1.merge_cells('A1:AR1')
ws1['A1'] = '1. DIAGRAMA DE RED - METODOLOGIA AON (Activity On Node)'
ws1['A1'].font = title_font; ws1['A1'].alignment = center
ws1.merge_cells('A2:AR2')
ws1['A2'] = 'Estructura del nodo:  [ ES | Actividad (duracion) | EF ]  arriba  /  [ LS | Holgura | LF ]  abajo.  Verde = actividad critica.'
ws1['A2'].font = Font(italic=True, size=10); ws1['A2'].alignment = left
# posiciones (fila, col) por actividad (caja 3x2)
pos = {'A': (6, 8), 'B': (14, 3), 'C': (14, 9), 'D': (10, 15), 'E': (10, 22),
       'F': (18, 15), 'G': (18, 22), 'H': (22, 29), 'I': (24, 9), 'J': (14, 29),
       'K': (24, 16), 'L': (24, 22), 'M': (14, 36), 'N': (14, 42)}
for x, (r, c) in pos.items():
    cr = crow(x)
    # arriba: ES | Act (d) | EF   -> celda central muestra "A (4)" via formula
    ws1.cell(row=r, column=c, value=f'=E{cr}')                          # ES (ref CPM)
    ws1.cell(row=r, column=c+1, value=f'="{x} ("&C{cr}&")"')            # Act (duracion)
    ws1.cell(row=r, column=c+2, value=f'=F{cr}')                        # EF
    # abajo: LS | Holgura | LF
    ws1.cell(row=r+1, column=c, value=f'=G{cr}')                        # LS
    ws1.cell(row=r+1, column=c+1, value=f'=I{cr}')                      # Holgura
    ws1.cell(row=r+1, column=c+2, value=f'=H{cr}')                      # LF
    for dr2 in (0, 1):
        for dc in range(3):
            cell = ws1.cell(row=r+dr2, column=c+dc)
            cell.border = border; cell.alignment = center
            cell.font = Font(size=9, bold=(dc == 1))
        # resaltar nodo critico (holgura 0) con formato condicional por nodo
    rng = f'{get_column_letter(c)}{r}:{get_column_letter(c+2)}{r+1}'
    ws1.conditional_formatting.add(rng,
        FormulaRule(formula=[f'${get_column_letter(c+1)}${r+1}=0'], fill=crit_fill))


# Relaciones de precedencia (arcos) y leyenda
ws1.cell(row=29, column=1, value='RELACIONES DE PRECEDENCIA (arcos de la red):').font = sub_font
rel = 'INICIO->A; INICIO->B; B->C; B->I; A,C->D; C->F; D->E; F->G; F->H; E,G->J; I->K; K->L; J->M; M,H,I->N->FIN'
ws1.cell(row=30, column=1, value=rel)
ws1.cell(row=32, column=1, value='LEYENDA DEL NODO:').font = sub_font
ws1.cell(row=33, column=1, value='ES'); ws1.cell(row=33, column=2, value='Act (d)'); ws1.cell(row=33, column=3, value='EF')
ws1.cell(row=34, column=1, value='LS'); ws1.cell(row=34, column=2, value='Holgura'); ws1.cell(row=34, column=3, value='LF')
for rr in (33, 34):
    for cc in (1, 2, 3):
        ws1.cell(row=rr, column=cc).border = border
        ws1.cell(row=rr, column=cc).alignment = center
ws1.cell(row=36, column=1, value='RUTA CRITICA: B -> C -> D -> E -> J -> M -> N  =  31 semanas').font = Font(bold=True, color='C00000')


# ============================================================
# HOJA: SOLUCION 3 - Ruta Critica
# ============================================================
ws3 = wb.create_sheet('SOLUCION 3 - Ruta Critica')
for c in 'ABCDEFGH':
    ws3.column_dimensions[c].width = 17
ws3.merge_cells('A1:H1')
ws3['A1'] = '3. ACTIVIDADES CRITICAS Y DURACION DE CADA RUTA DEL PROYECTO'
ws3['A1'].font = title_font; ws3['A1'].alignment = center
ws3['A3'] = 'ACTIVIDADES CRITICAS (holgura = 0):'; ws3['A3'].font = sub_font
for i, x in enumerate(['B', 'C', 'D', 'E', 'J', 'M', 'N']):
    CR(ws3.cell(row=4, column=i+1, value=x))
ws3['A6'] = 'TODAS LAS RUTAS (duracion = suma de duraciones normales, formulada desde CPM):'
ws3['A6'].font = sub_font
for i, h in enumerate(['#', 'Ruta (secuencia de actividades)', '', '', '', '', 'Duracion (sem)', 'Critica'], 1):
    H(ws3.cell(row=7, column=i, value=h))
rutas = [
    (1, ['A', 'D', 'E', 'J', 'M', 'N']),
    (2, ['B', 'C', 'D', 'E', 'J', 'M', 'N']),
    (3, ['B', 'C', 'F', 'G', 'J', 'M', 'N']),
    (4, ['B', 'C', 'F', 'H', 'N']),
    (5, ['B', 'I', 'K', 'L']),
    (6, ['B', 'I', 'N']),
]
for i, (num, ruta) in enumerate(rutas):
    r = 8 + i
    C(ws3.cell(row=r, column=1, value=num))
    ws3.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    C(ws3.cell(row=r, column=2, value=' -> '.join(ruta)), ctr=False)
    dur_formula = '=' + '+'.join(f"'SOLUCION 2 - CPM y Ki'!C{crow(a)}" for a in ruta)  # suma d_normal desde CPM
    C(ws3.cell(row=r, column=7, value=dur_formula))
    # critica si la duracion == T (D2 de CPM)
    C(ws3.cell(row=r, column=8, value=f"=IF(G{r}='SOLUCION 2 - CPM y Ki'!$D$2,\"SI (CRITICA)\",\"No\")"))
ws3.cell(row=15, column=1, value='ANALISIS:').font = sub_font
ws3.cell(row=16, column=1, value='La ruta mas larga (31 sem) es la RUTA CRITICA: B-C-D-E-J-M-N. Determina la duracion minima del proyecto.')
ws3.cell(row=17, column=1, value='Las actividades A, F, G, H, I, K, L tienen holgura positiva: pueden retrasarse sin afectar la fecha final.')


# ============================================================
# HOJA: SOLUCION 4 - Modelo de Transbordo / Red (algebraico)
# ============================================================
ws4 = wb.create_sheet('SOLUCION 4 - Modelo Transbordo')
w4 = {'A': 16, 'B': 22, 'C': 22, 'D': 14, 'E': 18, 'F': 16, 'G': 16}
for c, w in w4.items():
    ws4.column_dimensions[c].width = w
ws4.merge_cells('A1:G1')
ws4['A1'] = '4. MODELO LINEAL - ENFOQUE DE RED / TRANSBORDO (Aceleracion del proyecto a 28 semanas)'
ws4['A1'].font = title_font; ws4['A1'].alignment = center

row = 3
def put(txt, bold=False, color=None):
    global row
    cell = ws4.cell(row=row, column=1, value=txt)
    if bold: cell.font = Font(bold=True, size=11, color=color or '1F3864')
    row += 1

put('CONCEPTO (Escenario 6 - Modelo de transbordo):', bold=True)
put('El proyecto se representa como una RED: un nodo ORIGEN (INICIO), nodos de TRANSBORDO (eventos intermedios)')
put('y un nodo DESTINO (FIN). Cada ACTIVIDAD es un ARCO con una "longitud" igual a su duracion. En los nodos de')
put('transbordo se cumple la conservacion: un evento ocurre solo cuando han terminado todas las actividades que llegan a el.')
put('La RUTA CRITICA es la RUTA MAS LARGA de la red (la que define la duracion minima del proyecto).')
put('Acelerar = reducir la longitud (duracion) de ciertos arcos pagando un costo Ki por semana, minimizando el costo total.')
row += 1
put('NODOS DE LA RED (eventos):', bold=True)


# Tabla de nodos
node_hdr_row = row
for i, h in enumerate(['Nodo (evento)', 'Tipo', 'Descripcion'], 1):
    H(ws4.cell(row=node_hdr_row, column=i, value=h))
nodos = [
    ('INICIO', 'ORIGEN', 'Arranque del proyecto (oferta = 1 unidad de flujo)'),
    ('e_A ... e_M', 'TRANSBORDO', 'Eventos de finalizacion de cada actividad intermedia'),
    ('FIN', 'DESTINO', 'Inauguracion (fin de N): demanda = 1 unidad de flujo'),
]
for i, nd in enumerate(nodos):
    r = node_hdr_row + 1 + i
    for j, v in enumerate(nd, 1):
        C(ws4.cell(row=r, column=j, value=v), ctr=(j != 3))
row = node_hdr_row + len(nodos) + 2

# Tabla de arcos (actividades)
put('ARCOS DE LA RED (actividades):', bold=True)
arc_hdr = row
for i, h in enumerate(['Arco (Actividad)', 'Nodo inicio (desde)', 'Nodo fin (hasta)', 'Duracion d', 'Ki (COP/sem)'], 1):
    H(ws4.cell(row=arc_hdr, column=i, value=h))
arc_def = {
    'A': ('INICIO', 'e_A'), 'B': ('INICIO', 'e_B'), 'C': ('e_B', 'e_C'),
    'D': ('e_A, e_C', 'e_D'), 'E': ('e_D', 'e_E'), 'F': ('e_C', 'e_F'),
    'G': ('e_F', 'e_G'), 'H': ('e_F', 'e_H'), 'I': ('e_B', 'e_I'),
    'J': ('e_E, e_G', 'e_J'), 'K': ('e_I', 'e_K'), 'L': ('e_K', 'FIN'),
    'M': ('e_J', 'e_M'), 'N': ('e_M, e_H, e_I', 'FIN'),
}
for i, x in enumerate(names):
    r = arc_hdr + 1 + i
    desde, hasta = arc_def[x]
    C(ws4.cell(row=r, column=1, value=x))
    C(ws4.cell(row=r, column=2, value=desde), ctr=False)
    C(ws4.cell(row=r, column=3, value=hasta), ctr=False)
    C(ws4.cell(row=r, column=4, value=f"='SOLUCION 2 - CPM y Ki'!C{crow(x)}"))
    cell = ws4.cell(row=r, column=5, value=f"='SOLUCION 2 - CPM y Ki'!K{crow(x)}")
    C(cell); cell.number_format = '$#,##0'
row = arc_hdr + n + 2


# Formulacion algebraica
put('VARIABLES DE DECISION:', bold=True)
put('t_i = tiempo de ocurrencia del evento de fin de la actividad i  (potencial del nodo i, en semanas)')
put('x_i = numero de semanas que se acelera (reduce) la actividad i  (semanas),  0 <= x_i <= Delta_i')
put('       Delta_i = d_normal_i - d_acelerado_i  (maxima reduccion posible del arco i)')
put('T   = tiempo total de terminacion del proyecto (semanas)')
row += 1
put('FUNCION OBJETIVO (minimizar el costo de aceleracion):', bold=True)
put('min Z = 100.000.000 xA + 50.000.000 xB + 35.000.000 xC + 6.000.000 xD + 5.000.000 xE')
put('        + 12.000.000 xF + 7.500.000 xG + 3.000.000 xH + 4.000.000 xI + 4.000.000 xJ')
put('        + 25.000.000 xK + 12.000.000 xL + 2.000.000 xM + 0 xN      =   Sum( Ki * x_i )')
row += 1
put('RESTRICCIONES DE ARCO (precedencia / conservacion en la red):', bold=True)
put('Para cada arco i->j:   t_j >= t_i + ( d_i - x_i )   (un evento no ocurre antes de terminar la actividad que entra)')
arcs_constraints = [
    'tA >= 0 + (4 - xA)', 'tB >= 0 + (6 - xB)', 'tC >= tB + (4 - xC)',
    'tD >= tA + (5 - xD)   y   tD >= tC + (5 - xD)   (merge A,C)',
    'tE >= tD + (9 - xE)', 'tF >= tC + (3 - xF)', 'tG >= tF + (5 - xG)',
    'tH >= tF + (3 - xH)', 'tI >= tB + (6 - xI)',
    'tJ >= tE + (4 - xJ)   y   tJ >= tG + (4 - xJ)   (merge E,G)',
    'tK >= tI + (2 - xK)', 'tL >= tK + (3 - xL)', 'tM >= tJ + (2 - xM)',
    'tN >= tM + (1 - xN), tN >= tH + (1 - xN), tN >= tI + (1 - xN)   (merge M,H,I)',
]
for cstr in arcs_constraints:
    put('   ' + cstr)
row += 1
put('RESTRICCION DE TERMINACION (nodo destino):', bold=True)
put('   T >= tN     y     T >= tL      (N y L son actividades terminales)')
put('META DE ACELERACION:', bold=True)
put('   T <= 28  semanas')
put('LIMITES DE ACELERACION POR ARCO:', bold=True)
put('   0 <= xA<=2, xB<=3, xC<=2, xD<=2, xE<=5, xF<=1, xG<=2, xH<=1, xI<=3, xJ<=2, xK<=1, xL<=1, xM<=1, xN=0')
put('NO NEGATIVIDAD:', bold=True)
put('   t_i >= 0 para todo i ;   T >= 0')


# ============================================================
# Funcion para construir hojas Solver (red/transbordo operativa)
# ============================================================
def build_solver_sheet(title_text, sheet_name, prefill=None):
    prefill = prefill or {}
    ws = wb.create_sheet(sheet_name)
    ww = {'A': 5, 'B': 44, 'C': 10, 'D': 10, 'E': 9, 'F': 16, 'G': 14, 'H': 12, 'I': 11, 'J': 10, 'K': 16}
    for c, w in ww.items():
        ws.column_dimensions[c].width = w
    ws.merge_cells('A1:K1')
    ws['A1'] = title_text
    ws['A1'].font = title_font; ws['A1'].alignment = center
    ws['A2'] = 'Celdas AMARILLAS (col G) = variables de decision x_i (las cambia Solver). Col I/J = red de precedencias (conservacion de flujo).'
    ws['A2'].font = Font(italic=True, size=9); ws['A2'].alignment = left
    hh = ['Act', 'Descripcion', 'd norm', 'd acel', 'Delta', 'Ki (COP/sem)',
          'x_i (VAR)', 'd_efect', 't_i inicio', 'EF_i', 'Costo = Ki*x_i']
    for i, h in enumerate(hh, 1):
        H(ws.cell(row=3, column=i, value=h))
    for i, x in enumerate(names):
        r = i + 4; cr = crow(x)
        C(ws.cell(row=r, column=1, value=f"='SOLUCION 2 - CPM y Ki'!A{cr}"))
        C(ws.cell(row=r, column=2, value=f"='SOLUCION 2 - CPM y Ki'!B{cr}"), ctr=False)
        C(ws.cell(row=r, column=3, value=f"='SOLUCION 2 - CPM y Ki'!C{cr}"))
        C(ws.cell(row=r, column=4, value=f"='SOLUCION 2 - CPM y Ki'!D{cr}"))
        C(ws.cell(row=r, column=5, value=f'=C{r}-D{r}'))
        cell = ws.cell(row=r, column=6, value=f"='SOLUCION 2 - CPM y Ki'!K{cr}")
        C(cell); cell.number_format = '$#,##0'
        gc = ws.cell(row=r, column=7, value=prefill.get(x, 0)); C(gc); gc.fill = var_fill; gc.font = Font(bold=True)
        C(ws.cell(row=r, column=8, value=f'=C{r}-G{r}'))           # d_efectiva
        ps = pred_map[x]
        if not ps:
            ws.cell(row=r, column=9, value=0)
        elif len(ps) == 1:
            ws.cell(row=r, column=9, value=f'=J{srow(ps[0])}')
        else:
            ws.cell(row=r, column=9, value='=MAX(' + ','.join(f'J{srow(p)}' for p in ps) + ')')
        C(ws.cell(row=r, column=9))
        C(ws.cell(row=r, column=10, value=f'=I{r}+H{r}'))          # EF = ti + d_efectiva
        cc = ws.cell(row=r, column=11, value=f'=F{r}*G{r}'); C(cc); cc.number_format = '$#,##0'
    return ws


# ---------- SOLUCION 5: acelerar a 28 semanas ----------
ws5 = build_solver_sheet('5. SOLVER - ACELERAR EL PROYECTO A 28 SEMANAS (min Z = costo de aceleracion)',
                         'SOLUCION 5 - Solver 28 sem', prefill={'J': 2, 'M': 1})
b = n + 5  # fila 19
ws5.cell(row=b, column=2, value='COSTO TOTAL DE ACELERACION (Z):').font = Font(bold=True)
zc = ws5.cell(row=b, column=11, value=f'=SUM(K4:K{n+3})'); zc.font = Font(bold=True, size=12); zc.number_format = '$#,##0'
ws5.cell(row=b+1, column=2, value='DURACION DEL PROYECTO (T = MAX EF):').font = Font(bold=True)
tc = ws5.cell(row=b+1, column=11, value=f'=MAX(J4:J{n+3})'); tc.font = Font(bold=True, size=12)
# Config Solver
s = b + 3
ws5.cell(row=s, column=1, value='CONFIGURACION DE SOLVER:').font = sub_font
cfg5 = [
    ('Celda objetivo:', f'K{b}  (Costo total Z)  ->  MINIMIZAR'),
    ('Cambiando celdas:', f'G4:G{n+3}  (variables x_i)'),
    ('Restriccion 1:', f'K{b+1} <= 28      (T <= 28 semanas)'),
    ('Restriccion 2:', f'G4:G{n+3} <= E4:E{n+3}   (x_i <= Delta_i)'),
    ('Restriccion 3:', f'G4:G{n+3} >= 0           (no negatividad)'),
    ('Metodo:', 'Simplex LP (modelo lineal)'),
]
for i, (a_, b_) in enumerate(cfg5):
    ws5.cell(row=s+1+i, column=1, value=a_).font = Font(bold=True)
    ws5.cell(row=s+1+i, column=2, value=b_)
# Solucion optima esperada
so = s + len(cfg5) + 2
ws5.cell(row=so, column=1, value='SOLUCION OPTIMA (tras ejecutar Solver):').font = sub_font
ws5.cell(row=so+1, column=1, value='Escriba en col G: xJ=2 (fila 13), xM=1 (fila 16); el resto = 0.')
ws5.cell(row=so+2, column=1, value='Resultado: Z = $10.000.000 COP ; T = 28 semanas.')


# Perfil de ejecucion + conclusiones SOLUCION 5
pe = so + 4
ws5.cell(row=pe, column=1, value='CONCLUSIONES A LA JUNTA DIRECTIVA DE BANCOLOMBIA:').font = sub_font
concl5 = ('Para cumplir la meta de la Junta de inaugurar la oficina de Ipiales en 28 semanas (3 menos que las 31 '
          'normales), el modelo de red indica que el costo MINIMO de aceleracion es $10.000.000 COP. La estrategia '
          'optima reduce 1 semana la actividad M (asignacion de responsabilidades, Ki=$2M/sem) y 2 semanas la '
          'actividad J (capacitar personal, Ki=$4M/sem), por ser las de menor costo marginal sobre la ruta critica. '
          'El resto de actividades conservan su duracion normal. Se recomienda aprobar la aceleracion: el sobrecosto '
          'de $10M es bajo frente al beneficio de iniciar la captacion de clientes 3 semanas antes.')
ws5.merge_cells(start_row=pe+1, start_column=1, end_row=pe+4, end_column=11)
ws5.cell(row=pe+1, column=1, value=concl5).alignment = left

# ---------- SOLUCION 6: maxima aceleracion con presupuesto 640M ----------
ws6 = build_solver_sheet('6. SOLVER - MAXIMA ACELERACION CON PRESUPUESTO <= $640.000.000 COP',
                         'SOLUCION 6 - Solver Ppto 640M',
                         prefill={'A':2,'B':3,'C':2,'D':2,'E':5,'F':1,'G':2,'H':1,'I':3,'J':2,'K':1,'L':1,'M':1,'N':0})
b6 = n + 5
ws6.cell(row=b6, column=2, value='COSTO TOTAL DE ACELERACION (Z):').font = Font(bold=True)
z6 = ws6.cell(row=b6, column=11, value=f'=SUM(K4:K{n+3})'); z6.font = Font(bold=True, size=12); z6.number_format = '$#,##0'
ws6.cell(row=b6+1, column=2, value='DURACION DEL PROYECTO (T = MAX EF):').font = Font(bold=True)
t6 = ws6.cell(row=b6+1, column=11, value=f'=MAX(J4:J{n+3})'); t6.font = Font(bold=True, size=12)
ws6.cell(row=b6+2, column=2, value='PRESUPUESTO MAXIMO:').font = Font(bold=True)
pm = ws6.cell(row=b6+2, column=11, value=640000000); pm.number_format = '$#,##0'
ws6.cell(row=b6+3, column=2, value='PRESUPUESTO REMANENTE:').font = Font(bold=True)
pr = ws6.cell(row=b6+3, column=11, value=f'=K{b6+2}-K{b6}'); pr.number_format = '$#,##0'


# Config Solver y conclusiones SOLUCION 6
s6 = b6 + 5
ws6.cell(row=s6, column=1, value='CONFIGURACION DE SOLVER:').font = sub_font
cfg6 = [
    ('Celda objetivo:', f'K{b6+1}  (Duracion T)  ->  MINIMIZAR'),
    ('Cambiando celdas:', f'G4:G{n+3}  (variables x_i)'),
    ('Restriccion 1:', f'K{b6} <= 640000000   (presupuesto)'),
    ('Restriccion 2:', f'G4:G{n+3} <= E4:E{n+3}   (x_i <= Delta_i)'),
    ('Restriccion 3:', f'G4:G{n+3} >= 0           (no negatividad)'),
    ('Metodo:', 'Simplex LP (modelo lineal)'),
]
for i, (a_, b_) in enumerate(cfg6):
    ws6.cell(row=s6+1+i, column=1, value=a_).font = Font(bold=True)
    ws6.cell(row=s6+1+i, column=2, value=b_)
so6 = s6 + len(cfg6) + 2
ws6.cell(row=so6, column=1, value='SOLUCION OPTIMA (tras ejecutar Solver):').font = sub_font
ws6.cell(row=so6+1, column=1, value='Todas las actividades se aceleran a su maximo (x_i = Delta_i):')
ws6.cell(row=so6+2, column=1, value='xA=2, xB=3, xC=2, xD=2, xE=5, xF=1, xG=2, xH=1, xI=3, xJ=2, xK=1, xL=1, xM=1, xN=0')
ws6.cell(row=so6+3, column=1, value='Resultado: T = 16 semanas ; Costo = $546.000.000 ; Remanente = $94.000.000.')
ws6.cell(row=so6+5, column=1, value='RECOMENDACIONES A LA JUNTA DIRECTIVA DE BANCOLOMBIA:').font = sub_font
concl6 = ('Con el presupuesto de $640.000.000 COP es posible comprimir el proyecto al maximo tecnicamente posible: '
          '16 semanas (15 menos que las 31 normales). El costo de aceleracion es $546.000.000, quedando un remanente '
          'de $94.000.000 que NO puede usarse porque todas las actividades ya alcanzaron su limite de aceleracion (Delta_i). '
          'No es posible bajar de 16 semanas aunque hubiera mas dinero. Se recomienda aprobar la inversion de $546M '
          'para adelantar la apertura 15 semanas, priorizando -segun el modelo de red- las actividades de menor Ki sobre '
          'la ruta critica; las no criticas tambien se aceleran para evitar que se conviertan en nuevas rutas criticas.')
ws6.merge_cells(start_row=so6+6, start_column=1, end_row=so6+10, end_column=11)
ws6.cell(row=so6+6, column=1, value=concl6).alignment = left


# ============================================================
# REORDENAR HOJAS Y GUARDAR
# ============================================================
orden = ['PORTADA', 'Respuestas Caso 2', 'DATOS CASO 2',
         'SOLUCION 1 - Diagrama AON', 'SOLUCION 2 - CPM y Ki',
         'SOLUCION 3 - Ruta Critica', 'SOLUCION 4 - Modelo Transbordo',
         'SOLUCION 5 - Solver 28 sem', 'SOLUCION 6 - Solver Ppto 640M']
wb._sheets.sort(key=lambda s: orden.index(s.title))
wb.active = 0
wb.save(OUTPUT_FILE)
print('OK -> ' + OUTPUT_FILE)
print('Hojas:', wb.sheetnames)
