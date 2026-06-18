#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ENTREGA PREVIA 2 - SEMANA 7 | CASO 2: Traslado Oficina Bancolombia a Ipiales
Investigacion de Operaciones - Modelo de RED / TRANSBORDO + CPM/AON + Aceleracion (PL)
Respeta la estructura del "Formato de entrega". Todas las celdas de calculo usan FORMULAS.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName

OUT = '/projects/sandbox/Entrega_Caso2_Bancolombia.xlsx'
wb = openpyxl.Workbook()

# ---------------- ESTILOS ----------------
thin = Side(style='thin', color='808080')
med = Side(style='medium', color='1F3864')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
box = Border(left=med, right=med, top=med, bottom=med)
NAVY = '1F3864'; BLUE = '2E5496'; LBLUE = 'D9E1F2'; GREEN = '92D050'
YELLOW = 'FFF2CC'; VAR = 'FFE699'; GREY = 'F2F2F2'
hfont = Font(bold=True, size=11, color='FFFFFF', name='Calibri')
hfill = PatternFill('solid', fgColor=BLUE)
crit_fill = PatternFill('solid', fgColor=GREEN)
var_fill = PatternFill('solid', fgColor=VAR)
lblue_fill = PatternFill('solid', fgColor=LBLUE)
grey_fill = PatternFill('solid', fgColor=GREY)
title_font = Font(bold=True, size=14, color=NAVY)
sub_font = Font(bold=True, size=12, color=NAVY)
bold = Font(bold=True)
ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)
lft = Alignment(horizontal='left', vertical='center', wrap_text=True)
MONEY = '$#,##0'

def H(c):
    c.font = hfont; c.fill = hfill; c.alignment = ctr; c.border = border

def CC(c, center=True, money=False):
    c.border = border; c.alignment = ctr if center else lft
    if money: c.number_format = MONEY


# ---------------- DATOS DEL CASO ----------------
# (Act, Descripcion, Predecesores, d_normal, d_acelerado, Costo_normal, Costo_acelerado)
A = [
    ('A', 'Seleccion lugar de la oficina de microcreditos', '-', 4, 2, 200000000, 400000000),
    ('B', 'Elaboracion del plan organizacional y presupuestal', '-', 6, 3, 150000000, 300000000),
    ('C', 'Recursos humanos: requerimientos de personal', 'B', 4, 2, 70000000, 140000000),
    ('D', 'Recursos fisicos: disenos de la oficina', 'A,C', 5, 3, 12000000, 24000000),
    ('E', 'Recursos fisicos: construccion de interiores', 'D', 9, 4, 25000000, 50000000),
    ('F', 'Recursos humanos: seleccionar personal a transferir', 'C', 3, 2, 12000000, 24000000),
    ('G', 'Recursos humanos: contratar nuevos empleados', 'F', 5, 3, 15000000, 30000000),
    ('H', 'Sistemas: asignar claves', 'F', 3, 2, 3000000, 6000000),
    ('I', 'Tesoreria: apartar recursos segun presupuesto', 'B', 6, 3, 12000000, 24000000),
    ('J', 'Recursos humanos: capacitar al nuevo personal', 'E,G', 4, 2, 8000000, 16000000),
    ('K', 'Recursos fisicos: elaboracion de publicidad', 'I', 2, 1, 25000000, 50000000),
    ('L', 'Recursos fisicos: llevar publicidad a medios', 'K', 3, 2, 12000000, 24000000),
    ('M', 'Asignacion de responsabilidades', 'J', 2, 1, 2000000, 4000000),
    ('N', 'Inauguracion de la nueva oficina', 'M,H,I', 1, 1, 16000000, 32000000),
]
n = len(A)
names = [a[0] for a in A]
pred = {a[0]: ([] if a[2] == '-' else a[2].split(',')) for a in A}
succ = {x: [] for x in names}
for a, ps in pred.items():
    for p in ps:
        succ[p].append(a)

# nombres de hoja (respetan el formato)
SH_DATA = 'DATOS CASO 2'
SH_AON = '1. Diagrama AON'
SH_CPM = 'Soporte CPM Caso 2'
SH_RUTA = '3. Rutas y Act Criticas'
SH_PL = 'Soporte Modelo PL Caso 2'
SH_S5 = '5. Solver 28 semanas'
SH_S6 = '6. Solver Presupuesto 640M'
SH_CONC = '7. Conclusiones Gerenciales'
SH_RESP = 'Respuestas Caso 2 Escenario 7'

def drow(x): return names.index(x) + 3   # DATOS: encabezado fila 2
def crow(x): return names.index(x) + 4   # CPM: encabezado fila 3
def srow(x): return names.index(x) + 4   # Solver: encabezado fila 3


# ============================================================
# HOJA: PORTADA
# ============================================================
wp = wb.active
wp.title = 'PORTADA'
for col in 'ABCDEFGHI':
    wp.column_dimensions[col].width = 13
for r in range(1, 33):
    wp.row_dimensions[r].height = 20
wp.sheet_view.showGridLines = False
wp.merge_cells('A2:I4')
c = wp['A2']; c.value = 'POLITECNICO GRANCOLOMBIANO'
c.font = Font(bold=True, size=22, color=NAVY); c.alignment = ctr
wp.merge_cells('A5:I5')
c = wp['A5']; c.value = 'Modelos para la Toma de Decisiones - Unidad 3'
c.font = Font(size=13, italic=True, color=BLUE); c.alignment = ctr
wp.merge_cells('A8:I10')
c = wp['A8']; c.value = 'ENTREGA PREVIA 2 - SEMANA 7\nCASO 2: TRASLADO DE LA OFICINA DE BANCOLOMBIA A IPIALES'
c.font = Font(bold=True, size=15, color='C00000'); c.alignment = ctr
c.fill = lblue_fill
for rr in range(8, 11):
    for cc in range(1, 10):
        wp.cell(row=rr, column=cc).border = box
wp.merge_cells('A12:I12')
c = wp['A12']; c.value = 'Aplicaciones de Programacion Lineal, Modelo de Transbordo y Analisis de Sensibilidad'
c.font = Font(italic=True, size=11); c.alignment = ctr
wp.merge_cells('A13:I13')
c = wp['A13']; c.value = 'Metodologia aplicada: Modelo de RED / TRANSBORDO + Ruta Critica (CPM-AON) + PL con Solver'
c.font = Font(bold=True, size=11, color=NAVY); c.alignment = ctr

wp.merge_cells('B16:H16')
c = wp['B16']; c.value = 'INTEGRANTES DEL GRUPO'; c.font = Font(bold=True, size=12, color='FFFFFF'); c.fill = hfill; c.alignment = ctr
integ = ['Diana Caterine Forero Arciniegas', 'Maria Teresa Acosta Trujillo',
         'Juan Pablo Leon Quiroga', 'Brigitte Alexandra Aragon', 'Jenny Fernanda Guarin Alvarez']
for i, nm in enumerate(integ):
    wp.merge_cells(f'B{17+i}:H{17+i}')
    c = wp.cell(row=17+i, column=2, value=nm); c.alignment = ctr; c.border = border
    c.fill = grey_fill if i % 2 else PatternFill('solid', fgColor='FFFFFF')
wp.merge_cells('B23:D23'); wp['B23'] = 'DOCENTE'; wp['B23'].font = sub_font
wp.merge_cells('B24:D24'); wp['B24'] = 'Nathalia Meneses Goyes'
wp.merge_cells('F23:H23'); wp['F23'] = 'ASIGNATURA'; wp['F23'].font = sub_font
wp.merge_cells('F24:H24'); wp['F24'] = 'Modelos de Toma de Decisiones'
wp.merge_cells('A27:I27'); c = wp['A27']; c.value = 'Bogota D.C. - 2025'
c.font = Font(bold=True, size=11, color=BLUE); c.alignment = ctr


# ============================================================
# HOJA: DATOS CASO 2 (fuente)
# ============================================================
wd = wb.create_sheet(SH_DATA)
wd.sheet_view.showGridLines = False
W = {'A': 11, 'B': 52, 'C': 14, 'D': 16, 'E': 18, 'F': 20, 'G': 20}
for k, v in W.items():
    wd.column_dimensions[k].width = v
wd.merge_cells('A1:G1')
c = wd['A1']; c.value = 'DATOS CASO 2 - LISTA DE ACTIVIDADES (Traslado Oficina Bancolombia a Ipiales)'
c.font = title_font; c.alignment = ctr
heads = ['ACTIVIDAD', 'DESCRIPCION', 'PREDECESORES', 'TIEMPO NORMAL\n(semanas)',
         'TIEMPO ACELERADO\n(semanas)', 'COSTO NORMAL\n(COP)', 'COSTO ACELERADO\n(COP)']
for i, h in enumerate(heads, 1):
    H(wd.cell(row=2, column=i, value=h))
for i, a in enumerate(A):
    r = i + 3
    for j, v in enumerate(a, 1):
        cell = wd.cell(row=r, column=j, value=v)
        CC(cell, center=(j != 2), money=(j >= 6))
        if i % 2 == 0 and j <= 7:
            if cell.fill.fgColor.rgb in (None, '00000000'):
                cell.fill = grey_fill
wd.cell(row=n+4, column=1,
        value='Fuente: archivo "04 Datos Caso 2.xlsx", hoja DATOS CASO 2. Costos en pesos colombianos (COP).').font = Font(italic=True, size=9)
# Totales de control
wd.cell(row=n+3, column=5, value='TOTALES:').font = bold
CC(wd.cell(row=n+3, column=6, value=f'=SUM(F3:F{n+2})'), money=True)
CC(wd.cell(row=n+3, column=7, value=f'=SUM(G3:G{n+2})'), money=True)


# ============================================================
# HOJA: Soporte CPM Caso 2  (PARTE 2 - todo formulado)
# ============================================================
wc = wb.create_sheet(SH_CPM)
wc.sheet_view.showGridLines = False
W = {'A': 6, 'B': 44, 'C': 11, 'D': 11, 'E': 8, 'F': 8, 'G': 8, 'H': 8, 'I': 11, 'J': 11, 'K': 18}
for k, v in W.items():
    wc.column_dimensions[k].width = v
wc.merge_cells('A1:K1')
c = wc['A1']; c.value = '2. MODELO DE RED CPM-AON: ES, EF, LS, LF, HOLGURA, RUTA CRITICA y Ki (FORMULADO)'
c.font = title_font; c.alignment = ctr
wc['A2'] = 'DURACION DEL PROYECTO (T):'; wc['A2'].font = sub_font
cc = wc['D2']; cc.value = '=MAX(F4:F17)'; cc.font = Font(bold=True, size=13, color='C00000'); cc.alignment = ctr; cc.fill = lblue_fill; cc.border = box
wc['E2'] = 'semanas'; wc['E2'].font = bold
hd = ['Act', 'Descripcion', 'd normal', 'd acel.', 'ES', 'EF', 'LS', 'LF', 'Holgura', 'Critica', 'Ki (COP/sem)']
for i, h in enumerate(hd, 1):
    H(wc.cell(row=3, column=i, value=h))
for i, a in enumerate(A):
    r = i + 4; x = a[0]; dr = drow(x)
    CC(wc.cell(row=r, column=1, value=f"='{SH_DATA}'!A{dr}"))
    CC(wc.cell(row=r, column=2, value=f"='{SH_DATA}'!B{dr}"), center=False)
    CC(wc.cell(row=r, column=3, value=f"='{SH_DATA}'!D{dr}"))
    CC(wc.cell(row=r, column=4, value=f"='{SH_DATA}'!E{dr}"))
    ps = pred[x]
    if not ps:
        wc.cell(row=r, column=5, value=0)
    elif len(ps) == 1:
        wc.cell(row=r, column=5, value=f'=F{crow(ps[0])}')
    else:
        wc.cell(row=r, column=5, value='=MAX(' + ','.join(f'F{crow(p)}' for p in ps) + ')')
    CC(wc.cell(row=r, column=5))
    CC(wc.cell(row=r, column=6, value=f'=E{r}+C{r}'))          # EF = ES + d
    CC(wc.cell(row=r, column=7, value=f'=H{r}-C{r}'))          # LS = LF - d
    ss = succ[x]
    if not ss:
        wc.cell(row=r, column=8, value='=$D$2')                 # terminal: LF = T
    elif len(ss) == 1:
        wc.cell(row=r, column=8, value=f'=G{crow(ss[0])}')
    else:
        wc.cell(row=r, column=8, value='=MIN(' + ','.join(f'G{crow(s)}' for s in ss) + ')')
    CC(wc.cell(row=r, column=8))
    CC(wc.cell(row=r, column=9, value=f'=G{r}-E{r}'))           # Holgura = LS - ES
    CC(wc.cell(row=r, column=10, value=f'=IF(I{r}=0,"SI","No")'))
    CC(wc.cell(row=r, column=11, value=f"=IF(C{r}-D{r}=0,0,('{SH_DATA}'!G{dr}-'{SH_DATA}'!F{dr})/(C{r}-D{r}))"), money=True)
# Formato condicional: resaltar ruta critica (holgura=0)
wc.conditional_formatting.add(f'A4:K17', FormulaRule(formula=['$I4=0'], fill=crit_fill, font=bold))


# Notas de formulas CPM
fr = n + 5
wc.cell(row=fr, column=1, value='FORMULAS APLICADAS (recorrido de red):').font = sub_font
notas = [
    'ES(i) = MAX{ EF(j) } de todos los predecesores j ; 0 si no tiene  (recorrido hacia adelante)',
    'EF(i) = ES(i) + d_normal(i)',
    'LF(i) = MIN{ LS(j) } de todos los sucesores j ; = T si es terminal  (recorrido hacia atras)',
    'LS(i) = LF(i) - d_normal(i)',
    'Holgura H(i) = LS(i) - ES(i) = LF(i) - EF(i)',
    'Ki = (Costo_acelerado - Costo_normal) / (d_normal - d_acelerado)  [COP por semana reducida]',
    'CRITICA si Holgura = 0 (resaltado en verde por formato condicional). Ruta critica = ruta mas larga.',
]
for i, t in enumerate(notas):
    wc.cell(row=fr+1+i, column=1, value=t).font = Font(size=10)

# ============================================================
# HOJA: 1. Diagrama AON  (PARTE 1)
# ============================================================
wn = wb.create_sheet(SH_AON)
wn.sheet_view.showGridLines = False
for ci in range(1, 50):
    wn.column_dimensions[get_column_letter(ci)].width = 5.2
wn.merge_cells('A1:AS1')
c = wn['A1']; c.value = '1. DIAGRAMA DE RED - METODOLOGIA AON (Activity On Node)'
c.font = title_font; c.alignment = ctr
wn.merge_cells('A2:AS2')
c = wn['A2']; c.value = 'Cada nodo: [ ES | Actividad (d) | EF ] arriba  /  [ LS | Holgura | LF ] abajo.  Verde = actividad critica.'
c.font = Font(italic=True, size=10); c.alignment = lft
# posiciones de cada nodo (fila, col); caja 3x2
pos = {'A': (6, 9), 'B': (15, 3), 'C': (15, 10), 'D': (10, 17), 'E': (10, 24),
       'F': (19, 17), 'G': (20, 24), 'H': (24, 31), 'I': (26, 10), 'J': (15, 31),
       'K': (26, 17), 'L': (26, 24), 'M': (15, 38), 'N': (15, 44)}
for x, (r, col) in pos.items():
    cr = crow(x)
    wn.cell(row=r, column=col, value=f'=\'{SH_CPM}\'!E{cr}')        # ES
    wn.cell(row=r, column=col+1, value=f'="{x} ("&\'{SH_CPM}\'!C{cr}&")"')  # Act(d)
    wn.cell(row=r, column=col+2, value=f'=\'{SH_CPM}\'!F{cr}')      # EF
    wn.cell(row=r+1, column=col, value=f'=\'{SH_CPM}\'!G{cr}')      # LS
    wn.cell(row=r+1, column=col+1, value=f'=\'{SH_CPM}\'!I{cr}')    # Holgura
    wn.cell(row=r+1, column=col+2, value=f'=\'{SH_CPM}\'!H{cr}')    # LF
    for dr in (0, 1):
        for dc in range(3):
            cell = wn.cell(row=r+dr, column=col+dc)
            cell.border = box if dc == 1 else border
            cell.alignment = ctr
            cell.font = Font(size=9, bold=(dc == 1))
            if dr == 0 and dc == 1:
                cell.fill = lblue_fill
    rng = f'{get_column_letter(col)}{r}:{get_column_letter(col+2)}{r+1}'
    wn.conditional_formatting.add(rng, FormulaRule(formula=[f'${get_column_letter(col+1)}${r+1}=0'], fill=crit_fill))


# Nodos INICIO y FIN
for label, (r, col) in {'INICIO': (15, 0), 'FIN': (15, 48)}.items():
    cell = wn.cell(row=r, column=col if col > 0 else 1, value=label)
    cell.font = Font(bold=True, size=10, color='FFFFFF'); cell.fill = hfill
    cell.alignment = ctr; cell.border = box
# Leyenda del nodo
wn.cell(row=31, column=1, value='LEYENDA DEL NODO:').font = sub_font
leg = [('ES', 'Act (d)', 'EF'), ('LS', 'Holgura', 'LF')]
for i, fila in enumerate(leg):
    for j, v in enumerate(fila):
        cell = wn.cell(row=32+i, column=1+j, value=v)
        cell.border = border; cell.alignment = ctr; cell.font = Font(size=9, bold=(j == 1))
wn.cell(row=35, column=1, value='RUTA CRITICA:').font = sub_font
c = wn.cell(row=35, column=4, value='B -> C -> D -> E -> J -> M -> N  =  31 semanas')
c.font = Font(bold=True, color='C00000')

# Tabla base AON (Parte 1: Nodo, Actividad, Predecesores, Duracion)
tr = 38
wn.cell(row=tr, column=1, value='TABLA BASE DE LA RED AON:').font = sub_font
for i, h in enumerate(['Nodo', 'Actividad', 'Predecesores', 'Sucesores', 'Duracion (sem)'], 1):
    H(wn.cell(row=tr+1, column=i, value=h))
for i, a in enumerate(A):
    r = tr+2+i; x = a[0]; dr = drow(x)
    CC(wn.cell(row=r, column=1, value=i+1))
    CC(wn.cell(row=r, column=2, value=f"='{SH_DATA}'!A{dr}"))
    CC(wn.cell(row=r, column=3, value=f"='{SH_DATA}'!C{dr}"))
    CC(wn.cell(row=r, column=4, value=(','.join(succ[x]) if succ[x] else 'FIN')))
    CC(wn.cell(row=r, column=5, value=f"='{SH_DATA}'!D{dr}"))
# Relaciones de precedencia (arcos)
ar = tr + n + 3
wn.cell(row=ar, column=1, value='RELACIONES DE PRECEDENCIA (arcos): INICIO->A,B ; B->C,I ; A,C->D ; C->F ; D->E ; F->G,H ; E,G->J ; I->K ; K->L ; J->M ; M,H,I->N->FIN').font = Font(size=10, italic=True)


# ============================================================
# HOJA: 3. Rutas y Act Criticas  (PARTE 3)
# ============================================================
wr = wb.create_sheet(SH_RUTA)
wr.sheet_view.showGridLines = False
for c_ in 'ABCDEFGH':
    wr.column_dimensions[c_].width = 17
wr.merge_cells('A1:H1')
c = wr['A1']; c.value = '3. ANALISIS DE RUTAS - ACTIVIDADES CRITICAS Y DURACION DE CADA RUTA'
c.font = title_font; c.alignment = ctr
wr['A3'] = 'ACTIVIDADES CRITICAS (holgura = 0):'; wr['A3'].font = sub_font
crit = ['B', 'C', 'D', 'E', 'J', 'M', 'N']
for i, x in enumerate(crit):
    cell = wr.cell(row=4, column=i+1, value=f"='{SH_CPM}'!A{crow(x)}")
    cell.fill = crit_fill; cell.font = bold; cell.border = border; cell.alignment = ctr
wr['A6'] = 'TODAS LAS RUTAS DEL PROYECTO (duracion formulada = suma de duraciones desde CPM):'
wr['A6'].font = sub_font
for i, h in enumerate(['#', 'Ruta (secuencia)', '', '', '', '', 'Duracion (sem)', 'Es critica?'], 1):
    H(wr.cell(row=7, column=i, value=h))
rutas = [
    ['A', 'D', 'E', 'J', 'M', 'N'],
    ['B', 'C', 'D', 'E', 'J', 'M', 'N'],
    ['B', 'C', 'F', 'G', 'J', 'M', 'N'],
    ['B', 'C', 'F', 'H', 'N'],
    ['B', 'I', 'K', 'L'],
    ['B', 'I', 'N'],
]
for i, ru in enumerate(rutas):
    r = 8 + i
    CC(wr.cell(row=r, column=1, value=i+1))
    wr.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    CC(wr.cell(row=r, column=2, value=' -> '.join(ru)), center=False)
    dur = '=' + '+'.join(f"'{SH_CPM}'!C{crow(a)}" for a in ru)
    CC(wr.cell(row=r, column=7, value=dur))
    CC(wr.cell(row=r, column=8, value=f"=IF(G{r}='{SH_CPM}'!$D$2,\"SI (CRITICA)\",\"No\")"))
wr.conditional_formatting.add('A8:H13', FormulaRule(formula=["$H8=\"SI (CRITICA)\""], fill=crit_fill, font=bold))
wr.cell(row=15, column=1, value='ANALISIS GERENCIAL:').font = sub_font
ana = [
    'La RUTA CRITICA es B -> C -> D -> E -> J -> M -> N, con duracion de 31 semanas: es la ruta mas larga y define',
    'la duracion minima del proyecto. Cualquier retraso en estas actividades retrasa la inauguracion de la oficina.',
    'Las actividades A, F, G, H, I, K, L poseen holgura positiva: pueden desplazarse sin afectar la fecha final.',
    'Para reducir la duracion del proyecto es obligatorio acelerar actividades de la ruta critica (ver Solver).',
]
for i, t in enumerate(ana):
    wr.cell(row=16+i, column=1, value=t).font = Font(size=10)


# ============================================================
# HOJA: Soporte Modelo PL Caso 2  (PARTE 4 + PARTE 7 transbordo)
# ============================================================
wm = wb.create_sheet(SH_PL)
wm.sheet_view.showGridLines = False
for k, v in {'A': 18, 'B': 22, 'C': 22, 'D': 14, 'E': 18, 'F': 16, 'G': 16}.items():
    wm.column_dimensions[k].width = v
wm.merge_cells('A1:G1')
c = wm['A1']; c.value = '4. MODELO LINEAL DE ACELERACION - ENFOQUE DE RED / TRANSBORDO (meta: T <= 28 semanas)'
c.font = title_font; c.alignment = ctr
rr = [3]
def P(txt, b=False, color=None, size=11):
    cell = wm.cell(row=rr[0], column=1, value=txt)
    if b: cell.font = Font(bold=True, size=size, color=color or NAVY)
    else: cell.font = Font(size=10)
    rr[0] += 1
P('INTERPRETACION COMO RED DE FLUJO (Lecturas 5 y 6 - Transporte y Transbordo):', b=True)
P('El proyecto se modela como una RED dirigida: un nodo ORIGEN (INICIO), nodos de TRANSBORDO (eventos')
P('intermedios donde se conserva el flujo: un evento ocurre solo cuando terminan TODAS las actividades que llegan')
P('a el) y un nodo DESTINO (FIN = inauguracion). Cada ACTIVIDAD es un ARCO cuya "longitud" es su duracion.')
P('La RUTA CRITICA equivale a la RUTA MAS LARGA de la red. Acelerar = reducir la longitud de ciertos arcos')
P('pagando un costo unitario Ki por semana; el objetivo es minimizar el costo total de aceleracion (analogo a')
P('minimizar el costo de flujo en transbordo, sujeto a la conservacion en cada nodo).')
rr[0] += 1
P('NODOS DE LA RED:', b=True)
nh = rr[0]
for i, h in enumerate(['Nodo', 'Tipo', 'Descripcion'], 1):
    H(wm.cell(row=nh, column=i, value=h))
nodos = [('INICIO', 'ORIGEN', 'Arranque del proyecto (oferta = 1 unidad de flujo)'),
         ('e_A ... e_M', 'TRANSBORDO', 'Eventos de fin de cada actividad intermedia (conservacion de flujo)'),
         ('FIN', 'DESTINO', 'Inauguracion de la oficina (demanda = 1 unidad de flujo)')]
for i, nd in enumerate(nodos):
    for j, v in enumerate(nd, 1):
        CC(wm.cell(row=nh+1+i, column=j, value=v), center=(j != 3))
rr[0] = nh + len(nodos) + 2


P('ARCOS DE LA RED (cada actividad es un arco):', b=True)
ah = rr[0]
for i, h in enumerate(['Arco (Actividad)', 'Nodo inicio', 'Nodo fin', 'Duracion d', 'Ki (COP/sem)'], 1):
    H(wm.cell(row=ah, column=i, value=h))
arc = {'A': ('INICIO', 'e_A'), 'B': ('INICIO', 'e_B'), 'C': ('e_B', 'e_C'),
       'D': ('e_A, e_C', 'e_D'), 'E': ('e_D', 'e_E'), 'F': ('e_C', 'e_F'),
       'G': ('e_F', 'e_G'), 'H': ('e_F', 'e_H'), 'I': ('e_B', 'e_I'),
       'J': ('e_E, e_G', 'e_J'), 'K': ('e_I', 'e_K'), 'L': ('e_K', 'FIN'),
       'M': ('e_J', 'e_M'), 'N': ('e_M, e_H, e_I', 'FIN')}
for i, x in enumerate(names):
    r = ah+1+i; d, h2 = arc[x]
    CC(wm.cell(row=r, column=1, value=x))
    CC(wm.cell(row=r, column=2, value=d), center=False)
    CC(wm.cell(row=r, column=3, value=h2), center=False)
    CC(wm.cell(row=r, column=4, value=f"='{SH_CPM}'!C{crow(x)}"))
    CC(wm.cell(row=r, column=5, value=f"='{SH_CPM}'!K{crow(x)}"), money=True)
rr[0] = ah + n + 2

P('VARIABLES DE DECISION:', b=True)
P('t_i = tiempo de ocurrencia del evento de FIN de la actividad i (potencial del nodo, en semanas)')
P('x_i = numero de semanas que se acelera (reduce) la actividad i  (semanas) ;  0 <= x_i <= Delta_i')
P('         Delta_i = d_normal_i - d_acelerado_i  (maxima reduccion posible del arco i)')
P('T   = tiempo total de terminacion del proyecto (semanas)')
rr[0] += 1
P('FUNCION OBJETIVO  (minimizar el costo total de aceleracion):', b=True)
P('Min Z = 100.000.000 xA + 50.000.000 xB + 35.000.000 xC + 6.000.000 xD + 5.000.000 xE + 12.000.000 xF')
P('        + 7.500.000 xG + 3.000.000 xH + 4.000.000 xI + 4.000.000 xJ + 25.000.000 xK + 12.000.000 xL')
P('        + 2.000.000 xM + 0 xN          =   SUM ( Ki * x_i )')
rr[0] += 1
P('SUJETO A:', b=True)
P('(1) Restricciones de ARCO / precedencia (conservacion de flujo en la red):  t_j >= t_i + ( d_i - x_i )')
for s in ['tA >= 0 + (4 - xA)', 'tB >= 0 + (6 - xB)', 'tC >= tB + (4 - xC)',
          'tD >= tA + (5 - xD) ; tD >= tC + (5 - xD)', 'tE >= tD + (9 - xE)', 'tF >= tC + (3 - xF)',
          'tG >= tF + (5 - xG)', 'tH >= tF + (3 - xH)', 'tI >= tB + (6 - xI)',
          'tJ >= tE + (4 - xJ) ; tJ >= tG + (4 - xJ)', 'tK >= tI + (2 - xK)', 'tL >= tK + (3 - xL)',
          'tM >= tJ + (2 - xM)', 'tN >= tM + (1) ; tN >= tH + (1) ; tN >= tI + (1)']:
    P('       ' + s)
P('(2) Terminacion del proyecto (nodo destino):  T >= tN   y   T >= tL')
P('(3) Meta de aceleracion:  T <= 28')
P('(4) Limites de reduccion por arco:  0 <= xA<=2, xB<=3, xC<=2, xD<=2, xE<=5, xF<=1, xG<=2, xH<=1, xI<=3, xJ<=2, xK<=1, xL<=1, xM<=1, xN=0')
P('(5) No negatividad:  t_i >= 0  para todo i ;  T >= 0')


# ============================================================
# Funcion para hojas Solver (modelo de red operativo)
# ============================================================
def solver_sheet(sheet_name, title_text, prefill=None):
    prefill = prefill or {}
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False
    for k, v in {'A': 5, 'B': 42, 'C': 10, 'D': 10, 'E': 9, 'F': 16, 'G': 13, 'H': 11, 'I': 11, 'J': 10, 'K': 16}.items():
        ws.column_dimensions[k].width = v
    ws.merge_cells('A1:K1')
    c = ws['A1']; c.value = title_text; c.font = title_font; c.alignment = ctr
    ws.merge_cells('A2:K2')
    c = ws['A2']; c.value = 'Celdas AMARILLAS (col G) = variables de decision x_i (las modifica Solver). Col I-J = red de precedencias (conservacion de flujo).'
    c.font = Font(italic=True, size=9); c.alignment = lft
    hh = ['Act', 'Descripcion', 'd norm', 'd acel', 'Delta', 'Ki (COP/sem)', 'x_i (VAR)', 'd_efect', 't_i inicio', 'EF_i', 'Costo Ki*x_i']
    for i, h in enumerate(hh, 1):
        H(ws.cell(row=3, column=i, value=h))
    for i, x in enumerate(names):
        r = i + 4; cr = crow(x)
        CC(ws.cell(row=r, column=1, value=f"='{SH_CPM}'!A{cr}"))
        CC(ws.cell(row=r, column=2, value=f"='{SH_CPM}'!B{cr}"), center=False)
        CC(ws.cell(row=r, column=3, value=f"='{SH_CPM}'!C{cr}"))
        CC(ws.cell(row=r, column=4, value=f"='{SH_CPM}'!D{cr}"))
        CC(ws.cell(row=r, column=5, value=f'=C{r}-D{r}'))
        CC(ws.cell(row=r, column=6, value=f"='{SH_CPM}'!K{cr}"), money=True)
        g = ws.cell(row=r, column=7, value=prefill.get(x, 0)); CC(g); g.fill = var_fill; g.font = bold
        CC(ws.cell(row=r, column=8, value=f'=C{r}-G{r}'))
        ps = pred[x]
        if not ps:
            ws.cell(row=r, column=9, value=0)
        elif len(ps) == 1:
            ws.cell(row=r, column=9, value=f'=J{srow(ps[0])}')
        else:
            ws.cell(row=r, column=9, value='=MAX(' + ','.join(f'J{srow(p)}' for p in ps) + ')')
        CC(ws.cell(row=r, column=9))
        CC(ws.cell(row=r, column=10, value=f'=I{r}+H{r}'))
        CC(ws.cell(row=r, column=11, value=f'=F{r}*G{r}'), money=True)
    return ws


# ---------- PARTE 5: Solver a 28 semanas ----------
w5 = solver_sheet(SH_S5, '5. SOLVER - ACELERAR EL PROYECTO A 28 SEMANAS (Min Z = costo de aceleracion)',
                  prefill={'J': 2, 'M': 1})
b = n + 5
w5.cell(row=b, column=2, value='COSTO TOTAL DE ACELERACION (Z):').font = bold
z = w5.cell(row=b, column=11, value=f'=SUM(K4:K{n+3})'); z.font = Font(bold=True, size=12, color='C00000'); z.number_format = MONEY; z.fill = lblue_fill; z.border = box
w5.cell(row=b+1, column=2, value='DURACION DEL PROYECTO (T = MAX EF):').font = bold
t = w5.cell(row=b+1, column=11, value=f'=MAX(J4:J{n+3})'); t.font = Font(bold=True, size=12, color='C00000'); t.fill = lblue_fill; t.border = box
# Defined names (nombres de celda)
wb.defined_names.add(DefinedName('Costo_Aceleracion_28', attr_text=f"'{SH_S5}'!$K${b}"))
wb.defined_names.add(DefinedName('Duracion_Proyecto_28', attr_text=f"'{SH_S5}'!$K${b+1}"))
s = b + 3
w5.cell(row=s, column=1, value='CONFIGURACION DE SOLVER (Datos > Solver):').font = sub_font
cfg = [('Celda objetivo:', f'$K${b}  ->  MINIMIZAR'), ('Celdas variables:', f'$G$4:$G${n+3}  (x_i)'),
       ('Restriccion 1:', f'$K${b+1} <= 28   (T <= 28 semanas)'), ('Restriccion 2:', f'$G$4:$G${n+3} <= $E$4:$E${n+3}   (x_i <= Delta_i)'),
       ('Restriccion 3:', f'$G$4:$G${n+3} >= 0   (no negatividad)'), ('Metodo:', 'LP Simplex (modelo lineal)')]
for i, (a_, b_) in enumerate(cfg):
    w5.cell(row=s+1+i, column=1, value=a_).font = bold
    w5.cell(row=s+1+i, column=2, value=b_)
so = s + len(cfg) + 2
w5.cell(row=so, column=1, value='PERFIL DE ACELERACION (solucion optima):').font = sub_font
w5.cell(row=so+1, column=1, value='Se reduce 2 semanas la actividad J (Ki=$4M/sem) y 1 semana la actividad M (Ki=$2M/sem), ambas en la ruta critica.')
w5.cell(row=so+2, column=1, value='Costo total = $10.000.000 COP ; el proyecto pasa de 31 a 28 semanas. (Ya cargado en col G; ejecutar Solver lo confirma.)')


# ---------- PARTE 6: Solver con presupuesto 640M ----------
w6 = solver_sheet(SH_S6, '6. SOLVER - MAXIMA ACELERACION CON PRESUPUESTO <= $640.000.000 (Min T)',
                  prefill={'A':2,'B':3,'C':2,'D':2,'E':5,'F':1,'G':2,'H':1,'I':3,'J':2,'K':1,'L':1,'M':1,'N':0})
b = n + 5
w6.cell(row=b, column=2, value='COSTO TOTAL DE ACELERACION (Z):').font = bold
z = w6.cell(row=b, column=11, value=f'=SUM(K4:K{n+3})'); z.font = Font(bold=True, size=12, color='C00000'); z.number_format = MONEY; z.fill = lblue_fill; z.border = box
w6.cell(row=b+1, column=2, value='DURACION DEL PROYECTO (T = MAX EF):').font = bold
t = w6.cell(row=b+1, column=11, value=f'=MAX(J4:J{n+3})'); t.font = Font(bold=True, size=12, color='C00000'); t.fill = lblue_fill; t.border = box
w6.cell(row=b+2, column=2, value='PRESUPUESTO MAXIMO:').font = bold
pm = w6.cell(row=b+2, column=11, value=640000000); pm.number_format = MONEY; pm.border = border
w6.cell(row=b+3, column=2, value='SOBRECOSTO / PRESUPUESTO REMANENTE:').font = bold
pr = w6.cell(row=b+3, column=11, value=f'=K{b+2}-K{b}'); pr.number_format = MONEY; pr.border = border
wb.defined_names.add(DefinedName('Costo_Aceleracion_640', attr_text=f"'{SH_S6}'!$K${b}"))
wb.defined_names.add(DefinedName('Duracion_Proyecto_640', attr_text=f"'{SH_S6}'!$K${b+1}"))
wb.defined_names.add(DefinedName('Presupuesto_Maximo', attr_text=f"'{SH_S6}'!$K${b+2}"))
s = b + 5
w6.cell(row=s, column=1, value='CONFIGURACION DE SOLVER (Datos > Solver):').font = sub_font
cfg = [('Celda objetivo:', f'$K${b+1}  ->  MINIMIZAR (duracion T)'), ('Celdas variables:', f'$G$4:$G${n+3}  (x_i)'),
       ('Restriccion 1:', f'$K${b} <= 640000000   (presupuesto)'), ('Restriccion 2:', f'$G$4:$G${n+3} <= $E$4:$E${n+3}'),
       ('Restriccion 3:', f'$G$4:$G${n+3} >= 0'), ('Metodo:', 'LP Simplex (modelo lineal)')]
for i, (a_, b_) in enumerate(cfg):
    w6.cell(row=s+1+i, column=1, value=a_).font = bold
    w6.cell(row=s+1+i, column=2, value=b_)
so = s + len(cfg) + 2
w6.cell(row=so, column=1, value='PERFIL DE ACELERACION (solucion optima):').font = sub_font
w6.cell(row=so+1, column=1, value='Con el presupuesto se aceleran TODAS las actividades a su maximo (x_i = Delta_i). Tiempo minimo alcanzable = 16 semanas.')
w6.cell(row=so+2, column=1, value='Costo de aceleracion = $546.000.000 ; remanente = $94.000.000 (no usable: no quedan semanas por reducir).')


# ============================================================
# HOJA: 7. Conclusiones Gerenciales
# ============================================================
wg = wb.create_sheet(SH_CONC)
wg.sheet_view.showGridLines = False
wg.column_dimensions['A'].width = 4
for k, v in {'B': 30, 'C': 22, 'D': 22, 'E': 26}.items():
    wg.column_dimensions[k].width = v
wg.merge_cells('B1:E1')
c = wg['B1']; c.value = '7. CONCLUSIONES Y RECOMENDACIONES A LA JUNTA DIRECTIVA DE BANCOLOMBIA'
c.font = title_font; c.alignment = ctr
# Cuadro comparativo de escenarios
wg.merge_cells('B3:E3'); wg['B3'] = 'COMPARACION DE ESCENARIOS'; wg['B3'].font = sub_font
for i, h in enumerate(['Escenario', 'Duracion (sem)', 'Costo aceleracion', 'Observacion'], 2):
    H(wg.cell(row=4, column=i, value=h))
filas = [
    ('Normal (sin acelerar)', "='Soporte CPM Caso 2'!D2", 0, 'Linea base del proyecto'),
    ('Meta 28 semanas', "='5. Solver 28 semanas'!K19", "='5. Solver 28 semanas'!K19", 'Aceleracion minima requerida'),
    ('Maxima compresion ($640M)', "='6. Solver Presupuesto 640M'!K20", "='6. Solver Presupuesto 640M'!K19", 'Limite tecnico de aceleracion'),
]
# fix: duracion col for row1 normal uses CPM D2; meta28 duracion is K20
filas = [
    ('Normal (sin acelerar)', "='Soporte CPM Caso 2'!D2", None, 'Linea base: 31 semanas, sin sobrecosto'),
    ('Meta 28 semanas', "='5. Solver 28 semanas'!K20", "='5. Solver 28 semanas'!K19", 'Aceleracion minima de bajo costo'),
    ('Maxima compresion ($640M)', "='6. Solver Presupuesto 640M'!K20", "='6. Solver Presupuesto 640M'!K19", 'Limite tecnico: 16 semanas'),
]
for i, (esc, dur, cost, obs) in enumerate(filas):
    r = 5 + i
    CC(wg.cell(row=r, column=2, value=esc), center=False)
    CC(wg.cell(row=r, column=3, value=dur))
    CC(wg.cell(row=r, column=4, value=(cost if cost is not None else 0)), money=True)
    CC(wg.cell(row=r, column=5, value=obs), center=False)
# Texto gerencial
wg.cell(row=9, column=2, value='ANALISIS TIEMPO-COSTO Y RECOMENDACION ESTRATEGICA:').font = sub_font
txt = [
    '1. El proyecto en condiciones normales dura 31 semanas; la ruta critica es B-C-D-E-J-M-N.',
    '2. Para cumplir la meta de 28 semanas basta invertir $10.000.000 (reducir J en 2 y M en 1 semana), por ser',
    '   las actividades de menor costo marginal (Ki) sobre la ruta critica. Es una decision altamente costo-eficiente.',
    '3. Con el presupuesto de $640.000.000 el proyecto puede comprimirse hasta 16 semanas (15 menos que lo normal),',
    '   con un costo de aceleracion de $546.000.000 y un remanente de $94.000.000 que no puede emplearse, pues todas',
    '   las actividades alcanzan su limite tecnico de reduccion (Delta_i). No es posible bajar de 16 semanas.',
    '4. RECOMENDACION: si el objetivo es solo cumplir 28 semanas, aprobar $10.000.000 (mejor relacion costo-beneficio).',
    '   Si la prioridad estrategica es abrir lo antes posible para captar mercado en Ipiales, aprobar hasta $546.000.000',
    '   para inaugurar en 16 semanas; el adelanto de 15 semanas en captacion de clientes y microcreditos justifica la inversion.',
    '5. El enfoque de red (transbordo) garantiza que la solucion es optima: se prioriza el flujo de aceleracion por los',
    '   arcos de menor costo unitario sin violar las precedencias (conservacion de flujo en cada evento).',
]
for i, t in enumerate(txt):
    wg.cell(row=10+i, column=2, value=t).font = Font(size=10)


# ============================================================
# HOJA: Respuestas Caso 2 Escenario 7  (formato exacto)
# ============================================================
wq = wb.create_sheet(SH_RESP)
wq.sheet_view.showGridLines = False
wq.column_dimensions['A'].width = 4
wq.column_dimensions['B'].width = 56
wq.column_dimensions['C'].width = 34
wq.column_dimensions['D'].width = 34
wq.column_dimensions['E'].width = 72
wq.merge_cells('B1:E1')
c = wq['B1']; c.value = 'HOJA DE RESPUESTAS - CASO 2 (ESCENARIO 7)'; c.font = title_font; c.alignment = ctr
for i, h in enumerate(['Pregunta', 'Valores / Resultado', 'Hoja y celda donde se encuentra la solucion', 'Respuesta - Analisis'], 2):
    H(wq.cell(row=2, column=i, value=h))
filas = [
    ('1. Elabore el diagrama de red AON con relaciones de precedencia.',
     'Red AON de 14 actividades (A-N) con nodos y arcos.',
     "Hoja '1. Diagrama AON' (nodos en filas 6-27; tabla base en A38:E52).",
     'Se construyo la red AON: cada actividad es un nodo con [ES|Act(d)|EF]/[LS|Holgura|LF]. Las criticas se resaltan en verde. Las precedencias se muestran como arcos INICIO->...->FIN.'),
    ('2. Modelo de red AON con ES, EF, LS, LF, holgura, ruta critica y Ki, todo formulado.',
     "T = 31 semanas (celda 'Soporte CPM Caso 2'!D2).",
     "Hoja 'Soporte CPM Caso 2', tabla A3:K17 (T en D2).",
     'Todo formulado con MAX/MIN. Recorrido hacia adelante (ES,EF) y hacia atras (LS,LF). Holgura=LS-ES. Ki=(C.acel-C.normal)/(d.normal-d.acel). Si cambian los datos, todo se recalcula automaticamente.'),
    ('3. Actividades criticas y duracion de cada ruta del proyecto.',
     'Criticas: B,C,D,E,J,M,N. Ruta critica = 31 sem. 6 rutas en total.',
     "Hoja '3. Rutas y Act Criticas', A4:H13.",
     'Las actividades con holgura 0 son criticas. Se listan las 6 rutas con su duracion formulada; la mas larga (31 sem) es la critica y define la duracion minima del proyecto.'),
    ('4. Modelo lineal algebraico para acelerar a 28 semanas (variables, FO y restricciones).',
     'Min Z = SUM(Ki*x_i) ; s.a. red + T<=28.',
     "Hoja 'Soporte Modelo PL Caso 2' (modelo completo).",
     'Modelo de red/transbordo: variables x_i (semanas a reducir) y t_i (tiempo de evento). FO minimiza el costo de aceleracion. Restricciones de arco (t_j>=t_i+d_i-x_i), terminacion, meta T<=28, limites y no negatividad.'),
    ('5. Solucion con Solver para acelerar a 28 semanas (perfil y conclusiones).',
     'Z = $10.000.000 ; T = 28 semanas.',
     "Hoja '5. Solver 28 semanas': costo en K19, T en K20.",
     'Solver (Simplex LP) determina reducir J en 2 semanas y M en 1 semana (menor Ki en la ruta critica). El costo minimo de aceleracion es $10.000.000 para cumplir las 28 semanas. Decision costo-eficiente para la Junta.'),
    ('6. Modelo con restriccion presupuestal de $640.000.000 (maxima aceleracion).',
     'T = 16 semanas ; Costo = $546.000.000 ; Remanente = $94.000.000.',
     "Hoja '6. Solver Presupuesto 640M': costo K19, T K20, remanente K22.",
     'Con el presupuesto se acelera al maximo tecnico: 16 semanas. Se usan $546.000.000 y sobran $94.000.000 (no aplicables). Se recomienda a la Junta inaugurar en 16 semanas para captar mercado, dado el alto retorno del adelanto.'),
]
for i, (p, v, h, a) in enumerate(filas):
    r = 3 + i
    wq.row_dimensions[r].height = 86
    CC(wq.cell(row=r, column=2, value=p), center=False)
    CC(wq.cell(row=r, column=3, value=v), center=False)
    CC(wq.cell(row=r, column=4, value=h), center=False)
    CC(wq.cell(row=r, column=5, value=a), center=False)
    if i % 2:
        for col in range(2, 6):
            wq.cell(row=r, column=col).fill = grey_fill

# ============================================================
# REORDENAR Y GUARDAR
# ============================================================
orden = ['PORTADA', SH_RESP, SH_DATA, SH_AON, SH_CPM, SH_RUTA, SH_PL, SH_S5, SH_S6, SH_CONC]
wb._sheets.sort(key=lambda s: orden.index(s.title))
wb.active = 0
wb.save(OUT)
print('OK ->', OUT)
print('Hojas:', wb.sheetnames)
