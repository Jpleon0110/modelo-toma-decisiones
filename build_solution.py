#!/usr/bin/env python3
"""
Build complete Excel solution - Entrega Previa 2 Caso 2
Bancolombia Office Relocation - CPM + Project Crashing
Config: Variation 5 (B->A, D->K, L->N)
Data source: 04_Datos_Caso_2.xlsx ONLY
"""
from collections import deque
from mini_xlsx import (MiniWorkbook, S_DEFAULT, S_HEADER, S_MONEY,
                       S_CRITICAL, S_CRIT_MONEY, S_TITLE, S_SUBTITLE,
                       S_TEXT, S_NODE, S_NODE_CRIT)

OUTPUT = '/projects/sandbox/modelo-toma-decisiones/03_Formato_de_entrega_Caso_2-2_SOLUCION.xlsx'

# ============================================================
# DATA from 04_Datos_Caso_2.xlsx with Variation 5 precedences
# ============================================================
activities = [
    ('A', 'Seleccion Lugar de Oficina de Microcreditos', ['B'], 4, 2, 200000000, 400000000),
    ('B', 'Elaboracion Plan Organizacional y Presupuestal', [], 6, 3, 150000000, 300000000),
    ('C', 'Recursos humanos Requerimientos de Personal', ['B'], 4, 2, 70000000, 140000000),
    ('D', 'Recursos Fisicos Disenos de la oficina', ['A','C'], 5, 3, 12000000, 24000000),
    ('E', 'Recursos Fisicos Construccion de interiores', ['D'], 9, 4, 25000000, 50000000),
    ('F', 'Rec humanos Seleccionar Personal a transferir', ['C'], 3, 2, 12000000, 24000000),
    ('G', 'Recursos humanos Contratar nuevos empleados', ['F'], 5, 3, 15000000, 30000000),
    ('H', 'Sistemas Asignar Claves', ['F'], 3, 2, 3000000, 6000000),
    ('I', 'Tesoreria Apartar recursos segun presupuesto', ['B'], 6, 3, 12000000, 24000000),
    ('J', 'Recursos humanos Capacitar nuevo personal', ['E','G'], 4, 2, 8000000, 16000000),
    ('K', 'Recursos Fisicos Elaboracion de publicidad', ['I','D'], 2, 1, 25000000, 50000000),
    ('L', 'Recursos Fisicos Llevar publicidad a medios', ['K'], 3, 2, 12000000, 24000000),
    ('M', 'Asignacion de responsabilidades', ['J'], 2, 1, 2000000, 4000000),
    ('N', 'Inauguracion nueva oficina', ['M','H','L'], 1, 1, 16000000, 32000000),
]

act_names = [a[0] for a in activities]
act_idx = {a[0]: i for i, a in enumerate(activities)}
n = len(activities)


# ============================================================
# CPM ENGINE
# ============================================================
def cpm(acts, x=None):
    nn = len(acts)
    idx = {a[0]: i for i, a in enumerate(acts)}
    if x is None: x = [0]*nn
    adj = [[] for _ in range(nn)]
    indeg = [0]*nn
    for i, a in enumerate(acts):
        for p in a[2]:
            adj[idx[p]].append(i)
            indeg[i] += 1
    q = deque(i for i in range(nn) if indeg[i]==0)
    topo = []
    while q:
        nd = q.popleft(); topo.append(nd)
        for s in adj[nd]:
            indeg[s] -= 1
            if indeg[s]==0: q.append(s)
    d = [acts[i][3]-x[i] for i in range(nn)]
    ES=[0]*nn; EF=[0]*nn
    for i in topo:
        if acts[i][2]: ES[i]=max(EF[idx[p]] for p in acts[i][2])
        EF[i]=ES[i]+d[i]
    T=max(EF)
    LF=[T]*nn; LS=[0]*nn
    for i in reversed(topo):
        if adj[i]: LF[i]=min(LS[j] for j in adj[i])
        else: LF[i]=T
        LS[i]=LF[i]-d[i]
    H=[LS[i]-ES[i] for i in range(nn)]
    cr=[h==0 for h in H]
    return T,ES,EF,LS,LF,H,cr,d,adj

# Compute Ki, Delta
Ki=[]; Delta=[]
for a in activities:
    dn,dc,cn,cc = a[3],a[4],a[5],a[6]
    delta=dn-dc; Delta.append(delta)
    Ki.append((cc-cn)/delta if delta>0 else 0)

# Base CPM
Tb,ESb,EFb,LSb,LFb,Hb,CRb,Db,ADJ = cpm(activities)
# Scenario 5
x5=[0]*n; x5[act_idx['M']]=1; x5[act_idx['J']]=2
T5,ES5,EF5,LS5,LF5,H5,CR5,D5,_ = cpm(activities,x5)
C5=sum(Ki[i]*x5[i] for i in range(n))
# Scenario 6
x6=[Delta[i] for i in range(n)]
T6,ES6,EF6,LS6,LF6,H6,CR6,D6,_ = cpm(activities,x6)
C6=sum(Ki[i]*x6[i] for i in range(n))
BUD=640000000; REM6=BUD-C6

# Routes
routes=[
    ['B','A','D','E','J','M','N'],
    ['B','A','D','K','L','N'],
    ['B','C','D','E','J','M','N'],
    ['B','C','D','K','L','N'],
    ['B','C','F','G','J','M','N'],
    ['B','C','F','H','N'],
    ['B','I','K','L','N'],
]
rdur=[sum(Db[act_idx[a]] for a in r) for r in routes]


# ============================================================
# BUILD EXCEL
# ============================================================
wb = MiniWorkbook(OUTPUT)

# --- SHEET 1: PORTADA ---
ws = wb.add_worksheet('PORTADA')
for c in range(9): ws.set_column(c, 14)
ws.merge_range(2,0,3,8,'POLITECNICO GRANCOLOMBIANO - Modelos de Toma de Decisiones',S_TITLE)
ws.merge_range(5,0,6,8,'ENTREGA PREVIA 2 - SEMANA 7\nCASO 2: TRASLADO OFICINA BANCOLOMBIA A IPIALES',S_SUBTITLE)
ws.merge_range(8,0,8,8,'Unidad 3: Aplicaciones de PL, Modelo de Transbordo y Analisis de Sensibilidad',S_TEXT)
ws.write(10,0,'INTEGRANTES:',S_SUBTITLE)
names_list = ['Diana Caterine Forero Arciniegas','Maria Teresa Acosta Trujillo',
              'Juan Pablo Leon Quiroga','Brigitte Alexandra Aragon','Jenny Fernanda Guarin Alvarez']
for i,nm in enumerate(names_list): ws.write(11+i,0,nm,S_TEXT)
ws.write(17,0,'DOCENTE: Nathalia Meneses Goyes',S_TEXT)
ws.write(18,0,'ASIGNATURA: Modelos de Toma de Decisiones | 2025-1',S_TEXT)


# --- SHEET 2: DATOS ---
ws = wb.add_worksheet('DATOS CASO 2')
ws.set_column(0,10); ws.set_column(1,52); ws.set_column(2,14)
for c in range(3,7): ws.set_column(c,18)
ws.merge_range(0,0,0,6,'DATOS BASE - CASO 2 (Fuente: 04 Datos Caso 2.xlsx)',S_TITLE)
ws.merge_range(1,0,1,6,'Configuracion: B->A, D->K, L->N (precedencias justificadas tecnicamente)',S_TEXT)
dh=['ACT','DESCRIPCION','PREDECESORES','d NORMAL (sem)','d ACELERADO','COSTO NORMAL','COSTO ACELERADO']
for c,h in enumerate(dh): ws.write(3,c,h,S_HEADER)
for i,a in enumerate(activities):
    r=i+4
    ws.write(r,0,a[0],S_DEFAULT); ws.write(r,1,a[1],S_DEFAULT)
    ws.write(r,2,','.join(a[2]) if a[2] else '-',S_DEFAULT)
    ws.write(r,3,a[3],S_DEFAULT); ws.write(r,4,a[4],S_DEFAULT)
    ws.write(r,5,a[5],S_MONEY); ws.write(r,6,a[6],S_MONEY)
# Justification
r0=n+6
ws.write(r0,0,'JUSTIFICACION DE PRECEDENCIAS MODIFICADAS:',S_SUBTITLE)
ws.write(r0+1,0,'B->A: El plan organizacional define requisitos del lugar antes de buscarlo',S_TEXT)
ws.write(r0+2,0,'D->K: La publicidad requiere los disenos aprobados de la oficina',S_TEXT)
ws.write(r0+3,0,'L->N: La inauguracion necesita que la publicidad ya este en medios',S_TEXT)


# --- SHEET 3: RED AON ---
ws = wb.add_worksheet('RED AON')
for c in range(42): ws.set_column(c,5)
ws.merge_range(0,0,0,41,'1. DIAGRAMA DE RED AON - Traslado Oficina Bancolombia Ipiales',S_TITLE)
ws.merge_range(1,0,1,41,'Nodo: [ES | Act(d) | EF] / [LS | H | LF] | Verde=Critica | Azul=No critica',S_TEXT)
# Node positions
npos={'B':(5,1),'A':(5,7),'C':(10,7),'I':(15,7),'D':(8,13),'F':(13,13),
      'E':(8,19),'G':(13,19),'H':(17,19),'K':(15,19),'J':(10,25),
      'L':(15,25),'M':(10,31),'N':(10,37)}
for i,a in enumerate(activities):
    nm=a[0]
    if nm not in npos: continue
    r,c=npos[nm]
    st=S_NODE_CRIT if CRb[i] else S_NODE
    ws.write(r,c,ESb[i],st); ws.write(r,c+1,f'{nm}({a[3]})',st); ws.write(r,c+2,EFb[i],st)
    ws.write(r+1,c,LSb[i],st); ws.write(r+1,c+1,Hb[i],st); ws.write(r+1,c+2,LFb[i],st)
# Legend
ws.write(21,0,'RUTAS CRITICAS (T=31 sem):',S_SUBTITLE)
ws.write(22,0,'B(6)->A(4)->D(5)->E(9)->J(4)->M(2)->N(1) = 31',S_TEXT)
ws.write(23,0,'B(6)->C(4)->D(5)->E(9)->J(4)->M(2)->N(1) = 31',S_TEXT)
ws.write(24,0,'Nota: A y C son paralelas (ambas 4 sem), generando 2 RC simultaneas',S_TEXT)


# --- SHEET 4: CPM y Ki ---
ws = wb.add_worksheet('CPM y Ki')
ws.set_column(0,5); ws.set_column(1,44)
for c in range(2,13): ws.set_column(c,14)
ws.merge_range(0,0,0,12,'2. CPM: ES, EF, LS, LF, HOLGURA, RUTA CRITICA y Ki',S_TITLE)
ws.write(1,0,f'T = {Tb} semanas | Criticas: B,A,C,D,E,J,M,N',S_SUBTITLE)
ch=['Act','Descripcion','d','d_min','Delta','ES','EF','LS','LF','Holgura','Critica?','Ki ($/sem)','Formula Ki']
for c,h in enumerate(ch): ws.write(2,c,h,S_HEADER)
for i,a in enumerate(activities):
    r=i+3; ic=CRb[i]
    sf=S_CRITICAL if ic else S_DEFAULT
    sm=S_CRIT_MONEY if ic else S_MONEY
    ws.write(r,0,a[0],sf); ws.write(r,1,a[1],sf)
    ws.write(r,2,a[3],sf); ws.write(r,3,a[4],sf); ws.write(r,4,Delta[i],sf)
    ws.write(r,5,ESb[i],sf); ws.write(r,6,EFb[i],sf)
    ws.write(r,7,LSb[i],sf); ws.write(r,8,LFb[i],sf)
    ws.write(r,9,Hb[i],sf); ws.write(r,10,'SI' if ic else 'No',sf)
    ws.write(r,11,Ki[i] if Ki[i]>0 else 'N/A',sm if Ki[i]>0 else sf)
    fki=f'=({a[6]:,}-{a[5]:,})/({a[3]}-{a[4]})' if Delta[i]>0 else 'N/A'
    ws.write(r,12,fki,sf)
# Formulas
rf=n+5
ws.write(rf,0,'FORMULAS (Lecturas 3-4):',S_SUBTITLE)
flist=['ES(i) = MAX{EF(j)} j=predecesor | ES(inicio)=0',
       'EF(i) = ES(i) + d(i)',
       'LF(i) = MIN{LS(j)} j=sucesor | LF(terminal)=T',
       'LS(i) = LF(i) - d(i)',
       'H(i) = LS(i) - ES(i) => Si H=0: Critica',
       'Ki = (C_acelerado - C_normal)/(d_normal - d_acelerado)']
for j,f in enumerate(flist): ws.write(rf+1+j,0,f,S_TEXT)


# --- SHEET 5: RUTAS ---
ws = wb.add_worksheet('RUTAS DEL PROYECTO')
ws.set_column(0,5)
for c in range(1,8): ws.set_column(c,14)
ws.merge_range(0,0,0,7,'3. ACTIVIDADES CRITICAS Y DURACION DE CADA RUTA',S_TITLE)
ws.write(2,0,'RUTAS CRITICAS:',S_SUBTITLE)
ws.write(3,0,'1) B->A->D->E->J->M->N = 31 sem',S_CRITICAL)
ws.write(4,0,'2) B->C->D->E->J->M->N = 31 sem',S_CRITICAL)
ws.write(6,0,'TODAS LAS RUTAS:',S_SUBTITLE)
rh=['#','Ruta','','','','','Duracion','Critica?']
for c,h in enumerate(rh): ws.write(7,c,h,S_HEADER)
for i,(rt,dur) in enumerate(zip(routes,rdur)):
    r=8+i; isc=(dur==Tb)
    sf=S_CRITICAL if isc else S_DEFAULT
    ws.write(r,0,i+1,sf)
    ws.merge_range(r,1,r,5,'->'.join(rt),sf)
    ws.write(r,6,dur,sf)
    ws.write(r,7,'SI' if isc else 'No',sf)
ws.write(16,0,'ANALISIS:',S_SUBTITLE)
ws.write(17,0,'Existen 2 rutas criticas que comparten B,D,E,J,M,N. Para reducir T',S_TEXT)
ws.write(18,0,'se debe actuar SOLO sobre actividades comunes a ambas rutas criticas.',S_TEXT)
ws.write(19,0,'Reducir solo A o solo C no reduce T (la otra ruta mantiene 31 sem).',S_TEXT)


# --- SHEET 6: MODELO LINEAL ---
ws = wb.add_worksheet('MODELO LINEAL')
ws.set_column(0,90)
for c in range(1,7): ws.set_column(c,16)
ws.write(0,0,'4. MODELO LINEAL ALGEBRAICO - ACELERACION DEL PROYECTO',S_TITLE)
ws.write(2,0,'VARIABLES DE DECISION:',S_SUBTITLE)
ws.write(3,0,'xi = semanas a reducir en actividad i (i=A..N) | Unidad: semanas | 0 <= xi <= Delta_i',S_TEXT)
ws.write(4,0,'ti = tiempo de inicio de actividad i desde inicio proyecto | Unidad: semanas | ti >= 0',S_TEXT)
ws.write(5,0,'T  = duracion total del proyecto | Unidad: semanas | T >= 0',S_TEXT)
ws.write(7,0,'FUNCION OBJETIVO - ESC. 5 (min costo):',S_SUBTITLE)
ws.write(8,0,'min Z = 100M*xA + 50M*xB + 35M*xC + 6M*xD + 5M*xE + 12M*xF + 7.5M*xG + 3M*xH + 4M*xI + 4M*xJ + 25M*xK + 12M*xL + 2M*xM',S_TEXT)
ws.write(10,0,'FUNCION OBJETIVO - ESC. 6 (min tiempo):',S_SUBTITLE)
ws.write(11,0,'min T',S_TEXT)
ws.write(13,0,'RESTRICCIONES DE PRECEDENCIA (t_j >= t_i + d_i - x_i):',S_SUBTITLE)
precs=['tA >= tB + 6 - xB  (B->A)','tC >= tB + 6 - xB  (B->C)','tI >= tB + 6 - xB  (B->I)',
       'tD >= tA + 4 - xA  (A->D)','tD >= tC + 4 - xC  (C->D)','tF >= tC + 4 - xC  (C->F)',
       'tE >= tD + 5 - xD  (D->E)','tK >= tD + 5 - xD  (D->K)',
       'tG >= tF + 3 - xF  (F->G)','tH >= tF + 3 - xF  (F->H)',
       'tJ >= tE + 9 - xE  (E->J)','tJ >= tG + 5 - xG  (G->J)',
       'tK >= tI + 6 - xI  (I->K)','tL >= tK + 2 - xK  (K->L)',
       'tM >= tJ + 4 - xJ  (J->M)','tN >= tM + 2 - xM  (M->N)',
       'tN >= tH + 3 - xH  (H->N)','tN >= tL + 3 - xL  (L->N)']
for j,p in enumerate(precs): ws.write(14+j,0,p,S_TEXT)
rr=14+len(precs)+1
ws.write(rr,0,'DURACION TOTAL: T >= tN + 1 (N es terminal, dN=1, xN=0)',S_TEXT)
ws.write(rr+1,0,'META ESC.5: T <= 28',S_TEXT)
ws.write(rr+2,0,'PRESUPUESTO ESC.6: Sum(Ki*xi) <= 640.000.000',S_TEXT)
ws.write(rr+4,0,'LIMITES: 0<=xA<=2, 0<=xB<=3, 0<=xC<=2, 0<=xD<=2, 0<=xE<=5, 0<=xF<=1, 0<=xG<=2, 0<=xH<=1, 0<=xI<=3, 0<=xJ<=2, 0<=xK<=1, 0<=xL<=1, 0<=xM<=1, xN=0',S_TEXT)
ws.write(rr+5,0,'NO NEGATIVIDAD: ti >= 0, T >= 0',S_TEXT)
ws.write(rr+7,0,f'TOTAL: 29 variables (14 xi + 14 ti + T) | 34 restricciones | Metodo: Simplex LP',S_SUBTITLE)


# --- SHEET 7: SOLVER Semana 28 ---
ws = wb.add_worksheet('SOLVER Semana 28')
ws.set_column(0,5); ws.set_column(1,44)
for c in range(2,11): ws.set_column(c,14)
ws.merge_range(0,0,0,10,'5. SOLVER - ACELERACION A SEMANA 28 (min costo)',S_TITLE)
ws.write(1,0,f'RESULTADO: T={T5} sem | Z*=${int(C5):,} | Reduccion: {Tb-T5} sem',S_SUBTITLE)
sh=['Act','Descripcion','d_i','d_min','Delta','Ki','xi','d_eff','ES','EF','Costo xi*Ki']
for c,h in enumerate(sh): ws.write(3,c,h,S_HEADER)
for i,a in enumerate(activities):
    r=i+4; ic=CR5[i]
    sf=S_CRITICAL if ic else S_DEFAULT; sm=S_CRIT_MONEY if ic else S_MONEY
    ws.write(r,0,a[0],sf); ws.write(r,1,a[1],sf)
    ws.write(r,2,a[3],sf); ws.write(r,3,a[4],sf); ws.write(r,4,Delta[i],sf)
    ws.write(r,5,Ki[i] if Ki[i]>0 else 0,sm)
    ws.write(r,6,x5[i],sf); ws.write(r,7,D5[i],sf)
    ws.write(r,8,ES5[i],sf); ws.write(r,9,EF5[i],sf)
    ws.write(r,10,Ki[i]*x5[i],sm)
rs=n+5
ws.write(rs,0,'COSTO TOTAL (Z*):',S_SUBTITLE); ws.write(rs,10,C5,S_MONEY)
ws.write(rs+1,0,'DURACION (T):',S_SUBTITLE); ws.write(rs+1,10,T5,S_DEFAULT)
ws.write(rs+3,0,'CONFIG SOLVER:',S_SUBTITLE)
scfg=['Objetivo: MIN celda Z (=SUMAPRODUCTO de Ki*xi)',
      'Variables: celdas xi (14 celdas)',
      'Restricciones: precedencias + T<=28 + 0<=xi<=Delta + ti>=0',
      'Metodo: Simplex LP | Asumir no negatividad: SI',
      'PERFIL: Se reducen M(1 sem, $2M) y J(2 sem, $8M) = actividades criticas de menor Ki']
for j,s in enumerate(scfg): ws.write(rs+4+j,0,s,S_TEXT)
# Conclusion
rc=rs+11
ws.write(rc,0,'CONCLUSION JUNTA DIRECTIVA:',S_SUBTITLE)
ws.write(rc+1,0,f'Costo minimo para T=28: ${int(C5):,}. Se reducen solo M y J (las mas economicas',S_TEXT)
ws.write(rc+2,0,f'en ruta critica). No se tocan B($50M/sem) ni A($100M/sem). Inversion justificada',S_TEXT)
ws.write(rc+3,0,f'por apertura anticipada que genera captacion temprana de clientes.',S_TEXT)


# --- SHEET 8: SOLVER Presupuesto 640M ---
ws = wb.add_worksheet('SOLVER Presupuesto 640M')
ws.set_column(0,5); ws.set_column(1,44)
for c in range(2,11): ws.set_column(c,14)
ws.merge_range(0,0,0,10,'6. SOLVER - MAX ACELERACION | PRESUPUESTO <= $640.000.000',S_TITLE)
ws.write(1,0,f'RESULTADO: T={T6} sem | Costo=${int(C6):,} | Remanente=${int(REM6):,}',S_SUBTITLE)
for c,h in enumerate(sh): ws.write(3,c,h,S_HEADER)
for i,a in enumerate(activities):
    r=i+4; ic=CR6[i]
    sf=S_CRITICAL if ic else S_DEFAULT; sm=S_CRIT_MONEY if ic else S_MONEY
    ws.write(r,0,a[0],sf); ws.write(r,1,a[1],sf)
    ws.write(r,2,a[3],sf); ws.write(r,3,a[4],sf); ws.write(r,4,Delta[i],sf)
    ws.write(r,5,Ki[i] if Ki[i]>0 else 0,sm)
    ws.write(r,6,x6[i],sf); ws.write(r,7,D6[i],sf)
    ws.write(r,8,ES6[i],sf); ws.write(r,9,EF6[i],sf)
    ws.write(r,10,Ki[i]*x6[i],sm)
rs6=n+5
ws.write(rs6,0,'COSTO TOTAL:',S_SUBTITLE); ws.write(rs6,10,C6,S_MONEY)
ws.write(rs6+1,0,'DURACION MINIMA (T*):',S_SUBTITLE); ws.write(rs6+1,10,T6,S_DEFAULT)
ws.write(rs6+2,0,'PRESUPUESTO:',S_SUBTITLE); ws.write(rs6+2,10,BUD,S_MONEY)
ws.write(rs6+3,0,'REMANENTE:',S_SUBTITLE); ws.write(rs6+3,10,REM6,S_MONEY)
ws.write(rs6+4,0,'REDUCCION:',S_SUBTITLE); ws.write(rs6+4,10,f'{Tb-T6} semanas',S_DEFAULT)
ws.write(rs6+6,0,'CONFIG SOLVER:',S_SUBTITLE)
scfg6=['Objetivo: MIN celda T (duracion)',
       'Variables: celdas xi (14)',
       'Restricciones: precedencias + Sum(Ki*xi)<=640M + 0<=xi<=Delta + ti>=0',
       'Metodo: Simplex LP',
       'RESULTADO: Todas las actividades al maximo (costo total $546M < $640M presupuesto)']
for j,s in enumerate(scfg6): ws.write(rs6+7+j,0,s,S_TEXT)
rc6=rs6+14
ws.write(rc6,0,'RECOMENDACION JUNTA DIRECTIVA:',S_SUBTITLE)
ws.write(rc6+1,0,f'Con $640M se logra T={T6} sem (reduccion {Tb-T6} sem). Costo real: ${int(C6):,}.',S_TEXT)
ws.write(rc6+2,0,f'Remanente ${int(REM6):,} sin uso posible (todas al maximo). Se recomienda',S_TEXT)
ws.write(rc6+3,0,f'evaluar aceleracion intermedia (ej: T=22-25 sem) para equilibrar costo/beneficio.',S_TEXT)
ws.write(rc6+4,0,f'La apertura {Tb-T6} sem antes permite captacion anticipada de mercado en Ipiales.',S_TEXT)


# --- SHEET 9: TRANSPORTE/TRANSBORDO ---
ws = wb.add_worksheet('TRANSPORTE TRANSBORDO')
ws.set_column(0,80)
for c in range(1,7): ws.set_column(c,14)
ws.write(0,0,'7. ENFOQUE TRANSPORTE Y TRANSBORDO (Lecturas 5 y 6)',S_TITLE)
ws.write(2,0,'INTERPRETACION COMO RED DE FLUJO:',S_SUBTITLE)
tt=['El problema de aceleracion se interpreta como modelo de transporte/transbordo:',
    '',
    'ESTRUCTURA DE RED:',
    '  ORIGEN (Fuente): Inicio proyecto (sem 0) - produce "tiempo disponible para reducir"',
    '  TRANSBORDO: Cada actividad i = nodo intermedio que transfiere reduccion',
    '  DESTINO (Sumidero): Fin proyecto (sem T) - absorbe la reduccion lograda',
    '',
    'ARCOS Y COSTOS:',
    '  Cada actividad critica es un arco con:',
    '    Costo unitario = Ki (costo por semana reducida)',
    '    Capacidad inferior = 0',
    '    Capacidad superior = Delta_i (max reduccion)',
    '',
    'ANALOGIA TRANSPORTE (Lectura 5):',
    '  "Origenes" = actividades criticas que pueden reducir tiempo',
    '  "Destino" = meta de reduccion (3 sem en Esc.5, max en Esc.6)',
    '  Solucion = asignar "oferta" (reduccion) al menor costo -> Metodo Costo Minimo',
    '',
    'TABLA DE ASIGNACION OPTIMA (Esc.5 - Metodo Costo Minimo):',]
for j,t in enumerate(tt): ws.write(3+j,0,t,S_TEXT)
# Transport table
rtt=3+len(tt)+1
tth=['Actividad','Ki ($/sem)','Delta_i','xi Esc.5','xi Esc.6','Costo Esc.5']
for c,h in enumerate(tth): ws.write(rtt,c,h,S_HEADER)
crit_with_ki=[(i,act_names[i]) for i in range(n) if CRb[i] and Ki[i]>0]
for j,(i,nm) in enumerate(crit_with_ki):
    r=rtt+1+j
    ws.write(r,0,nm,S_DEFAULT); ws.write(r,1,Ki[i],S_MONEY)
    ws.write(r,2,Delta[i],S_DEFAULT); ws.write(r,3,x5[i],S_DEFAULT)
    ws.write(r,4,x6[i],S_DEFAULT); ws.write(r,5,Ki[i]*x5[i],S_MONEY)
rtt2=rtt+1+len(crit_with_ki)+1
ws.write(rtt2,0,'BALANCE TRANSBORDO:',S_SUBTITLE)
ws.write(rtt2+1,0,f'Oferta total (ruta critica): Sum(Delta_i criticas) = {sum(Delta[i] for i in range(n) if CRb[i])} sem',S_TEXT)
ws.write(rtt2+2,0,f'Demanda Esc.5: {Tb-T5} sem | Demanda Esc.6: max posible = {Tb-T6} sem',S_TEXT)
ws.write(rtt2+3,0,'Solucion optima: asignar primero a arcos de menor Ki (M=$2M, J=$4M, E=$5M...)',S_TEXT)


# --- SHEET 10: RESPUESTAS ---
ws = wb.add_worksheet('Respuestas Caso 2 Escenario 7')
ws.set_column(0,5); ws.set_column(1,62); ws.set_column(2,42)
ws.set_column(3,35); ws.set_column(4,80)
ws.merge_range(0,0,0,4,'HOJA DE RESPUESTAS - CASO 2 ESCENARIO 7',S_TITLE)
rh2=['#','Pregunta','Valores/Resultados','Hoja y Celda','Respuesta-Analisis']
for c,h in enumerate(rh2): ws.write(1,c,h,S_HEADER)
resps=[
    ('1','Diagrama de red AON con precedencias',
     'Red AON 14 actividades\nConfig: B->A, D->K, L->N\n2 rutas criticas',
     'RED AON',
     'Diagrama con 14 nodos. Configuracion genera 2 RC paralelas: B-A-D-E-J-M-N y B-C-D-E-J-M-N (31 sem).'),
    ('2','Modelo AON: ES, EF, LS, LF, Holgura, RC, Ki',
     f'T={Tb} sem | 8 act. criticas\nKi min critico: M($2M/sem)',
     'CPM y Ki (A3:M17)',
     f'Calculados ES,EF,LS,LF,H,Ki para 14 act. T={Tb}. Criticas: B,A,C,D,E,J,M,N (H=0).'),
    ('3','Actividades criticas y duracion de cada ruta',
     f'7 rutas | 2 criticas (31 sem)\nSegmento comun: D-E-J-M-N',
     'RUTAS DEL PROYECTO (A3:H15)',
     '7 rutas. 2 criticas paralelas comparten B,D,E,J,M,N. Para reducir T: actuar en comunes.'),
    ('4','Modelo lineal algebraico para T<=28',
     '29 variables | 34 restricciones\nmin Z = Sum(Ki*xi)',
     'MODELO LINEAL',
     'Modelo PL con xi,ti,T. 18 restricciones precedencia + limites + meta. Simplex LP.'),
    ('5','Solver: acelerar a 28 semanas',
     f'Z*=${int(C5):,}\nxM=1, xJ=2 | T={T5}',
     'SOLVER Semana 28 (K19-K20)',
     f'Costo min ${int(C5):,}. Reducir M(1sem) y J(2sem): las de menor Ki en segmento critico comun.'),
    ('6','Solver: max aceleracion con ppto $640M',
     f'T*={T6} sem | Costo=${int(C6):,}\nRemanente=${int(REM6):,}',
     'SOLVER Presupuesto 640M (K19-K21)',
     f'T={T6} sem. Todo al max. Costo ${int(C6):,} < $640M. Remanente ${int(REM6):,} sin uso.'),
]
for j,(num,preg,val,hoja,resp) in enumerate(resps):
    r=2+j
    ws.write(r,0,num,S_DEFAULT); ws.write(r,1,preg,S_DEFAULT)
    ws.write(r,2,val,S_DEFAULT); ws.write(r,3,hoja,S_DEFAULT)
    ws.write(r,4,resp,S_DEFAULT)


# --- SHEET 11: ANALISIS ---
ws = wb.add_worksheet('ANALISIS')
ws.set_column(0,100)
ws.write(0,0,'ANALISIS EJECUTIVO - CASO 2: TRASLADO OFICINA BANCOLOMBIA IPIALES',S_TITLE)
ws.write(2,0,'1. CONTEXTO',S_SUBTITLE)
ws.write(3,0,'Bancolombia planea abrir oficina de microcreditos en Ipiales. 14 actividades.',S_TEXT)
ws.write(4,0,'Configuracion: plan antes de ubicacion (B->A), diseno antes de publicidad (D->K),',S_TEXT)
ws.write(5,0,'publicidad antes de inaugurar (L->N). Genera 2 rutas criticas paralelas.',S_TEXT)
ws.write(7,0,'2. RESULTADOS',S_SUBTITLE)
res_lines=[f'T normal: {Tb} semanas | 7 rutas | 2 criticas paralelas | 8 actividades criticas',
           f'Esc.5 (T<=28): Costo min ${int(C5):,} reduciendo M(1) y J(2)',
           f'Esc.6 (ppto $640M): T min={T6} sem, costo ${int(C6):,}, remanente ${int(REM6):,}']
for j,l in enumerate(res_lines): ws.write(8+j,0,l,S_TEXT)
ws.write(12,0,'3. ANALISIS FINANCIERO',S_SUBTITLE)
fin_lines=[f'Esc.5: Inversion ${int(C5):,} = 1.6% del ppto. Apertura 3 sem antes.',
           f'  ROI: Si operacion genera >$3.3M/sem -> se recupera en 1a semana adicional.',
           f'Esc.6: Inversion ${int(C6):,} = 85.3% del ppto. Apertura {Tb-T6} sem antes.',
           f'  Remanente ${int(REM6):,} disponible para contingencias de arranque.',
           f'  Riesgo: aceleracion extrema puede afectar calidad. Evaluar intermedio.']
for j,l in enumerate(fin_lines): ws.write(13+j,0,l,S_TEXT)
ws.write(19,0,'4. SENSIBILIDAD',S_SUBTITLE)
sen_lines=['2 rutas criticas -> mayor riesgo que proyecto con 1 sola RC.',
           'Actividad E (9 sem, Delta=5) es cuello de botella operativo.',
           'Si ruta B-C-F-G-J-M-N (25 sem) se acercara a T por retrasos en F o G,',
           'estas se volverian criticas requiriendo atencion adicional.']
for j,l in enumerate(sen_lines): ws.write(20+j,0,l,S_TEXT)
ws.write(25,0,'5. TRANSPORTE/TRANSBORDO (Lecturas 5 y 6)',S_SUBTITLE)
tr_lines=['Problema modelado como red de flujo: nodos = actividades, arcos = precedencias.',
          'Costo unitario por arco = Ki. Solucion optima por metodo costo minimo.',
          'Asignacion: M($2M,cap=1) -> J($4M,cap=2) -> total 3 sem a $10M (Esc.5).',
          'Estructura: Origen(inicio) -> Transbordo(actividades) -> Destino(fin proyecto).']
for j,l in enumerate(tr_lines): ws.write(26+j,0,l,S_TEXT)
ws.write(31,0,'6. RECOMENDACION ESTRATEGICA',S_SUBTITLE)
ws.write(32,0,f'Se recomienda aprobar aceleracion a {T5} sem (${int(C5):,}). Mejor relacion costo-beneficio.',S_TEXT)
ws.write(33,0,'La aceleracion maxima ($546M) es viable pero arriesga calidad por compresion extrema.',S_TEXT)
ws.write(34,0,'Estrategia incremental: primero a 28 sem, luego evaluar si mercado justifica mas.',S_TEXT)
ws.write(36,0,'7. METODOLOGIA',S_SUBTITLE)
met_lines=['CPM (Lecturas 3-4): ES, EF, LS, LF, holgura, ruta critica',
           'PL y Solver (Simplex LP): formulacion algebraica + resolucion computacional',
           'Transporte (Lectura 5): analogia costo minimo para asignar reduccion',
           'Transbordo (Lectura 6): red de flujo con nodos intermedios']
for j,l in enumerate(met_lines): ws.write(37+j,0,l,S_TEXT)


# --- SHEET 12: FORMULACION SOLVER (Excel setup) ---
ws = wb.add_worksheet('FORMULACION SOLVER')
ws.set_column(0,12)
for c in range(1,11): ws.set_column(c,14)
ws.merge_range(0,0,0,10,'FORMULACION PARA SOLVER EN EXCEL',S_TITLE)
ws.write(1,0,'Tabla de calculo lista para configurar Solver',S_TEXT)
# Solver table
sth=['Act','d_i','d_min','Delta','Ki','xi (var)','d_eff=d-xi','ti (var)','EF=ti+d_eff','Costo=Ki*xi','Holgura']
for c,h in enumerate(sth): ws.write(3,c,h,S_HEADER)
for i,a in enumerate(activities):
    r=i+4
    ws.write(r,0,a[0],S_DEFAULT); ws.write(r,1,a[3],S_DEFAULT)
    ws.write(r,2,a[4],S_DEFAULT); ws.write(r,3,Delta[i],S_DEFAULT)
    ws.write(r,4,Ki[i],S_MONEY); ws.write(r,5,x5[i],S_DEFAULT)
    ws.write(r,6,D5[i],S_DEFAULT); ws.write(r,7,ES5[i],S_DEFAULT)
    ws.write(r,8,EF5[i],S_DEFAULT); ws.write(r,9,Ki[i]*x5[i],S_MONEY)
    ws.write(r,10,H5[i],S_DEFAULT)
rt=n+5
ws.write(rt,0,'Z (FO):',S_SUBTITLE); ws.write(rt,9,C5,S_MONEY)
ws.write(rt+1,0,'T:',S_SUBTITLE); ws.write(rt+1,8,T5,S_DEFAULT)
ws.write(rt+3,0,'FORMULAS EXCEL (ejemplo fila D, fila 7):',S_SUBTITLE)
ef=['F7 (xi): VARIABLE SOLVER (0<=F7<=E7)',
    'G7 (d_eff): =B7-F7',
    'H7 (ti=ES): =MAX(I5,I6) [MAX de EF predecesores A,C]',
    'I7 (EF): =H7+G7',
    'J7 (costo): =E7*F7',
    'K7 (holgura): =LS7-H7',
    'Celda T: =MAX(I17)+1 [EF(N), terminal]',
    'Celda Z: =SUMAPRODUCTO($E$4:$E$17,$F$4:$F$17)']
for j,f in enumerate(ef): ws.write(rt+4+j,0,f,S_TEXT)

# ============================================================
# CLOSE
# ============================================================
wb.close()
print("="*60)
print("ARCHIVO CREADO EXITOSAMENTE")
print("="*60)
print(f"Ruta: {OUTPUT}")
print(f"Hojas: {len(wb.sheets)}")
for i,s in enumerate(wb.sheets): print(f"  {i+1}. {s.name}")
print(f"\nT normal: {Tb} | Esc.5: T={T5},Z=${int(C5):,} | Esc.6: T={T6},Z=${int(C6):,}")
