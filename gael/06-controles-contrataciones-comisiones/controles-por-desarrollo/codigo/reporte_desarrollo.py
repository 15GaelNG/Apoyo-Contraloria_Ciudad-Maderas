# REPORTE MENSUAL por desarrollo con el formato del especialista (CONTRATADOS y COMISIONES por sede, habitacional / comercial)
# y comparación contra el reporte que ella entregó y contra su control (lote por lote).
#   python reporte_desarrollo.py CMCQRO 2026-09
import sys, os, re, json, glob, unicodedata, warnings
warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment

MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']
M3 = {m[:3]: i + 1 for i, m in enumerate(MESES)}

def norm(s):
    if s is None or (isinstance(s, float) and pd.isna(s)): return ''
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper()
    return ' '.join(s.replace('\n', ' ').split())

def uso_de_lote(lote):
    """La 4.a letra de la clave del clúster indica el uso: H = habitacional; C, G, V… = comercial."""
    l = str(lote).upper()
    if '-COM' in l: return 'COMERCIAL'
    m = re.match(r'^[A-Z0-9]+-([A-Z0-9]{3,5})-', l)
    if m and not m.group(1).endswith('H'): return 'COMERCIAL'
    return 'HABITACIONAL'

def clave(texto):
    """Clave para emparejar una validación con la columna del control o del reporte: (tipo, día)."""
    n = norm(texto)
    n = re.sub(r'^(SUMA|CUENTA) DE ', '', n)
    if 'RESGUARDO' in n or 'RESGUADO' in n: t = 'RESGUARDO CASAS' if 'CASAS' in n else 'RESGUARDO'
    elif 'WOOD CITY' in n and 'CASAS' in n: t = 'CASAS PREMIUM WOOD CITY'
    elif 'WOOD CITY' in n: t = 'WOOD CITY'
    elif 'UPGRADE' in n: t = 'UPGRADE'
    elif 'CASAS PREMIUM' in n: t = 'CASAS PREMIUM'
    elif 'REWARDS' in n: t = 'MADERAS REWARDS'
    elif 'GASTON' in n: t = 'GASTON JURY'
    elif 'REESTRUCTURA' in n: t = 'REESTRUCTURA'
    elif 'INTERNOMEX' in n: t = 'INTERNOMEX'
    else: t = 'OTRA'
    if 'EXTEM' in n: t += ' EXTEMPORANEA'
    if t.startswith('RESGUARDO'): return (t, 0)
    sin_anio = re.sub(r'\b(19|20)\d{2}\b', ' ', n)
    d = re.search(r'\b(\d{1,2})\b', sin_anio)
    return (t, int(d.group(1)) if d else 0)

def mes_en_texto(texto):
    n = norm(texto)
    m = re.search(r'(?<![A-Z])(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)[A-Z]*', n)
    y = re.search(r'\b(20\d{2})\b', n)
    if not y and m:
        y2 = re.match(r'[- /]?(\d{2})\b', n[m.end():])
        if y2: return (M3.get(m.group(1)), 2000 + int(y2.group(1)))
    return (M3.get(m.group(1)) if m else None, int(y.group(1)) if y else None)

def etiqueta(k, mes, anio):
    t, d = k
    t = {'CASAS PREMIUM WOOD CITY': 'WOOD CITY CASAS', 'INTERNOMEX EXTEMPORANEA': 'INTERNOMEX EXTEM'}.get(t, t)
    return f"{t} {MESES[mes-1]} {anio}" if d == 0 else f"{t} {d:02d} {MESES[mes-1]} {anio}"

# ---------------------------------------------------------------- insumos
def crm(des):
    """Descarga del CRM «Reportes › Lotes contratados» (la que baja el especialista con el botón de Excel).
    Devuelve: ventas con su sede (para la sede del reporte), la fecha de contratado por lote (= Estatus 15) y la fecha de descarga."""
    import crm_exportes
    LC = crm_exportes.contratados(des)
    ven = pd.DataFrame({'LOTE': LC.LOTE_L, 'ESTATUS_VENTA': 'VIGENTE', 'sede': LC.get('SEDE'), 'F': LC.F}).sort_values('F')
    e15 = LC.groupby('LOTE_L').F.max().rename('FECHA_ESTATUS15_CRM')
    return ven, e15, crm_exportes.descargado('LOTES_CONTRATADOS')

def sede_por_lote(ven):
    v = ven.copy(); v['ORD'] = (v.ESTATUS_VENTA == 'VIGENTE').astype(int)
    v = v[v.sede.notna() & (v.sede.astype(str).str.strip() != '')].sort_values('ORD')
    return v.drop_duplicates('LOTE', keep='last').set_index('LOTE').sede

def pagos_mes(des, anio, mes):
    P = pd.read_pickle(rutas.t('pagos_todos.pkl'))
    a = P[P.PROYECTO.astype(str).str.strip().str.upper() == des].copy()
    def mes_pago(r):
        f = r.FECHA_ARCHIVO
        if pd.notna(f): return (f.year, f.month)
        m, y = mes_en_texto(r.ARCHIVO)
        if m and y: return (y, m)
        m, y = mes_en_texto(r.CARPETA)
        return (y or anio, m)
    a['YM'] = a.apply(mes_pago, axis=1)
    a = a[a.YM == (anio, mes)].copy()
    # un mismo archivo puede estar copiado en dos carpetas (p. ej. Upgrade 10-sep también en la carpeta del 21-ago): se cuenta una vez
    def carpeta_buena(g):
        f = g.FECHA_ARCHIVO.iloc[0]
        cs = list(g.CARPETA.unique())
        if pd.notna(f):
            ok = [c for c in cs if MESES[f.month-1][:3] in norm(c) and str(f.day) in re.findall(r'\d+', norm(c))]
            if ok: return ok[0]
        return sorted(cs)[-1]
    elegida = a.groupby('ARCHIVO').apply(carpeta_buena)
    a = a[a.CARPETA == a.ARCHIVO.map(elegida)].copy()
    a['LOTE_L'] = a.LOTE.astype(str).str.strip().str.upper().str.split(r'\s|\(').str[0]
    a['USO'] = a.LOTE_L.map(uso_de_lote)
    a['CLAVE'] = a.ARCHIVO.map(clave)
    # un resguardo que viene de la carpeta de Casas Premium es RESGUARDO CASAS aunque el nombre del archivo no lo diga
    if 'GRUPO' in a:
        es = (a.GRUPO.astype(str).str.upper() == 'CASAS') & a.CLAVE.map(lambda k: k[0] == 'RESGUARDO')
        a.loc[es, 'CLAVE'] = a.loc[es, 'CLAVE'].map(lambda k: ('RESGUARDO CASAS', k[1]))
    return a

CATALOGO_SEDES = {'CDMX': 'Ciudad de México', 'CIUDAD DE MEXICO': 'Ciudad de México', 'QRO': 'Querétaro', 'QUERETARO': 'Querétaro',
    'MTY': 'Monterrey', 'MONTERREY': 'Monterrey', 'SLP': 'San Luis Potosí', 'SAN LUIS': 'San Luis Potosí', 'SAN LUS': 'San Luis Potosí',
    'SAN LUIS POTOSI': 'San Luis Potosí', 'LEON': 'León', 'CANCUN': 'Cancún', 'PENINSULA': 'Península', 'MERIDA': 'Península',
    'GUADALAJARA': 'Guadalajara', 'TIJUANA': 'Tijuana', 'MORELIA': 'Morelia', 'PUEBLA': 'Puebla', 'SALTILLO': 'Saltillo',
    'AGUASCALIENTES': 'Aguascalientes', 'SANTA FE': 'Santa Fe', 'CHICAGO': 'Chicago', 'ESTADO DE MEXICO': 'Estado de México',
    'ESTADO DE MEXICO NORTE': 'Estado de México Norte', 'ESTADO DE MEXICO OCCIDENTE': 'Estado de México Occidente',
    'ESTADO DE MEXICO ORIENTE': 'Estado de México Oriente', 'N/A': None, 'SIN ESPECIFICAR': None, '': None}

def limpia_sede(s):
    n = norm(s)
    if n in CATALOGO_SEDES: return CATALOGO_SEDES[n]
    return str(s).strip() if n else None

def sede_control(rutas_control):
    """Sede de la venta como la tiene el especialista en su control (columna Sede), un valor por lote."""
    import control_columnas
    out = []
    for ruta in [x for x in rutas_control if x and os.path.exists(x)]:
        cv = control_columnas.leer(ruta, rutas.TRABAJO)[0]
        if len(cv):
            c = cv.copy(); c['S'] = c.SEDE_CONTROL.map(limpia_sede)
            c['ORD'] = c.ESTATUS_CONTROL.astype(str).str.upper().str.contains('CONTRATADO').astype(int)
            out.append(c.dropna(subset=['S']).sort_values('ORD').drop_duplicates('LOTE', keep='last').set_index('LOTE').S)
    return pd.concat(out) if out else pd.Series(dtype=object)

def sede_de_venta(des, ven):
    """Sede de la VENTA (criterio del área: toda la comisión del lote va a la sede de la venta).
    1) sede de la venta en el CRM; 2) sede del asesor con más comisión en las validaciones del lote."""
    P = pd.read_pickle(rutas.t('pagos_todos.pkl'))
    a = P[P.PROYECTO.astype(str).str.strip().str.upper() == des].copy()
    a['L'] = a.LOTE.astype(str).str.strip().str.upper().str.split(r'\s|\(').str[0]
    ase = a[a.PUESTO.astype(str).str.upper().str.contains('ASESOR') & a.SEDE.notna() & (a.SEDE.astype(str).str.strip() != '')]
    s_ase = ase.groupby(['L', 'SEDE']).MONTO_PAGADO.sum().reset_index().sort_values('MONTO_PAGADO').drop_duplicates('L', keep='last').set_index('L').SEDE
    s_crm = sede_por_lote(ven)
    return s_crm.combine_first(s_ase)

# ---------------------------------------------------------------- generar
def generar(des, anio, mes, control_hab=None, control_com=None, reporte_entregado=None, out_dir=None):
    out_dir = out_dir or rutas.REPORTES
    notas = []
    ven, e15, descargado = crm(des)
    sedes = sede_control([control_hab, control_com]).combine_first(sede_de_venta(des, ven).map(limpia_sede))
    sedes = sedes[~sedes.index.duplicated()]
    # ---- comisiones
    a = pagos_mes(des, anio, mes)
    a['SEDE_R'] = a.LOTE_L.map(sedes).fillna(a.SEDE.where(a.SEDE.notna() & (a.SEDE.astype(str).str.strip() != ''))).fillna('SIN ESPECIFICAR')
    a['VALIDACION'] = a.CLAVE.map(lambda k: etiqueta(k, mes, anio))
    BP = pd.DataFrame({'USO': a.USO, 'SEDE': a.SEDE_R, 'VALIDACION': a.VALIDACION, 'LOTE': a.LOTE_L, 'CLIENTE': a.CLIENTE,
                       'REFERENCIA': a.REFERENCIA, 'COMISIONISTA': a.USUARIO, 'PUESTO': a.PUESTO, 'MONTO': a.MONTO_PAGADO.round(2),
                       'COLUMNA_MONTO': a.COLUMNA_MONTO, 'ARCHIVO_ORIGEN': a.ARCHIVO, 'CARPETA': a.CARPETA})
    # ---- contratados (mismo criterio que el control: FECHA DE CONTRATADO de «Lotes contratados» = Estatus 15)
    import crm_exportes
    LC = crm_exportes.contratados(des)
    sel = LC[(LC.F.dt.year == anio) & (LC.F.dt.month == mes)].drop_duplicates('ID ÚNICO')
    originales = [c for c in LC.columns if c not in ('F', 'LOTE_L')]
    BV = sel[originales].copy()
    BV.insert(0, 'SEDE REPORTE', sel.LOTE_L.map(sedes).fillna('SIN ESPECIFICAR').values)
    BV.insert(0, 'USO', sel.LOTE_L.map(uso_de_lote).values)
    BV = BV.sort_values(['USO', 'LOTE'])
    HV = pd.DataFrame({'LOTE': sel.LOTE_L.values, 'FECHA_ESTATUS15': sel.F.values, 'SEDE': sel.LOTE_L.map(sedes).fillna('SIN ESPECIFICAR').values,
                       'USO': sel.LOTE_L.map(uso_de_lote).values})
    # ¿la descarga alcanza para el mes? (el sistema filtra por fecha de apartado; un contrato se firma hasta 3 meses después)
    ini_mes = pd.Timestamp(anio, mes, 1); fin_mes = ini_mes + pd.offsets.MonthEnd(0)
    todas = crm_exportes.cargar('LOTES_CONTRATADOS')
    fa = pd.to_datetime(todas['FECHA DE APARTADO'], errors='coerce')
    desde = fa.min()
    if pd.notna(desde) and desde > ini_mes - pd.DateOffset(months=4):
        notas.append(f'La descarga de Lotes contratados empieza en apartados del {desde:%d/%m/%Y}. Para no perder contratos de {MESES[mes-1]}, descárgala con fecha inicial {ini_mes - pd.DateOffset(months=6):%d/%m/%Y} o anterior.')
    try:
        f_desc = pd.Timestamp(descargado)
        if f_desc < fin_mes: notas.append(f'La descarga de Lotes contratados es del {f_desc:%d/%m/%Y}, antes de que terminara {MESES[mes-1]}; descárgala de nuevo para tener el mes completo.')
    except Exception: pass

    # ---- comparación contra el reporte que entregó el especialista
    comp, det_com, det_con = [], [], []
    for (u, k), g in BP.assign(K=a.CLAVE).groupby(['USO', 'K']):
        comp.append({'FUENTE': 'HERRAMIENTA', 'HOJA': 'COMISIONES', 'USO': u, 'CONCEPTO': etiqueta(k, mes, anio), 'VALOR': round(g.MONTO.sum(), 2)})
    for u, g in BV.groupby('USO'):
        comp.append({'FUENTE': 'HERRAMIENTA', 'HOJA': 'CONTRATADOS', 'USO': u, 'CONCEPTO': 'CONTRATOS FIRMADOS', 'VALOR': len(g)})
    if reporte_entregado and os.path.exists(reporte_entregado):
        import leer_reporte_entregado
        R = leer_reporte_entregado.leer(reporte_entregado)
        for (h, u, c), g in R.groupby(['HOJA', 'USO', 'CONCEPTO']):
            if h == 'COMISIONES':
                k = clave(c); m, y = mes_en_texto(c)
                if m and m != mes: notas.append(f'En el reporte entregado la columna "{c}" dice {MESES[m-1]}; se comparó con el corte del día {k[1]} de {MESES[mes-1]}.')
                c2 = etiqueta(k, mes, anio)
            else: c2 = 'CONTRATOS FIRMADOS'
            comp.append({'FUENTE': 'ENTREGADO', 'HOJA': h, 'USO': u, 'CONCEPTO': c2, 'VALOR': round(g.VALOR.sum(), 2)})
    C = pd.DataFrame(comp)

    # ---- detalle lote por lote contra el control del especialista
    for ruta in [x for x in (control_hab, control_com) if x and os.path.exists(x)]:
        import control_columnas
        cv, cp, hoja, cols = control_columnas.leer(ruta, rutas.TRABAJO)
        cols = cols.sort_values('COL').copy()
        mm = cols.COLUMNA_CONTROL.map(mes_en_texto)
        cols['MES'] = [m for m, y in mm]; cols['ANIO'] = [y for m, y in mm]
        cols['ANIO'] = cols.ANIO.where(cols.MES.notna()); cols[['MES', 'ANIO']] = cols[['MES', 'ANIO']].ffill()
        mes_col = cols.set_index('COL')[['MES', 'ANIO']]
        uso_ctl = 'COMERCIAL' if 'COMER' in norm(hoja) or 'COMERCIAL' in norm(os.path.basename(ruta)) else 'HABITACIONAL'
        if len(cp):
            cp = cp.copy(); cp['K'] = cp.COLUMNA_CONTROL.map(clave)
            cp = cp.join(mes_col, on='COL')
            cp = cp[(cp.MES == mes) & (cp.ANIO.isna() | (cp.ANIO == anio))]
            for k, g in cp.groupby('K'):
                det_com.append(g.groupby('LOTE').agg(CONTROL=('MONTO', 'sum'), COLUMNA_CONTROL=('COLUMNA_CONTROL', 'first')).reset_index().assign(K=[k] * g.LOTE.nunique(), USO_CONTROL=uso_ctl))
        if len(cv) and uso_ctl == 'HABITACIONAL':
            f15 = cv[(cv.FECHA_ESTATUS15_CONTROL.dt.year == anio) & (cv.FECHA_ESTATUS15_CONTROL.dt.month == mes)]
            det_con.append(f15[['LOTE', 'CLIENTE', 'SEDE_CONTROL', 'FECHA_ESTATUS15_CONTROL', 'ESTATUS_CONTROL']])
            todos15_ctl = cv.dropna(subset=['FECHA_ESTATUS15_CONTROL']).groupby('LOTE').FECHA_ESTATUS15_CONTROL.max()
    DL = None
    if det_com:
        ctl = pd.concat(det_com, ignore_index=True)
        her = BP.assign(K=a.CLAVE.values).groupby(['K', 'LOTE']).agg(HERRAMIENTA=('MONTO', 'sum'), USO=('USO', 'first'), SEDE=('SEDE', 'first')).reset_index()
        DL = her.merge(ctl, on=['K', 'LOTE'], how='outer')
        DL['HERRAMIENTA'] = DL.HERRAMIENTA.fillna(0).round(2); DL['CONTROL'] = DL.CONTROL.fillna(0).round(2)
        DL['DIFERENCIA'] = (DL.HERRAMIENTA - DL.CONTROL).round(2)
        DL['VALIDACION'] = DL.K.map(lambda k: etiqueta(k, mes, anio))
        DL['RESULTADO'] = DL.apply(lambda r: 'CUADRA' if abs(r.DIFERENCIA) < 0.01 else ('NO ESTÁ EN EL CONTROL' if r.CONTROL == 0 else ('NO ESTÁ EN LAS VALIDACIONES' if r.HERRAMIENTA == 0 else 'MONTO DISTINTO')), axis=1)
        DL = DL[['VALIDACION', 'LOTE', 'USO', 'SEDE', 'HERRAMIENTA', 'CONTROL', 'DIFERENCIA', 'RESULTADO', 'COLUMNA_CONTROL', 'USO_CONTROL']].sort_values(['RESULTADO', 'VALIDACION', 'LOTE'])
    DC = None
    if det_con:
        p = pd.concat(det_con, ignore_index=True).drop_duplicates('LOTE')
        h = HV[HV.USO == 'HABITACIONAL'][['LOTE', 'FECHA_ESTATUS15', 'SEDE']]
        DC = p.merge(h, on='LOTE', how='outer')
        DC['FECHA_ESTATUS15_CRM_CUALQUIER_MES'] = DC.LOTE.map(e15)
        DC['FECHA_ESTATUS15_CONTROL_CUALQUIER_MES'] = DC.LOTE.map(todos15_ctl)
        def res(r):
            if pd.notna(r.FECHA_ESTATUS15) and pd.notna(r.FECHA_ESTATUS15_CONTROL): return 'EN AMBOS'
            if pd.isna(r.FECHA_ESTATUS15):
                f = r.FECHA_ESTATUS15_CRM_CUALQUIER_MES
                return 'SOLO EN CONTROL (no aparece en la descarga de Lotes contratados)' if pd.isna(f) else f'SOLO EN CONTROL (en el CRM la fecha de contratado es {f:%d/%m/%Y})'
            f = r.FECHA_ESTATUS15_CONTROL_CUALQUIER_MES
            return 'SOLO EN CRM (el control no tiene fecha de Estatus 15)' if pd.isna(f) else f'SOLO EN CRM (en el control la fecha es {f:%d/%m/%Y})'
        DC['RESULTADO'] = DC.apply(res, axis=1)
        DC = DC.rename(columns={'FECHA_ESTATUS15': 'FECHA_ESTATUS15_CRM', 'SEDE': 'SEDE_CRM'})
        DC = DC[['LOTE', 'CLIENTE', 'RESULTADO', 'FECHA_ESTATUS15_CONTROL', 'FECHA_ESTATUS15_CRM', 'SEDE_CONTROL', 'SEDE_CRM']].sort_values(['RESULTADO', 'LOTE'])

    # ---- Excel
    wb = Workbook(); ws = wb.active; ws.title = f"CONTRATADOS {MESES[mes-1][:7]} {str(anio)[2:]}"
    wb.create_sheet(f"COMISIONES {MESES[mes-1][:7]} {str(anio)[2:]}")
    wb.create_sheet('COMPARACION VS ENTREGADO')
    def tabla(nombre, df, tname, anchos=None, fmt_money=(), fmt_fecha=()):
        w = wb.create_sheet(nombre)
        cols = list(df.columns) if df is not None and len(df.columns) else ['SIN DATOS']
        w.append(cols)
        if df is not None:
            for row in df.itertuples(index=False):
                w.append([None if (x is None or x is pd.NaT or x is pd.NA or (isinstance(x, float) and pd.isna(x))) else (x.to_pydatetime() if isinstance(x, pd.Timestamp) else (str(x) if isinstance(x, tuple) else x)) for x in row])
        n = max(len(df) if df is not None else 0, 1)
        if df is None or len(df) == 0: w.append([None] * len(cols))
        t = Table(displayName=tname, ref=f"A1:{get_column_letter(len(cols))}{n + 1}"); t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); w.add_table(t)
        for i, c in enumerate(cols, 1):
            w.column_dimensions[get_column_letter(i)].width = max(12, min(55, len(str(c)) + 6))
            for cell in w.iter_cols(min_col=i, max_col=i, min_row=2):
                for x in cell:
                    if c in fmt_money: x.number_format = '#,##0.00'
                    if c in fmt_fecha: x.number_format = 'dd/mm/yyyy'
        return w
    tabla('BASE COMPARACION', C, 'tblComparacion', fmt_money=('VALOR',))
    tabla('DETALLE COMISIONES', DL, 'tblDetalleComisiones', fmt_money=('HERRAMIENTA', 'CONTROL', 'DIFERENCIA'))
    tabla('DETALLE CONTRATADOS', DC, 'tblDetalleContratados', fmt_fecha=('FECHA_ESTATUS15_CONTROL', 'FECHA_ESTATUS15_CRM'))
    tabla('BASE COMISIONES', BP, 'tblBaseComisiones', fmt_money=('MONTO',))
    tabla('BASE CONTRATADOS', BV, 'tblBaseContratados', fmt_money=('PRECIO DE FIANZA',), fmt_fecha=tuple(c for c in BV.columns if norm(c).startswith('FECHA')))
    w = wb.create_sheet('LEEME')
    lineas = [f'REPORTE MENSUAL {des} {MESES[mes-1]} {anio} · generado por la herramienta (prototipo)', '',
              'Fuentes:',
              '· Comisiones: archivos de validación de las carpetas de Contraloría (Terrenos, Casas Premium y Upgrade) de ese mes, solo los lotes de este desarrollo.',
              '· Contratados: descarga del CRM «Reportes › Lotes contratados» (botón de Excel). Se cuenta la venta cuando su FECHA DE CONTRATADO cae en el mes; es la misma fecha que "Fecha Contratación Sistema (Estatus 15)" del control.',
              '· BASE CONTRATADOS trae TODAS las columnas de esa descarga, tal como salen del sistema; al inicio se agregan USO y SEDE REPORTE (la que usan las tablas dinámicas).',
              f'· Descarga de Lotes contratados: {descargado}',
              '· Habitacional / comercial: la 4.a letra de la clave del clúster (H = habitacional; C, G o V = comercial).',
              '· Sede: la de la VENTA, igual que en el control (toda la comisión del lote va a una sede): primero la columna Sede de su control; si está vacía, la del CRM; si no, la del asesor en las validaciones. Las variantes (CDMX, QRO, SAN LUS…) se unifican.', '',
              'Hojas:',
              '· CONTRATADOS y COMISIONES: el reporte con el formato de siempre (tablas dinámicas).',
              '· COMPARACION VS ENTREGADO: tabla dinámica con lo que dio la herramienta, lo que se entregó y la diferencia.',
              '· DETALLE COMISIONES: cada lote y validación contra la columna del control del especialista.',
              '· DETALLE CONTRATADOS: cada lote del CRM contra la "Fecha Contratación Sistema (Estatus 15)" del control del especialista (solo habitacional).',
              '· BASE COMISIONES y BASE CONTRATADOS: el detalle de cada número del reporte.']
    if reporte_entregado: lineas += ['', f'Reporte entregado usado para comparar: {reporte_entregado}']
    if notas: lineas += ['', 'Observaciones:'] + ['· ' + x for x in notas]
    for x in lineas: w.append([x])
    w['A1'].font = Font(bold=True, size=14); w.column_dimensions['A'].width = 140
    f = os.path.join(out_dir, f"REPORTE MENSUAL {des} {MESES[mes-1]} {anio}.xlsx"); wb.save(f)
    res = {'archivo': f, 'comisiones': round(BP.MONTO.sum(), 2), 'contratados': BV.USO.value_counts().to_dict()}
    if len(C) and (C.FUENTE == 'ENTREGADO').any():
        pv = C.pivot_table(index=['HOJA', 'USO', 'CONCEPTO'], columns='FUENTE', values='VALOR', aggfunc='sum').fillna(0)
        pv['DIF'] = (pv.get('HERRAMIENTA', 0) - pv.get('ENTREGADO', 0)).round(2); res['comparacion'] = pv
    if DL is not None: res['detalle_comisiones'] = DL.RESULTADO.value_counts().to_dict()
    if DC is not None: res['detalle_contratados'] = DC.RESULTADO.str.split(' \\(').str[0].value_counts().to_dict()
    res['notas'] = notas
    return res

if __name__ == '__main__':
    des = sys.argv[1].upper(); anio, mes = map(int, sys.argv[2].split('-'))
    cfg = rutas.DESARROLLOS.get(des, {})
    entregado = None
    for pat in cfg.get('reportes_entregados', []):
        hits = [x for x in glob.glob(pat) if MESES[mes-1] in norm(os.path.basename(x)) and str(anio) in x]
        if hits: entregado = hits[0]; break
    r = generar(des, anio, mes, cfg.get('control_hab'), cfg.get('control_com'), entregado)
    print(f"  Comisiones del mes: ${r['comisiones']:,.2f}")
    print(f"  Contratados del mes: {sum(r['contratados'].values())} " + str({k.lower(): v for k, v in r['contratados'].items()}))
    if entregado: print(f"  Se comparó contra el reporte entregado: {os.path.basename(entregado)}")
    else: print("  No se encontró el reporte entregado de ese mes para comparar.")
    if 'comparacion' in r:
        c = r['comparacion']; ok = (c.DIF.abs() < 0.01).sum()
        print(f"  Renglones que cuadran contra el reporte entregado: {ok} de {len(c)}")
        for idx, row in c[c.DIF.abs() >= 0.01].iterrows():
            print(f"    REVISAR -> {idx[0]} {idx[1]} {idx[2]}: herramienta {row.get('HERRAMIENTA', 0):,.2f} / entregado {row.get('ENTREGADO', 0):,.2f} / diferencia {row.DIF:,.2f}")
    for n in r.get('notas', []): print('    NOTA -> ' + n)
    print("  El detalle lote por lote está en las hojas DETALLE COMISIONES y DETALLE CONTRATADOS.")
