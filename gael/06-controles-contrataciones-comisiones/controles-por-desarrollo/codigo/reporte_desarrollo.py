# REPORTE MENSUAL por desarrollo con el formato del especialista (CONTRATADOS y COMISIONES por sede, habitacional / comercial)
# Contratados desde el control del especialista (Estatus 15); comisiones desde las validaciones; detalle lote por lote contra su control.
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
    a = a[[mes_pago(r) == (anio, mes) for r in a.itertuples(index=False)]].copy()
    a['YM'] = pd.Series([(anio, mes)] * len(a), index=a.index, dtype=object)
    # un mismo archivo puede estar copiado en dos carpetas (p. ej. Upgrade 10-sep también en la carpeta del 21-ago): se cuenta una vez
    def carpeta_buena(g):
        f = g.FECHA_ARCHIVO.iloc[0]
        cs = list(g.CARPETA.unique())
        if pd.notna(f):
            ok = [c for c in cs if MESES[f.month-1][:3] in norm(c) and str(f.day) in re.findall(r'\d+', norm(c))]
            if ok: return ok[0]
        return sorted(cs)[-1]
    elegida = {k: carpeta_buena(g) for k, g in a.groupby('ARCHIVO')}
    a = a[a.CARPETA == a.ARCHIVO.map(elegida)].copy()
    a['LOTE_L'] = a.LOTE.astype(str).str.strip().str.upper().str.split(r'\s|\(').str[0]
    a['USO'] = [uso_de_lote(x) for x in a.LOTE_L]
    a['CLAVE'] = pd.Series([clave(x) for x in a.ARCHIVO], index=a.index, dtype=object)
    # un resguardo que viene de la carpeta de Casas Premium es RESGUARDO CASAS aunque el nombre del archivo no lo diga
    if 'GRUPO' in a:
        es = (a.GRUPO.astype(str).str.upper() == 'CASAS') & pd.Series([k[0] == 'RESGUARDO' for k in a.CLAVE], index=a.index, dtype=bool)
        a['CLAVE'] = [('RESGUARDO CASAS', k[1]) if e else k for k, e in zip(a.CLAVE, es)]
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
        cv = control_columnas.leer_o_vacio(ruta, rutas.TRABAJO)[0]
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
def uso_del_control(ruta, hoja):
    """HABITACIONAL o COMERCIAL según el nombre del control; None si es un control general (se usa la clave del lote)."""
    n = norm(os.path.basename(ruta)) + ' ' + norm(hoja)
    if 'COMER' in n: return 'COMERCIAL'
    if 'HABITA' in n: return 'HABITACIONAL'
    return None

def generar(des, anio, mes, controles_rutas=(), out_dir=None):
    out_dir = out_dir or rutas.REPORTES
    notas = []
    import control_columnas, crm_exportes
    ven, e15, descargado = crm(des)
    sedes = sede_control(list(controles_rutas)).combine_first(sede_de_venta(des, ven).map(limpia_sede))
    sedes = sedes[~sedes.index.duplicated()]
    def sd(l):
        v = sedes.get(l)
        return v if isinstance(v, str) and v.strip() else None
    controles = []
    for ruta in [x for x in controles_rutas if x and os.path.exists(x)]:
        cv, cp, hoja, cols = control_columnas.leer_o_vacio(ruta, rutas.TRABAJO, notas)
        if not len(cv) and not hoja: continue
        controles.append({'ruta': ruta, 'cv': cv, 'cp': cp, 'hoja': hoja, 'cols': cols, 'uso': uso_del_control(ruta, hoja)})
    if not controles: notas.append(f'No encontré copia de tu control de {des}. Ve al paso «Copias de Contraloría» y presiona «Copiar ahora».')
    # ---- comisiones
    a = pagos_mes(des, anio, mes)
    a['SEDE_R'] = a.LOTE_L.map(sedes).fillna(a.SEDE.where(a.SEDE.notna() & (a.SEDE.astype(str).str.strip() != ''))).fillna('SIN ESPECIFICAR')
    a['VALIDACION'] = [etiqueta(k, mes, anio) for k in a.CLAVE]
    BP = pd.DataFrame({'USO': a.USO, 'SEDE': a.SEDE_R, 'VALIDACION': a.VALIDACION, 'LOTE': a.LOTE_L, 'CLIENTE': a.CLIENTE,
                       'REFERENCIA': a.REFERENCIA, 'COMISIONISTA': a.USUARIO, 'PUESTO': a.PUESTO, 'MONTO': pd.to_numeric(a.MONTO_PAGADO, errors='coerce').round(2),
                       'COLUMNA_MONTO': a.COLUMNA_MONTO, 'ARCHIVO_ORIGEN': a.ARCHIVO, 'CARPETA': a.CARPETA})
    if len(BP) == 0: notas.append(f'No encontré pagos de {des} en las validaciones de {MESES[mes-1]} {anio}. Revisa que ya copiaste las validaciones del mes.')

    # ---- contratados: igual que el especialista, desde su control (columna «Fecha Contratación Sistema (Estatus 15)» dentro del mes)
    LC = crm_exportes.contratados(des)
    sel = LC[(LC.F.dt.year == anio) & (LC.F.dt.month == mes)].drop_duplicates('ID ÚNICO')
    partes, cubiertos = [], set()
    for c in controles:
        cv = c['cv']
        if not len(cv) or 'FECHA_ESTATUS15_CONTROL' not in cv: continue
        f = pd.to_datetime(cv.FECHA_ESTATUS15_CONTROL, errors='coerce')
        if f.notna().sum() == 0:
            notas.append(f'El control «{os.path.basename(c["ruta"])}» no tiene la columna «Fecha Contratación Sistema (Estatus 15)» con fechas; sus contratados se tomaron del CRM.')
            continue
        cubiertos |= ({c['uso']} if c['uso'] else {'HABITACIONAL', 'COMERCIAL'})
        s = cv[(f.dt.year == anio) & (f.dt.month == mes)]
        for r in s.itertuples(index=False):
            lote = str(r.LOTE).strip().upper()
            partes.append({'USO': c['uso'] or uso_de_lote(lote), 'SEDE REPORTE': limpia_sede(r.SEDE_CONTROL) or sd(lote) or 'SIN ESPECIFICAR',
                           'LOTE': lote, 'CLIENTE': r.CLIENTE, 'FECHA CONTRATACION SISTEMA (ESTATUS 15)': r.FECHA_ESTATUS15_CONTROL,
                           'ESTATUS EN EL CONTROL': r.ESTATUS_CONTROL, 'FUENTE': 'CONTROL: ' + os.path.basename(c['ruta'])})
    for r in sel.itertuples(index=False):
        lote = str(getattr(r, 'LOTE_L')); uso = uso_de_lote(lote)
        if uso in cubiertos: continue
        partes.append({'USO': uso, 'SEDE REPORTE': sd(lote) or 'SIN ESPECIFICAR', 'LOTE': lote, 'CLIENTE': getattr(r, 'CLIENTE', None),
                       'FECHA CONTRATACION SISTEMA (ESTATUS 15)': getattr(r, 'F'), 'ESTATUS EN EL CONTROL': None, 'FUENTE': 'CRM: Lotes contratados'})
    BV = pd.DataFrame(partes, columns=['USO', 'SEDE REPORTE', 'LOTE', 'CLIENTE', 'FECHA CONTRATACION SISTEMA (ESTATUS 15)', 'ESTATUS EN EL CONTROL', 'FUENTE'])
    BV['FECHA DE CONTRATADO EN EL CRM'] = BV.LOTE.map(e15)
    BV = BV.sort_values(['USO', 'SEDE REPORTE', 'LOTE']).reset_index(drop=True)
    faltan_usos = {'HABITACIONAL', 'COMERCIAL'} - cubiertos
    if faltan_usos and controles:
        notas.append('Contratados ' + ' y '.join(sorted(u.lower() for u in faltan_usos)) + ': no hay control con «Fecha Contratación Sistema (Estatus 15)»; se tomaron de la descarga del CRM «Lotes contratados».')
    # ¿la descarga del CRM alcanza para el mes? (el sistema filtra por fecha de apartado; un contrato se firma hasta 3 meses después)
    ini_mes = pd.Timestamp(anio, mes, 1); fin_mes = ini_mes + pd.offsets.MonthEnd(0)
    todas = crm_exportes.cargar('LOTES_CONTRATADOS')
    fa = pd.to_datetime(todas['FECHA DE APARTADO'], errors='coerce', dayfirst=True) if 'FECHA DE APARTADO' in todas else pd.Series(dtype='datetime64[ns]')
    desde = fa.min()
    afecta = 'los contratados' if faltan_usos else 'la hoja DETALLE CONTRATADOS'
    if pd.notna(desde) and desde > ini_mes - pd.DateOffset(months=4):
        notas.append(f'La descarga de Lotes contratados empieza en apartados del {desde:%d/%m/%Y} (afecta {afecta}). Para no perder contratos de {MESES[mes-1]}, descárgala con fecha inicial {ini_mes - pd.DateOffset(months=6):%d/%m/%Y} o anterior.')
    try:
        f_desc = pd.Timestamp(descargado)
        if f_desc < fin_mes: notas.append(f'La descarga de Lotes contratados es del {f_desc:%d/%m/%Y}, antes de que terminara {MESES[mes-1]} (afecta {afecta}); descárgala de nuevo.')
    except Exception: pass

    # ---- detalle lote por lote: comisiones de las validaciones contra las columnas de tu control
    det_com, det_con, todos15_ctl = [], [], []
    for c in controles:
        cp, cols, uso_ctl = c['cp'], c['cols'].sort_values('COL').copy(), (c['uso'] or 'GENERAL')
        mm = [mes_en_texto(x) for x in cols.COLUMNA_CONTROL]
        cols['MES'] = [m for m, y in mm]; cols['ANIO'] = [y for m, y in mm]
        cols['ANIO'] = cols.ANIO.where(cols.MES.notna()); cols[['MES', 'ANIO']] = cols[['MES', 'ANIO']].ffill()
        mes_col = cols.set_index('COL')[['MES', 'ANIO']]
        if len(cp):
            cp = cp.join(mes_col, on='COL')
            cp = cp[(cp.MES == mes) & (cp.ANIO.isna() | (cp.ANIO == anio))]
            if len(cp):
                det_com.append(pd.DataFrame({'LOTE': cp.LOTE.astype(str).str.strip().str.upper().str.split(r'\s|\(', regex=True).str[0], 'CONTROL': pd.to_numeric(cp.MONTO, errors='coerce'),
                                             'COLUMNA': cp.COLUMNA_CONTROL.astype(str), 'CONTROL_ARCHIVO': os.path.basename(c['ruta'])}))
        cv = c['cv']
        if len(cv) and 'FECHA_ESTATUS15_CONTROL' in cv:
            f = pd.to_datetime(cv.FECHA_ESTATUS15_CONTROL, errors='coerce')
            det_con.append(cv[(f.dt.year == anio) & (f.dt.month == mes)][['LOTE', 'CLIENTE', 'SEDE_CONTROL', 'FECHA_ESTATUS15_CONTROL', 'ESTATUS_CONTROL']])
            todos15_ctl.append(cv.assign(F=f).dropna(subset=['F']).groupby('LOTE').F.max())
    todos15_ctl = pd.concat(todos15_ctl).groupby(level=0).max() if todos15_ctl else pd.Series(dtype='datetime64[ns]')
    # comisiones del mes por lote: lo que suman las validaciones contra lo que suman las columnas de pago del mes en tu control
    DL = None
    if controles and not det_com:
        notas.append(f'No encontré en tu control columnas de pago de {MESES[mes-1]} {anio} (o tienen otro formato); por eso la hoja DETALLE COMISIONES va vacía.')
    if controles and det_com:
        her = BP.groupby('LOTE').agg(USO=('USO', 'first'), SEDE=('SEDE', 'first'), HERRAMIENTA=('MONTO', 'sum'),
                                     VALIDACIONES=('VALIDACION', lambda x: ', '.join(sorted(set(map(str, x)))))).reset_index()
        if True:
            ctl = pd.concat(det_com, ignore_index=True).groupby('LOTE').agg(CONTROL=('CONTROL', 'sum'),
                    COLUMNAS_DEL_CONTROL=('COLUMNA', lambda x: ', '.join(list(dict.fromkeys(map(str, x)))[:6]))).reset_index()
        else: ctl = pd.DataFrame(columns=['LOTE', 'CONTROL', 'COLUMNAS_DEL_CONTROL'])
        DL = her.merge(ctl, on='LOTE', how='outer')
        DL['HERRAMIENTA'] = pd.to_numeric(DL.HERRAMIENTA, errors='coerce').fillna(0).astype(float).round(2)
        DL['CONTROL'] = pd.to_numeric(DL.CONTROL, errors='coerce').fillna(0).astype(float).round(2)
        DL['DIFERENCIA'] = (DL.HERRAMIENTA - DL.CONTROL).round(2)
        DL['RESULTADO'] = ['CUADRA' if abs(d) < 0.01 else ('NO ESTÁ EN EL CONTROL' if c == 0 else ('NO ESTÁ EN LAS VALIDACIONES' if h == 0 else 'MONTO DISTINTO'))
                           for d, c, h in zip(DL.DIFERENCIA, DL.CONTROL, DL.HERRAMIENTA)]
        DL = DL[['LOTE', 'USO', 'SEDE', 'VALIDACIONES', 'HERRAMIENTA', 'CONTROL', 'DIFERENCIA', 'RESULTADO', 'COLUMNAS_DEL_CONTROL']].sort_values(['RESULTADO', 'LOTE'])
    # ---- detalle lote por lote: contratados de tu control contra la descarga de Lotes contratados del CRM
    DC = None
    if det_con:
        p = pd.concat(det_con, ignore_index=True).drop_duplicates('LOTE')
        h = pd.DataFrame({'LOTE': sel.LOTE_L.astype(str).values, 'FECHA_ESTATUS15_CRM': sel.F.values,
                          'SEDE_CRM': [sd(x) or 'SIN ESPECIFICAR' for x in sel.LOTE_L.astype(str)]}).drop_duplicates('LOTE')
        DC = p.merge(h, on='LOTE', how='outer')
        def res(f_ctl, f_crm, lote):
            if pd.notna(f_crm) and pd.notna(f_ctl): return 'EN AMBOS'
            if pd.isna(f_crm):
                f = e15.get(lote)
                return 'SOLO EN CONTROL (no aparece en la descarga de Lotes contratados)' if f is None or pd.isna(f) else f'SOLO EN CONTROL (en el CRM la fecha de contratado es {pd.Timestamp(f):%d/%m/%Y})'
            f = todos15_ctl.get(lote)
            return 'SOLO EN CRM (el control no tiene fecha de Estatus 15)' if f is None or pd.isna(f) else f'SOLO EN CRM (en el control la fecha es {pd.Timestamp(f):%d/%m/%Y})'
        DC['RESULTADO'] = pd.Series([res(a1, b1, l) for a1, b1, l in zip(DC.FECHA_ESTATUS15_CONTROL, DC.FECHA_ESTATUS15_CRM, DC.LOTE)], index=DC.index, dtype=object)
        DC = DC[['LOTE', 'CLIENTE', 'RESULTADO', 'FECHA_ESTATUS15_CONTROL', 'FECHA_ESTATUS15_CRM', 'SEDE_CONTROL', 'SEDE_CRM']].sort_values(['RESULTADO', 'LOTE'])

    # ---- Excel
    wb = Workbook(); ws = wb.active; ws.title = f"CONTRATADOS {MESES[mes-1][:7]} {str(anio)[2:]}"
    wb.create_sheet(f"COMISIONES {MESES[mes-1][:7]} {str(anio)[2:]}")
    def tabla(nombre, df, tname, fmt_money=(), fmt_fecha=()):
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
    tabla('DETALLE COMISIONES', DL, 'tblDetalleComisiones', fmt_money=('HERRAMIENTA', 'CONTROL', 'DIFERENCIA'))
    tabla('DETALLE CONTRATADOS', DC, 'tblDetalleContratados', fmt_fecha=('FECHA_ESTATUS15_CONTROL', 'FECHA_ESTATUS15_CRM'))
    tabla('BASE COMISIONES', BP, 'tblBaseComisiones', fmt_money=('MONTO',))
    tabla('BASE CONTRATADOS', BV, 'tblBaseContratados', fmt_fecha=('FECHA CONTRATACION SISTEMA (ESTATUS 15)', 'FECHA DE CONTRATADO EN EL CRM'))
    w = wb.create_sheet('LEEME')
    lineas = [f'REPORTE MENSUAL {des} {MESES[mes-1]} {anio} · generado por la herramienta', '',
              'Fuentes:',
              '· Comisiones: archivos de validación de las carpetas de Contraloría (Terrenos, Casas Premium y Upgrade) de ese mes, solo los lotes de este desarrollo.',
              '· Contratados: igual que el especialista, de su control: se cuenta cada venta cuya "Fecha Contratación Sistema (Estatus 15)" cae en el mes (habitacional del control habitacional y comercial del control comercial). Si no hay control con esa columna, se toma la descarga del CRM «Reportes › Lotes contratados».',
              f'· Descarga de Lotes contratados del CRM: {descargado} (se usa para la sede cuando el control no la trae y para la hoja DETALLE CONTRATADOS).',
              '· Sede: la columna Sede del control; si está vacía, la del CRM; si no, la del asesor en las validaciones. Las variantes (CDMX, QRO, SAN LUS…) se unifican.', '',
              'Hojas:',
              '· CONTRATADOS y COMISIONES: el reporte con el formato de siempre (tablas dinámicas por sede, habitacional y comercial).',
              '· DETALLE COMISIONES: cada lote: lo pagado en las validaciones del mes contra lo que suman las columnas de pago de ese mes en tu control (CUADRA o qué falta).',
              '· DETALLE CONTRATADOS: los contratados del mes de tu control contra la descarga de Lotes contratados del CRM.',
              '· BASE COMISIONES y BASE CONTRATADOS: el detalle de cada número del reporte.']
    if notas: lineas += ['', 'Observaciones:'] + ['· ' + x for x in notas]
    for x in lineas: w.append([x])
    w['A1'].font = Font(bold=True, size=14); w.column_dimensions['A'].width = 140
    f = os.path.join(out_dir, f"REPORTE MENSUAL {des} {MESES[mes-1]} {anio}.xlsx"); wb.save(f)
    res = {'archivo': f, 'comisiones': round(float(BP.MONTO.sum()), 2), 'contratados': {str(k): int(v) for k, v in BV.USO.value_counts().items()},
           'contratados_sede': BV.groupby(['USO', 'SEDE REPORTE']).size()}
    if DL is not None: res['detalle_comisiones'] = {str(k): int(v) for k, v in DL.RESULTADO.value_counts().items()}
    if DC is not None: res['detalle_contratados'] = {str(k): int(v) for k, v in DC.RESULTADO.astype(str).str.split(' (', regex=False).str[0].value_counts().items()}
    res['notas'] = notas
    return res

if __name__ == '__main__':
    des = sys.argv[1].upper(); anio, mes = map(int, sys.argv[2].split('-'))
    cfg = rutas.DESARROLLOS.get(des, {})
    r = generar(des, anio, mes, cfg.get('controles') or [])
    print('  Controles usados: ' + (', '.join(os.path.basename(x) for x in (cfg.get('controles') or [])) or 'ninguno'))
    print(f"  Comisiones del mes: ${r['comisiones']:,.2f}")
    print(f"  Contratados del mes: {sum(r['contratados'].values())} " + str({k.lower(): v for k, v in r['contratados'].items()}))
    for (u, s), n in r['contratados_sede'].items(): print(f"     {u.lower()} · {s}: {n}")
    if 'detalle_comisiones' in r:
        d = r['detalle_comisiones']; ok = d.get('CUADRA', 0)
        print(f"  Comisiones del mes contra tu control: {ok} de {sum(d.values())} lotes cuadran.")
    for n in r.get('notas', []): print('    NOTA -> ' + n)
    print("  El detalle lote por lote está en las hojas DETALLE COMISIONES y DETALLE CONTRATADOS.")
