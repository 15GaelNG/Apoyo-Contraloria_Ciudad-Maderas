# Lee el CONTROL de un desarrollo (copia local; nunca el archivo del servidor) y devuelve:
#   datos  -> una fila por renglón de la hoja principal (datos de la venta que hoy solo están en el control:
#             superficie, $/m², fecha de firma del cliente, Estatus 15, plazo, comisionistas, sede…)
#   pagos  -> histórico de pagos de comisión en formato largo (una fila por pago)
# Reconoce los dos formatos que existen:
#   A) "COMISIONES PAGADAS" en filas (modelo CONTROL GENERAL CDMAGS) + columnas por corte que hayan quedado en la hoja principal
#   B) "una columna por corte" (controles de Corregidora: CMCQRO, CPCQRO…)
import os, re, warnings
warnings.filterwarnings('ignore')
import pandas as pd, numpy as np
import control_columnas
from utilidades import norm, clave, mes_en_texto, fecha_excel, tipo_desde_texto, limpia_sede, MESES

# ------------------------------------------------------------------ lectura cruda (con memoria)
def _hojas(ruta):
    if ruta.lower().endswith('.xlsb'):
        from pyxlsb import open_workbook
        with open_workbook(ruta) as wb: return list(wb.sheets)
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True); n = wb.sheetnames; wb.close(); return n

_LEIDAS = {}
def _filas(ruta, hoja):
    """Renglones de una hoja (se guardan en memoria para no leer dos veces la misma hoja: los .xlsb grandes tardan)."""
    k = (ruta, hoja)
    if k not in _LEIDAS:
        if len(_LEIDAS) > 3: _LEIDAS.clear()
        _LEIDAS[k] = _filas_leer(ruta, hoja)
    return _LEIDAS[k]

def _filas_leer(ruta, hoja):
    if ruta.lower().endswith('.xlsb'):
        from pyxlsb import open_workbook
        with open_workbook(ruta) as wb:
            with wb.get_sheet(hoja) as sh: return [[c.v for c in r] for r in sh.rows()]
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    rows = [list(r) for r in wb[hoja].iter_rows(values_only=True)]; wb.close(); return rows

def _memoria(ruta, memoria_dir, etiqueta, fn):
    firma = (os.path.basename(ruta), os.path.getsize(ruta), int(os.path.getmtime(ruta)))
    mem = os.path.join(memoria_dir, f'memoria_{etiqueta}_' + re.sub(r'[^A-Za-z0-9]+', '_', os.path.basename(ruta)) + '.pkl')
    if os.path.exists(mem):
        try:
            k, datos = pd.read_pickle(mem)
            if k == firma: return datos
        except Exception: pass
    datos = fn(); pd.to_pickle((firma, datos), mem); return datos

# ------------------------------------------------------------------ hoja principal
CAMPOS = {   # nombre estándar <- encabezados posibles (normalizados)
    'REFERENCIA_CONTROL': ['REFERENCIA BANCARIA'], 'CLIENTE_CONTROL': ['CLIENTE'], 'SUPERFICIE': ['SUP.', 'SUP', 'SUPERFICIE'],
    'PRECIO_M2_CONTROL': ['$M2', 'PRECIO $M2', 'PRECIO M2'], 'COSTO_TOTAL_CONTROL': ['COSTO TOTAL'],
    'TIPO_CONTRATO_CONTROL': ['TIPO DE CONTRATO'], 'FIRMA_CLIENTE_CONTROL': ['FECHA DE CONTRATO'],
    'FECHA_ESTATUS15_CONTROL': ['FECHA CONTRATACION SISTEMA (ESTATUS 15)'], 'PLAZO_CONTROL': ['PLAZO'],
    'INICIO_MENSUALIDAD_CONTROL': ['INICIO DE MENSUALIDAD', 'FECHA INICIO DE MENS.'],
    'MENSUALIDAD_MSI': ['MENSUALIDAD MSI', 'MENSUALIDADES SIN/INT'], 'MENSUALIDAD_ENG_DIFERIDO': ['MENSUALIDADES DIFERIDAS.', 'MENSUALIDAD ENG. DIFERIDO', 'MENSUALIDADES CON ENGANCHE DIFERIDO'],
    'MENSUALIDAD_1': ['MENSUALIDAD 1%', 'MENSUALIDADES CON EL 1% SSI'], 'MENSUALIDAD_1_25': ['MENSUALIDAD 1.25%', 'MENSUALIDADES CON EL 1.25% SSI'],
    'MENSUALIDAD_1_50': ['MENSUALIDAD 1.50%', 'MENSUALIDADES CON/INT. 1.50% SSI'],
    'PRIMER_APARTADO_CONTROL': ['FECHA DEL PRIMER APARTADO', 'FECHA 1ER DEPOSITO'], 'PCT_ENGANCHE_CONTROL': ['% ENGANCHE'],
    'ENGANCHE_CONTROL': ['ENGANCHES/ APARTADOS', 'ENGANCHES', 'ENGANCHES/APARTADOS'], 'COMISION_TOTAL_CONTROL': ['COMISION TOTAL'],
    'PCT_COMISION_CONTROL': ['% COMISION'], 'SUBDIRECTOR_CONTROL': ['SUBDIRECTOR'], 'GERENTE_CONTROL': ['GERENTE'],
    'COORDINADOR_CONTROL': ['COORDINADOR'], 'ASESOR_CONTROL': ['ASESOR'], 'SEDE_CONTROL': ['SEDE'], 'ESTATUS_CONTROL': ['ESTATUS'],
    'MODALIDAD_CONTROL': ['MODALIDAD DE VENTA', 'MODALIDAD'],
}
def fecha_amplia(x):
    """Como fecha_excel, pero sin descartar años raros (2125, 2031, 2002…): así se pueden reportar como fechas mal capturadas."""
    try:
        if isinstance(x, bool): return pd.NaT
        if isinstance(x, str) and re.fullmatch(r'\s*\d+(\.\d+)?\s*', x): x = float(x)     # número guardado como texto (copia _RAW)
        if isinstance(x, (int, float)) and not pd.isna(x):
            return pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(x)) if 1 <= x < 100000 else pd.NaT
        return fecha_excel(x)
    except Exception: return pd.NaT

FECHAS = ('FIRMA_CLIENTE_CONTROL', 'FECHA_ESTATUS15_CONTROL', 'INICIO_MENSUALIDAD_CONTROL', 'PRIMER_APARTADO_CONTROL')

def _hoja_principal(ruta, hojas):
    """La hoja del control: la primera que tenga 'LOTE INVENTARIO' o 'LOTE SISTEMA' en sus primeras 20 filas."""
    for h in hojas[:4]:
        rows = _filas(ruta, h)
        hi = next((i for i, r in enumerate(rows[:20]) if any(control_columnas.es_encabezado_lote(x) for x in r if x is not None)), None)
        if hi is not None: return h, rows, hi
    return None, None, None

def _leer_principal(ruta):
    hojas = _hojas(ruta)
    h, rows, hi = _hoja_principal(ruta, hojas)
    if h is None: raise ValueError(f'No encontré la columna "LOTE INVENTARIO" ni "LOTE SISTEMA" en {os.path.basename(ruta)}.')
    hdr = [norm(x) for x in rows[hi]]
    def col(nombres):
        for n in nombres:
            for j, x in enumerate(hdr):
                if x == n: return j
        return None
    cL = control_columnas.columna_lote(hdr, rows[hi + 1:hi + 400]); cN = next((k for k, x in enumerate(hdr) if x.startswith('LOTE NUEVO')), None)
    idx = {k: col(v) for k, v in CAMPOS.items()}
    if idx['SEDE_CONTROL'] is None: idx['SEDE_CONTROL'] = col(['PLAZA'])          # controles de Península: PLAZA en lugar de SEDE
    if idx['FECHA_ESTATUS15_CONTROL'] is None: idx['FECHA_ESTATUS15_CONTROL'] = next((j for j, x in enumerate(hdr) if 'FECHA' in x and 'ESTATUS 15' in x), None)
    out = []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        g = lambda j: r[j] if j is not None and j < len(r) else None
        lote = g(cL); nuevo = g(cN)
        if isinstance(nuevo, str) and re.match(r'^[A-Z]{2,}[A-Z0-9]*-[A-Z0-9Ñ]+-[A-Z0-9]+', nuevo.strip().upper()): lote = nuevo
        lt = str(lote).strip().upper() if lote is not None else ''
        if not re.match(r'^[A-Z]{2,}[A-Z0-9]*-[A-Z0-9Ñ]+-[A-Z0-9-]+$', lt): continue
        d = {'FILA_CONTROL': i, 'LOTE_CONTROL': lt}
        for k, j in idx.items(): d[k] = g(j)
        out.append(d)
    D = pd.DataFrame(out)
    if len(D):
        for c in FECHAS:
            D[c + '_RAW'] = D[c].map(lambda x: None if x is None else str(x))
            D[c] = D[c].map(fecha_amplia)
        for c in ('SUPERFICIE', 'PRECIO_M2_CONTROL', 'COSTO_TOTAL_CONTROL', 'COMISION_TOTAL_CONTROL', 'ENGANCHE_CONTROL', 'PLAZO_CONTROL',
                  'MENSUALIDAD_MSI', 'MENSUALIDAD_ENG_DIFERIDO', 'MENSUALIDAD_1', 'MENSUALIDAD_1_25', 'MENSUALIDAD_1_50'):
            D[c] = pd.to_numeric(D[c], errors='coerce')
        D['CANCELADO_EN_CONTROL'] = D.LOTE_CONTROL.astype(str).str.contains(r'-C\d*$') | D.ESTATUS_CONTROL.astype(str).str.upper().str.contains('CANCEL') | \
                                    D.REFERENCIA_CONTROL.astype(str).str.upper().str.contains(r'-C\d*$')
        D['LOTE'] = D.LOTE_CONTROL.astype(str).str.replace(r'-C\d*$', '', regex=True)
    return D, h, hojas

# ------------------------------------------------------------------ formato A: COMISIONES PAGADAS en filas
PUESTOS_FILAS = {'ASESOR': 'Asesor', 'COORDINADOR': 'Coordinador', 'GERENTE': 'Gerente', 'MKTD COMISION': 'MKTD', 'MKTD': 'MKTD',
                 'DIRECTOR': 'Director', 'SUBDIRECTOR': 'Subdirector'}

def _pagos_filas(ruta, hoja):
    rows = _filas(ruta, hoja)
    hp = next((i for i, r in enumerate(rows[:15]) if any(norm(x) == 'FECHA DE VALIDACION' for x in r if x is not None)), None)
    if hp is None: return pd.DataFrame()
    hdr = [norm(x) for x in rows[hp]]
    def col(*ns):
        for n in ns:
            if n in hdr: return hdr.index(n)
        return None
    cF, cV, cR, cC, cK, cL, cT, cE, cS = (col('FECHA DE VALIDACION'), col('VALIDACION'), col('REFERENCIA BANCARIA', 'REFERENCIA'), col('CLIENTE'),
                                         col('CLUSTER', 'CONDOMINIO'), col('LOTE', 'LOTE SISTEMA'), col('COMISION TOTAL'), col('ESTATUS CONTRATO', 'ESTATUS'), col('SEDE'))
    pcols = {}
    for j, x in enumerate(hdr):
        if x in PUESTOS_FILAS and PUESTOS_FILAS[x] not in pcols.values() and (cV is None or j < max(cV, cT or 0) + 1 or j < 20): pcols[j] = PUESTOS_FILAS[x]
    out = []
    for i, r in enumerate(rows[hp + 1:], start=hp + 2):
        g = lambda j: r[j] if j is not None and j < len(r) else None
        lote = g(cL)
        if lote is None or not str(lote).strip(): continue
        f = fecha_excel(g(cF)); val = g(cV)
        for j, p in pcols.items():
            v = g(j)
            if isinstance(v, (int, float)) and abs(v) > 0.004:
                out.append({'FILA_CONTROL': i, 'FECHA_PAGO': f, 'VALIDACION_ORIGINAL': val, 'REFERENCIA': g(cR), 'CLIENTE': g(cC), 'CONDOMINIO': g(cK),
                            'LOTE_CONTROL': str(lote).strip().upper(), 'ESTATUS_CONTRATO': g(cE), 'SEDE': g(cS), 'PUESTO': p, 'MONTO': round(float(v), 2)})
    P = pd.DataFrame(out)
    if len(P):
        P['TIPO_VALIDACION'] = P.VALIDACION_ORIGINAL.map(tipo_desde_texto)
        P['FUENTE_FECHA'] = 'fecha de validación de la pestaña COMISIONES PAGADAS'
        P['ORIGEN'] = 'HISTÓRICO CONTROL (COMISIONES PAGADAS)'; P['ARCHIVO_ORIGEN'] = os.path.basename(ruta) + ' · ' + hoja
    return P

def _columnas_en_principal(ruta, hoja, P_filas):
    """Pagos capturados como una columna por corte en la hoja principal de un control en filas (p. ej. CDMAGS jul-2024 a mar-2025).
    Si ese mismo corte (tipo y fecha) ya está en COMISIONES PAGADAS, la columna no se cuenta (evita la doble captura)."""
    rows = _filas(ruta, hoja)
    hi = next((i for i, r in enumerate(rows[:20]) if any(control_columnas.es_encabezado_lote(x) for x in r if x is not None)), None)
    hdr = [norm(x) for x in rows[hi]]
    cL = control_columnas.columna_lote(hdr, rows[hi + 1:hi + 400])
    ini = max([j for j, x in enumerate(hdr) if x in ('FECHA CONTRATACION SISTEMA (ESTATUS 15)', 'COMENTARIOS', 'NO LOTE')] or [len(hdr)])
    palabras = ('INTERNOMEX', 'RESGUARDO', 'CASAS PREMIUM', 'UPGRADE', 'WOOD', 'REWARDS', 'GASTON', 'REESTRUCTURA', 'EXTEM', 'VALIDACION DE COMISIONES')
    cols = [j for j, x in enumerate(hdr) if j > ini and any(p in x for p in palabras)]
    ya = set()
    if len(P_filas):
        ya = {(t, f.normalize()) for t, f in zip(P_filas.TIPO_VALIDACION, P_filas.FECHA_PAGO) if pd.notna(f)}
    out, omitidas, anterior = [], [], pd.NaT
    for j in cols:
        h = str(rows[hi][j]).strip(); f = fecha_excel(h); t = tipo_desde_texto(h); fuente = 'fecha en el encabezado de la columna'
        if pd.isna(f):
            m, y = mes_en_texto(h)
            if m and y: f = pd.Timestamp(y, m, 1) + pd.offsets.MonthEnd(0); fuente = 'mes y año del encabezado'
            elif m and pd.notna(anterior):
                y = anterior.year + (1 if m < anterior.month else 0); f = pd.Timestamp(y, m, 1) + pd.offsets.MonthEnd(0); fuente = 'mes del encabezado (año de la columna anterior)'
            else: f = anterior; fuente = 'misma fecha que la columna anterior'
        anterior = f
        if pd.notna(f) and (t, f.normalize()) in ya: omitidas.append(h); continue
        for i, r in enumerate(rows[hi + 1:], start=hi + 2):
            v = r[j] if j < len(r) else None
            if isinstance(v, (int, float)) and abs(v) > 0.004:
                lote = r[cL] if cL < len(r) else None
                if lote is None: continue
                out.append({'FILA_CONTROL': i, 'FECHA_PAGO': f, 'VALIDACION_ORIGINAL': h, 'LOTE_CONTROL': str(lote).strip().upper(), 'PUESTO': 'Sin desglose (total del lote)',
                            'MONTO': round(float(v), 2), 'TIPO_VALIDACION': t, 'FUENTE_FECHA': fuente,
                            'ORIGEN': 'HISTÓRICO CONTROL (columna por corte)', 'ARCHIVO_ORIGEN': os.path.basename(ruta) + ' · ' + hoja})
    return pd.DataFrame(out), omitidas

# ------------------------------------------------------------------ formato B: una columna por corte (lógica probada con Corregidora)
TIPO_HIST = {'INTERNOMEX': 'INTERNOMEX', 'INTERNOMEX EXTEMPORANEA': 'INTERNOMEX', 'RESGUARDO': 'RESGUARDOS TERRENOS', 'RESGUARDO CASAS': 'RESGUARDOS CASAS',
             'CASAS PREMIUM': 'CASAS PREMIUM', 'CASAS PREMIUM EXTEMPORANEA': 'CASAS PREMIUM', 'CASAS PREMIUM WOOD CITY': 'CASAS PREMIUM WOOD CITY',
             'UPGRADE': 'UPGRADE', 'WOOD CITY': 'WOOD CITY', 'MADERAS REWARDS': 'MADERAS REWARDS', 'GASTON JURY': 'COMISIONES GASTON JURY', 'REESTRUCTURA': 'REESTRUCTURA'}
def _tipo_columna(h):
    n = norm(h); t = clave(h)[0]
    if t in TIPO_HIST: return TIPO_HIST[t]
    if 'MKT' in n: return 'MKT (CLUB MADERAS)'
    if 'ANTICIPO' in n: return 'ANTICIPO'
    if 'SUMA' in n: return 'SUMA DE VARIOS CORTES (sin detalle)'
    return 'COMISIÓN (sin tipo en el control)'

def _fechas_columnas(cols):
    cols = cols.sort_values('COL').copy(); f, fuente = [], []
    for arriba, h in zip(cols.ARRIBA, cols.COLUMNA_CONTROL):
        d = pd.NaT; src = ''
        for x in reversed(arriba):
            d = fecha_excel(x)
            if pd.notna(d) and 2015 <= d.year <= 2030: src = 'fecha arriba del encabezado'; break
            d = pd.NaT
        if pd.isna(d):
            d = fecha_excel(h)
            if pd.notna(d) and not (2015 <= d.year <= 2030): d = pd.NaT
            if pd.notna(d): src = 'fecha en el encabezado'
        if pd.isna(d):
            m, y = mes_en_texto(h)
            if m and y: d = pd.Timestamp(y, m, 1) + pd.offsets.MonthEnd(0); src = 'mes y año del encabezado'
        f.append(d); fuente.append(src)
    cols['FECHA_PAGO'] = pd.Series(f, index=cols.index); cols['FUENTE_FECHA'] = fuente
    sin = cols.FECHA_PAGO.isna(); cols['FECHA_PAGO'] = cols.FECHA_PAGO.ffill()
    cols.loc[sin & cols.FECHA_PAGO.notna(), 'FUENTE_FECHA'] = 'misma fecha que la columna anterior'
    return cols

def _pagos_columnas(ruta, memoria_dir):
    cv, cp, hoja, cols = control_columnas.leer(ruta, memoria_dir)
    notas = []
    if not len(cp): return pd.DataFrame(), notas
    es_suma = pd.Series([bool(re.search('SUMA|SUBTOTAL|ACUMULAD', norm(x))) for x in cols.COLUMNA_CONTROL], index=cols.index, dtype=bool)
    subt = cols[es_suma].copy(); cols = _fechas_columnas(cols[~es_suma]); quitar = []
    for _, r in subt.iterrows():
        fs = [fecha_excel(x) for x in re.findall(r'\d{1,2}[/-][A-Z]{3}[A-Z]*[/-]\d{2,4}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}', norm(r.COLUMNA_CONTROL))]
        fs = [f for f in fs if pd.notna(f)]
        ini, fin_ = (min(fs), max(fs)) if len(fs) >= 2 else (pd.Timestamp('1900-01-01'), pd.Timestamp('2100-01-01'))
        det = cp.merge(cols[['COL', 'FECHA_PAGO']], on='COL')
        con_detalle = set(det[(det.FECHA_PAGO >= ini) & (det.FECHA_PAGO <= fin_)].FILA_CONTROL)
        filas = cp[cp.COL == r.COL]; dup = filas[filas.FILA_CONTROL.isin(con_detalle)]; quitar += list(dup.index)
        notas.append(f'Columna de suma de varios cortes "{r.COLUMNA_CONTROL}": {len(filas) - len(dup)} filas solo tienen esta suma (se cuenta); {len(dup)} ya tenían el detalle (no se cuenta dos veces).')
        subt.loc[r.name, 'FECHA_FIJA'] = fin_
    cp = cp.drop(index=quitar)
    if len(subt):
        subt = subt.assign(FECHA_PAGO=subt.FECHA_FIJA, FUENTE_FECHA='fin del periodo de la columna de suma')
        cols = pd.concat([cols, subt.drop(columns=['FECHA_FIJA'])], ignore_index=True)
    cols['TIPO_VALIDACION'] = cols.COLUMNA_CONTROL.map(_tipo_columna)
    p = cp.merge(cols[['COL', 'FECHA_PAGO', 'FUENTE_FECHA', 'TIPO_VALIDACION']], on='COL', how='left')
    P = pd.DataFrame({'FILA_CONTROL': p.FILA_CONTROL, 'FECHA_PAGO': p.FECHA_PAGO, 'VALIDACION_ORIGINAL': p.COLUMNA_CONTROL, 'LOTE_CONTROL': p.LOTE,
                      'SEDE': p.SEDE_CONTROL, 'PUESTO': 'Sin desglose (total del lote)', 'MONTO': p.MONTO, 'TIPO_VALIDACION': p.TIPO_VALIDACION,
                      'FUENTE_FECHA': p.FUENTE_FECHA, 'ORIGEN': 'HISTÓRICO CONTROL (columna por corte)', 'ARCHIVO_ORIGEN': os.path.basename(ruta) + ' · ' + hoja})
    return P, notas

# ------------------------------------------------------------------ punto de entrada
def leer(ruta, memoria_dir):
    """(datos, pagos, info) de un archivo de control."""
    def trabajo():
        D, hoja, hojas = _leer_principal(ruta)
        pag = next((h for h in hojas if norm(h) == 'COMISIONES PAGADAS'), None)
        notas = []
        if pag is not None:
            Pf = _pagos_filas(ruta, pag)
            Pc, omit = _columnas_en_principal(ruta, hoja, Pf)
            if omit: notas.append('Columnas de la hoja principal que ya estaban en COMISIONES PAGADAS (no se cuentan dos veces): ' + '; '.join(omit))
            P = pd.concat([Pf, Pc], ignore_index=True); formato = 'Pestaña COMISIONES PAGADAS (en filas)'
        else:
            P, notas = _pagos_columnas(ruta, memoria_dir); formato = 'Una columna por corte'
        if len(P):
            P['LOTE'] = P.LOTE_CONTROL.astype(str).str.strip().str.upper().str.replace(r'-C\d*$', '', regex=True)
            P['SEDE'] = P.SEDE.map(limpia_sede) if 'SEDE' in P else None
        return D, P, {'archivo': os.path.basename(ruta), 'hoja': hoja, 'formato': formato, 'notas': notas}
    D, P, info = _memoria(ruta, memoria_dir, 'ctlMG3', trabajo)
    if len(D):     # las fechas se vuelven a interpretar desde el valor original (así una mejora en la lectura de fechas no obliga a releer el control)
        D = D.copy()
        for c in FECHAS:
            if c + '_RAW' in D: D[c] = D[c + '_RAW'].map(fecha_amplia)
    return D, P, info
