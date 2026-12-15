# Lee un control "de columnas por corte" (una fila por lote y una columna por pago; encabezado LOTE INVENTARIO o LOTE SISTEMA): una fila por lote y una columna por cada validación pagada.
# Devuelve (ventas, pagos): ventas = datos clave de cada fila; pagos = formato largo (lote, columna, monto).
import os, re, unicodedata, pickle
import pandas as pd

PALABRAS_PAGO = ('INTERNOMEX', 'RESGUARDO', 'CASAS PREMIUM', 'UPGRADE', 'WOOD CITY', 'REWARDS', 'GASTON', 'REESTRUCTURA', 'EXTEM', 'COMISION', 'COMSION', 'COMISON', 'ANTICIPO', 'MKT', 'PAGO')

def norm(s):
    if s is None: return ''
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper()
    return ' '.join(s.replace('\n', ' ').split())

def buscar_col(h, *nombres):
    """Índice de la primera columna cuyo encabezado es igual a alguno de los nombres; si no hay, la que lo contiene."""
    for n in nombres:
        for j, x in enumerate(h):
            if x == n: return j
    for n in nombres:
        for j, x in enumerate(h):
            if n in x: return j
    return None

NO_PAGO = ('TOTAL', 'DESCUENTO', 'CONFIRMACION', 'ADEUDO', 'PORCENTAJE', '%')

def columnas_pago(h):
    """Columnas de pago de un control de columnas por corte (h = encabezados normalizados).
    1a regla (la de Corregidora): entre COMISION TOTAL / ESTATUS y COMISION TOTAL PAGADA.
    Si no encuentra ninguna, 2a regla para controles armados distinto (p. ej. CMMQRO: "COMISON TOTAL" con typo,
    ESTATUS al final y encabezados tipo "PAGO 1 (EQUIPO X-5%)"): desde COMISION TOTAL y aceptando % en columnas de PAGO/COMISION."""
    cE = buscar_col(h, 'ESTATUS'); cT = buscar_col(h, 'COMISION TOTAL')
    fin = buscar_col(h, 'COMISION TOTAL PAGADA') or len(h)
    inicio = max([x for x in (cT, cE) if x is not None] or [0])
    cols = [j for j, x in enumerate(h) if inicio < j < fin and any(p in x for p in PALABRAS_PAGO)
            and not any(q in x for q in NO_PAGO) and x != 'COMISION CASA']
    if cols: return cols
    cT2 = buscar_col(h, 'COMISION TOTAL', 'COMISON TOTAL', 'COMSION TOTAL')
    inicio = cT2 if cT2 is not None else 0
    fin2 = buscar_col(h, 'COMISION TOTAL PAGADA', 'TOTAL COMISION PAGADA', 'TOTAL PAGADO COMISION') or len(h)
    if fin2 <= inicio: fin2 = len(h)
    return [j for j, x in enumerate(h) if inicio < j < fin2 and (x.startswith('PAGO') or x.startswith('COMISION') or any(p in x for p in PALABRAS_PAGO))
            and not any(q in x for q in ('TOTAL', 'DESCUENTO', 'CONFIRMACION', 'ADEUDO', 'PORCENTAJE')) and x != 'COMISION CASA']

def _filas(ruta):
    if ruta.lower().endswith('.xlsb'):
        from pyxlsb import open_workbook
        with open_workbook(ruta) as wb:
            hoja = wb.sheets[0]
            with wb.get_sheet(hoja) as sh:
                return hoja, [[c.v for c in r] for r in sh.rows()]
    import openpyxl
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    return ws.title, [list(r) for r in ws.iter_rows(values_only=True)]

def _fecha(x):
    if isinstance(x, (int, float)) and 30000 < x < 60000: return pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(x))
    if hasattr(x, 'year'): return pd.Timestamp(x)
    return pd.NaT

def leer(ruta, memoria_dir=None):
    firma = (os.path.basename(ruta), os.path.getsize(ruta), int(os.path.getmtime(ruta)))
    mem = os.path.join(memoria_dir, 'memoria_ctl4_' + re.sub(r'[^A-Za-z0-9]+', '_', os.path.basename(ruta)) + '.pkl') if memoria_dir else None
    if mem and os.path.exists(mem):
        k, datos = pd.read_pickle(mem)
        if k == firma: return datos
    hoja, rows = _filas(ruta)
    hi = next((i for i, r in enumerate(rows[:20]) if any(norm(x) in ('LOTE INVENTARIO', 'LOTE SISTEMA') for x in r if x is not None)), None)
    if hi is None:
        raise ValueError(f'No encontré la columna "LOTE INVENTARIO" ni "LOTE SISTEMA" en las primeras 20 filas de la hoja "{hoja}" de {os.path.basename(ruta)}. '
                         'Este control está armado de otra forma (por ejemplo, con hoja COMISIONES PAGADAS); avisa a Control Interno para adaptarlo.')
    h = [norm(x) for x in rows[hi]]
    col = lambda *n: buscar_col(h, *n)
    cL = col('LOTE INVENTARIO', 'LOTE SISTEMA')
    # si el control tiene la columna con la nomenclatura nueva del CRM (ej. «LOTE NUEVO INVENTARIO 2025»), se usa esa y, si está vacía, la anterior
    cN = next((k for k, x in enumerate(h) if x.startswith('LOTE NUEVO')), None); cS = col('SEDE'); cE = col('ESTATUS'); cF = col('FECHA CONTRATACION SISTEMA (ESTATUS 15)', 'ESTATUS 15')
    cC = col('CLIENTE'); cR = col('REFERENCIA BANCARIA', 'REFERENCIA')
    pago_cols = columnas_pago(h)
    ventas, pagos = [], []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        lote = r[cL] if cL is not None and cL < len(r) else None
        nuevo = r[cN] if cN is not None and cN < len(r) else None
        if isinstance(nuevo, str) and re.match(r'^[A-Z]{2,}[A-Z0-9]*-[A-Z0-9Ñ]+-[A-Z0-9]+', nuevo.strip().upper()): lote = nuevo
        lt = str(lote).strip().upper() if lote is not None else ''
        if not lt or norm(lote) in ('TOTAL', 'N/A') or not (lt.startswith(('C', 'P', 'M')) or re.match(r'^[A-Z]{2,}[A-Z0-9]*-[A-Z0-9-]+$', lt)): continue
        lote = str(lote).strip().upper()
        g = lambda j: r[j] if j is not None and j < len(r) else None
        ventas.append({'FILA_CONTROL': i, 'LOTE': lote, 'CLIENTE': g(cC), 'REFERENCIA': g(cR), 'SEDE_CONTROL': g(cS),
                       'ESTATUS_CONTROL': g(cE), 'FECHA_ESTATUS15_CONTROL': _fecha(g(cF))})
        for j in pago_cols:
            v = g(j)
            if isinstance(v, (int, float)) and abs(v) > 0.004:
                pagos.append({'FILA_CONTROL': i, 'COL': j, 'LOTE': lote, 'SEDE_CONTROL': g(cS), 'COLUMNA_CONTROL': str(rows[hi][j]).strip(), 'MONTO': round(float(v), 2)})
    cols = pd.DataFrame({'COL': pago_cols, 'COLUMNA_CONTROL': [str(rows[hi][j]).strip() for j in pago_cols],
                         'ARRIBA': [[rows[k][j] if j < len(rows[k]) else None for k in range(hi)] for j in pago_cols]})
    datos = (pd.DataFrame(ventas), pd.DataFrame(pagos), hoja, cols)
    if mem: pd.to_pickle((firma, datos), mem)
    return datos
