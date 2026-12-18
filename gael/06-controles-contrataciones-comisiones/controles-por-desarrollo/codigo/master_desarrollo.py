# MASTER DE COMISIONES para desarrollos con control "de columnas por corte" (como los de Corregidora), con el mismo orden que el de CDMAGS:
# LEEME, CONTRATADOS, COMPARACION, RESUMEN, POR LOTE, VENTAS, PAGOS, VERIFICACION, CALIDAD DE DATOS, CATALOGOS, BITACORA.
#   python master_desarrollo.py CMCQRO
import sys, os, re, json, glob, warnings
warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd, numpy as np
import control_columnas
from reporte_desarrollo import norm, clave, mes_en_texto, uso_de_lote, limpia_sede, sede_control, sede_de_venta, MESES, M3

MES3 = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC']
num = lambda s: pd.to_numeric(s, errors='coerce')

# ------------------------------------------------------------ fechas de las columnas del control
def fecha_texto(x):
    if x is None: return pd.NaT
    if hasattr(x, 'year'): return pd.Timestamp(x)
    if isinstance(x, (int, float)):
        return pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(x)) if 30000 < x < 60000 else pd.NaT
    n = norm(x)
    m = re.search(r'(\d{1,2})[-/ ](\d{1,2})[-/ ](\d{2,4})', n)
    if m:
        y = int(m.group(3)); y = y + 2000 if y < 100 else y
        try: return pd.Timestamp(y, int(m.group(2)), int(m.group(1)))
        except Exception: pass
    m = re.search(r'(\d{1,2})[-/ ]?(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)[A-Z]*[-/ ]*(\d{4}|\d{2})?\b', n)
    if m and m.group(3):
        y = int(m.group(3)); y = y + 2000 if y < 100 else y
        try: return pd.Timestamp(y, MES3.index(m.group(2)) + 1, int(m.group(1)))
        except Exception: pass
    return pd.NaT

def fechas_columnas(cols):
    """Fecha de cada columna de pago: 1) fecha escrita arriba del encabezado; 2) fecha dentro del encabezado;
    3) mes y año del encabezado (último día del mes); 4) la de la columna anterior."""
    cols = cols.sort_values('COL').copy()
    f, fuente = [], []
    for arriba, h in zip(cols.ARRIBA, cols.COLUMNA_CONTROL):
        d = pd.NaT; src = ''
        for x in reversed(arriba):
            d = fecha_texto(x)
            if pd.notna(d) and 2015 <= d.year <= 2030: src = 'fecha arriba del encabezado'; break
            d = pd.NaT
        if pd.isna(d):
            d = fecha_texto(h)
            if pd.notna(d) and not (2015 <= d.year <= 2030): d = pd.NaT     # números del encabezado que no son fechas (ej. 39048)
            if pd.notna(d): src = 'fecha en el encabezado'
        if pd.isna(d):
            m, y = mes_en_texto(h)
            if m and y: d = pd.Timestamp(y, m, 1) + pd.offsets.MonthEnd(0); src = 'mes y año del encabezado'
        f.append(d); fuente.append(src)
    cols['FECHA_PAGO'] = pd.Series(f, index=cols.index); cols['FUENTE_FECHA'] = fuente
    sin = cols.FECHA_PAGO.isna()
    cols['FECHA_PAGO'] = cols.FECHA_PAGO.ffill()
    cols.loc[sin & cols.FECHA_PAGO.notna(), 'FUENTE_FECHA'] = 'misma fecha que la columna anterior'
    return cols

TIPO_HIST = {'INTERNOMEX': 'INTERNOMEX', 'INTERNOMEX EXTEMPORANEA': 'INTERNOMEX', 'RESGUARDO': 'RESGUARDOS TERRENOS', 'RESGUARDO CASAS': 'RESGUARDOS CASAS',
             'CASAS PREMIUM': 'CASAS PREMIUM', 'CASAS PREMIUM EXTEMPORANEA': 'CASAS PREMIUM', 'CASAS PREMIUM WOOD CITY': 'CASAS PREMIUM WOOD CITY',
             'UPGRADE': 'UPGRADE', 'WOOD CITY': 'WOOD CITY', 'MADERAS REWARDS': 'MADERAS REWARDS', 'GASTON JURY': 'COMISIONES GASTON JURY', 'REESTRUCTURA': 'REESTRUCTURA'}
def tipo_columna(h):
    n = norm(h); t = clave(h)[0]
    if t in TIPO_HIST: return TIPO_HIST[t]
    if 'MKT' in n: return 'MKT (CLUB MADERAS)'
    if 'ANTICIPO' in n: return 'ANTICIPO'
    if 'SUMA' in n: return 'SUMA DE VARIOS CORTES (sin detalle)'
    return 'COMISIÓN (encabezado sin tipo)'

PMAP = {'ASESOR': 'Asesor', 'ASESOR FINANCIERO': 'Asesor', 'COORDINADOR DE VENTAS': 'Coordinador', 'LIDER COMERCIAL': 'Coordinador',
        'GERENTE': 'Gerente', 'EMBAJADOR': 'Gerente', 'SUBDIRECTOR': 'Subdirector', 'SUBDIRECTOR COMERCIAL': 'Subdirector',
        'DIRECTOR': 'Director', 'DIRECTOR COMERCIAL GENERAL': 'Director'}
def tipo_validacion(r):
    t = str(r.TIPO_VALIDACION)
    if 'RESGUARDO' in t: return 'RESGUARDOS CASAS' if r.GRUPO == 'CASAS' else 'RESGUARDOS TERRENOS'
    return t.replace(' EXTEMPORANEA', '')

def armar(des):
    cfg = rutas.DESARROLLOS[des]
    from reporte_desarrollo import crm, pagos_mes
    ven, e15, descargado = crm(des)
    # ---------------- PAGOS del control (histórico)
    hist, ver_cols, cal = [], [], []
    for ruta in list(cfg.get('controles') or []):
        if not ruta or not os.path.exists(ruta): continue
        cv, cp, hoja, cols = control_columnas.leer_o_vacio(ruta, rutas.TRABAJO)
        # columnas de suma de varios cortes: se cuentan solo en las filas que NO tienen el detalle por corte de ese periodo
        es_suma = pd.Series([bool(re.search('SUMA|SUBTOTAL|ACUMULAD', norm(x))) for x in cols.COLUMNA_CONTROL], index=cols.index, dtype=bool)
        subt = cols[es_suma].copy(); cols = fechas_columnas(cols[~es_suma])
        quitar = []
        for _, r in subt.iterrows():
            fs = [fecha_texto(x) for x in re.findall(r'\d{1,2}[/-][A-Z]{3}[A-Z]*[/-]\d{2,4}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}', norm(r.COLUMNA_CONTROL))]
            fs = [f for f in fs if pd.notna(f)]
            ini, fin_ = (min(fs), max(fs)) if len(fs) >= 2 else (pd.Timestamp('1900-01-01'), pd.Timestamp('2100-01-01'))
            det = cp.merge(cols[['COL', 'FECHA_PAGO']], on='COL')
            con_detalle = set(det[(det.FECHA_PAGO >= ini) & (det.FECHA_PAGO <= fin_)].FILA_CONTROL)
            filas = cp[cp.COL == r.COL]
            dup = filas[filas.FILA_CONTROL.isin(con_detalle)]; quitar += list(dup.index)
            cal.append((f'Columna de suma de varios cortes: "{r.COLUMNA_CONTROL}"', round(filas.MONTO.sum(), 2),
                        f'{len(filas) - len(dup)} filas solo tienen esta suma (se cuenta, con fecha {fin_:%d/%m/%Y}); {len(dup)} ya tenían el detalle (no se cuenta dos veces)'))
            subt.loc[r.name, 'FECHA_FIJA'] = fin_
        cp = cp.drop(index=quitar)
        if len(subt):
            subt = subt.assign(FECHA_PAGO=subt.FECHA_FIJA, FUENTE_FECHA='fin del periodo de la columna de suma')
            cols = pd.concat([cols, subt.drop(columns=['FECHA_FIJA'])], ignore_index=True)
        cols['TIPO_VALIDACION'] = cols.COLUMNA_CONTROL.map(tipo_columna)
        cols['CONTROL'] = os.path.basename(ruta)
        ver_cols.append(cols.drop(columns=['ARRIBA']))
        p = cp.merge(cols[['COL', 'FECHA_PAGO', 'FUENTE_FECHA', 'TIPO_VALIDACION']], on='COL', how='left')
        p['ARCHIVO_ORIGEN'] = os.path.basename(ruta); p['ORIGEN'] = 'HISTÓRICO CONTROL ' + ('COMERCIAL' if 'COMER' in norm(hoja + ruta) else 'HABITACIONAL')
        hist.append(p)
        cal += [('Filas (ventas) en ' + os.path.basename(ruta), len(cv), ''),
                ('Columnas de pago en ' + os.path.basename(ruta), len(cols), 'Una columna por corte'),
                ('  de ellas con fecha tomada del mes del encabezado o de la columna anterior', int(cols.FUENTE_FECHA.isin(['mes y año del encabezado', 'misma fecha que la columna anterior']).sum()), 'La fecha exacta del corte no está escrita'),
                ('  de ellas sin tipo de validación en el encabezado (ej. "COMISION 61")', int((cols.TIPO_VALIDACION == 'COMISIÓN (encabezado sin tipo)').sum()), 'Histórico 2019-2022 principalmente'),
                ('Filas sin sede o con N/A en ' + os.path.basename(ruta), int(cv.SEDE_CONTROL.map(limpia_sede).isna().sum()), ''),
                ('Variantes distintas escritas en la columna Sede', int(cv.SEDE_CONTROL.dropna().astype(str).str.strip().nunique()), 'Ej. CDMX / Ciudad de México / CIUDAD DE MEXICO'),
                ('Pagos con monto negativo (ajustes o descuentos)', int((cp.MONTO < 0).sum()), '')]
    H = pd.concat(hist, ignore_index=True)
    # corte: desde el primer mes con validaciones leídas para este desarrollo se usan las validaciones (traen el detalle por puesto)
    P = pd.read_pickle(rutas.t('pagos_todos.pkl'))
    pv = P[P.PROYECTO.astype(str).str.strip().str.upper() == des]
    meses_val = sorted({(f.year, f.month) for f in pv.FECHA_ARCHIVO.dropna()})
    corte = pd.Timestamp(*meses_val[0], 1) if meses_val else pd.Timestamp('2100-01-01')
    H = H[H.FECHA_PAGO < corte]
    PH = pd.DataFrame({'FECHA_PAGO': H.FECHA_PAGO, 'TIPO_VALIDACION': H.TIPO_VALIDACION, 'VALIDACION_ORIGINAL': H.COLUMNA_CONTROL,
                       'LOTE': H.LOTE, 'CLIENTE': pd.NA, 'SEDE': H.SEDE_CONTROL.map(limpia_sede), 'PUESTO': 'Sin desglose (total del lote)',
                       'COMISIONISTA': pd.NA, 'MONTO': H.MONTO.round(2), 'COLUMNA_MONTO': 'COLUMNA DEL CONTROL', 'ORIGEN': H.ORIGEN,
                       'ARCHIVO_ORIGEN': H.ARCHIVO_ORIGEN, 'FUENTE_FECHA': H.FUENTE_FECHA, 'ID_UNICO': pd.NA})
    # ---------------- PAGOS de las validaciones (desde el corte)
    V_ = []
    for (y, m) in meses_val:
        a = pagos_mes(des, y, m)
        if len(a): V_.append(a)
    A = pd.concat(V_, ignore_index=True) if V_ else pd.DataFrame()
    PV = pd.DataFrame({'FECHA_PAGO': A.FECHA_ARCHIVO.fillna(pd.to_datetime(A.FECHA_CORTE, errors='coerce')).fillna(A.YM.map(lambda t: pd.Timestamp(t[0], t[1], 1) + pd.offsets.MonthEnd(0))),
                       'TIPO_VALIDACION': [tipo_validacion(r) for _, r in A.iterrows()], 'VALIDACION_ORIGINAL': A.VALIDACION,
                       'LOTE': A.LOTE_L, 'CLIENTE': A.CLIENTE, 'SEDE': A.SEDE, 'PUESTO': A.PUESTO.map(lambda p: PMAP.get(norm(p), str(p).strip().title())),
                       'COMISIONISTA': A.USUARIO, 'MONTO': A.MONTO_PAGADO.round(2), 'COLUMNA_MONTO': A.COLUMNA_MONTO, 'ORIGEN': 'VALIDACIÓN ' + A.GRUPO,
                       'ARCHIVO_ORIGEN': A.ARCHIVO, 'FUENTE_FECHA': 'nombre del archivo de validación', 'ID_UNICO': A.ID_UNICO})
    M = pd.concat([PH, PV], ignore_index=True)
    M = M[M.MONTO.fillna(0) != 0].copy()
    M['LOTE'] = M.LOTE.astype(str).str.strip().str.upper()
    M['USO'] = M.LOTE.map(uso_de_lote)
    sedes = sede_control(list(cfg.get('controles') or [])).combine_first(sede_de_venta(des, ven).map(limpia_sede))
    sedes = sedes[~sedes.index.duplicated()]
    M['SEDE'] = M.LOTE.map(sedes).fillna(M.SEDE.map(limpia_sede)).fillna('SIN ESPECIFICAR')
    M = M.sort_values(['FECHA_PAGO', 'LOTE']).reset_index(drop=True)
    M.insert(0, 'ID_REGISTRO', range(1, len(M) + 1)); M.insert(1, 'DESARROLLO', des)
    M['AÑO'] = M.FECHA_PAGO.dt.year; M['MES'] = M.FECHA_PAGO.dt.month.map(lambda x: f'{int(x):02d}-{MES3[int(x)-1]}' if pd.notna(x) else None)
    M['PERIODO'] = M.FECHA_PAGO.dt.strftime('%Y-%m')

    # ---------------- VENTAS: descargas del CRM (Comisiones › Activas, Liquidadas y Canceladas) + Reportes › Lotes contratados
    import crm_exportes
    V, LC = crm_exportes.ventas(des)
    # Activas no trae el cliente: si Lotes contratados tampoco lo tiene, se toma el ID ÚNICO de las validaciones de ese lote
    canc_ids = set(V.loc[V.ESTATUS_VENTA == 'CANCELADA', 'ID_UNICO'].dropna())
    idv = M.dropna(subset=['ID_UNICO']); idv = idv[~idv.ID_UNICO.isin(canc_ids)]
    idv = idv.assign(IL=idv.ID_UNICO.astype(str).str.split('-').str[0]).sort_values('FECHA_PAGO').drop_duplicates('IL', keep='last').set_index('IL').ID_UNICO
    falta = V.ID_UNICO.isna()
    V.loc[falta, 'ID_UNICO'] = V.loc[falta, 'ID_LOTE'].map(idv)
    V.loc[falta & V.ID_UNICO.notna(), 'FUENTE_ID_UNICO'] = 'Validaciones de comisiones'
    falta = V.ID_UNICO.isna(); V.loc[falta, 'ID_UNICO'] = V.loc[falta, 'ID_LOTE'] + '-SIN CLIENTE'
    V['CLIENTE'] = V['CLIENTE']
    fa = V['FECHA APARTADO'] if 'FECHA APARTADO' in V else pd.Series(pd.NaT, index=V.index)
    V['FECHA_APARTADO'] = pd.to_datetime(fa, errors='coerce').combine_first(pd.to_datetime(V.get('LC · FECHA DE APARTADO'), errors='coerce'))
    V = V.sort_values(['LOTE', 'FECHA_APARTADO']).drop_duplicates('ID_UNICO', keep='last').reset_index(drop=True)
    V['SIG_APARTADO'] = V.groupby('LOTE').FECHA_APARTADO.shift(-1)
    V['APARTADO_CONFIABLE'] = V.FECHA_APARTADO
    V['VENTAS_DEL_LOTE'] = V.groupby('LOTE').ID_UNICO.transform('count')
    # asignar cada pago a su venta
    grp = {l: g for l, g in V.groupby('LOTE')}
    asig, como = [], []
    for l, f, idu in zip(M.LOTE, M.FECHA_PAGO, M.ID_UNICO):
        g = grp.get(l)
        if g is None: asig.append(None); como.append('Lote sin venta con comisión en el CRM'); continue
        if isinstance(idu, str) and idu in set(g.ID_UNICO): asig.append(idu); como.append('ID ÚNICO de la validación'); continue
        prim = g.APARTADO_CONFIABLE.min()
        if pd.notna(prim) and pd.notna(f) and f < prim - pd.Timedelta(days=31):
            asig.append(None); como.append('Pago de una venta anterior que no está en el CRM'); continue
        if len(g) == 1: asig.append(g.ID_UNICO.iloc[0]); como.append('Única venta del lote'); continue
        ok = g[(g.FECHA_APARTADO <= f) & (g.SIG_APARTADO.isna() | (f < g.SIG_APARTADO))]
        if len(ok) == 1: asig.append(ok.ID_UNICO.iloc[0]); como.append('Por fecha (venta vigente en esa fecha)')
        else: asig.append(g.ID_UNICO.iloc[-1]); como.append('REVISAR: fecha fuera de rango, se asignó a la última venta')
    M['ID_UNICO_VENTA_ASIGNADA'] = asig; M['COMO_SE_ASIGNO_A_LA_VENTA'] = como
    casas = M.TIPO_VALIDACION.astype(str).str.contains('CASAS')
    pag_ctrl = M[~casas].groupby('ID_UNICO_VENTA_ASIGNADA').MONTO.sum()
    pag_ctrl_casas = M[casas].groupby('ID_UNICO_VENTA_ASIGNADA').MONTO.sum()
    pag_ctrl_lote = M[~casas & M.ID_UNICO_VENTA_ASIGNADA.notna()].groupby('LOTE').MONTO.sum()
    pag_crm_lote = V.groupby('LOTE').PAGADO_CRM.sum()   # lote con varias ventas: todo lo pagado del lote (vigente + canceladas)
    canc = V.ESTATUS_VENTA == 'CANCELADA'
    V['PAGADO_CRM_COMPARABLE'] = np.where(V.VENTAS_DEL_LOTE > 1, V.LOTE.map(pag_crm_lote), V.PAGADO_CRM).astype(float).round(2)
    V['PAGADO_CONTROL'] = V.ID_UNICO.map(pag_ctrl).fillna(0).round(2)
    V['PAGADO_CONTROL_CASAS_PREMIUM'] = V.ID_UNICO.map(pag_ctrl_casas).fillna(0).round(2)
    V['LOTE_CON_VARIAS_VENTAS'] = np.where(V.VENTAS_DEL_LOTE > 1, 'SÍ', 'NO')
    V['CONTROL_COMPARADO'] = np.where(V.VENTAS_DEL_LOTE > 1, V.LOTE.map(pag_ctrl_lote).fillna(0), V.PAGADO_CONTROL).round(2)
    V.loc[canc & (V.VENTAS_DEL_LOTE > 1), ['CONTROL_COMPARADO', 'PAGADO_CRM_COMPARABLE']] = np.nan
    V['DIFERENCIA_CONTROL_VS_CRM'] = (V.CONTROL_COMPARADO - V.PAGADO_CRM_COMPARABLE.fillna(0)).round(2)
    # el % del CRM incluye 1 punto de la EMPRESA (p. ej. 8% = 7% comisionistas + 1% empresa), que no se paga a personas ni va en el control
    pct = V.PORCENTAJE_COMISION
    sin_emp = pd.Series(np.where(pct > 0.01, V.PAGADO_CRM * (pct - 0.01) / pct, V.PAGADO_CRM), index=V.index)
    V['PAGADO_CRM_SIN_EMPRESA'] = np.where(V.VENTAS_DEL_LOTE > 1, V.LOTE.map(sin_emp.groupby(V.LOTE).sum()), sin_emp).astype(float).round(2)
    V.loc[canc & (V.VENTAS_DEL_LOTE > 1), 'PAGADO_CRM_SIN_EMPRESA'] = np.nan
    def cmp(r):
        if r.ESTATUS_VENTA == 'CANCELADA' and r.VENTAS_DEL_LOTE > 1: return 'VENTA CANCELADA (se compara en la venta vigente del lote)'
        if pd.isna(r.PAGADO_CRM_COMPARABLE) or (r.PAGADO_CRM_COMPARABLE == 0 and r.CONTROL_COMPARADO > 0): return 'SIN DATO EN CRM'
        d = r.DIFERENCIA_CONTROL_VS_CRM
        if abs(d) < 1: return 'CUADRA'
        if pd.notna(r.PAGADO_CRM_SIN_EMPRESA) and abs(r.CONTROL_COMPARADO - r.PAGADO_CRM_SIN_EMPRESA) < 1: return 'CUADRA SIN LA PARTE DE EMPRESA'
        if abs(d) <= 0.02 * max(abs(r.PAGADO_CRM_COMPARABLE), 1): return 'DIFERENCIA MENOR (≤2%)'
        return 'CONTROL MENOR AL CRM' if d < 0 else 'CONTROL MAYOR AL CRM'
    V['COMPARACION'] = pd.Series([cmp(r) for _, r in V.iterrows()], index=V.index, dtype=object)
    # fecha de contratación: FECHA DE CONTRATADO de Lotes contratados (= Estatus 15); si la venta no viene en esa descarga,
    # la "Fecha Contratación Sistema (Estatus 15)" del control del especialista
    e15_ctl = []
    for ruta in list(cfg.get('controles') or []):
        if ruta and os.path.exists(ruta):
            cv = control_columnas.leer_o_vacio(ruta, rutas.TRABAJO)[0]
            e15_ctl.append(cv.dropna(subset=['FECHA_ESTATUS15_CONTROL']).groupby('LOTE').FECHA_ESTATUS15_CONTROL.max())
    e15_ctl = pd.concat(e15_ctl).groupby(level=0).max() if e15_ctl else pd.Series(dtype='datetime64[ns]')
    V['FECHA_CONTRATADO_CRM'] = pd.to_datetime(V.get('LC · FECHA DE CONTRATADO'), errors='coerce')
    V['FECHA_ESTATUS15_CONTROL'] = V.LOTE.map(e15_ctl)
    V.loc[canc, ['FECHA_CONTRATADO_CRM', 'FECHA_ESTATUS15_CONTROL']] = pd.NaT
    fecha_ctr = V.FECHA_CONTRATADO_CRM.combine_first(V.FECHA_ESTATUS15_CONTROL)
    V['AÑO_FIRMA'] = fecha_ctr.dt.year
    V['MES_FIRMA'] = fecha_ctr.dt.month.map(lambda x: f'{int(x):02d}-{MES3[int(x)-1]}' if pd.notna(x) else None)
    V['FUENTE_FIRMA'] = np.select([V.FECHA_CONTRATADO_CRM.notna(), V.FECHA_ESTATUS15_CONTROL.notna()],
                                  ['CRM: Lotes contratados (fecha de contratado)', 'Control del especialista: Fecha Estatus 15'], 'Sin fecha de contratación')
    g = lambda c: V[c] if c in V else None
    V['TIPO_VENTA'] = g('TIPO DE VENTA'); V['PLAN'] = g('PLAN DE VENTA'); V['ASESOR'] = g('LC · ASESOR(ES)'); V['GERENTE'] = g('LC · GERENTE')
    V['TIPO_CONTRATO'] = g('LC · TIPO CONTRATO')
    ref = V['REFERENCIA'] if 'REFERENCIA' in V else pd.Series(index=V.index, dtype=object)
    V['REFERENCIA'] = ref.combine_first(V['LC · REFERENCIA']) if 'LC · REFERENCIA' in V else ref
    sedes = sede_control(list(cfg.get('controles') or [])).combine_first(sede_de_venta(des, ven).map(limpia_sede))
    sedes = sedes[~sedes.index.duplicated()]
    V['SEDE'] = V.LOTE.map(sedes).fillna(V.get('LC · SEDE').map(limpia_sede) if 'LC · SEDE' in V else None).fillna('SIN ESPECIFICAR')
    V['USO'] = V.LOTE.map(uso_de_lote)
    V['CONDOMINIO'] = g('CONDOMINIO')
    base = ['ID_UNICO', 'LOTE', 'CONDOMINIO', 'USO', 'CLIENTE', 'REFERENCIA', 'SEDE', 'ESTATUS_VENTA', 'TIPO_CONTRATO', 'TIPO_VENTA', 'PLAN', 'ASESOR', 'GERENTE',
            'FECHA_APARTADO', 'FECHA_CONTRATADO_CRM', 'FECHA_ESTATUS15_CONTROL', 'AÑO_FIRMA', 'MES_FIRMA', 'FUENTE_FIRMA', 'PRECIO', 'PORCENTAJE_COMISION',
            'COMISION_TOTAL_CRM', 'PAGADO_CRM', 'PENDIENTE_CRM', 'PAGADO_CRM_COMPARABLE', 'PAGADO_CRM_SIN_EMPRESA', 'PAGADO_CONTROL', 'PAGADO_CONTROL_CASAS_PREMIUM',
            'LOTE_CON_VARIAS_VENTAS', 'CONTROL_COMPARADO', 'DIFERENCIA_CONTROL_VS_CRM', 'COMPARACION', 'ORIGEN_CRM', 'FUENTE_ID_UNICO']
    quitar = set(base) | {'PROYECTO', 'ID LOTE', 'ID_LOTE', 'SIG_APARTADO', 'APARTADO_CONFIABLE', 'VENTAS_DEL_LOTE', 'TIPO DE VENTA', 'PLAN DE VENTA', 'PRECIO FINAL LOTE', '% COMISIÓN TOTAL', 'PORCENTAJE',
                          'IMPORTE COMISIÓN PAGADA', 'IMPORTE COMISIÓN PENDIENTE', 'FECHA APARTADO', 'ID ÚNICO', 'LC · FECHA DE CONTRATADO', 'LC · ASESOR(ES)', 'LC · GERENTE',
                          'LC · TIPO CONTRATO', 'LC · REFERENCIA', 'LC · SEDE', 'LC · FECHA DE APARTADO'}
    resto = [c for c in V.columns if c not in quitar]
    VEN = V[base + resto]
    PAG = M.drop(columns=['ID_UNICO'])
    # ---------------- VERIFICACION: validaciones contra columnas del control (meses con ambos)
    ver = []
    for (y, m) in meses_val:
        for ruta in list(cfg.get('controles') or []):
            if not ruta or not os.path.exists(ruta): continue
            cv, cp, hoja, cols = control_columnas.leer_o_vacio(ruta, rutas.TRABAJO)
            cols = fechas_columnas(cols)
            mm = cols.COLUMNA_CONTROL.map(mes_en_texto)
            cols['M'] = [a for a, b in mm]; cols['Y'] = [b for a, b in mm]
            cols[['M', 'Y']] = cols[['M', 'Y']].where(cols.M.notna()).ffill()
            sel = cols[(cols.M == m) & (cols.Y.isna() | (cols.Y == y))]
            c = cp[cp.COL.isin(sel.COL)].copy(); c['K'] = c.COL.map(sel.set_index('COL').COLUMNA_CONTROL).map(lambda h: '|'.join(map(str, clave(h))))
            uso = 'COMERCIAL' if 'COMER' in norm(hoja + ruta) else 'HABITACIONAL'
            a = pagos_mes(des, y, m); a = a[a.USO == uso].copy(); a['K'] = a.CLAVE.map(lambda k: '|'.join(map(str, k)))
            for k in sorted(set(c.K) | set(a.K)):
                vc = round(c[c.K == k].MONTO.sum(), 2); va = round(a[a.K == k].MONTO_PAGADO.sum(), 2)
                ver.append({'MES': f'{MESES[m-1]} {y}', 'USO': uso, 'VALIDACION': (k.split('|')[0] + ('' if k.endswith('|0') else ' ' + k.split('|')[1])),
                            'CAPTURADO EN EL CONTROL': vc, 'LEÍDO DE LOS ARCHIVOS DE VALIDACIÓN': va, 'DIFERENCIA': round(va - vc, 2),
                            '¿CUADRA?': 'SÍ' if abs(va - vc) < 0.01 else 'NO'})
    VER = pd.DataFrame(ver)
    COLS = pd.concat(ver_cols, ignore_index=True)[['CONTROL', 'COL', 'COLUMNA_CONTROL', 'TIPO_VALIDACION', 'FECHA_PAGO', 'FUENTE_FECHA']]
    COLS = COLS.rename(columns={'COL': 'NUM_COLUMNA', 'COLUMNA_CONTROL': 'ENCABEZADO EN EL CONTROL', 'FECHA_PAGO': 'FECHA ASIGNADA'})
    cal += [('Pagos en la base (histórico del control + validaciones)', len(PAG), f'{PAG.MONTO.sum():,.2f}'),
            ('Pagos tomados del histórico del control', int(PAG.ORIGEN.astype(str).str.startswith('HISTÓRICO').sum()), f'Hasta {corte - pd.Timedelta(days=1):%d/%m/%Y}'),
            ('Pagos tomados de los archivos de validación', int(PAG.ORIGEN.astype(str).str.startswith('VALIDACIÓN').sum()), f'Desde {corte:%d/%m/%Y}; traen el desglose por puesto'),
            ('Ventas en el CRM (vigentes + canceladas)', len(VEN), 'Comisiones › Activas, Liquidadas y Canceladas'),
            ('Pagos de lotes sin venta con comisión en el CRM', int((PAG.COMO_SE_ASIGNO_A_LA_VENTA == 'Lote sin venta con comisión en el CRM').sum()), f"{PAG[PAG.COMO_SE_ASIGNO_A_LA_VENTA == 'Lote sin venta con comisión en el CRM'].MONTO.sum():,.2f}"),
            ('Pagos de ventas anteriores que no están en el CRM (pagados antes del apartado de la venta registrada)', int((PAG.COMO_SE_ASIGNO_A_LA_VENTA == 'Pago de una venta anterior que no está en el CRM').sum()), f"{PAG[PAG.COMO_SE_ASIGNO_A_LA_VENTA == 'Pago de una venta anterior que no está en el CRM'].MONTO.sum():,.2f}"),
            ('Descargas del CRM usadas', 4, ' · '.join(f"{t.replace('_', ' ').title()}: {crm_exportes.descargado(t)}" for t in crm_exportes.TIPOS)),
            ('Ventas activas sin cliente en la descarga (ID ÚNICO tomado de Lotes contratados o de las validaciones)', int((VEN.FUENTE_ID_UNICO != 'Descarga de comisiones').sum()), f"{int(VEN.ID_UNICO.astype(str).str.endswith('SIN CLIENTE').sum())} quedaron sin ID ÚNICO")]
    CAL = pd.DataFrame(cal, columns=['CONCEPTO', 'VALOR', 'NOTA'])
    B = pd.read_pickle(rutas.t('bitacora_todos.pkl'))
    return dict(PAG=PAG, VEN=VEN, VER=VER, CAL=CAL, COLS=COLS, BIT=B, corte=corte, descargado=descargado)

if __name__ == '__main__':
    des = (sys.argv[1] if len(sys.argv) > 1 else 'CMCQRO').upper()
    X = armar(des)
    import escribir_master_desarrollo
    out = escribir_master_desarrollo.escribir(des, X)
    v = X['VEN']
    print(f'  Pagos: {len(X["PAG"]):,} por ${X["PAG"].MONTO.sum():,.2f}')
    print(f'  Ventas: {len(v):,} ({(v.ESTATUS_VENTA=="VIGENTE").sum():,} vigentes, {(v.ESTATUS_VENTA=="CANCELADA").sum():,} canceladas)')
    print('  Comparación control contra CRM: ' + ', '.join(f'{k}: {n}' for k, n in v.COMPARACION.value_counts().items()))
    if len(X['VER']): print(f'  Verificación validaciones contra control: {(X["VER"]["¿CUADRA?"]=="SÍ").sum()} de {len(X["VER"])} cuadran')
    print('  Master: ' + out)
