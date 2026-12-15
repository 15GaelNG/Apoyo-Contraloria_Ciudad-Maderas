# Paso 1: lee los insumos (control histórico, validaciones y descargas del CRM) y deja tablas limpias en la carpeta "trabajo".
import sys, os, glob, re, pickle, warnings
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd, numpy as np
warnings.filterwarnings('ignore')
from lector_validaciones import leer_carpeta

def log(m): print('  ' + m, flush=True)

# ---- memoria: si un archivo o carpeta no cambió desde la última vez, se reutiliza lo ya leído (ahorra minutos)
def _firma(rutas_archivos):
    return sorted((os.path.basename(a), os.path.getsize(a), int(os.path.getmtime(a))) for a in rutas_archivos)
def _memoria(nombre, firma):
    f = rutas.t('memoria_' + nombre + '.pkl')
    if os.path.exists(f):
        try:
            k, datos = pd.read_pickle(f)
            if k == firma: return datos
        except Exception: pass
    return None
def _guardar(nombre, firma, datos):
    pd.to_pickle((firma, datos), rutas.t('memoria_' + nombre + '.pkl'))

def control_historico():
    from pyxlsb import open_workbook, convert_date
    f = rutas.CONTROL_HISTORICO
    firma = _firma([f])
    if _memoria('control', firma) is not None and os.path.exists(rutas.t('cdmags_control.pkl')) and os.path.exists(rutas.t('cdmags_pagadas_raw.pkl')):
        log(f'Control histórico sin cambios ({os.path.basename(f)}): se usa la lectura anterior'); return
    log(f'Leyendo control histórico: {os.path.basename(f)} (tarda varios minutos)')
    with open_workbook(f) as wb:
        with wb.get_sheet(rutas.DESARROLLO) as sh:
            rows = [[c.v for c in r] for r in sh.rows()]
        with wb.get_sheet('COMISIONES PAGADAS') as sh:
            rp = [[c.v for c in r] for r in sh.rows()]
    hi = next(i for i, r in enumerate(rows[:15]) if any(str(x).strip().upper() == 'LOTE SISTEMA' for x in r if x))
    hdr = [str(x).strip() if x is not None else '' for x in rows[hi]]
    cuerpo = [r for r in rows[hi + 1:] if any(x is not None for x in r[:10])]
    pickle.dump((hdr, cuerpo), open(rutas.t('cdmags_control.pkl'), 'wb'))
    hp = next(i for i, r in enumerate(rp[:15]) if any(str(x).strip().upper() == 'FECHA DE VALIDACIÓN' for x in r if x))
    cols = [str(x).strip() if x is not None else f'C{i}' for i, x in enumerate(rp[hp])]
    n = cols.index('VALIDACION') + 1
    df = pd.DataFrame([r[:n] for r in rp[hp + 1:]], columns=cols[:n])
    df = df[df['Lote'].notna()].reset_index(drop=True)
    df['FECHA'] = df['FECHA DE VALIDACIÓN'].map(lambda x: pd.Timestamp(convert_date(x)) if isinstance(x, (int, float)) and 30000 < x < 60000 else pd.NaT)
    df.to_pickle(rutas.t('cdmags_pagadas_raw.pkl'))
    log(f'  {len(cuerpo)} registros en la hoja {rutas.DESARROLLO}; {len(df)} en COMISIONES PAGADAS')
    _guardar('control', firma, True)

def validaciones():
    dfs, bits = [], []
    for grupo, raiz in (('TERRENOS', rutas.VALIDACIONES), ('UPGRADE', rutas.UPGRADE), ('CASAS', rutas.CASAS)):
        for carpeta in sorted(glob.glob(os.path.join(raiz, '*'))):
            if not os.path.isdir(carpeta): continue
            firma = _firma(glob.glob(os.path.join(carpeta, '*.xls*')))
            nom = re.sub(r'[^A-Za-z0-9]+', '_', grupo + '_' + os.path.basename(carpeta))
            mem = _memoria(nom, firma)
            if mem is not None:
                df, b = mem; log(f'Validaciones {grupo}: {os.path.basename(carpeta)} (sin cambios)')
            else:
                log(f'Leyendo validaciones {grupo}: {os.path.basename(carpeta)}')
                df, b = leer_carpeta(carpeta)
                if not (b['RESULTADO'] == 'OMITIDO').any(): _guardar(nom, firma, (df, b))
            df = df.copy(); b = b.copy(); df['GRUPO'] = grupo; b['GRUPO'] = grupo
            dfs.append(df); bits.append(b)
    if not dfs:
        print('  ERROR: no hay validaciones en insumos\\validaciones, insumos\\upgrade ni insumos\\casas. Ejecute primero el boton 0. COPIAR INSUMOS DEL SERVIDOR.', flush=True); sys.exit(1)
    P = pd.concat(dfs, ignore_index=True); B = pd.concat(bits, ignore_index=True)
    P.to_pickle(rutas.t('pagos_todos.pkl')); B.to_pickle(rutas.t('bitacora_todos.pkl'))
    log(f'  {len(P)} pagos leídos de {int((B.RESULTADO=="LEÍDO").sum())} archivos; {int((B.RESULTADO!="LEÍDO").sum())} excluidos u omitidos')

def crm():
    c = rutas.CRM
    A = pd.read_csv(os.path.join(c, f'CRMviejo_Activas_{rutas.DESARROLLO}.csv'), encoding='utf-8-sig', dtype=str).assign(ORIGEN_CRM='ACTIVA')
    L = pd.read_csv(os.path.join(c, f'CRMviejo_Liquidadas_{rutas.DESARROLLO}.csv'), encoding='utf-8-sig', dtype=str).assign(ORIGEN_CRM='LIQUIDADA')
    K = pd.read_csv(os.path.join(c, f'CRMviejo_Canceladas_{rutas.DESARROLLO}.csv'), encoding='utf-8-sig', dtype=str).assign(ORIGEN_CRM='CANCELADA')
    K = K.rename(columns={'idCliente': 'id_cliente_x', 'nombre_cliente': 'nombreCliente', 'comision_total': 'Comision_total'})
    K['id_cliente'] = K['id_cliente'].fillna(K['id_cliente_x'])
    V = pd.concat([A, L, K], ignore_index=True)
    V['ID_UNICO'] = V.idLote.astype(str) + '-' + V.id_cliente.astype(str)
    for col in ['Precio_Total', 'Comision_total', 'Comisiones_Pagadas', 'Comisiones_pendientes']: V[col] = pd.to_numeric(V[col], errors='coerce')
    V.to_pickle(rutas.t('crm_viejo_ventas_cdmags.pkl')); log(f'CRM ventas: {len(V)} (activas {len(A)}, liquidadas {len(L)}, canceladas {len(K)})')
    fs = sorted(glob.glob(os.path.join(c, f'CRMnuevo_LotesContratados_{rutas.DESARROLLO}_*.xlsx')))
    N = pd.concat([pd.read_excel(f).assign(ANIO=f[-9:-5]) for f in fs], ignore_index=True)
    N.to_pickle(rutas.t('crm_nuevo_cdmags.pkl')); log(f'CRM nuevo: {len(N)} ventas de {len(fs)} archivos')
    h = pd.read_csv(os.path.join(c, f'CRMviejo_HistorialProceso_{rutas.DESARROLLO}.csv'), encoding='utf-8-sig')
    h['f'] = pd.to_datetime(h.modificado, errors='coerce'); h = h.sort_values(['idLote', 'f'])
    h['st'] = h.nombreStatus.str.extract(r'^(\d+)\.')[0].astype(float)
    def fechas(g):
        g = g.reset_index(drop=True); i10 = g.index[g.st == 10]
        if not len(i10): return pd.Series({'lote': g.nombreLote.iloc[0], 'env6': pd.NaT, 'st8': pd.NaT, 'st9': pd.NaT, 'fin': pd.NaT})
        prev = g.iloc[:i10[-1] + 1]; i6 = prev.index[prev.st == 6]; l6 = i6[-1] if len(i6) else None
        i8 = prev.index[prev.st == 8]
        st8 = prev.loc[[i for i in i8 if l6 is None or i > l6]].f.min() if len(i8) else pd.NaT
        return pd.Series({'lote': g.nombreLote.iloc[0], 'env6': g.f[l6] if l6 is not None else pd.NaT, 'st8': st8, 'st9': prev.loc[prev.st == 9].f.max(), 'fin': g.f[i10[-1]]})
    F = h.groupby('idLote').apply(fechas).reset_index(); F.to_pickle(rutas.t('crm_fechas_lote.pkl')); log(f'Historial de proceso: {len(F)} lotes')
    fh = sorted(glob.glob(os.path.join(c, f'CRMviejo_HistorialComisiones_{rutas.DESARROLLO}_20*-20*.csv')))[-1]
    P = pd.read_csv(fh, encoding='utf-8-sig', dtype=str)
    for col in ['TOTAL DE LA COMISION', 'DISPERSADO', 'PAGAD0', 'PENDIENTE', 'PAGADO CLIENTE', 'PRECIO DEL LOTE']: P[col] = pd.to_numeric(P[col], errors='coerce')
    P = P.drop_duplicates('ID'); P.to_pickle(rutas.t('crm_historial_cdmags.pkl')); log(f'Historial de pagos CRM: {len(P)} movimientos')

def control_verificacion():
    f = rutas.CONTROL_VERIFICACION_2
    if not os.path.exists(f): return
    firma = _firma([f])
    if _memoria('verificacion', firma) is not None and os.path.exists(rutas.t('csjqro_rows.pkl')):
        log('Control de verificación CSJQRO sin cambios: se usa la lectura anterior'); return
    import openpyxl
    ws = openpyxl.load_workbook(f, read_only=True, data_only=True)['COMISIONES PAGADAS']
    rows, vac = [], 0
    for r in ws.iter_rows(min_row=1, max_col=20, values_only=True):
        if all(x is None for x in r):
            vac += 1
            if vac > 50 and len(rows) > 10: break
            continue
        vac = 0; rows.append(r)
    pd.to_pickle(rows, rutas.t('csjqro_rows.pkl')); log(f'Control de verificación CSJQRO: {len(rows)} renglones')
    _guardar('verificacion', firma, True)

if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == 'validaciones': validaciones()   # flujo por desarrollo (esta carpeta)
    else: control_historico(); validaciones(); crm(); control_verificacion()
