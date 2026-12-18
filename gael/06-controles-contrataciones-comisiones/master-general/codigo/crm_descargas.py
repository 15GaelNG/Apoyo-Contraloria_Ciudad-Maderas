# DESCARGAS DEL CRM TERRENOS tal como las baja el usuario con el botón verde de Excel del sistema.
# Todas traen TODOS los desarrollos; el programa toma los que se elijan. El tipo se reconoce por los encabezados, no por el nombre.
#   1. Comisiones › Activas      (Sede: Toda la información)          -> ventas vigentes con comisión pendiente
#   2. Comisiones › Liquidadas   (Sede: Toda la información)          -> ventas vigentes ya liquidadas
#   3. Comisiones › Canceladas                                         -> ventas canceladas (histórico de clientes)
#   4. Reportes › Lotes contratados (rango de fechas; se pueden cargar varias y se acumulan) -> fecha de contratado (finalización),
#      tipo de contrato, enganche, plazo, MSI, primera mensualidad, asesor y gerente
#   5. (opcional) Reportes › Estatus 9 (rango de fechas; se acumulan)  -> fecha de envío del contrato al representante legal
#   python crm_descargas.py importar --lista lista.txt
#   python crm_descargas.py estado
import sys, os, re, json, shutil, unicodedata, warnings
from datetime import datetime
warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd
import crm_nuevo   # CRM Terrenos nuevo (dic-2026): traduce los nombres de columna nuevos

TIPOS = {
    'COMISIONES_ACTIVAS':    {'titulo': 'Comisiones activas', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles', 'obligatoria': True},
    'COMISIONES_LIQUIDADAS': {'titulo': 'Comisiones liquidadas', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles', 'obligatoria': True},
    'COMISIONES_CANCELADAS': {'titulo': 'Comisiones canceladas', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles', 'obligatoria': True},
    'LOTES_CONTRATADOS':     {'titulo': 'Lotes contratados', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles', 'obligatoria': True},
    'ESTATUS_9':             {'titulo': 'Estatus 9 (envío a RL)', 'ruta': 'Reportes › Estatus 9', 'obligatoria': False},
}
ACUMULABLES = ('LOTES_CONTRATADOS', 'ESTATUS_9')     # varias descargas (por rango de fechas) se juntan sin duplicar
INFO = os.path.join(rutas.CRM, 'descargas_crm.json')

def norm(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper()
    return ' '.join(s.split())

def tipo_por_encabezados(cols):
    cols = crm_nuevo.columnas(cols)
    c = {norm(x) for x in cols}
    if 'FECHA DE CONTRATADO' in c and 'PROYECTO' in c: return 'LOTES_CONTRATADOS'
    if 'MODALIDAD' in c and 'IMPORTE COMISION PENDIENTE' in c:
        return 'COMISIONES_LIQUIDADAS' if 'ID UNICO' in c else 'COMISIONES_ACTIVAS'
    if 'FECHA APARTADO' in c and 'ID UNICO' in c and 'IMPORTE COMISION PAGADA' in c: return 'COMISIONES_CANCELADAS'
    if any(re.search(r'\b(ESTATUS|STATUS) ?9\b', x) for x in c) and ({'ID UNICO', 'REFERENCIA', 'LOTE'} & c): return 'ESTATUS_9'
    return None

def detectar(ruta):
    """(tipo, fila_de_encabezados, titulo) leyendo solo las primeras filas."""
    if str(ruta).lower().endswith('.csv'):
        return tipo_por_encabezados(list(crm_nuevo.leer_csv(ruta).columns)), 0, ''
    from openpyxl import load_workbook
    wb = load_workbook(ruta, read_only=True)
    ws = wb.worksheets[0]; titulo = ''
    for i, r in enumerate(ws.iter_rows(max_row=8, values_only=True)):
        vals = [x for x in r if x is not None]
        if len(vals) == 1 and not titulo: titulo = str(vals[0]).strip()
        t = tipo_por_encabezados(vals)
        if t: wb.close(); return t, i, titulo
    wb.close()
    return None, None, titulo

def leer_archivo(ruta, fila):
    d = crm_nuevo.leer_csv(ruta) if str(ruta).lower().endswith('.csv') else pd.read_excel(ruta, header=fila, dtype=object)
    d.columns = [str(c).strip() for c in d.columns]
    d = d[[c for c in d.columns if not c.startswith('Unnamed') and norm(c) != 'ACCIONES']]
    for c in d.columns:
        if d[c].dtype == object: d[c] = d[c].map(lambda x: x.strip() if isinstance(x, str) else x)
    return crm_nuevo.adaptar(d.dropna(how='all').reset_index(drop=True))

def _info():
    try: return json.load(open(INFO, encoding='utf-8'))
    except Exception: return {}

def _fechas(s):
    s = s.astype(str)
    iso = s.str.match(r'^\d{4}-').mean() > 0.5
    return pd.to_datetime(s.where(s.str.strip().ne('') & ~s.isin(['None', 'nan', 'NaT', 'NO APLICA'])), errors='coerce', dayfirst=not iso)

def importar(archivos):
    os.makedirs(rutas.CRM, exist_ok=True)
    info = _info(); malos = 0
    en_esta_carga = {}   # CRM nuevo: Activas/Liquidadas/Canceladas vienen por esquema (histórico, vigente, Network): se juntan
    for f in archivos:
        nom = os.path.basename(f)
        if not os.path.exists(f): print(f'✖ No encontré el archivo {f}', flush=True); malos += 1; continue
        try: tipo, fila, titulo = detectar(f)
        except Exception as e: print(f'✖ «{nom}» no se pudo abrir como Excel ({e}).', flush=True); malos += 1; continue
        if not tipo:
            print(f'✖ «{nom}» no parece una descarga del CRM (Activas, Liquidadas, Canceladas, Lotes contratados o Estatus 9).', flush=True); malos += 1; continue
        print(f'   Leyendo «{nom}» ({TIPOS[tipo]["titulo"]})…', flush=True)
        d = leer_archivo(f, fila)
        fecha = datetime.fromtimestamp(os.path.getmtime(f))
        m = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})\s*(\d{2})(\d{2})(\d{2})', titulo + ' ' + nom)
        if m:
            try: fecha = datetime(*map(int, m.groups()))
            except Exception: pass
        pk = os.path.join(rutas.CRM, tipo + '.pkl')
        previas = info.get(tipo, {}).get('cargas', []) if tipo in ACUMULABLES else []
        ant = None
        if tipo in ACUMULABLES and os.path.exists(pk):
            try: ant = pd.read_pickle(pk)
            except Exception: ant = _reconstruir(tipo)
        if ant is not None:
            llave = next((c for c in d.columns if norm(c) == 'ID UNICO'), None)
            d = pd.concat([ant, d], ignore_index=True)
            d = d.drop_duplicates(llave, keep='last') if llave else d.drop_duplicates(keep='last')
            d = d.reset_index(drop=True)
        if tipo not in ACUMULABLES and tipo in en_esta_carga:
            d = pd.concat([en_esta_carga[tipo], d], ignore_index=True).drop_duplicates(keep='last').reset_index(drop=True)
        en_esta_carga[tipo] = d
        d.to_pickle(pk); _CARGADAS.pop(tipo, None)
        destino = os.path.join(rutas.CRM, tipo + (f'_{len(previas) + 1:02d}' if tipo in ACUMULABLES else '') + '.xlsx')
        if os.path.abspath(f) != os.path.abspath(destino): shutil.copy2(f, destino)
        x = {'archivo_original': f, 'descargado': fecha.strftime('%Y-%m-%d %H:%M'), 'importado': datetime.now().strftime('%Y-%m-%d %H:%M'),
             'filas': int(len(d)), 'columnas': list(d.columns),
             'desarrollos': {k: int(v) for k, v in d['PROYECTO'].astype(str).str.strip().str.upper().value_counts().items()} if 'PROYECTO' in d else {}}
        if tipo == 'LOTES_CONTRATADOS':
            fc = _fechas(d['FECHA DE CONTRATADO']); fa = _fechas(d['FECHA DE APARTADO'])
            x['fecha_contratado_min'] = f'{fc.min():%Y-%m-%d}' if fc.notna().any() else ''
            x['fecha_contratado_max'] = f'{fc.max():%Y-%m-%d}' if fc.notna().any() else ''
        if tipo in ACUMULABLES: x['cargas'] = previas + [{'archivo': nom, 'descargado': x['descargado']}]
        info[tipo] = x
        extra = f' (acumulado con {len(previas)} descarga(s) anterior(es))' if previas else ''
        print(f'✔ {TIPOS[tipo]["titulo"]}: {len(d):,} filas de {len(x["desarrollos"])} desarrollos, descargado el {fecha:%d/%m/%Y %H:%M}{extra}.', flush=True)
    json.dump(info, open(INFO, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return malos

def estado():
    """Una línea por descarga: TIPO|OK/FALTA|fecha de descarga|filas|desarrollos|rango"""
    info = _info()
    for t in TIPOS:
        x = info.get(t)
        if not x or not os.path.exists(os.path.join(rutas.CRM, t + '.pkl')): print(f'{t}|FALTA||||'); continue
        rango = f"{x.get('fecha_contratado_min', '')} a {x.get('fecha_contratado_max', '')}" if t == 'LOTES_CONTRATADOS' else ''
        print(f"{t}|OK|{x['descargado']}|{x['filas']}|{len(x.get('desarrollos', {}))}|{rango}|{len(x.get('cargas', [])) or 1}")

def desarrollos():
    """Desarrollos que aparecen en las descargas de comisiones (para la lista de la ventana): CLAVE|ventas"""
    info = _info(); n = {}
    for t in ('COMISIONES_ACTIVAS', 'COMISIONES_LIQUIDADAS', 'COMISIONES_CANCELADAS'):
        for k, v in info.get(t, {}).get('desarrollos', {}).items():
            if re.match(r'^[A-Z0-9]{4,8}$', k): n[k] = n.get(k, 0) + v
    for k in sorted(n): print(f'{k}|{n[k]}')

_CARGADAS = {}
def _reconstruir(tipo):
    """Vuelve a leer las copias en Excel de la descarga (carpeta insumos/crm) cuando la memoria .pkl no se puede abrir
    (por ejemplo, si se generó en otro equipo con otra versión de Python/pandas)."""
    import glob
    fs = sorted(glob.glob(os.path.join(rutas.CRM, tipo + ('_*.xlsx' if tipo in ACUMULABLES else '.xlsx'))))
    ds = []
    for f in fs:
        try:
            t, fila, _ = detectar(f)
            if t == tipo: ds.append(leer_archivo(f, fila))
        except Exception: pass
    if not ds: return None
    d = pd.concat(ds, ignore_index=True)
    if tipo in ACUMULABLES:
        llave = next((c for c in d.columns if norm(c) == 'ID UNICO'), None)
        d = (d.drop_duplicates(llave, keep='last') if llave else d.drop_duplicates(keep='last')).reset_index(drop=True)
    try: d.to_pickle(os.path.join(rutas.CRM, tipo + '.pkl'))
    except Exception: pass
    return d

def cargar(tipo, obligatoria=True):
    if tipo in _CARGADAS: return _CARGADAS[tipo]
    p = os.path.join(rutas.CRM, tipo + '.pkl'); d = None
    if os.path.exists(p):
        try: d = pd.read_pickle(p)
        except Exception: d = None
    if d is None: d = _reconstruir(tipo)
    if d is not None: _CARGADAS[tipo] = d; return d
    if not obligatoria: return pd.DataFrame()
    raise SystemExit(f'Falta la descarga del CRM «{TIPOS[tipo]["titulo"]}» ({TIPOS[tipo]["ruta"]}). Cárgala en el paso 2 de la ventana.')

def descargado(tipo):
    return _info().get(tipo, {}).get('descargado', '')

def lote_limpio(s):
    return s.astype(str).str.strip().str.upper().str.split(r'\s|\(').str[0]

def _del(d, des):
    if d.empty or 'PROYECTO' not in d: return d.iloc[0:0].copy()
    return d[d['PROYECTO'].astype(str).str.strip().str.upper() == des.upper()].copy()

def contratados(des):
    d = _del(cargar('LOTES_CONTRATADOS'), des)
    for c in [c for c in d.columns if norm(c).startswith('FECHA')]: d[c] = _fechas(d[c])
    d['F'] = d['FECHA DE CONTRATADO']; d['LOTE_L'] = lote_limpio(d['LOTE'])
    return d

def estatus9(des):
    """Fecha de Estatus 9 (contrato validado y enviado al representante legal) por ID ÚNICO, si se cargó esa descarga."""
    d = cargar('ESTATUS_9', obligatoria=False)
    if d.empty: return pd.Series(dtype='datetime64[ns]')
    if 'PROYECTO' in d: d = _del(d, des)
    cid = next((c for c in d.columns if norm(c) == 'ID UNICO'), None)
    cf = next((c for c in d.columns if re.search(r'(ESTATUS|STATUS) ?9', norm(c)) and 'FECHA' in norm(c)), None) or \
         next((c for c in d.columns if norm(c).startswith('FECHA')), None)
    if not cid or not cf: return pd.Series(dtype='datetime64[ns]')
    return pd.Series(_fechas(d[cf]).values, index=d[cid].astype(str).str.strip()).dropna().groupby(level=0).max()

def ventas(des):
    """Una fila por venta con comisión (Activas + Liquidadas = ACTIVA; Canceladas = CANCELADA), con las columnas del sistema
    y nombres estándar. Se completa con Lotes contratados (tipo de contrato, plazo, enganche, fechas, asesor y gerente)."""
    num = lambda s: pd.to_numeric(s, errors='coerce')
    A = _del(cargar('COMISIONES_ACTIVAS'), des); A['MODULO_CRM'] = 'Comisiones › Activas'
    L = _del(cargar('COMISIONES_LIQUIDADAS'), des); L['MODULO_CRM'] = 'Comisiones › Liquidadas'
    C = _del(cargar('COMISIONES_CANCELADAS'), des); C['MODULO_CRM'] = 'Comisiones › Canceladas'
    LC = contratados(des)
    V = pd.concat([A, L], ignore_index=True); V['ESTATUS'] = 'ACTIVA'
    C = C.rename(columns={'% COMISION TOTAL': '% COMISIÓN TOTAL', 'IMPORTE COMISION PAGADA': 'IMPORTE COMISIÓN PAGADA', 'ID': 'ID LOTE', 'PLAN VENTA': 'PLAN DE VENTA'})
    C['ESTATUS'] = 'CANCELADA'
    V = pd.concat([V, C], ignore_index=True)
    if V.empty: return V, LC
    V['VIENE_DE_REUBICACION'] = V['LOTE'].astype(str).str.contains(r'\(', regex=True).map({True: 'SÍ', False: 'NO'})
    V['LOTE_EN_EL_CRM'] = V['LOTE'].astype(str).str.strip()
    V['LOTE'] = lote_limpio(V['LOTE'])
    V['ID_LOTE'] = num(V['ID LOTE']).astype('Int64').astype(str)
    # un mismo ID de lote puede traer ventas viejas con la nomenclatura anterior del clúster: todas toman el nombre actual del lote
    actual = V[V.ESTATUS == 'ACTIVA'].drop_duplicates('ID_LOTE', keep='last').set_index('ID_LOTE').LOTE
    if len(LC):
        lc_nom = LC.assign(IL=num(LC['ID LOTE']).astype('Int64').astype(str)).drop_duplicates('IL', keep='last').set_index('IL').LOTE_L
        actual = actual.combine_first(lc_nom)
    V['LOTE'] = V.ID_LOTE.map(actual).fillna(V.LOTE)
    idu = V['ID ÚNICO'] if 'ID ÚNICO' in V else pd.Series(index=V.index, dtype=object)
    # Activas no trae el cliente: se toma el ID ÚNICO de Lotes contratados (la venta más reciente de ese lote)
    if len(LC):
        lc_ult = LC.sort_values('F').drop_duplicates('ID LOTE', keep='last').copy()
        lc_ult['ID_LOTE'] = num(lc_ult['ID LOTE']).astype('Int64').astype(str)
        V['ID_UNICO'] = idu.where(idu.notna(), V.ID_LOTE.map(lc_ult.set_index('ID_LOTE')['ID ÚNICO']))
    else: V['ID_UNICO'] = idu
    V['ID_UNICO'] = V.ID_UNICO.astype(object).where(V.ID_UNICO.notna(), None)
    V['FUENTE_ID_UNICO'] = [('Descarga de comisiones' if pd.notna(a) else ('Lotes contratados' if b else 'Sin ID ÚNICO')) for a, b in zip(idu, V.ID_UNICO.notna())]
    V['PRECIO'] = num(V['PRECIO FINAL LOTE'])
    V['PORCENTAJE_COMISION'] = num(V['% COMISIÓN TOTAL']).combine_first(num(V['PORCENTAJE']) if 'PORCENTAJE' in V else None)
    V['PAGADO_CRM'] = num(V['IMPORTE COMISIÓN PAGADA']).round(2)
    V['PENDIENTE_CRM'] = num(V['IMPORTE COMISIÓN PENDIENTE']).round(2) if 'IMPORTE COMISIÓN PENDIENTE' in V else 0
    V.loc[V.ESTATUS == 'CANCELADA', 'PENDIENTE_CRM'] = 0
    V['COMISION_TOTAL_CRM'] = (V.PAGADO_CRM.fillna(0) + V.PENDIENTE_CRM.fillna(0)).round(2)
    V['FECHA_APARTADO_CRM'] = _fechas(V['FECHA APARTADO']) if 'FECHA APARTADO' in V else pd.NaT
    # tipo de contrato y proceso: vienen dentro de la columna CONTRATACIÓN de Activas / Liquidadas
    con = V['CONTRATACIÓN'].astype(str) if 'CONTRATACIÓN' in V else pd.Series('', index=V.index)
    V['TIPO_CONTRATO_CRM'] = con.str.extract(r'\(\s*(Digital|F[íi]sico)\s*\)', flags=re.I)[0].str.title().str.replace('Fisico', 'Físico')
    V['PROCESO_CONTRATACION'] = con.str.extract(r'(Proceso (?:nuevo|antiguo)[^()]*\([^)]*\))', flags=re.I)[0]
    pl = V['PLAN DE VENTA'].astype(str) if 'PLAN DE VENTA' in V else pd.Series('', index=V.index)
    V['PROCESO_CONTRATACION'] = V.PROCESO_CONTRATACION.fillna(pl.str.extract(r'(Proceso (?:nuevo|antiguo)[^()]*\([^)]*\))', flags=re.I)[0])
    V['PLAN'] = pd.Series([None if x in ('nan', 'None', '') else x for x in (re.sub(r'Proceso (?:nuevo|antiguo).*$', '', str(t)).strip() for t in pl)],
                          index=V.index, dtype=object)
    # datos de Lotes contratados (por ID ÚNICO)
    if len(LC):
        lc = LC.drop_duplicates('ID ÚNICO', keep='last').set_index('ID ÚNICO')
        for c in [c for c in LC.columns if c not in ('PROYECTO', 'CONDOMINIO', 'ID LOTE', 'LOTE', 'ID ÚNICO', 'TIPO DE VENTA', 'F', 'LOTE_L')]:
            V['LC · ' + c] = V.ID_UNICO.map(lc[c])
    return V.reset_index(drop=True), LC

if __name__ == '__main__':
    acc = sys.argv[1] if len(sys.argv) > 1 else 'estado'
    if acc == 'importar':
        fs = sys.argv[2:]
        if fs[:1] == ['--lista']: fs = [l.strip().lstrip('﻿') for l in open(fs[1], encoding='utf-8-sig') if l.strip()]
        sys.exit(1 if importar(fs) == len(fs) else 0)
    elif acc == 'desarrollos': desarrollos()
    else: estado()
