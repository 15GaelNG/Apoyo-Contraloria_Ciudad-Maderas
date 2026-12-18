# DESCARGAS DEL CRM TERRENOS tal como las baja el especialista con el botón de Excel del sistema.
# Se usan 4 descargas (todas traen TODOS los desarrollos; la herramienta filtra el suyo):
#   1. Reportes › Lotes contratados                  -> contratados del mes (columna FECHA DE CONTRATADO = Estatus 15)
#   2. Comisiones › Activas      (sede: Toda la información)
#   3. Comisiones › Liquidadas   (sede: Toda la información)
#   4. Comisiones › Canceladas
# El tipo de archivo se reconoce por sus encabezados, no por su nombre.
#   python crm_exportes.py importar <archivo1> <archivo2> ...     (o: importar --lista lista.txt)
#   python crm_exportes.py estado
import sys, os, re, json, shutil, unicodedata, warnings
from datetime import datetime
warnings.filterwarnings('ignore')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd
import crm_nuevo   # CRM Terrenos nuevo (dic-2026): traduce los nombres de columna nuevos

TIPOS = {
    'LOTES_CONTRATADOS':     {'titulo': 'Lotes contratados', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles'},
    'COMISIONES_ACTIVAS':    {'titulo': 'Comisiones activas', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles'},
    'COMISIONES_LIQUIDADAS': {'titulo': 'Comisiones liquidadas', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles'},
    'COMISIONES_CANCELADAS': {'titulo': 'Comisiones canceladas', 'ruta': 'favorito Descargas CRM (v6) › Bases para Controles'},
}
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
    return None

def detectar(ruta):
    """(tipo, fila_de_encabezados, titulo) leyendo solo las primeras filas."""
    if str(ruta).lower().endswith('.csv'):
        return tipo_por_encabezados(list(crm_nuevo.leer_csv(ruta).columns)), 0, ''
    from openpyxl import load_workbook
    wb = load_workbook(ruta, read_only=True)
    ws = wb.worksheets[0]; titulo = ''
    for i, r in enumerate(ws.iter_rows(max_row=6, values_only=True)):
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
            print(f'✖ «{nom}» no parece una descarga del CRM (Lotes contratados, Activas, Liquidadas o Canceladas).', flush=True); malos += 1; continue
        print(f'   Leyendo «{nom}» ({TIPOS[tipo]["titulo"]})…', flush=True)
        d = leer_archivo(f, fila)
        if tipo in en_esta_carga:
            d = pd.concat([en_esta_carga[tipo], d], ignore_index=True).drop_duplicates(keep='last').reset_index(drop=True)
        en_esta_carga[tipo] = d
        d.to_pickle(os.path.join(rutas.CRM, tipo + '.pkl'))
        destino = os.path.join(rutas.CRM, tipo + '.xlsx')
        if os.path.abspath(f) != os.path.abspath(destino): shutil.copy2(f, destino)
        fecha = datetime.fromtimestamp(os.path.getmtime(f))
        m = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})\s*(\d{2})(\d{2})(\d{2})', titulo + ' ' + nom)
        if m:
            try: fecha = datetime(*map(int, m.groups()))
            except Exception: pass
        x = {'archivo_original': f, 'descargado': fecha.strftime('%Y-%m-%d %H:%M'), 'importado': datetime.now().strftime('%Y-%m-%d %H:%M'),
             'filas': int(len(d)), 'columnas': list(d.columns),
             'desarrollos': {k: int(v) for k, v in d['PROYECTO'].astype(str).str.strip().str.upper().value_counts().items()} if 'PROYECTO' in d else {}}
        if tipo == 'LOTES_CONTRATADOS':
            fc = pd.to_datetime(d['FECHA DE CONTRATADO'], errors='coerce')
            x['fecha_contratado_min'] = f'{fc.min():%Y-%m-%d}' if fc.notna().any() else ''
            x['fecha_contratado_max'] = f'{fc.max():%Y-%m-%d}' if fc.notna().any() else ''
        info[tipo] = x
        print(f'✔ {TIPOS[tipo]["titulo"]}: {len(d):,} filas de {len(x["desarrollos"])} desarrollos (descargado el {fecha:%d/%m/%Y %H:%M}).', flush=True)
    json.dump(info, open(INFO, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return malos

def estado(des=None):
    info = _info()
    for t, d in TIPOS.items():
        x = info.get(t)
        if not x or not os.path.exists(os.path.join(rutas.CRM, t + '.pkl')): print(f'{t}|FALTA|||'); continue
        n = x['desarrollos'].get(des.upper(), 0) if des else x['filas']
        print(f"{t}|OK|{x['descargado']}|{n}|{x.get('fecha_contratado_min', '')}|{x.get('fecha_contratado_max', '')}")

def cargar(tipo):
    p = os.path.join(rutas.CRM, tipo + '.pkl')
    if os.path.exists(p): return pd.read_pickle(p)
    x = os.path.join(rutas.CRM, tipo + '.xlsx')
    if os.path.exists(x):
        t, fila, _ = detectar(x); return leer_archivo(x, fila)
    raise SystemExit(f'Falta la descarga del CRM «{TIPOS[tipo]["titulo"]}» ({TIPOS[tipo]["ruta"]}). Ve al paso «Descargas del CRM» del asistente.')

def descargado(tipo):
    return _info().get(tipo, {}).get('descargado', '')

def lote_limpio(s):
    return s.astype(str).str.strip().str.upper().str.split(r'\s|\(').str[0]

def _del(d, des):
    return d[d['PROYECTO'].astype(str).str.strip().str.upper() == des.upper()].copy()

def contratados(des):
    """Filas de Reportes › Lotes contratados del desarrollo, con TODAS sus columnas; F = FECHA DE CONTRATADO como fecha."""
    d = _del(cargar('LOTES_CONTRATADOS'), des)
    for c in [c for c in d.columns if norm(c).startswith('FECHA')]:
        d[c] = pd.to_datetime(d[c], errors='coerce', dayfirst=not d[c].astype(str).str.match(r'^\d{4}-').any())
    d['F'] = d['FECHA DE CONTRATADO']; d['LOTE_L'] = lote_limpio(d['LOTE'])
    return d

def ventas(des):
    """Una fila por venta con comisión (Activas + Liquidadas = VIGENTE; Canceladas = CANCELADA), con las columnas del sistema
    y nombres estándar para la herramienta. Se completa con Lotes contratados (asesor, gerente, sede, fechas…)."""
    num = lambda s: pd.to_numeric(s, errors='coerce')
    A = _del(cargar('COMISIONES_ACTIVAS'), des); A['ORIGEN_CRM'] = 'COMISIONES ACTIVAS'
    L = _del(cargar('COMISIONES_LIQUIDADAS'), des); L['ORIGEN_CRM'] = 'COMISIONES LIQUIDADAS'
    C = _del(cargar('COMISIONES_CANCELADAS'), des); C['ORIGEN_CRM'] = 'COMISIONES CANCELADAS'
    LC = contratados(des)
    V = pd.concat([A, L], ignore_index=True)
    V['ESTATUS_VENTA'] = 'VIGENTE'
    C = C.rename(columns={'% COMISION TOTAL': '% COMISIÓN TOTAL', 'IMPORTE COMISION PAGADA': 'IMPORTE COMISIÓN PAGADA', 'ID': 'ID LOTE', 'PLAN VENTA': 'PLAN DE VENTA'})
    C['ESTATUS_VENTA'] = 'CANCELADA'
    V = pd.concat([V, C], ignore_index=True)
    V['VIENE_DE_REUBICACION'] = V['LOTE'].astype(str).str.contains(r'\(', regex=True).map({True: 'SÍ', False: 'NO'})
    V['LOTE'] = lote_limpio(V['LOTE'])
    V['ID_LOTE'] = num(V['ID LOTE']).astype('Int64').astype(str)
    # un mismo lote (mismo ID LOTE) puede tener ventas viejas con la nomenclatura anterior del clúster (p. ej. CPCQRO-PBTH-003 → CPCQRO-ABEH-003):
    # todas se ponen con el nombre actual del lote, el de su venta vigente (o el de Lotes contratados)
    actual = V[V.ESTATUS_VENTA == 'VIGENTE'].drop_duplicates('ID_LOTE', keep='last').set_index('ID_LOTE').LOTE
    lc_nom = LC.assign(IL=num(LC['ID LOTE']).astype('Int64').astype(str)).drop_duplicates('IL', keep='last').set_index('IL').LOTE_L
    actual = actual.combine_first(lc_nom)
    V['LOTE_EN_EL_CRM'] = V.LOTE
    V['LOTE'] = V.ID_LOTE.map(actual).fillna(V.LOTE)
    idu = V['ID ÚNICO'] if 'ID ÚNICO' in V else pd.Series(index=V.index, dtype=object)
    # Activas no trae el cliente: se toma el ID ÚNICO de Lotes contratados (la venta más reciente de ese lote)
    lc_ult = LC.sort_values('F').drop_duplicates('ID LOTE', keep='last')
    lc_ult['ID_LOTE'] = num(lc_ult['ID LOTE']).astype('Int64').astype(str)
    V['ID_UNICO'] = idu.where(idu.notna(), V.ID_LOTE.map(lc_ult.set_index('ID_LOTE')['ID ÚNICO']))
    V['ID_UNICO'] = V.ID_UNICO.astype(object).where(V.ID_UNICO.notna(), None)
    V['FUENTE_ID_UNICO'] = [('Descarga de comisiones' if pd.notna(a) else ('Lotes contratados' if b else 'SIN ID ÚNICO (Activas no trae el cliente)')) for a, b in zip(idu, V.ID_UNICO.notna())]
    V['PRECIO'] = num(V['PRECIO FINAL LOTE'])
    V['PORCENTAJE_COMISION'] = num(V['% COMISIÓN TOTAL']).combine_first(num(V['PORCENTAJE']) if 'PORCENTAJE' in V else None)
    V['PAGADO_CRM'] = num(V['IMPORTE COMISIÓN PAGADA']).round(2)
    V['PENDIENTE_CRM'] = num(V['IMPORTE COMISIÓN PENDIENTE']).round(2) if 'IMPORTE COMISIÓN PENDIENTE' in V else 0
    V.loc[V.ESTATUS_VENTA == 'CANCELADA', 'PENDIENTE_CRM'] = 0
    V['COMISION_TOTAL_CRM'] = (V.PAGADO_CRM.fillna(0) + V.PENDIENTE_CRM.fillna(0)).round(2)
    if 'FECHA APARTADO' in V: V['FECHA APARTADO'] = pd.to_datetime(V['FECHA APARTADO'], errors='coerce', dayfirst=True)
    # datos de Lotes contratados (por ID ÚNICO)
    lc = LC.drop_duplicates('ID ÚNICO', keep='last').set_index('ID ÚNICO')
    extra = [c for c in LC.columns if c not in ('PROYECTO', 'CONDOMINIO', 'ID LOTE', 'LOTE', 'ID ÚNICO', 'CLIENTE', 'TIPO DE VENTA', 'F', 'LOTE_L', 'ID CLIENTE')]
    for c in extra: V['LC · ' + c] = V.ID_UNICO.map(lc[c])
    return V.reset_index(drop=True), LC

if __name__ == '__main__':
    acc = sys.argv[1] if len(sys.argv) > 1 else 'estado'
    if acc == 'importar':
        fs = sys.argv[2:]
        if fs[:1] == ['--lista']: fs = [l.strip().lstrip('﻿') for l in open(fs[1], encoding='utf-8-sig') if l.strip()]
        sys.exit(1 if importar(fs) == len(fs) else 0)
    else:
        estado(sys.argv[2] if len(sys.argv) > 2 else None)
