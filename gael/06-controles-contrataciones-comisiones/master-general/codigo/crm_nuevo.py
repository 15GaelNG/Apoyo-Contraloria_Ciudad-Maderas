# ADAPTADOR PARA EL CRM TERRENOS NUEVO (crmterrenos.gphsis.com, diciembre 2026)
# El CRM nuevo cambió el nombre de varias columnas en sus descargas (Comisiones › Dispersión: Activas, Liquidadas,
# Canceladas; Reportes › Lotes contratados). Aquí se traducen a los nombres de siempre para que el resto del
# programa siga igual. Si la descarga ya viene con los nombres anteriores, no se toca nada.
import re, unicodedata
import pandas as pd

def _n(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().upper()
    return ' '.join(s.split())

# nombre nuevo (normalizado) -> nombre de siempre
ALIAS = {
    'DESARROLLO': 'PROYECTO',
    'FECHA PROCESO FINALIZADO': 'FECHA DE CONTRATADO',
    'TIPO DE CONTRATO': 'TIPO CONTRATO',
    '% DE ENGANCHE': 'PORCENTAJE ENGANCHE',
    'VENTA CON SOBREPRECIO': 'VENTA C/ SOBREPRECIO WOOD CITY',
    'INICIO DE MENS.': 'FECHA PRIMER MENSUALIDAD',
    'MENSUALIDADES SIN/INT.': 'NÚMERO DE MSI',
    'MENSUALIDADES DIFERIDAS': 'MSI ENGANCHE DIFERIDO',
    'PLAZO': 'TOTAL DEL PLAZO',
    'EDAD DEL CLIENTE': 'EDAD DEL CLIENTE (CF)',
    '% COMISION': '% COMISIÓN TOTAL',
    'COMISION PAGADA': 'IMPORTE COMISIÓN PAGADA',
    'COMISION PENDIENTE': 'IMPORTE COMISIÓN PENDIENTE',
    'TOTAL COMISION': 'TOTAL',
}

def es_nuevo(cols):
    c = {_n(x) for x in cols}
    return 'DESARROLLO' in c and 'PROYECTO' not in c

def columnas(cols):
    """Encabezados con los nombres de siempre agregados (solo para reconocer el tipo de descarga)."""
    cols = [x for x in cols if x is not None]
    if not es_nuevo(cols): return cols
    c = {_n(x) for x in cols}
    extra = [ALIAS[_n(x)] for x in cols if _n(x) in ALIAS and _n(ALIAS[_n(x)]) not in c]
    if 'ID UNICO' not in c and 'ID LOTE' in c and 'ID CLIENTE' in c: extra.append('ID ÚNICO')
    if 'FECHA PROCESO FINALIZADO' in c and 'ASESOR' in c: extra.append('ASESOR(ES)')
    if 'ESTADO EN DISPERSION' in c and 'FECHA APARTADO' in c:          # Dispersión › Canceladas
        extra += ['IMPORTE COMISIÓN PAGADA', 'PRECIO FINAL LOTE', '% COMISIÓN TOTAL']
    return list(cols) + extra

def clave_desarrollo(v):
    """'CMBQRO - CIUDAD MADERAS BOSQUES' -> 'CMBQRO' (el CRM viejo traía solo la clave)."""
    if not isinstance(v, str): return v
    m = re.match(r'^\s*([A-Z0-9]{4,8})\s+-\s+', v.upper())
    return m.group(1) if m else v.strip()

def adaptar(d):
    """Traduce una descarga del CRM nuevo a las columnas de siempre (copia las columnas, no borra las nuevas)."""
    if not es_nuevo(d.columns): return d
    d = d.copy()
    por_n = {_n(c): c for c in d.columns}
    for nuevo, viejo in ALIAS.items():
        if nuevo in por_n and _n(viejo) not in por_n:
            d[viejo] = d[por_n[nuevo]]
    por_n = {_n(c): c for c in d.columns}
    if 'PROYECTO' in d: d['PROYECTO'] = d['PROYECTO'].map(clave_desarrollo)
    if 'ID UNICO' not in por_n and 'ID LOTE' in por_n and 'ID CLIENTE' in por_n:
        il = pd.to_numeric(d[por_n['ID LOTE']], errors='coerce').astype('Int64').astype(str)
        ic = pd.to_numeric(d[por_n['ID CLIENTE']], errors='coerce').astype('Int64').astype(str)
        d['ID ÚNICO'] = (il + '-' + ic).where(~il.isin(['<NA>']) & ~ic.isin(['<NA>']))
    if 'FECHA PROCESO FINALIZADO' in por_n and 'ASESOR' in por_n and 'ASESOR(ES)' not in d:
        d['ASESOR(ES)'] = d[por_n['ASESOR']]
    if 'ESTADO EN DISPERSION' in por_n and 'FECHA APARTADO' in por_n:   # Dispersión › Canceladas no trae pagado ni precio
        for c in ('IMPORTE COMISIÓN PAGADA', 'PRECIO FINAL LOTE', '% COMISIÓN TOTAL'):
            if c not in d: d[c] = pd.NA
    if 'CONTRATACIÓN' in d:   # el CRM nuevo exporta "Contratado" o el número de estatus; se deja igual
        pass
    return d

def leer_csv(ruta):
    for enc in ('utf-8-sig', 'latin-1'):
        try: return pd.read_csv(ruta, dtype=object, encoding=enc)
        except UnicodeDecodeError: continue
    return pd.read_csv(ruta, dtype=object, encoding='utf-8', encoding_errors='replace')
