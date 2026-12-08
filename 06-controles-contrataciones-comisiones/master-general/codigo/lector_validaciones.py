"""Lector de archivos de validación de comisiones (prototipo).
Lee la hoja CONCENTRADO (o LOTES PAGADOS en Gastón Jury) de cada archivo y la
convierte a una tabla estándar: una fila por pago a un comisionista."""
import os, re, glob, unicodedata, warnings
import openpyxl, pandas as pd
warnings.filterwarnings('ignore')

def norm(s):
    s = '' if s is None else str(s)
    s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode()
    return re.sub(r'\s+', ' ', s).strip().upper()

# nombre estándar <- posibles encabezados
MAPA = {
    'FECHA_CORTE': ['FECHA DE CORTE', 'FECHA CORTE'],
    'VALIDACION': ['VALIDACION'],
    'ID_PAGO': ['ID PAGO', 'ID'],
    'PROYECTO': ['PROYECTO'],
    'CONDOMINIO': ['CONDOMINIO'],
    'LOTE': ['LOTE', 'NOMBRE LOTE'],
    'ID_LOTE': ['ID LOTE'],
    'CLIENTE': ['CLIENTE', 'NOMBRE CLIENTE'],
    'ID_CLIENTE': ['ID CLIENTE'],
    'ID_UNICO': ['ID UNICO'],
    'REFERENCIA': ['REFERENCIA', 'REFERENCIA1'],
    'PRECIO_LOTE': ['PRECIO DEL LOTE', 'PRECIO LOTE', 'COSTO CONSTRUCCION'],
    'EMPRESA': ['EMPRESA'],
    'TOTAL_COMISION': ['TOTAL DE LA COMISION', 'TOTAL COMISION'],
    'SOLICITADO': ['SOLICITADO'],
    'DESCUENTO': ['DESCUENTO'],
    'IMPUESTO': ['IMPUESTO'],
    'DESCUENTO_2': ['DESCUENTO 2'],
    'TOTAL_A_PAGAR': ['TOTAL A PAGAR'],
    'DISPERSADO': ['DISPERSADO', 'DISPERSADO NEODATA'],
    'PAGADO': ['PAGADO'],
    'PORCENTAJE': ['PORCENTAJE'],
    'PLAN_VENTA': ['PLAN DE VENTA'],
    'SEDE': ['SEDE'],
    'USUARIO': ['USUARIO', 'COMISIONISTA'],
    'ID_USUARIO': ['ID USUARIO'],
    'ESTATUS': ['ESTATUS', 'ESTATUS ACTUAL'],
    'PUESTO': ['PUESTO'],
    'FECHA_ENVIO': ['FECHA DE ENVIO', 'FECHA DE PAGO'],
}

EXCLUIDOS = [  # (palabra en el nombre del archivo, motivo)
    ('MANTENIMIENTO', 'Mantenimiento'), ('PREDIAL', 'Prediales'), ('MEMBRESIA', 'Membresías'),
    ('M2 PREMIUM', 'M2 Premium / SUMA'), ('SUMA', 'M2 Premium / SUMA'), ('OOAM', 'OOAM'),
    ('SEGURO', 'Seguro Maderas'), ('UNIVERSIDAD', 'Universidad Maderas'), ('SALES FORCE', 'Sales Force'),
    ('SALESFORCE', 'Sales Force'), ('MEMORIAL', 'Memorial Maderas'), ('APOYO', 'Apoyos / Maderas Flex'),
    ('FLEX', 'Apoyos / Maderas Flex'), ('BONO', 'Bonos'), ('PENSION', 'Pensión alimenticia'),
    ('SOLICITUD DE PAGO', 'Solicitud de pagos'), ('ADELANTO', 'Adelantos'), ('DEVOLUCION', 'Devoluciones'),
    ('SOLICITUD COMISIONES WOOD CITY', 'Solicitud de pago en dólares (Comisiones no maneja dólares)'),
]
def motivo_exclusion(nombre):
    n = norm(nombre)
    for k, m in EXCLUIDOS:
        if (' ' in k and k in n) or any(w.startswith(k) for w in re.split(r'[^A-Z0-9]+', n)):
            return m
    return None

def tipo_validacion(nombre):
    n = norm(nombre)
    if 'RESGUARDO' in n: t = 'RESGUARDOS DIR-SUB'
    elif 'GASTON' in n: t = 'COMISIONES GASTON JURY'
    elif 'REWARDS' in n: t = 'MADERAS REWARDS'
    elif 'WOOD CITY' in n and 'CASAS' in n: t = 'CASAS PREMIUM WOOD CITY'
    elif 'WOOD CITY' in n: t = 'WOOD CITY'
    elif 'UPGRADE' in n: t = 'UPGRADE'
    elif 'CASAS PREMIUM' in n: t = 'CASAS PREMIUM'
    elif 'INTERNOMEX' in n: t = 'INTERNOMEX'
    elif 'PENSION' in n: t = 'PENSION ALIMENTICIA'
    elif 'APOYO' in n or 'FLEX' in n: t = 'APOYOS / MADERAS FLEX'
    elif 'SOLICITUD' in n: t = 'SOLICITUD ESPECIAL'
    else: t = 'VALIDACION ESPECIAL'  # p. ej. validación de una persona: cuenta, la atiende el responsable del desarrollo
    if 'EXTEMPORANE' in n or 'EXTRA' in n.split(): t += ' EXTEMPORANEA'
    return t

MESES3 = {'ENE':1,'FEB':2,'MAR':3,'ABR':4,'MAY':5,'JUN':6,'JUL':7,'AGO':8,'SEP':9,'OCT':10,'NOV':11,'DIC':12}

def fecha_de_nombre(nombre):
    """Fecha del corte según el nombre del archivo: 10-SEPTIEMBRE-2026, 10-SEP-2026, 25-SEPTIEMB-2026, 17-09-2026."""
    n = norm(nombre)
    m = re.search(r'(\d{1,2})[- ]?(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)[A-Z]*[- ]?(\d{4})', n)
    if m: return pd.Timestamp(int(m.group(3)), MESES3[m.group(2)], int(m.group(1)))
    m = re.search(r'(\d{1,2})-(\d{1,2})-(\d{4})', n)
    if m: return pd.Timestamp(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    return pd.NaT

def mes_de_nombre(nombre):
    """Solo mes y año, para archivos mensuales: 'SEPTIEMBRE 2026', '(SEP-26)'. Devuelve el último día del mes."""
    n = norm(nombre)
    m = re.search(r'(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)[A-Z]*[- ]?(\d{4}|\d{2})\b', n)
    if not m: return pd.NaT
    y = int(m.group(2)); y = y + 2000 if y < 100 else y
    return pd.Timestamp(y, MESES3[m.group(1)], 1) + pd.offsets.MonthEnd(0)

def leer_hoja(ws, max_vacias=50):
    filas, hdr, vacias = [], None, 0
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if hdr is None:
            up = [norm(v) for v in row]
            if ('REFERENCIA' in up or 'REFERENCIA1' in up) and ('PUESTO' in up or 'USUARIO' in up or 'COMISIONISTA' in up):
                hdr = up
            elif i > 30:
                return None
            continue
        if not any(v not in (None, '') for v in row):
            vacias += 1
            if vacias >= max_vacias: break
            continue
        vacias = 0
        filas.append(row[:len(hdr)])
    if hdr is None: return None
    df = pd.DataFrame(filas, columns=hdr[:len(filas[0])] if filas else hdr)
    out = pd.DataFrame(index=df.index)
    usados = set()
    for std, opciones in MAPA.items():
        for o in opciones:
            cols = [c for c in df.columns if c == o and c not in usados]
            if cols:
                out[std] = df.iloc[:, list(df.columns).index(cols[0])]
                usados.add(cols[0]); break
    return out

COLUMNA_MONTO_POR_TIPO = {  # confirmado con Comisiones (02-dic-2026)
    'INTERNOMEX': ['SOLICITADO'], 'MADERAS REWARDS': ['SOLICITADO'], 'UPGRADE': ['SOLICITADO'],
    'CASAS PREMIUM': ['SOLICITADO'], 'WOOD CITY': ['SOLICITADO'],
    'CASAS PREMIUM WOOD CITY': ['SOLICITADO', 'TOTAL_A_PAGAR'],   # no trae SOLICITADO
    'RESGUARDOS DIR-SUB': ['DISPERSADO', 'TOTAL_A_PAGAR'],         # "a pagar o dispersado"
}

def leer_gaston(ruta, nombre):
    # La hoja LOTES PAGADOS es el acumulado desde 2021. Lo del mes es la hoja COMISIONES:
    # renglones con ESTATUS COMISIÓN = ACTIVO y su columna PENDIENTE (encabezado 'TOTAL A PAGAR').
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    if 'COMISIONES' not in wb.sheetnames: return None, 'Gastón Jury sin hoja COMISIONES'
    rows = list(wb['COMISIONES'].iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows[:15]) if 'REFERENCIA' in [norm(x) for x in r])
    hdr = [norm(x) for x in rows[hi]]
    df = pd.DataFrame(rows[hi+1:], columns=[h if h else f'C{i}' for i, h in enumerate(hdr)]).dropna(how='all')
    df = df[df['ESTATUS COMISION'].astype(str).str.strip().str.upper() == 'ACTIVO'].copy()
    out = pd.DataFrame({'PROYECTO': df['PROYECTO'], 'CONDOMINIO': df['CONDOMINIO'], 'LOTE': df['LOTE'],
        'ID_LOTE': df.get('ID LOTE'), 'CLIENTE': df.get('CLIENTE'), 'REFERENCIA': df['REFERENCIA'],
        'PRECIO_LOTE': df.get('COSTO TOTAL LOTE'), 'EMPRESA': df.get('EMPRESA'), 'TOTAL_COMISION': df.get('TOTAL COMISION'),
        'TOTAL_A_PAGAR': df['PENDIENTE'], 'USUARIO': 'GASTON JURY AGUILAR', 'PUESTO': 'Gerente',
        'ESTATUS': df['ESTATUS COMISION']})
    out['MONTO_PAGADO'] = pd.to_numeric(out['TOTAL_A_PAGAR'], errors='coerce'); out['COLUMNA_MONTO'] = 'TOTAL A PAGAR'
    out['ARCHIVO'] = nombre; out['HOJA'] = 'COMISIONES (ACTIVO)'
    out['TIPO_VALIDACION'] = 'COMISIONES GASTON JURY'; out['FECHA_ARCHIVO'] = mes_de_nombre(nombre)
    return out, f'{len(out)} filas ACTIVO leídas de la hoja COMISIONES (TOTAL A PAGAR)'

def leer_archivo(ruta):
    nombre = os.path.basename(ruta)
    m = motivo_exclusion(nombre)
    if m: return None, f'EXCLUIDO: {m} no se considera comisión'
    if 'GASTON' in norm(nombre): return leer_gaston(ruta, nombre)
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    hojas = [h for h in wb.sheetnames if norm(h) in ('CONCENTRADO', 'LOTES PAGADOS')]
    if not hojas:
        return None, f'Sin hoja CONCENTRADO ({", ".join(wb.sheetnames)})'
    df = leer_hoja(wb[hojas[0]])
    if df is None or df.empty:
        return None, f'Hoja {hojas[0]} sin encabezados reconocibles'
    df['ARCHIVO'] = nombre
    df['HOJA'] = hojas[0]
    df['TIPO_VALIDACION'] = tipo_validacion(nombre)
    df['FECHA_ARCHIVO'] = fecha_de_nombre(nombre)
    base = df['TIPO_VALIDACION'].iloc[0].replace(' EXTEMPORANEA', '') if len(df) else ''
    for col in COLUMNA_MONTO_POR_TIPO.get(base, ['SOLICITADO', 'DISPERSADO', 'TOTAL_A_PAGAR', 'PAGADO']):
        if col in df:
            df['MONTO_PAGADO'] = pd.to_numeric(df[col], errors='coerce'); df['COLUMNA_MONTO'] = col.replace('_', ' '); break
    df = df[df.get('REFERENCIA').notna() | df.get('ID_PAGO').notna()] if 'REFERENCIA' in df else df
    return df, f'{len(df)} filas leídas de la hoja {hojas[0]}'

def leer_carpeta(carpeta):
    datos, bitacora = [], []
    for ruta in sorted(glob.glob(os.path.join(carpeta, '**', '*.xlsx'), recursive=True)):
        if os.path.basename(ruta).startswith('~$'): continue
        try:
            df, msg = leer_archivo(ruta)
        except Exception as e:
            df, msg = None, f'ERROR: {e}'
        bitacora.append({'CARPETA': os.path.basename(os.path.dirname(ruta)), 'ARCHIVO': os.path.basename(ruta),
                         'TIPO_VALIDACION': tipo_validacion(os.path.basename(ruta)),
                         'RESULTADO': 'LEÍDO' if df is not None else ('EXCLUIDO' if str(msg).startswith('EXCLUIDO') else 'OMITIDO'), 'DETALLE': msg,
                         'FILAS': 0 if df is None else len(df),
                         'MONTO_TOTAL': 0 if df is None or 'MONTO_PAGADO' not in df else float(df['MONTO_PAGADO'].sum())})
        if df is not None:
            df['CARPETA'] = os.path.basename(os.path.dirname(ruta))
            datos.append(df)
    return (pd.concat(datos, ignore_index=True) if datos else pd.DataFrame()), pd.DataFrame(bitacora)
