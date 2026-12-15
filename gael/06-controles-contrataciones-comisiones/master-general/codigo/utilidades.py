# Funciones de apoyo compartidas (textos, sedes, tipos de validación y fechas).
import re, unicodedata
import pandas as pd

MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']
MES3 = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC']
M3 = {m: i + 1 for i, m in enumerate(MES3)}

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
    """(tipo, día) de una validación a partir de su nombre o del encabezado de la columna del control."""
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

CATALOGO_SEDES = {'CDMX': 'Ciudad de México', 'CIUDAD DE MEXICO': 'Ciudad de México', 'QRO': 'Querétaro', 'QUERETARO': 'Querétaro',
    'MTY': 'Monterrey', 'MONTERREY': 'Monterrey', 'SLP': 'San Luis Potosí', 'SAN LUIS': 'San Luis Potosí', 'SAN LUS': 'San Luis Potosí',
    'SAN LUIS POTOSI': 'San Luis Potosí', 'LEON': 'León', 'CANCUN': 'Cancún', 'PENINSULA': 'Península', 'MERIDA': 'Península',
    'GUADALAJARA': 'Guadalajara', 'TIJUANA': 'Tijuana', 'MORELIA': 'Morelia', 'PUEBLA': 'Puebla', 'SALTILLO': 'Saltillo',
    'AGUASCALIENTES': 'Aguascalientes', 'SANTA FE': 'Santa Fe', 'CHICAGO': 'Chicago', 'ESTADO DE MEXICO': 'Estado de México',
    'ESTADO DE MEXICO NORTE': 'Estado de México Norte', 'ESTADO DE MEXICO OCCIDENTE': 'Estado de México Occidente',
    'ESTADO DE MEXICO ORIENTE': 'Estado de México Oriente', 'TEXAS U.S.A': 'Texas U.S.A', 'TEXAS': 'Texas U.S.A',
    'N/A': None, '#N/A': None, 'NA': None, '0X2A': None, 'SIN ESPECIFICAR': None, 'NAN': None, 'NONE': None, '': None}

def limpia_sede(s):
    n = norm(s)
    if n in CATALOGO_SEDES: return CATALOGO_SEDES[n]
    if '/' in n:
        partes = [CATALOGO_SEDES.get(p.strip(), p.strip().title()) for p in n.split('/') if p.strip()]
        return ' / '.join(p for p in partes if p) or None
    return str(s).strip().title() if n else None

# tipo de validación normalizado (mismos nombres que la pestaña COMISIONES PAGADAS)
def tipo_desde_texto(v):
    n = norm(v)
    if n in ('', 'NAN', 'NONE', '0X2A'): return 'SIN DATO'
    if ('RESGUARDO' in n or 'RESGUADO' in n) and 'CASA' in n: return 'RESGUARDOS CASAS'
    if 'RESGUARDO' in n or 'RESGUADO' in n: return 'RESGUARDOS TERRENOS'
    if 'WOOD' in n and 'CASA' in n: return 'CASAS PREMIUM WOOD CITY'
    if 'CASAS PREMIUM' in n or 'CASA PREMIUM' in n or n.startswith('CASAS'): return 'CASAS PREMIUM'
    if 'INTERNOMEX' in n: return 'INTERNOMEX'
    if 'REWARD' in n: return 'MADERAS REWARDS'
    if 'GASTON' in n or 'JURY' in n: return 'COMISIONES GASTON JURY'
    if 'WOOD' in n: return 'WOOD CITY'
    if 'UPGRADE' in n: return 'UPGRADE'
    if 'REEST' in n: return 'REESTRUCTURA'
    if 'MKT' in n: return 'MKT (CLUB MADERAS)'
    if 'ANTICIPO' in n: return 'ANTICIPO'
    if 'ESPECIAL' in n: return 'VALIDACION ESPECIAL'
    return 'COMISIÓN (sin tipo en el control)'

# puestos de las validaciones -> columna del control (verificado al centavo con CDMAGS y CSJQRO, sep-2026)
PMAP = {'ASESOR': 'Asesor', 'ASESOR FINANCIERO': 'Asesor', 'COORDINADOR': 'Coordinador', 'COORDINADOR DE VENTAS': 'Coordinador',
        'LIDER COMERCIAL': 'Coordinador', 'GERENTE': 'Gerente', 'EMBAJADOR': 'Gerente', 'SUBDIRECTOR': 'Subdirector',
        'SUBDIRECTOR COMERCIAL': 'Subdirector', 'DIRECTOR': 'Director', 'DIRECTOR COMERCIAL GENERAL': 'Director',
        'DIRECTOR REGIONAL': 'Director regional', 'EMPRESA': 'Empresa', 'MKTD': 'MKTD', 'MKTD COMISION': 'MKTD'}
def puesto(p):
    return PMAP.get(norm(p), str(p).strip().title() if norm(p) else 'Sin dato')

def fecha_excel(x):
    if x is None: return pd.NaT
    if isinstance(x, pd.Timestamp): return x
    if hasattr(x, 'year'): return pd.Timestamp(x)
    if isinstance(x, (int, float)) and not pd.isna(x): return pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(x)) if 20000 < x < 60000 else pd.NaT
    n = norm(x)
    m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})', n)          # texto ISO: 2023-03-06 08:55:31 (año primero)
    if m:
        try: return pd.Timestamp(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception: return pd.NaT
    m = re.search(r'(\d{1,2})[-/ ](\d{1,2})[-/ ](\d{2,4})', n)
    if m:
        y = int(m.group(3)); y = y + 2000 if y < 100 else y
        try: return pd.Timestamp(y, int(m.group(2)), int(m.group(1)))
        except Exception: pass
    m = re.search(r'(\d{1,2})[-/ ]?(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)[A-Z]*[-/ ]*(\d{4}|\d{2})\b', n)
    if m:
        y = int(m.group(3)); y = y + 2000 if y < 100 else y
        try: return pd.Timestamp(y, M3[m.group(2)], int(m.group(1)))
        except Exception: pass
    return pd.NaT

def texto_mes(ts):
    return f'{ts.month:02d}-{MES3[ts.month - 1]}' if pd.notna(ts) else None
