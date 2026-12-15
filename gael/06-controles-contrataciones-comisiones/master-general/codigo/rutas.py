# Rutas del programa MASTER GENERAL DE CONTROLES. Todo es relativo a la carpeta del programa
# (la que tiene "INICIAR MASTER GENERAL.bat"). No hay que tocar este archivo.
import os, csv, glob, re
BASE = os.environ.get('MASTER_BASE', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
CODIGO = os.path.join(BASE, 'codigo')
TRABAJO = os.path.join(BASE, 'trabajo')                 # memoria de lecturas (se puede borrar; se vuelve a generar)
INSUMOS = os.path.join(BASE, 'insumos')
VALIDACIONES = os.path.join(INSUMOS, 'validaciones')    # copias de Terrenos (carpeta 26 del servidor), una subcarpeta por mes
UPGRADE = os.path.join(INSUMOS, 'upgrade')              # copias de Upgrade (carpeta 26)
CASAS = os.path.join(INSUMOS, 'casas')                  # copias de Casas Premium (carpeta 26)
CRM = os.path.join(INSUMOS, 'crm')                      # descargas del CRM Terrenos (botón verde de Excel)
CONTROLES = os.path.join(INSUMOS, 'controles')          # copia del control de cada desarrollo (opcional), una subcarpeta por desarrollo
SALIDA = os.path.join(BASE, 'salida')
CATALOGO = os.path.join(BASE, 'DESARROLLOS.csv')
for d in (TRABAJO, SALIDA, CRM, CONTROLES): os.makedirs(d, exist_ok=True)
def t(nombre): return os.path.join(TRABAJO, nombre)

def catalogo():
    """DESARROLLOS.csv: clave del desarrollo, nombre y carpeta del control en el servidor (solo para copiarlo)."""
    out = {}
    if not os.path.exists(CATALOGO): return out
    with open(CATALOGO, encoding='utf-8-sig') as fh:
        for r in csv.DictReader(fh):
            d = (r.get('DESARROLLO') or '').strip().upper()
            if d: out[d] = {k: (v or '').strip() for k, v in r.items()}
    return out

_MES = r'(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|SET|OCT|NOV|DIC)'
def familia_control(nombre):
    """Nombre del control sin número inicial ni fecha («2. Control Habitacional PENINSULA II 09-11-2026» -> «CONTROL HABITACIONAL PENINSULA II»)."""
    x = os.path.splitext(os.path.basename(nombre))[0].upper()
    x = re.sub(r'^\s*\d+\s*[\.\-]\s*', '', x)
    x = re.sub(r'\d{1,2}\s*[-/\.]\s*\d{1,2}\s*[-/\.]\s*\d{2,4}', ' ', x)
    x = re.sub(r'\b\d{1,2}\s*(DE\s+)?' + _MES + r'[A-Z]*\.?\s*(DEL?\s+)?(\d{2,4})?\b', ' ', x)
    x = re.sub(r'\b' + _MES + r'[A-Z]*\.?\s*\d{4}\b', ' ', x)
    x = re.sub(r'\b(ACTUALIZADO|ACTUALIZACION|CORTE)\b', ' ', x)
    return ' '.join(re.sub(r'[\s_\-]+', ' ', x).split())

def controles(des):
    """Archivos de control copiados para el desarrollo: el más reciente de cada control (habitacional, comercial o uno por etapa)."""
    fs = [f for f in glob.glob(os.path.join(CONTROLES, des, '*.xls*')) if not os.path.basename(f).startswith('~$')]
    for filtro in (lambda n: 'CONTROL' in n, lambda n: not re.search('INVENTARIO|CLUSTER', n), lambda n: des in n):
        x = [f for f in fs if filtro(os.path.basename(f).upper())]
        if x: fs = x
    fam = {}
    for f in fs:
        k = familia_control(f)
        if k not in fam or os.path.getmtime(f) > os.path.getmtime(fam[k]): fam[k] = f
    return sorted(fam.values())
