# Rutas de la herramienta. Todo es relativo a la carpeta de la herramienta (la que tiene los botones).
# Los desarrollos se dan de alta en DESARROLLOS.csv (se abre con Excel); no hay que tocar este archivo.
import os, csv, glob
BASE = os.environ.get('MASTER_BASE', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
CODIGO = os.path.join(BASE, 'codigo')
TRABAJO = os.path.join(BASE, 'trabajo')          # memoria de lecturas (se puede borrar; se vuelve a generar)
INSUMOS = os.path.join(BASE, 'insumos')
VALIDACIONES = os.path.join(INSUMOS, 'validaciones')   # copias de Terrenos (carpeta 26), una subcarpeta por mes
UPGRADE = os.path.join(INSUMOS, 'upgrade')             # copias de Upgrade (carpeta 26)
CASAS = os.path.join(INSUMOS, 'casas')                 # copias de Casas Premium (carpeta 26)
CRM = os.path.join(INSUMOS, 'crm')                     # descargas del CRM Terrenos
CONTROLES = os.path.join(INSUMOS, 'controles')         # copia del control del especialista, una subcarpeta por desarrollo
REPORTES = os.path.join(BASE, 'reportes')
CATALOGO = os.path.join(BASE, 'DESARROLLOS.csv')
# compatibilidad con el flujo de CDMAGS (no se usa en esta carpeta)
DESARROLLO = 'CDMAGS'
CONTROL_HISTORICO = os.path.join(CONTROLES, 'CDMAGS', 'no_se_usa.xlsb')
CONTROL_VERIFICACION_2 = os.path.join(CONTROLES, 'no_se_usa.xlsx')
for d in (TRABAJO, REPORTES): os.makedirs(d, exist_ok=True)
def t(nombre): return os.path.join(TRABAJO, nombre)

import re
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

def ultimos_controles(carpeta, clave=None):
    """El más reciente de cada control de la carpeta (habitacional, comercial o uno por etapa)."""
    fs = [f for f in glob.glob(os.path.join(carpeta, '*.xls*')) if not os.path.basename(f).startswith('~$')]
    for filtro in (lambda n: 'CONTROL' in n, lambda n: not re.search('INVENTARIO|CLUSTER', n), lambda n: bool(clave) and clave in n):
        x = [f for f in fs if filtro(os.path.basename(f).upper())]
        if x: fs = x
    fam = {}
    for f in fs:
        k = familia_control(f)
        if k not in fam or os.path.getmtime(f) > os.path.getmtime(fam[k]): fam[k] = f
    return sorted(fam.values())

def _cargar():
    des = {}
    if not os.path.exists(CATALOGO): return des
    with open(CATALOGO, encoding='utf-8-sig') as fh:
        for r in csv.DictReader(fh):
            d = (r.get('DESARROLLO') or '').strip().upper()
            if not d: continue
            ctl = ultimos_controles(os.path.join(CONTROLES, d), d)
            hab = [f for f in ctl if 'HABITA' in os.path.basename(f).upper()]
            com = [f for f in ctl if 'COMER' in os.path.basename(f).upper()]
            des[d] = {'controles': ctl, 'control_hab': hab[0] if hab else (ctl[0] if ctl else None), 'control_com': com[0] if com else None,
                      'id_residencial_crm': (r.get('ID_RESIDENCIAL_CRM') or '').strip()}
    return des
DESARROLLOS = _cargar()
