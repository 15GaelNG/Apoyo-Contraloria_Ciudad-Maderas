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

def _mas_reciente(carpeta, palabra=None, clave=None):
    fs = [f for f in glob.glob(os.path.join(carpeta, '*.xls*')) if not os.path.basename(f).startswith('~$')]
    if clave and any(clave in os.path.basename(f).upper() for f in fs): fs = [f for f in fs if clave in os.path.basename(f).upper()]
    if palabra: fs = [f for f in fs if palabra in os.path.basename(f).upper()]
    return max(fs, key=os.path.getmtime) if fs else None

def _cargar():
    des = {}
    if not os.path.exists(CATALOGO): return des
    with open(CATALOGO, encoding='utf-8-sig') as fh:
        for r in csv.DictReader(fh):
            d = (r.get('DESARROLLO') or '').strip().upper()
            if not d: continue
            c = os.path.join(CONTROLES, d)
            hab, com = _mas_reciente(c, 'HABITACIONAL', d), _mas_reciente(c, 'COMERCIAL', d)
            if not hab and not com: hab = _mas_reciente(c, None, d)     # desarrollos con un solo control general
            des[d] = {'control_hab': hab, 'control_com': com,
                      'reportes_entregados': [os.path.join(INSUMOS, 'reportes_entregados', d, '*.xlsx')],
                      'id_residencial_crm': (r.get('ID_RESIDENCIAL_CRM') or '').strip()}
    return des
DESARROLLOS = _cargar()
