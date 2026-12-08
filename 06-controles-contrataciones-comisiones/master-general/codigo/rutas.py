# Rutas del programa MASTER GENERAL DE CONTROLES. Todo es relativo a la carpeta del programa
# (la que tiene "INICIAR MASTER GENERAL.bat"). No hay que tocar este archivo.
import os, csv, glob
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

def controles(des):
    """Archivos de control copiados para el desarrollo (pueden ser 0, 1 o 2: habitacional y comercial)."""
    c = os.path.join(CONTROLES, des)
    fs = [f for f in glob.glob(os.path.join(c, '*.xls*')) if not os.path.basename(f).startswith('~$')]
    if not fs: return []
    suyos = [f for f in fs if des in os.path.basename(f).upper()]
    if suyos: fs = suyos
    elegidos = []
    for p in ('HABITACIONAL', 'COMERCIAL'):
        x = [f for f in fs if p in os.path.basename(f).upper()]
        if x: elegidos.append(max(x, key=os.path.getmtime))
    if not elegidos: elegidos = [max(fs, key=os.path.getmtime)]
    return elegidos
