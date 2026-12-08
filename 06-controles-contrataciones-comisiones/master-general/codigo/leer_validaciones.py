# Lee los archivos de validación de comisiones copiados del servidor (carpeta 26: Terrenos, Upgrade y Casas Premium)
# y deja una sola tabla de pagos (una fila por pago a un comisionista) en trabajo\pagos_todos.pkl.
# Si una carpeta no cambió desde la última vez, reutiliza lo ya leído (ahorra muchos minutos).
import sys, os, glob, re, warnings
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd
warnings.filterwarnings('ignore')
from lector_validaciones import leer_carpeta

def log(m): print('  ' + m, flush=True)

def _firma(archivos):
    return sorted((os.path.basename(a), os.path.getsize(a), int(os.path.getmtime(a))) for a in archivos)

def _memoria(nombre, firma):
    f = rutas.t('memoria_' + nombre + '.pkl')
    if os.path.exists(f):
        try:
            k, datos = pd.read_pickle(f)
            if k == firma: return datos
        except Exception: pass
    return None

def validaciones():
    dfs, bits, nuevas = [], [], 0
    for grupo, raiz in (('TERRENOS', rutas.VALIDACIONES), ('UPGRADE', rutas.UPGRADE), ('CASAS', rutas.CASAS)):
        for carpeta in sorted(glob.glob(os.path.join(raiz, '*'))):
            if not os.path.isdir(carpeta): continue
            archivos = glob.glob(os.path.join(carpeta, '*.xls*'))
            if not archivos and not glob.glob(os.path.join(carpeta, '**', '*.xls*'), recursive=True): continue
            firma = _firma(archivos)
            nom = re.sub(r'[^A-Za-z0-9]+', '_', grupo + '_' + os.path.basename(carpeta))
            mem = _memoria(nom, firma)
            if mem is not None: df, b = mem
            else:
                log(f'Leyendo validaciones de {grupo.title()}: {os.path.basename(carpeta)}'); nuevas += 1
                df, b = leer_carpeta(carpeta)
                if not (b['RESULTADO'] == 'OMITIDO').any(): pd.to_pickle((firma, (df, b)), rutas.t('memoria_' + nom + '.pkl'))
            df = df.copy(); b = b.copy(); df['GRUPO'] = grupo; b['GRUPO'] = grupo
            dfs.append(df); bits.append(b)
    if not dfs:
        print('  ✖ No hay validaciones copiadas. Usa primero el paso 1 «Copiar del servidor».', flush=True); sys.exit(1)
    P = pd.concat(dfs, ignore_index=True); B = pd.concat(bits, ignore_index=True)
    P.to_pickle(rutas.t('pagos_todos.pkl')); B.to_pickle(rutas.t('bitacora_todos.pkl'))
    log(f'{len(P):,} pagos leídos de {int((B.RESULTADO == "LEÍDO").sum())} archivos '
        f'({nuevas} carpeta(s) nuevas o con cambios; el resto ya estaba leído). Excluidos u omitidos: {int((B.RESULTADO != "LEÍDO").sum())}.')

if __name__ == '__main__':
    validaciones()
