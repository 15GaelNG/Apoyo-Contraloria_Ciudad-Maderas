# Revisión rápida (solo lee los encabezados) de si un control es compatible con la herramienta.
# Uso: python revisar_control.py <archivo1> [<archivo2> ...]   ->  una línea por archivo: ESTADO|mensaje
import sys, os, unicodedata, warnings
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from control_columnas import columnas_pago
warnings.filterwarnings('ignore')
PAGO = ('INTERNOMEX', 'RESGUARDO', 'CASAS PREMIUM', 'UPGRADE', 'WOOD CITY', 'REWARDS', 'GASTON', 'COMISION', 'PAGO')
def norm(s):
    if s is None: return ''
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode().upper()
    return ' '.join(s.replace('\n', ' ').split())
def revisar(f):
    if f.lower().endswith('.xlsb'):
        from pyxlsb import open_workbook
        with open_workbook(f) as wb:
            hojas = list(wb.sheets)
            with wb.get_sheet(hojas[0]) as sh:
                rows = []
                for i, r in enumerate(sh.rows()):
                    rows.append([c.v for c in r])
                    if i >= 19: break
    else:
        import openpyxl
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True); hojas = wb.sheetnames
        rows = [list(r) for r in wb.worksheets[0].iter_rows(min_row=1, max_row=20, values_only=True)]; wb.close()
    cp = any(norm(h) == 'COMISIONES PAGADAS' for h in hojas)
    hi = next((i for i, r in enumerate(rows) if any(norm(x) in ('LOTE INVENTARIO', 'LOTE SISTEMA') for x in r if x is not None)), None)
    if hi is None:
        if cp: return 'no', 'Lleva los pagos en la hoja COMISIONES PAGADAS. Este formato todavía no es compatible; se está adaptando.'
        return 'no', 'No encontré la columna LOTE INVENTARIO / LOTE SISTEMA en la primera hoja. Revisa que sea el control vigente.'
    h = [norm(x) for x in rows[hi]]
    n = len(columnas_pago(h))
    e15 = any('ESTATUS 15' in x for x in h)
    if n >= 20: return 'ok', f'Compatible: una fila por lote y {n} columnas de pago' + ('' if e15 else ' (sin columna de Estatus 15: los contratados se toman del CRM)') + '.'
    if cp: return 'no', 'Lleva los pagos en la hoja COMISIONES PAGADAS. Este formato todavía no es compatible; se está adaptando.'
    return 'aviso', f'Lee los lotes, pero solo encontré {n} columnas de pago. Puede que los pagos estén en otra hoja o con otro formato; hay que revisarlo con Control Interno.'
for f in sys.argv[1:]:
    try: e, m = revisar(f)
    except Exception as ex: e, m = 'aviso', f'No pude abrir el archivo ({type(ex).__name__}).'
    print(f'{e}|{os.path.basename(f)}|{m}', flush=True)
