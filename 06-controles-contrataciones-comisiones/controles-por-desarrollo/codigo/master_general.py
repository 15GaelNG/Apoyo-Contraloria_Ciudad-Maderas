# MASTER GENERAL DE CONTROLES: junta en un solo archivo los masters de todos los desarrollos
# (lo que pidió la Dirección de Contraloría: un control para todos, con vistas por desarrollo y por sede).
# Lee las tablas VENTAS y PAGOS de cada Master_Comisiones_<DES>*.xlsx de la carpeta de la herramienta
# y de la subcarpeta "masters_de_otros". No modifica esos archivos.
import os, sys, glob, re, warnings
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
warnings.filterwarnings('ignore')
import rutas
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

SALIDA = os.path.join(rutas.BASE, 'MASTER GENERAL DE CONTROLES.xlsx')
AZ = '06263A'; H = Font(bold=True, color='FFFFFF'); FILL = PatternFill('solid', fgColor=AZ); TIT = Font(bold=True, size=14, color=AZ); MON = '#,##0.00'
MONEDA = ('PRECIO', 'COMISION_TOTAL_CRM', 'PAGADO_CRM', 'DE_ELLO_EMPRESA', 'DE_ELLO_DESCUENTOS', 'PENDIENTE_CRM', 'POR_SOLICITAR_CRM', 'PAGADO_CRM_COMPARABLE',
          'PAGADO_CONTROL', 'PAGADO_CONTROL_CASAS_PREMIUM', 'CONTROL_COMPARADO', 'DIFERENCIA_CONTROL_VS_CRM', 'MONTO', 'PRECIO_EN_CONTROL')

def leer_tabla(ws):
    filas = ws.iter_rows(values_only=True)
    hdr = None
    for i, r in enumerate(filas):
        if r and r[0] in ('ID_UNICO', 'ID_REGISTRO'): hdr = [str(x) if x is not None else f'C{j}' for j, x in enumerate(r)]; break
        if i > 10: break
    if not hdr: return pd.DataFrame()
    datos = [r[:len(hdr)] for r in filas if r and any(x is not None for x in r[:3])]
    return pd.DataFrame(datos, columns=hdr)

def masters():
    fs = glob.glob(os.path.join(rutas.BASE, 'Master_Comisiones_*.xlsx')) + glob.glob(os.path.join(rutas.BASE, 'masters_de_otros', 'Master_Comisiones_*.xlsx'))
    vistos = {}
    for f in sorted(fs, key=os.path.getmtime):          # si hay dos del mismo desarrollo, se queda el más reciente
        if os.path.basename(f).startswith('~$'): continue
        m = re.match(r'MASTER_COMISIONES_([A-Z0-9]+)', os.path.basename(f).upper())
        if m: vistos[m.group(1)] = f
    return vistos

def armar():
    V, P, D = [], [], []
    for des, f in sorted(masters().items()):
        print(f'  Leyendo el master de {des}: {os.path.basename(f)}', flush=True)
        wb = load_workbook(f, read_only=True, data_only=True)
        v = leer_tabla(wb['VENTAS']) if 'VENTAS' in wb.sheetnames else pd.DataFrame()
        p = leer_tabla(wb['PAGOS']) if 'PAGOS' in wb.sheetnames else pd.DataFrame()
        wb.close()
        if v.empty: print(f'    (sin hoja VENTAS; se omite)'); continue
        v.insert(0, 'DESARROLLO', des); p['DESARROLLO'] = des
        # nombres comunes entre masters
        v = v.rename(columns={'FECHA_FINALIZADO': 'FINALIZADO', 'FECHA_ESTATUS_9': 'FECHA_ESTATUS_9_CRM'})
        v['ESTATUS'] = v.ESTATUS_VENTA.astype(str).str.upper().map(lambda x: 'CANCELADA' if 'CANCEL' in x else 'ACTIVA')
        for c in MONEDA:
            if c in v: v[c] = pd.to_numeric(v[c], errors='coerce')
        if 'MONTO' in p: p['MONTO'] = pd.to_numeric(p.MONTO, errors='coerce')
        D.append({'DESARROLLO': des, 'ARCHIVO DEL MASTER': os.path.basename(f), 'ACTUALIZADO': pd.Timestamp(os.path.getmtime(f), unit='s').tz_localize('UTC').tz_convert('America/Mexico_City').tz_localize(None).floor('min'),
                  'VENTAS': len(v), 'CANCELADAS': int((v.ESTATUS == 'CANCELADA').sum()), 'PAGOS': len(p), 'MONTO PAGADO (BASE)': round(p.MONTO.sum(), 2) if 'MONTO' in p else 0,
                  'COMISION TOTAL CRM': round(v.COMISION_TOTAL_CRM.sum(), 2), 'PAGADO CRM': round(v.PAGADO_CRM.sum(), 2), 'PENDIENTE CRM': round(v.PENDIENTE_CRM.sum(), 2)})
        V.append(v); P.append(p)
    if not V: raise SystemExit('No encontré ningún master de desarrollo. Genere primero el master de al menos un desarrollo (botón «Generar master»).')
    V = pd.concat(V, ignore_index=True); P = pd.concat(P, ignore_index=True)
    primero = ['DESARROLLO', 'ID_UNICO', 'ESTATUS', 'ESTATUS_VENTA', 'LOTE', 'CONDOMINIO', 'USO', 'CLIENTE', 'REFERENCIA', 'SEDE', 'TIPO_CONTRATO', 'TIPO_VENTA', 'PLAN',
               'ASESOR', 'COORDINADOR', 'GERENTE', 'SUBDIRECTOR', 'FECHA_APARTADO', 'FIRMA_CLIENTE', 'ENVIO_A_RL', 'FIRMA_RL', 'FINALIZADO', 'AÑO_FIRMA', 'MES_FIRMA', 'FUENTE_FIRMA',
               'PRECIO', 'COMISION_TOTAL_CRM', 'PAGADO_CRM', 'PENDIENTE_CRM', 'PAGADO_CONTROL', 'DIFERENCIA_CONTROL_VS_CRM', 'COMPARACION']
    V = V[[c for c in primero if c in V] + [c for c in V.columns if c not in primero]]
    pp = ['DESARROLLO', 'FECHA_PAGO', 'AÑO', 'MES', 'PERIODO', 'TIPO_VALIDACION', 'LOTE', 'CLIENTE', 'SEDE', 'PUESTO', 'COMISIONISTA', 'MONTO', 'ID_UNICO_VENTA_ASIGNADA', 'ORIGEN', 'ARCHIVO_ORIGEN']
    P = P[[c for c in pp if c in P] + [c for c in P.columns if c not in pp and c != 'ID_REGISTRO']]
    for c in ('FECHA_APARTADO', 'FIRMA_CLIENTE', 'ENVIO_A_RL', 'FIRMA_RL', 'FINALIZADO', 'FECHA_ESTATUS15'):
        if c in V: V[c] = pd.to_datetime(V[c], errors='coerce')
    if 'FECHA_PAGO' in P: P['FECHA_PAGO'] = pd.to_datetime(P.FECHA_PAGO, errors='coerce')
    return V, P, pd.DataFrame(D)

def escribir(V, P, D):
    wb = Workbook()
    def hoja(nombre, df, tabla, titulo, nota=''):
        ws = wb.create_sheet(nombre); ws['A1'] = titulo; ws['A1'].font = TIT
        if nota: ws['A2'] = nota; ws['A2'].font = Font(italic=True, color='595959')
        fila = 4
        for j, c in enumerate(df.columns, 1):
            cell = ws.cell(fila, j, c); cell.font = H; cell.fill = FILL; cell.alignment = Alignment(wrap_text=True, vertical='center')
        fechas = [j for j, c in enumerate(df.columns, 1) if str(df[c].dtype).startswith('datetime')]
        mon = [j for j, c in enumerate(df.columns, 1) if c in MONEDA or 'MONTO' in c or c in ('COMISION TOTAL CRM', 'PAGADO CRM', 'PENDIENTE CRM')]
        for i, row in enumerate(df.itertuples(index=False), fila + 1):
            for j, v in enumerate(row, 1):
                if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT: continue
                if isinstance(v, pd.Timestamp): v = v.to_pydatetime()
                c = ws.cell(i, j, v)
                if j in fechas: c.number_format = 'dd/mm/yyyy'
                elif j in mon: c.number_format = MON
        t = Table(displayName=tabla, ref=f'A{fila}:{get_column_letter(df.shape[1])}{fila + max(len(df), 1)}')
        t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); ws.add_table(t)
        for j, c in enumerate(df.columns, 1): ws.column_dimensions[get_column_letter(j)].width = min(max(len(str(c)) + 2, 12), 34)
        ws.freeze_panes = ws.cell(fila + 1, 1)
    ws = wb.active; ws.title = 'LEEME'
    L = [('MASTER GENERAL DE CONTROLES · Contraloría, área de Comisiones', TIT),
         (f'Generado el {pd.Timestamp.now():%d/%m/%Y %H:%M} por la herramienta de Controles de Contrataciones y Comisiones (Control Interno).', None), ('', None),
         ('¿QUÉ ES?', Font(bold=True, color=AZ)),
         ('Un solo control para todos los desarrollos: todas las ventas (vigentes y canceladas) y todos los pagos de comisión, con lo pagado y lo pendiente por venta según el CRM.', None),
         ('Cada venta se identifica con su ID ÚNICO (ID del lote + ID del cliente) y su ESTATUS (activa o cancelada); ya no se usa el "-C1 / -C2" en la referencia.', None),
         ('Las ventas contratadas se cuentan por FIRMA DEL CLIENTE. Se guardan las fechas del CRM: firma del cliente, envío del contrato al representante legal, firma del representante legal (en el CRM viejo solo hasta 2022) y finalización.', None), ('', None),
         ('HOJAS', Font(bold=True, color=AZ)),
         ('RESUMEN · por desarrollo: número de ventas, comisión total, pagado y pendiente según el CRM y pagado según el control. Filtros: estatus y sede.', None),
         ('CONTRATADOS · ventas contratadas por año y mes de firma del cliente, por desarrollo. Filtros: sede, tipo de contrato y estatus.', None),
         ('PAGADO POR MES · comisiones pagadas por mes y desarrollo. Filtros: tipo de validación, sede y puesto.', None),
         ('COMPARACION · cuántas ventas cuadran entre el control y el CRM, por desarrollo.', None),
         ('DESARROLLOS · qué desarrollos están incluidos y cuándo se actualizó cada uno.', None),
         ('VENTAS · base completa de ventas (una fila por venta).', None),
         ('CANCELADAS · solo las ventas canceladas, con lo que se les pagó.', None),
         ('PAGOS · base completa de pagos (una fila por pago), ligados a su venta.', None), ('', None),
         ('PARA ACTUALIZAR', Font(bold=True, color=AZ)),
         ('En el asistente: generar el master de cada desarrollo y después «Generar master general». Las tablas dinámicas se actualizan con clic derecho > Actualizar.', None)]
    for i, (t, f) in enumerate(L, 1):
        c = ws.cell(i, 1, t); c.alignment = Alignment(wrap_text=True, vertical='top')
        if f: c.font = f
    ws.column_dimensions['A'].width = 140
    for n, t in (('RESUMEN', 'Resumen por desarrollo: comisión total, pagado y pendiente'), ('CONTRATADOS', 'Ventas contratadas por mes de firma del cliente'),
                 ('PAGADO POR MES', 'Comisiones pagadas por mes y desarrollo'), ('COMPARACION', 'Comparación de lo pagado: control contra CRM')):
        w = wb.create_sheet(n); w['A1'] = t; w['A1'].font = TIT
    hoja('DESARROLLOS', D, 'tblDesarrollos', 'Desarrollos incluidos en el master general')
    hoja('VENTAS', V, 'tblVentasGeneral', 'Ventas de todos los desarrollos (una fila por venta)', 'Llave: ID_UNICO. ESTATUS: ACTIVA o CANCELADA. Contratadas por firma del cliente.')
    C = V[V.ESTATUS == 'CANCELADA'].copy()
    hoja('CANCELADAS', C, 'tblCanceladas', 'Ventas canceladas (histórico)', 'Se conservan con su ID ÚNICO; un lote puede tener varias ventas con comisiones distintas.')
    hoja('PAGOS', P, 'tblPagosGeneral', 'Pagos de comisión de todos los desarrollos (una fila por pago)')
    wb.save(SALIDA)

if __name__ == '__main__':
    V, P, D = armar()
    print(f'  {len(D)} desarrollos · {len(V):,} ventas · {len(P):,} pagos', flush=True)
    escribir(V, P, D)
    print(f'  Guardado: {SALIDA}', flush=True)
