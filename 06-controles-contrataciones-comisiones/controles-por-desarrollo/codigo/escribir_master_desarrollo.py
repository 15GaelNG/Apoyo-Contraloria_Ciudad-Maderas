# Escribe el MASTER de un desarrollo de columnas por corte con el mismo orden y formato que el master de CDMAGS.
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import rutas
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

AZ = '1F3864'; H = Font(bold=True, color='FFFFFF'); F = PatternFill('solid', fgColor=AZ)
TIT = Font(bold=True, size=14, color=AZ); MON = '#,##0.00'

def escribir(des, X):
    wb = Workbook()
    def hoja(nombre, df, tabla, titulo, nota='', fila=4, anchos=None, moneda=()):
        ws = wb.create_sheet(nombre)
        ws['A1'] = titulo; ws['A1'].font = TIT
        if nota: ws['A2'] = nota; ws['A2'].font = Font(italic=True, color='595959')
        for j, c in enumerate(df.columns, 1):
            cell = ws.cell(fila, j, c); cell.font = H; cell.fill = F; cell.alignment = Alignment(wrap_text=True, vertical='center')
        for i, row in enumerate(df.itertuples(index=False), fila + 1):
            for j, v in enumerate(row, 1):
                if v is None or v is pd.NA or v is pd.NaT or (isinstance(v, float) and pd.isna(v)): v = None
                elif isinstance(v, pd.Timestamp): v = v.to_pydatetime()
                elif isinstance(v, (list, tuple)): v = str(v)
                c = ws.cell(i, j, v)
                if df.columns[j - 1] in moneda: c.number_format = MON
                elif hasattr(v, 'year') and hasattr(v, 'month'): c.number_format = 'dd/mm/yyyy'
        ref = f"A{fila}:{get_column_letter(df.shape[1])}{fila + max(len(df), 1)}"
        t = Table(displayName=tabla, ref=ref); t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True); ws.add_table(t)
        for j, c in enumerate(df.columns, 1):
            w = (anchos or {}).get(c, min(max(len(str(c)) + 2, int(df[c].astype(str).str.len().quantile(.9)) + 2 if len(df) else 10), 45))
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(fila + 1, 1)
        return ws
    PAG, VEN = X['PAG'], X['VEN']; corte = X['corte']
    ws = wb.active; ws.title = 'LEEME'
    L = [(f'MASTER DE COMISIONES · {des}', TIT),
         (f'Elaborado por Control Interno en apoyo a Contraloría · Comisiones. Mismo orden que el master de CDMAGS. Generado el {pd.Timestamp.now():%d/%m/%Y}.', None),
         ('', None), ('¿QUÉ ES?', Font(bold=True, color=AZ)),
         (f'Una sola base con TODOS los pagos de comisión de {des} y todas sus ventas (vigentes y canceladas), comparada contra el CRM. Las ventas salen de las descargas que el especialista baja del CRM con el botón de Excel.', None),
         (f'Junta el histórico capturado en los controles del especialista (una columna por corte, desde 2019) hasta el {corte - pd.Timedelta(days=1):%d/%m/%Y} con los pagos que se leen directo de los archivos de validación desde el {corte:%d/%m/%Y} (estos traen el desglose por puesto; el histórico es el total del lote).', None),
         ('', None), ('HOJAS', Font(bold=True, color=AZ)),
         ('CONTRATADOS · tabla dinámica: ventas por año y mes de contratación (Estatus 15): FECHA DE CONTRATADO de la descarga «Lotes contratados» del CRM; si la venta no viene en esa descarga, la «Fecha Contratación Sistema (Estatus 15)» del control. FUENTE_FIRMA dice de dónde salió.', None),
         ('COMPARACION · tabla dinámica: cuántas ventas cuadran entre lo pagado según el control y según el CRM, y la diferencia total.', None),
         ('VENTAS · una fila por venta (lote + cliente, llave ID ÚNICO), incluidas las canceladas: TODAS las columnas de las descargas del CRM (Comisiones › Activas, Liquidadas y Canceladas, y las de «Lotes contratados» con el prefijo «LC ·»), más lo pagado según el control y la diferencia.', None),
         ('PAGOS · la base completa de pagos (tabla tblPagos), cada uno ligado a su venta. Filtrable por fecha, lote, puesto, tipo de validación, sede, uso (habitacional / comercial).', None),
         ('RESUMEN · tabla dinámica: monto pagado por año y mes contra tipo de validación.', None),
         ('POR LOTE · tabla dinámica: lote contra puesto, igual que la vista del control.', None),
         ('VERIFICACION · por mes y validación: lo capturado a mano en el control del especialista contra lo leído de los archivos de validación.', None),
         ('CALIDAD DE DATOS · lo que se encontró en el control (sedes vacías o escritas de varias formas, columnas sin fecha o sin tipo, etc.).', None),
         ('CATALOGOS · cada columna del control: tipo de validación asignado y de dónde se tomó su fecha.', None),
         ('BITACORA · qué archivos de validación se leyeron y cuáles se excluyeron, con el motivo.', None),
         ('', None), ('PARA ACTUALIZAR', Font(bold=True, color=AZ)),
         ('Volver a correr el botón. Clic derecho sobre cualquier tabla dinámica > Actualizar (o Datos > Actualizar todo).', None),
         ('', None), ('CRITERIOS', Font(bold=True, color=AZ)),
         ('· Sede: la de la venta (columna Sede del control; si está vacía, la del CRM o la del asesor). Las variantes se unifican.', None),
         ('· Habitacional / comercial: 4.a letra de la clave del clúster (H = habitacional).', None),
         ('· Comparación: lo pagado en el control (sin Casas Premium) contra IMPORTE COMISIÓN PAGADA del CRM; en lotes con varias ventas (reubicaciones), total del lote contra total del lote.', None),
         ('  CUADRA SIN LA PARTE DE EMPRESA: el CRM incluye el punto de la Empresa (8% = 7% comisionistas + 1% empresa) y el control solo lo pagado a personas; quitándolo, cuadra. CONTROL MENOR AL CRM suele ser un pago ya registrado en el CRM que todavía no se captura en el control (o un descuento); CONTROL MAYOR, un pago capturado que el CRM no tiene.', None)]
    for i, (t, f) in enumerate(L, 1):
        c = ws.cell(i, 1, t); c.alignment = Alignment(wrap_text=True, vertical='top')
        if f: c.font = f
    ws.column_dimensions['A'].width = 130
    hoja('PAGOS', PAG, 'tblPagos', f'Base de pagos de comisión · {des}', 'Un renglón por pago. ORIGEN indica si viene del histórico del control o de un archivo de validación.',
         moneda=('MONTO',), anchos={'ARCHIVO_ORIGEN': 40, 'VALIDACION_ORIGINAL': 34, 'CLIENTE': 32, 'FUENTE_FECHA': 30})
    hoja('VENTAS', VEN, 'tblVentas', f'Ventas de {des} (una por cliente) con comisión según CRM y según control',
         'DIFERENCIA = pagado en control (sin Casas Premium; en lotes con varias ventas, total del lote) − pagado en CRM Terrenos sin Empresa ni descuentos.',
         moneda=('PRECIO', 'COMISION_TOTAL_CRM', 'PAGADO_CRM', 'PENDIENTE_CRM', 'PAGADO_CRM_COMPARABLE', 'PAGADO_CRM_SIN_EMPRESA',
                 'PAGADO_CONTROL', 'PAGADO_CONTROL_CASAS_PREMIUM', 'CONTROL_COMPARADO', 'DIFERENCIA_CONTROL_VS_CRM'), anchos={'CLIENTE': 32, 'CONDOMINIO': 30, 'FUENTE_FIRMA': 34, 'COMPARACION': 26, 'ASESOR': 30, 'GERENTE': 30, 'PLAN': 24})
    for n, t in [('RESUMEN', 'Resumen de pagos por mes y tipo de validación'), ('POR LOTE', 'Pagos por lote y puesto'),
                 ('CONTRATADOS', 'Ventas contratadas por mes de firma del cliente'), ('COMPARACION', 'Comparación de lo pagado: control contra CRM')]:
        w = wb.create_sheet(n); w['A1'] = t; w['A1'].font = TIT
    if len(X['VER']):
        hoja('VERIFICACION', X['VER'], 'tblVerificacion', 'Verificación: control capturado a mano contra archivos de validación', 'Si dice SÍ, la lectura automática reproduce lo que se capturó a mano.',
             moneda=('CAPTURADO EN EL CONTROL', 'LEÍDO DE LOS ARCHIVOS DE VALIDACIÓN', 'DIFERENCIA'))
    else: wb.create_sheet('VERIFICACION')
    hoja('CALIDAD DE DATOS', X['CAL'], 'tblCalidad', f'Hallazgos en los controles de {des}', anchos={'CONCEPTO': 70, 'VALOR': 16, 'NOTA': 60})
    hoja('CATALOGOS', X['COLS'], 'tblCatColumnas', 'Columnas del control: tipo de validación y fecha asignada', anchos={'CONTROL': 45, 'ENCABEZADO EN EL CONTROL': 50, 'TIPO_VALIDACION': 30, 'FUENTE_FECHA': 34})
    B = X['BIT'][[c for c in ['GRUPO', 'CARPETA', 'ARCHIVO', 'TIPO_VALIDACION', 'RESULTADO', 'DETALLE', 'FILAS', 'MONTO_TOTAL'] if c in X['BIT']]]
    hoja('BITACORA', B, 'tblBitacora', 'Bitácora de lectura de archivos de validación', 'FILAS y MONTO_TOTAL son de TODOS los desarrollos del archivo.', moneda=('MONTO_TOTAL',), anchos={'ARCHIVO': 70, 'DETALLE': 45})
    wb._sheets = [wb[n] for n in ['LEEME', 'CONTRATADOS', 'COMPARACION', 'RESUMEN', 'POR LOTE', 'VENTAS', 'PAGOS', 'VERIFICACION', 'CALIDAD DE DATOS', 'CATALOGOS', 'BITACORA']]; wb.active = 0
    out = os.path.join(rutas.BASE, f'Master_Comisiones_{des}_prototipo.xlsx')
    wb.save(out); return out
