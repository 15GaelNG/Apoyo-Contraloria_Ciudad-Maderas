# Arma "Sistema Reporte Maderas Rewards.xlsm" con Excel (pywin32).
# Uso: python construir.py <carpeta_destino>
#   Los modulos .bas deben estar en <carpeta_destino>\codigo (en ANSI / Windows-1252).
#   Requiere Excel con "Confiar en el acceso al modelo de objetos de proyectos de VBA" activado
#   solo mientras se construye.
import os, sys
import win32com.client as w

dest = sys.argv[1]
src = os.path.join(dest, 'codigo')
out = os.path.join(dest, 'Sistema Reporte Maderas Rewards.xlsm')
MODULOS = ['modUtil.bas', 'modCRM.bas', 'modPortal.bas', 'modCxp.bas', 'modFacturas.bas', 'modReporte.bas', 'modPanel.bas']

def rgb(r, g, b): return r + g * 256 + b * 65536
def hexrgb(h): return rgb(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
AZUL = rgb(11, 61, 110)
AMARILLO = rgb(255, 242, 204)
BLANCO = rgb(255, 255, 255)

xl = w.DispatchEx('Excel.Application')
xl.Visible = False
xl.DisplayAlerts = False
wb = xl.Workbooks.Add()
nombres = ['INICIO', 'CONFIG', 'CONCENTRADO', 'MADERAS REWARDS', 'Cxp', 'FACTURAS']
while wb.Worksheets.Count < len(nombres):
    wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
for i, n in enumerate(nombres):
    wb.Worksheets(i + 1).Name = n

def fmt_fecha(rango, con_hora=False):
    # Excel en español toma NumberFormat en su idioma: se prueba el local y, si no, el de VBA
    local = 'dd/mm/aaaa hh:mm' if con_hora else 'dd/mm/aaaa'
    ingles = 'dd/mm/yyyy hh:mm' if con_hora else 'dd/mm/yyyy'
    try:
        rango.NumberFormatLocal = local
        if 'yyyy' in str(rango.Cells(1, 1).Text):
            raise Exception('formato')
    except Exception:
        rango.NumberFormat = ingles

def encabezado(c, texto):
    c.Value = texto; c.Font.Bold = True; c.Font.Color = BLANCO; c.Interior.Color = AZUL

# ---------- INICIO ----------
ws = wb.Worksheets('INICIO'); ws.Activate()
ws.Cells.Font.Name = 'Calibri'
xl.ActiveWindow.DisplayGridlines = False
for col, wd in zip('ABCDEFG', [3, 40, 30, 14, 3, 46, 18]):
    ws.Columns(col).ColumnWidth = wd
ws.Range('B2').Value = 'SISTEMA REPORTE MADERAS REWARDS'
ws.Range('B2').Font.Size = 22; ws.Range('B2').Font.Bold = True; ws.Range('B2').Font.Color = AZUL
ws.Range('B3').Value = 'Contraloría · Comisiones — Ciudad Maderas   |   Control Interno'
ws.Range('B3').Font.Color = rgb(110, 110, 110)
ws.Range('B5').Value = 'MES:'; ws.Range('B6').Value = 'AÑO:'; ws.Range('B7').Value = 'FECHA DEL CORTE QUE ESTÁS TRABAJANDO:'
ws.Range('B5:B7').Font.Bold = True
c = ws.Range('C5'); c.Value = 'DICIEMBRE'
c.Validation.Delete(); c.Validation.Add(3, 1, 1, 'ENERO,FEBRERO,MARZO,ABRIL,MAYO,JUNIO,JULIO,AGOSTO,SEPTIEMBRE,OCTUBRE,NOVIEMBRE,DICIEMBRE')
c2 = ws.Range('C6'); c2.Value = 2026
c2.Validation.Delete(); c2.Validation.Add(3, 1, 1, '2026,2027,2028,2029,2030')
c3 = ws.Range('C7'); fmt_fecha(c3)
for cc in (c, c2, c3):
    cc.Font.Size = 12; cc.Font.Bold = True; cc.Interior.Color = AMARILLO; cc.HorizontalAlignment = -4108; cc.Borders.LineStyle = 1
wb.Names.Add('MesReporte', '=INICIO!$C$5')
wb.Names.Add('AnioReporte', '=INICIO!$C$6')
wb.Names.Add('CorteActual', '=INICIO!$C$7')
encabezado(ws.Range('B8'), 'CORTES DEL MES (FECHA DE CORTE)')
encabezado(ws.Range('C8'), 'MONTO QUE SOLICITÓ INTERNOMEX')
for r in range(9, 13):
    fmt_fecha(ws.Cells(r, 2)); ws.Cells(r, 3).NumberFormat = '@'
    for col in (2, 3):
        ws.Cells(r, col).Interior.Color = AMARILLO; ws.Cells(r, col).Borders.LineStyle = 1; ws.Cells(r, col).HorizontalAlignment = -4108
ws.Range('D9').Value = 'Pega el monto tal cual viene en el correo de Internomex (ej. $ 11,140.03).'
ws.Range('D9').Font.Size = 9; ws.Range('D9').Font.Italic = True; ws.Range('D9').Font.Color = rgb(110, 110, 110)
ws.Range('F14').Value = 'ESTADO'; ws.Range('G14').Value = 'ÚLTIMA VEZ'; ws.Range('F14:G14').Font.Bold = True
pasos = [('1. Cargar pagos del CRM', 'CargarCRM'),
         ('2. Cargar Excel del portal', 'CargarPortal'),
         ('3. Cargar Cuentas por pagar', 'CargarCxp'),
         ('4. Leer facturas XML', 'LeerFacturas'),
         ('5. Generar reporte', 'GenerarReporte')]
fila0 = 15
for i, (txt, mac) in enumerate(pasos):
    r = fila0 + i * 2
    ws.Rows(r).RowHeight = 30
    top = ws.Cells(r, 2).Top; left = ws.Cells(r, 2).Left
    width = ws.Cells(r, 5).Left - left
    s = ws.Shapes.AddShape(5, left, top + 1, width, 28)
    s.Fill.ForeColor.RGB = AZUL; s.Line.Visible = 0
    s.TextFrame2.TextRange.Text = txt
    s.TextFrame2.TextRange.Font.Size = 13; s.TextFrame2.TextRange.Font.Bold = True
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = BLANCO
    s.TextFrame2.VerticalAnchor = 3
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    s.OnAction = mac; s.Name = 'btn' + mac
    ws.Cells(r, 6).Value = 'Pendiente'; ws.Cells(r, 6).VerticalAlignment = -4108
    fmt_fecha(ws.Cells(r, 7), True); ws.Cells(r, 7).VerticalAlignment = -4108
    wb.Names.Add('EstadoPaso%d' % (i + 1), '=INICIO!$F$%d' % r)
    wb.Names.Add('FechaPaso%d' % (i + 1), '=INICIO!$G$%d' % r)
extras = [('Ver concentrado', 'IrConcentrado'), ('Ver facturas', 'IrFacturas'), ('Abrir carpeta de reportes', 'AbrirCarpetaReportes'),
          ('Configuración', 'IrConfig'), ('Nuevo mes (limpiar)', 'NuevoMes'), ('Ayuda', 'Ayuda')]
r = fila0 + 11
ws.Cells(r - 1, 2).Value = 'OTRAS OPCIONES'; ws.Cells(r - 1, 2).Font.Bold = True
x0 = ws.Cells(r, 2).Left
for i, (txt, mac) in enumerate(extras):
    col = i % 3; fil = i // 3
    s = ws.Shapes.AddShape(5, x0 + col * 175, ws.Cells(r, 2).Top + fil * 32, 168, 26)
    s.Fill.ForeColor.RGB = rgb(242, 242, 242); s.Line.ForeColor.RGB = AZUL
    s.TextFrame2.TextRange.Text = txt
    s.TextFrame2.TextRange.Font.Size = 10
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = AZUL
    s.TextFrame2.VerticalAnchor = 3
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    s.OnAction = mac; s.Name = 'btn' + mac
nota = fila0 + 15
ws.Cells(nota, 2).Value = ('El sistema solo LEE tus descargas (CRM, portal, Cuentas por pagar y XML); no entra a ningún sistema ni al correo. '
                           'Lo amarillo se captura a mano.')
ws.Cells(nota, 2).Font.Size = 9; ws.Cells(nota, 2).Font.Color = rgb(110, 110, 110)

# ---------- CONFIG ----------
ws = wb.Worksheets('CONFIG'); ws.Activate()
ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 10
ws.Columns('A').ColumnWidth = 44; ws.Columns('B').ColumnWidth = 48; ws.Columns('C').ColumnWidth = 70; ws.Columns('D').ColumnWidth = 12
ws.Range('A2').Value = 'CONFIGURACIÓN'; ws.Range('A2').Font.Size = 16; ws.Range('A2').Font.Bold = True
cfg = [('Carpeta de descargas', r'%USERPROFILE%\Downloads'),
       ('Carpeta donde se guarda el reporte', r'\\192.168.16.5\contraloria\SOLICITUDES\26. VALIDACION DE COMISIONES\ESPECIALISTAS DE COMISIONES\00.-MADERAS REWARDS'),
       ('Carpeta alterna (si no hay red)', r'%USERPROFILE%\Documents\Reporte Maderas Rewards'),
       ('Usuario del CRM a filtrar', 'REFERIDO MADERAS REWARDS'),
       ('Estatus del CRM a filtrar', 'NUEVA, SIN SOLICITAR'),
       ('Texto de la columna VALIDACION', 'INTERNOMEX MADERAS REWARDS'),
       ('Régimen si el CRM no lo trae', 'REMANENTE'),
       ('Texto que identifica la solicitud en Cxp', 'MADERAS REWARDS'),
       ('Proveedor (persona que factura)', 'MARIA DEL ROCIO VIRGINIA PERRUSQUIA GONZALEZ'),
       ('Tolerancia para cuadrar (pesos)', '0.05')]
for i, (k, v) in enumerate(cfg):
    ws.Cells(4 + i, 1).Value = k; ws.Cells(4 + i, 1).Font.Bold = True
    cc = ws.Range(ws.Cells(4 + i, 2), ws.Cells(4 + i, 3)); cc.Merge()
    ws.Cells(4 + i, 2).NumberFormat = '@'; ws.Cells(4 + i, 2).Value = v
    cc.Interior.Color = AMARILLO; cc.Borders.LineStyle = 1
ws.Range('A15').Value = 'Las rutas aceptan %USERPROFILE% (tu carpeta de usuario). Cambia solo lo amarillo.'
ws.Range('A15').Font.Italic = True; ws.Range('A15').Font.Size = 9

# Empresas
fe = 17
for j, h in enumerate(['EMPRESA (CLAVE)', 'RAZÓN SOCIAL (como viene en la factura)', 'RFC', 'COLOR']):
    encabezado(ws.Cells(fe, j + 1), h)
wb.Names.Add('TablaEmpresas', '=CONFIG!$A$%d' % fe)
empresas = [('IPQ', 'INMOBILIARIA PLAZA QUERETARO', '', 'CC99FF'),
            ('PHC', 'PROMOCIONES HABITACIONALES DEL CENTRO DE MEXICO', 'PHC850129F78', '00B0F0'),
            ('FRO', 'FRACCIONADORA LA ROMITA', '', '70AD47'),
            ('VME', 'VALLE DE LOS MEZQUITES', 'VME051026AM6', 'FFC000')]
for i, (a, b, c_, col) in enumerate(empresas):
    r = fe + 1 + i
    for j, v in enumerate((a, b, c_)):
        ws.Cells(r, j + 1).NumberFormat = '@'; ws.Cells(r, j + 1).Value = v
        ws.Cells(r, j + 1).Interior.Color = AMARILLO; ws.Cells(r, j + 1).Borders.LineStyle = 1
    ws.Cells(r, 4).Interior.Color = hexrgb(col); ws.Cells(r, 4).Borders.LineStyle = 1
ws.Range('A%d' % (fe + 6)).Value = 'Para agregar una empresa escribe una fila nueva justo debajo (sin dejar filas vacías).'
ws.Range('A%d' % (fe + 6)).Font.Italic = True; ws.Range('A%d' % (fe + 6)).Font.Size = 9

# Columnas del CRM
ENC = ['FECHA DE CORTE', 'VALIDACION', 'ID PAGO', 'PROYECTO', 'CONDOMINIO', 'LOTE', 'ID LOTE', 'CLIENTE', 'ID CLIENTE',
       'ID ÚNICO', 'REFERENCIA', 'PRECIO DEL LOTE', 'EMPRESA', 'TOTAL DE LA COMISIÓN', 'PAGADO POR EL CLIENTE', 'SOLICITADO',
       'DESCUENTO', 'IMPUESTO', 'DESCUENTO 2', 'TOTAL A PAGAR', 'TIPO DE VENTA', 'PLAN DE VENTA', 'PORCENTAJE', 'FECHA APARTADO',
       'SEDE', 'USUARIO', 'ID USUARIO', 'ESTATUS', 'PUESTO', 'PERIODO DE PAGO', 'CÓDIGO POSTAL', 'FECHA DE ENVÍO', 'REGIMEN',
       'COMENTARIOS', 'VALIDACION INTERNOMEX', 'ESTATUS PAGADO', 'REFERIDO', 'CTA CLABE']
SIN = {  # otros nombres con los que puede venir la columna en la descarga del CRM (se ajustan con la descarga real)
    3: 'ID|ID_PAGO|ID PAGO I|id_pago_i', 4: 'PROYECTOS|nombreResidencial', 5: 'nombreCondominio', 6: 'nombreLote',
    7: 'idLote', 8: 'NOMBRE CLIENTE|NOMBRE-CLIENTE|nombre_cliente|nombreCliente', 9: 'id_cliente|idCliente',
    10: 'ID UNICO', 11: 'referencia', 12: 'PRECIO|PRECIO LOTE|PRECIO FINAL LOTE|precio_lote|totalNeto2',
    13: 'empresa', 14: 'TOTAL COMISION|TOTAL DE LA COMISION|comision_total', 15: 'PAGADO CLIENTE|PAGO CLIENTE|pago_cliente',
    16: 'DISPERSADO|abono_neodata|pago_neodata', 17: 'descuento', 21: 'tipo_venta', 22: 'PLAN VENTA|plan_venta',
    23: 'porcentaje|porcentaje_decimal', 24: 'FECHA DE APARTADO|fechaApartado', 25: 'sede|nombreSede',
    26: 'user_names|usuario', 27: 'id_usuario', 28: 'estatus|estatus_actual', 29: 'POSICION|puesto',
    30: 'periodo', 31: 'CODIGO POSTAL|cp', 32: 'fecha_envio', 33: 'regimen'}
fc = fe + 9
for j, h in enumerate(['N° COLUMNA', 'COLUMNA DEL CONCENTRADO', 'OTROS NOMBRES EN LA DESCARGA DEL CRM (separados por |)']):
    encabezado(ws.Cells(fc, j + 1), h)
wb.Names.Add('TablaColumnasCRM', '=CONFIG!$A$%d' % fc)
r = fc + 1
for n in range(3, 34):
    if n in (18, 19, 20):
        continue
    ws.Cells(r, 1).Value = n; ws.Cells(r, 2).Value = ENC[n - 1]
    ws.Cells(r, 3).NumberFormat = '@'; ws.Cells(r, 3).Value = SIN.get(n, '')
    ws.Cells(r, 3).Interior.Color = AMARILLO
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Borders.LineStyle = 1
    r += 1
ws.Cells(r + 1, 1).Value = 'Solo se cambia si el CRM cambia el nombre de una columna. No borres filas.'
ws.Cells(r + 1, 1).Font.Italic = True; ws.Cells(r + 1, 1).Font.Size = 9

# ---------- CONCENTRADO ----------
ws = wb.Worksheets('CONCENTRADO'); ws.Activate()
ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 9
for j, t in enumerate(ENC):
    cc = ws.Cells(2, j + 1); cc.Value = t; cc.Font.Bold = True; cc.WrapText = True
    if j >= 33:
        cc.Interior.Color = AMARILLO
for col in ('P', 'Q', 'S', 'T'):
    ws.Range(col + '1').Formula = '=SUBTOTAL(9,%s3:%s5000)' % (col, col)
    ws.Range(col + '1').NumberFormat = '_-$* #,##0.00_-;-$* #,##0.00_-;_-$* "-"??_-;_-@_-'
    ws.Range(col + '1').Font.Bold = True
anchos = {'A': 11, 'B': 18, 'C': 9, 'D': 9, 'E': 24, 'F': 17, 'G': 8, 'H': 28, 'I': 8, 'J': 13, 'K': 11, 'L': 13, 'M': 9,
          'N': 12, 'O': 12, 'P': 12, 'Q': 11, 'R': 8, 'S': 11, 'T': 14, 'Z': 22, 'AH': 30, 'AI': 36, 'AJ': 12, 'AK': 32, 'AL': 20}
for k, v in anchos.items():
    ws.Columns(k).ColumnWidth = v
ws.Rows(2).RowHeight = 30
ws.Range('A2:AL2').AutoFilter(1)
ws.Range('A3').Select(); xl.ActiveWindow.FreezePanes = True

# ---------- MADERAS REWARDS / Cxp ----------
for n in ('MADERAS REWARDS', 'Cxp'):
    ws = wb.Worksheets(n); ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 9

# ---------- FACTURAS ----------
ws = wb.Worksheets('FACTURAS'); ws.Activate()
ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 9
hf = ['FECHA', 'EMISOR', 'RFC EMISOR', 'RECEPTOR', 'RFC RECEPTOR', 'EMPRESA', 'UUID', 'SUBTOTAL', 'TOTAL',
      'CORTE ASIGNADO', 'MONTO CONCENTRADO', 'DIFERENCIA', 'RESULTADO', 'ARCHIVO']
for j, t in enumerate(hf):
    encabezado(ws.Cells(1, j + 1), t)
for col, wd in zip('ABCDEFGHIJKLMN', [11, 36, 15, 40, 15, 9, 38, 14, 14, 12, 14, 12, 40, 44]):
    ws.Columns(col).ColumnWidth = wd
ws.Range('A2').Select(); xl.ActiveWindow.FreezePanes = True

# ---------- Codigo ----------
codigo_ok = False
try:
    vbp = wb.VBProject
    for f in MODULOS:
        vbp.VBComponents.Import(os.path.join(src, f))
    tw = vbp.VBComponents('ThisWorkbook').CodeModule
    tw.AddFromString('Private Sub Workbook_Open()\r\n    On Error Resume Next\r\n    Me.Worksheets("INICIO").Activate\r\nEnd Sub\r\n')
    codigo_ok = True
except Exception as e:
    print('NO SE PUDO IMPORTAR EL CODIGO:', e)

for n in reversed(nombres):
    wb.Worksheets(n).Activate(); wb.Worksheets(n).Range('A1').Select()
wb.Worksheets('INICIO').Tab.Color = AZUL
wb.Worksheets('CONFIG').Tab.Color = rgb(156, 87, 0)
if os.path.exists(out):
    os.remove(out)
wb.SaveAs(out, 52)
wb.Close(False)
xl.Quit()
print('LISTO', out, 'codigo_importado=', codigo_ok)
