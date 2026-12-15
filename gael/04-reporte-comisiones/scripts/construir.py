# Arma "Sistema Reporte de Comisiones.xlsm" con Excel (pywin32).
# Uso: python construir.py <carpeta_destino> [importar_codigo:1/0]
import os, sys, time
import win32com.client as w

dest = sys.argv[1]
importar = len(sys.argv) < 3 or sys.argv[2] == '1'
src = os.path.join(dest, 'codigo')
out = os.path.join(dest, 'Sistema Reporte de Comisiones.xlsm')

xl = w.DispatchEx('Excel.Application')
xl.Visible = False
xl.DisplayAlerts = False
wb = xl.Workbooks.Add()
while wb.Worksheets.Count < 5:
    wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
nombres = ['INICIO', 'CONFIG', 'ARCHIVOS', 'CONCENTRADO', 'PENDIENTES']
for i, n in enumerate(nombres):
    wb.Worksheets(i + 1).Name = n

AZUL = 0x6E3D0B  # BGR de #0B3D6E
VERDE = 0x377F1A
GRIS = 0xF2F2F2
def rgb(r, g, b): return r + g * 256 + b * 65536

# ---------- INICIO ----------
ws = wb.Worksheets('INICIO')
ws.Cells.Font.Name = 'Calibri'
xl.ActiveWindow.DisplayGridlines = False
ws.Columns('A').ColumnWidth = 3
ws.Columns('B').ColumnWidth = 14
ws.Columns('C').ColumnWidth = 22
ws.Columns('D').ColumnWidth = 22
ws.Columns('E').ColumnWidth = 58
ws.Columns('F').ColumnWidth = 18
ws.Range('B2').Value = 'SISTEMA REPORTE DE COMISIONES'
ws.Range('B2').Font.Size = 22; ws.Range('B2').Font.Bold = True; ws.Range('B2').Font.Color = rgb(11, 61, 110)
ws.Range('B3').Value = 'Contraloría · Comisiones — Ciudad Maderas   |   Control Interno'
ws.Range('B3').Font.Color = rgb(110, 110, 110)
ws.Range('B5').Value = 'MES:'; ws.Range('B6').Value = 'AÑO:'
ws.Range('B5:B6').Font.Bold = True; ws.Range('B5:B6').Font.Size = 13
c = ws.Range('C5'); c.Value = 'NOVIEMBRE'
c.Validation.Delete(); c.Validation.Add(3, 1, 1, 'ENERO,FEBRERO,MARZO,ABRIL,MAYO,JUNIO,JULIO,AGOSTO,SEPTIEMBRE,OCTUBRE,NOVIEMBRE,DICIEMBRE')
c2 = ws.Range('C6'); c2.Value = 2026
c2.Validation.Delete(); c2.Validation.Add(3, 1, 1, '2025,2026,2027,2028,2029,2030')
for cc in (c, c2):
    cc.Font.Size = 13; cc.Font.Bold = True; cc.Interior.Color = rgb(255, 242, 204); cc.HorizontalAlignment = -4108
    cc.Borders.LineStyle = 1
wb.Names.Add('MesReporte', '=INICIO!$C$5')
wb.Names.Add('AnioReporte', '=INICIO!$C$6')
ws.Range('B8').Value = 'ANTES DE EMPEZAR: baja la base del CRM del año actual y los 2 anteriores (CRM Terrenos > Comisiones > Historial > favorito "Descargas CRM" > "Base para Reporte de Comisiones").'
ws.Range('B8').Font.Italic = True; ws.Range('B8').Font.Color = rgb(156, 87, 0)
ws.Range('E10').Value = 'ESTADO'; ws.Range('F10').Value = 'ÚLTIMA VEZ'
ws.Range('E10:F10').Font.Bold = True
pasos = [('1. Buscar validaciones del mes', 'BuscarValidaciones'),
         ('2. Consolidar', 'Consolidar'),
         ('3. Cotejar con CRM', 'Cotejar'),
         ('4. Generar reporte', 'GenerarReporte')]
fila0 = 11
for i, (txt, mac) in enumerate(pasos):
    r = fila0 + i * 2
    ws.Rows(r).RowHeight = 30
    top = ws.Cells(r, 2).Top; left = ws.Cells(r, 2).Left
    width = ws.Cells(r, 5).Left - left - 8
    s = ws.Shapes.AddShape(5, left, top + 1, width, 28)
    s.Fill.ForeColor.RGB = rgb(11, 61, 110); s.Line.Visible = 0
    s.TextFrame2.TextRange.Text = txt
    s.TextFrame2.TextRange.Font.Size = 13; s.TextFrame2.TextRange.Font.Bold = True
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(255, 255, 255)
    s.TextFrame2.VerticalAnchor = 3
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    s.OnAction = mac
    s.Name = 'btn' + mac
    ws.Cells(r, 5).Value = 'Pendiente'; ws.Cells(r, 5).VerticalAlignment = -4108
    ws.Cells(r, 6).NumberFormat = 'dd/mm/yyyy hh:mm'; ws.Cells(r, 6).VerticalAlignment = -4108
    wb.Names.Add('EstadoPaso%d' % (i + 1), '=INICIO!$E$%d' % r)
    wb.Names.Add('FechaPaso%d' % (i + 1), '=INICIO!$F$%d' % r)
extras = [('Configuración', 'IrConfig'), ('Ver archivos', 'IrArchivos'), ('Ver concentrado', 'IrConcentrado'),
          ('Ver pendientes', 'IrPendientes'), ('Abrir carpeta del reporte', 'AbrirCarpetaSalida'),
          ('Abrir carpeta de bases CRM', 'AbrirCarpetaBasesCRM'), ('Nuevo mes (limpiar)', 'NuevoMes'), ('Ayuda', 'Ayuda')]
r = fila0 + 9
ws.Cells(r - 1, 2).Value = 'OTRAS OPCIONES'; ws.Cells(r - 1, 2).Font.Bold = True
x0 = ws.Cells(r, 2).Left
for i, (txt, mac) in enumerate(extras):
    col = i % 4; fil = i // 4
    s = ws.Shapes.AddShape(5, x0 + col * 165, ws.Cells(r, 2).Top + fil * 32, 158, 26)
    s.Fill.ForeColor.RGB = rgb(242, 242, 242); s.Line.ForeColor.RGB = rgb(11, 61, 110)
    s.TextFrame2.TextRange.Text = txt
    s.TextFrame2.TextRange.Font.Size = 10
    s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb(11, 61, 110)
    s.TextFrame2.VerticalAnchor = 3
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    s.OnAction = mac
    s.Name = 'btn' + mac
nota = fila0 + 13
ws.Cells(nota, 2).Value = 'El sistema solo LEE las carpetas de Contraloría; nunca las modifica. El reporte se guarda en tu carpeta local (ver CONFIG).'
ws.Cells(nota, 2).Font.Size = 9; ws.Cells(nota, 2).Font.Color = rgb(110, 110, 110)

# ---------- CONFIG ----------
ws = wb.Worksheets('CONFIG')
ws.Cells.Font.Name = 'Calibri'
ws.Columns('A').ColumnWidth = 42; ws.Columns('B').ColumnWidth = 75
ws.Columns('C').ColumnWidth = 22; ws.Columns('D').ColumnWidth = 22; ws.Columns('E').ColumnWidth = 12
ws.Range('A2').Value = 'CONFIGURACIÓN'; ws.Range('A2').Font.Size = 16; ws.Range('A2').Font.Bold = True
cfg = [('Ruta de validaciones', r'\\192.168.16.5\contraloria\SOLICITUDES\26. VALIDACION DE COMISIONES'),
       ('Ruta de GPH (mantenimiento y prediales)', r'\\192.168.16.5\contraloria\SOLICITUDES\28. COMISIONES MANTENIMIENTO'),
       ('Carpeta de bases del CRM', r'%USERPROFILE%\Downloads'),
       ('Carpeta de salida (local)', r'%USERPROFILE%\Documents\Reporte de Comisiones'),
       ('Palabras que descartan un archivo', 'APOYO,PENSION,SOLICITUD,METRICA,CONGLOMERADO,CONCENTRADO,CARTA,BONO,PRESTAMO,INCIDENCIA,CONTROL GENERAL')]
for i, (k, v) in enumerate(cfg):
    ws.Cells(4 + i, 1).Value = k; ws.Cells(4 + i, 2).Value = v
    ws.Cells(4 + i, 1).Font.Bold = True
    ws.Cells(4 + i, 2).Interior.Color = rgb(255, 242, 204); ws.Cells(4 + i, 2).Borders.LineStyle = 1
ws.Range('A10').Value = 'Las rutas aceptan %USERPROFILE% (tu carpeta de usuario). Cambia solo las celdas amarillas.'
ws.Range('A10').Font.Italic = True; ws.Range('A10').Font.Size = 9
hdr = ['PRODUCTO', 'CARPETA (dentro de la ruta de validaciones)', 'INCLUIR EN LA BÚSQUEDA', 'MARCADO POR DEFECTO', 'GRUPO CRM']
for j, h in enumerate(hdr):
    cc = ws.Cells(12, j + 1); cc.Value = h; cc.Font.Bold = True; cc.Font.Color = rgb(255, 255, 255); cc.Interior.Color = rgb(11, 61, 110)
prods = [('TERRENOS', '00. COMISIONES TERRENOS', 'SI', 'SI', 'P'),
         ('CASAS PREMIUM', '00. COMISIONES CASAS PREMIUM', 'SI', 'SI', '3'),
         ('OOAM', '00. COMISIONES OOAM', 'SI', 'SI', '6'),
         ('UPGRADE', '00. COMISIONES UPGRADE', 'SI', 'SI', 'P'),
         ('MEMORIAL MADERAS', '00. COMISIONES MEMORIAL MADERAS', 'SI', 'SI', '5'),
         ('SEGURO MADERAS', '00. COMISIONES SEGURO MADERAS', 'SI', 'SI', '4'),
         ('MADERAS FLEX', '00. COMISIONES MADERAS FLEX', 'SI', 'SI', '?'),
         ('SALES FORCE', '00. COMISIONES SALES FORCE', 'SI', 'NO', '?'),
         ('GPH MANTENIMIENTO', 'RUTA GPH', 'SI', 'SI', 'N/A')]
for i, p in enumerate(prods):
    for j, v in enumerate(p):
        cc = ws.Cells(13 + i, j + 1); cc.NumberFormat = '@'; cc.Value = v; cc.Borders.LineStyle = 1
        if j in (2, 3): cc.Interior.Color = rgb(255, 242, 204)
rg = ws.Range('C13:D%d' % (12 + len(prods)))
rg.Validation.Delete(); rg.Validation.Add(3, 1, 1, 'SI,NO')
ws.Range('A%d' % (14 + len(prods))).Value = ('GRUPO CRM: P = Terrenos/Upgrade, 3 = Casas, 4 = Seguro, 5 = Memorial, 6 = OOAM, '
                                             '? = buscar en todos, N/A = no está en CRM. No cambiar salvo indicación.')
ws.Range('A%d' % (14 + len(prods))).Font.Size = 9; ws.Range('A%d' % (14 + len(prods))).Font.Italic = True

# ---------- ARCHIVOS ----------
ws = wb.Worksheets('ARCHIVOS')
ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 10
ws.Range('B2').Value = 'Validaciones encontradas'; ws.Range('B2').Font.Size = 14; ws.Range('B2').Font.Bold = True
ws.Range('D2').Value = 'Cambia INCLUIR a NO en los archivos que no van. Lee la columna OBSERVACIÓN.'
ws.Range('D2').Font.Italic = True
h = ['INCLUIR', 'PRODUCTO', 'FECHA', 'ARCHIVO', 'CARPETA', 'TIPO', 'OBSERVACIÓN', 'FILAS LEÍDAS', 'MONTO LEÍDO', 'RUTA COMPLETA', 'GRUPO CRM']
for j, t in enumerate(h):
    cc = ws.Cells(4, j + 1); cc.Value = t; cc.Font.Bold = True; cc.Font.Color = rgb(255, 255, 255); cc.Interior.Color = rgb(11, 61, 110)
for col, wdt in zip('ABCDEFGHIJK', [9, 18, 9, 70, 40, 16, 60, 12, 16, 30, 10]):
    ws.Columns(col).ColumnWidth = wdt
ws.Range('I5:I3000').NumberFormat = '_-$* #,##0.00_-;-$* #,##0.00_-;_-$* "-"??_-;_-@_-'
ws.Range('H5:H3000').NumberFormat = '#,##0'
v = ws.Range('A5:A3000'); v.Validation.Delete(); v.Validation.Add(3, 1, 1, 'SI,NO')
fc = ws.Range('A5:A3000').FormatConditions.Add(1, 3, '="NO"'); fc.Interior.Color = rgb(255, 199, 206)
fc = ws.Range('A5:A3000').FormatConditions.Add(1, 3, '="SI"'); fc.Interior.Color = rgb(198, 239, 206)
ws.Activate(); ws.Range('A5').Select(); xl.ActiveWindow.FreezePanes = True

# ---------- CONCENTRADO ----------
ws = wb.Worksheets('CONCENTRADO')
ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 9
ws.Range('D2').Value = 'TOTAL COMISION MENSUAL'; ws.Range('D2:E2').Font.Bold = True
ws.Range('E2').Formula = '=SUBTOTAL(9,E5:E1048576)'
ws.Range('E2').NumberFormat = '_-$* #,##0.00_-;-$* #,##0.00_-;_-$* "-"??_-;_-@_-'
h = ['ID', ' PROYECTO ', ' CONDOMINIO ', ' LOTE ', ' SOLICITADO ', 'PRODUCTO', 'VALIDACIÓN', 'ESTATUS EN CRM', 'COMENTARIOS', 'RESULTADO COTEJO', 'GRUPO CRM']
for j, t in enumerate(h):
    cc = ws.Cells(4, j + 1); cc.Value = t; cc.Font.Bold = True
for col, wdt in zip('ABCDEFGHIJK', [10, 12, 30, 20, 14, 18, 60, 22, 30, 24, 9]):
    ws.Columns(col).ColumnWidth = wdt
ws.Range('A4:K4').AutoFilter(1)
ws.Activate(); ws.Range('A5').Select(); xl.ActiveWindow.FreezePanes = True

# ---------- PENDIENTES ----------
ws = wb.Worksheets('PENDIENTES')
ws.Cells.Font.Name = 'Calibri'; ws.Cells.Font.Size = 9
ws.Range('B2').Value = 'Pendientes'; ws.Range('B2').Font.Size = 14; ws.Range('B2').Font.Bold = True
h = ['ID', 'PROYECTO', 'CONDOMINIO', 'LOTE', 'SOLICITADO', 'PRODUCTO', 'VALIDACIÓN', 'ESTATUS EN CRM', 'RESULTADO',
     'SEGUIMIENTO / MOTIVO', 'RESPONSABLE', 'FECHA SEGUIMIENTO', 'RESPUESTA']
for j, t in enumerate(h):
    cc = ws.Cells(4, j + 1); cc.Value = t; cc.Font.Bold = True; cc.Font.Color = rgb(255, 255, 255)
    cc.Interior.Color = rgb(156, 0, 6) if j < 9 else rgb(11, 61, 110)
for col, wdt in zip('ABCDEFGHIJKLM', [10, 12, 30, 20, 14, 18, 55, 22, 26, 40, 20, 16, 40]):
    ws.Columns(col).ColumnWidth = wdt
ws.Activate(); ws.Range('A5').Select(); xl.ActiveWindow.FreezePanes = True

# ---------- Código ----------
codigo_ok = False
if importar:
    try:
        vbp = wb.VBProject
        for f in ['modUtil.bas', 'modBuscar.bas', 'modConsolidar.bas', 'modCotejar.bas', 'modReporte.bas', 'modPanel.bas']:
            vbp.VBComponents.Import(os.path.join(src, f))
        tw = vbp.VBComponents('ThisWorkbook').CodeModule
        tw.AddFromString('Private Sub Workbook_Open()\r\n    On Error Resume Next\r\n    Me.Worksheets("INICIO").Activate\r\nEnd Sub\r\n')
        codigo_ok = True
    except Exception as e:
        print('NO SE PUDO IMPORTAR EL CODIGO:', e)

for n in ['PENDIENTES', 'CONCENTRADO', 'ARCHIVOS', 'CONFIG', 'INICIO']:
    wb.Worksheets(n).Activate(); wb.Worksheets(n).Range('A1').Select()
wb.Worksheets('INICIO').Tab.Color = rgb(11, 61, 110)
wb.Worksheets('CONFIG').Tab.Color = rgb(156, 87, 0)
if os.path.exists(out): os.remove(out)
wb.SaveAs(out, 52)
wb.Close(False)
xl.Quit()
print('LISTO', out, 'codigo_importado=', codigo_ok)
