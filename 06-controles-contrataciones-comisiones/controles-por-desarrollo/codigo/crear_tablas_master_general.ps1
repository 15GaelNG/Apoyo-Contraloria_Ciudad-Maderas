# Crea las tablas dinamicas del MASTER GENERAL DE CONTROLES (todos los desarrollos).
# Uso: powershell -ExecutionPolicy Bypass -File crear_tablas_master_general.ps1 "<ruta del xlsx>"
param([string]$Ruta)
$ErrorActionPreference = 'Stop'
$ANIO = 'A' + [char]0x00D1 + 'O'
$ANIOF = 'A' + [char]0x00D1 + 'O_FIRMA'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Ruta)
  $cV = $wb.PivotCaches().Create(1, 'tblVentasGeneral', 6)
  $cP = $wb.PivotCaches().Create(1, 'tblPagosGeneral', 6)

  # ---- RESUMEN: por desarrollo, comision total / pagado / pendiente (CRM) y pagado segun control
  $ws = $wb.Worksheets.Item('RESUMEN')
  $ws.Range('A2').Value2 = 'Por desarrollo: ventas, comision total, pagado y pendiente segun el CRM, y pagado segun el control. Filtre por estatus (activa o cancelada) o por sede. Clic derecho > Actualizar.'
  $pt = $cV.CreatePivotTable($ws.Range('A7'), 'ptResumenGeneral', $true, 6)
  $pt.RowAxisLayout(1)
  $f = $pt.PivotFields('DESARROLLO'); $f.Orientation = 1
  foreach ($p in @('ESTATUS','SEDE')) { $pt.PivotFields($p).Orientation = 3 }
  $d = $pt.AddDataField($pt.PivotFields('ID_UNICO'), 'Ventas', -4112)
  foreach ($c in @(@('COMISION_TOTAL_CRM','Comision total (CRM)'), @('PAGADO_CRM','Pagado (CRM)'), @('PENDIENTE_CRM','Pendiente (CRM)'), @('PAGADO_CONTROL','Pagado segun control'))) {
    $x = $pt.AddDataField($pt.PivotFields($c[0]), $c[1], -4157); $x.NumberFormat = '#,##0.00' }
  $pt.TableStyle2 = 'PivotStyleMedium2'
  $ws.Columns.Item('A').ColumnWidth = 18; $ws.Columns.Item('B:F').ColumnWidth = 20

  # ---- CONTRATADOS: ano y mes de firma del cliente x desarrollo
  $ws2 = $wb.Worksheets.Item('CONTRATADOS')
  $ws2.Range('A2').Value2 = 'Ventas contratadas por fecha de firma del cliente (definicion de la Direccion), por desarrollo. Filtros: sede, tipo de contrato, estatus y fuente de la fecha.'
  $pt2 = $cV.CreatePivotTable($ws2.Range('A9'), 'ptContratadosGeneral', $true, 6)
  $pt2.RowAxisLayout(1)
  $f = $pt2.PivotFields($ANIOF); $f.Orientation = 1; $f.Position = 1
  $f = $pt2.PivotFields('MES_FIRMA'); $f.Orientation = 1; $f.Position = 2
  $f = $pt2.PivotFields('DESARROLLO'); $f.Orientation = 2
  foreach ($p in @('SEDE','TIPO_CONTRATO','ESTATUS','FUENTE_FIRMA')) { $pt2.PivotFields($p).Orientation = 3 }
  $d2 = $pt2.AddDataField($pt2.PivotFields('ID_UNICO'), 'Ventas', -4112)
  $pt2.TableStyle2 = 'PivotStyleMedium2'
  $ws2.Columns.Item('A:H').ColumnWidth = 15

  # ---- PAGADO POR MES: ano y mes x desarrollo
  $ws3 = $wb.Worksheets.Item('PAGADO POR MES')
  $ws3.Range('A2').Value2 = 'Comisiones pagadas por mes y desarrollo (base PAGOS). Filtros: tipo de validacion, sede y puesto.'
  $pt3 = $cP.CreatePivotTable($ws3.Range('A8'), 'ptPagadoMes', $true, 6)
  $pt3.RowAxisLayout(1)
  $f = $pt3.PivotFields($ANIO); $f.Orientation = 1; $f.Position = 1
  $f = $pt3.PivotFields('MES'); $f.Orientation = 1; $f.Position = 2
  $f = $pt3.PivotFields('DESARROLLO'); $f.Orientation = 2
  foreach ($p in @('TIPO_VALIDACION','SEDE','PUESTO')) { $pt3.PivotFields($p).Orientation = 3 }
  $d3 = $pt3.AddDataField($pt3.PivotFields('MONTO'), 'Monto pagado', -4157); $d3.NumberFormat = '#,##0.00'
  $pt3.TableStyle2 = 'PivotStyleMedium2'
  $ws3.Columns.Item('A:B').ColumnWidth = 12; $ws3.Columns.Item('C:J').ColumnWidth = 18

  # ---- COMPARACION: control contra CRM x desarrollo
  $ws4 = $wb.Worksheets.Item('COMPARACION')
  $ws4.Range('A2').Value2 = 'Cuantas ventas cuadran entre lo pagado segun el control y segun el CRM, por desarrollo. El detalle de cada venta esta en VENTAS.'
  $pt4 = $cV.CreatePivotTable($ws4.Range('A7'), 'ptComparacionGeneral', $true, 6)
  $pt4.RowAxisLayout(1)
  $f = $pt4.PivotFields('COMPARACION'); $f.Orientation = 1
  $f = $pt4.PivotFields('DESARROLLO'); $f.Orientation = 2
  $pt4.PivotFields('ESTATUS').Orientation = 3
  $d4 = $pt4.AddDataField($pt4.PivotFields('ID_UNICO'), 'Ventas', -4112)
  $pt4.TableStyle2 = 'PivotStyleMedium2'
  $ws4.Columns.Item('A').ColumnWidth = 40; $ws4.Columns.Item('B:F').ColumnWidth = 14

  $wb.Worksheets.Item('LEEME').Activate()
  $wb.Save(); $wb.Close($true)
  'OK tablas dinamicas del master general'
}
catch { 'ERROR: ' + $_.Exception.Message; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
