# Crea las tablas dinamicas RESUMEN y POR LOTE sobre la tabla tblPagos del master.
# Uso: powershell -ExecutionPolicy Bypass -File crear_tablas_dinamicas.ps1 "<ruta del xlsx>"
param([string]$Ruta)
$ErrorActionPreference = 'Stop'
$ANIO = 'A' + [char]0x00D1 + 'O'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Ruta)
  $cache = $wb.PivotCaches().Create(1, 'tblPagos', 6)

  # ---- RESUMEN: mes x tipo de validacion (filtros en filas 4-5, tabla desde fila 7)
  $ws = $wb.Worksheets.Item('RESUMEN')
  $ws.Range('A2').Value2 = 'Tabla dinamica sobre la hoja PAGOS. Para actualizar: clic derecho > Actualizar.'
  $pt = $cache.CreatePivotTable($ws.Range('A7'), 'ptResumen', $true, 6)
  $pt.RowAxisLayout(1)
  $f = $pt.PivotFields($ANIO);  $f.Orientation = 1; $f.Position = 1
  $f = $pt.PivotFields('MES');  $f.Orientation = 1; $f.Position = 2
  $f = $pt.PivotFields('TIPO_VALIDACION'); $f.Orientation = 2
  $f = $pt.PivotFields('ORIGEN'); $f.Orientation = 3
  $f = $pt.PivotFields('PUESTO'); $f.Orientation = 3
  $d = $pt.AddDataField($pt.PivotFields('MONTO'), 'Monto pagado', -4157)
  $d.NumberFormat = '#,##0.00'
  $pt.TableStyle2 = 'PivotStyleMedium2'
  $ws.Columns.Item('A').ColumnWidth = 12
  $ws.Columns.Item('B').ColumnWidth = 10
  $ws.Columns.Item('C:J').ColumnWidth = 17

  # ---- POR LOTE: lote x puesto (vista del control actual)
  $ws2 = $wb.Worksheets.Item('POR LOTE')
  $ws2.Range('A2').Value2 = 'Igual que la vista del control: un renglon por lote y una columna por puesto. Use los filtros de arriba (periodo, tipo de validacion, etc.).'
  $pt2 = $cache.CreatePivotTable($ws2.Range('A10'), 'ptPorLote', $true, 6)
  $pt2.RowAxisLayout(1)
  $f = $pt2.PivotFields('LOTE'); $f.Orientation = 1
  $f = $pt2.PivotFields('PUESTO'); $f.Orientation = 2
  foreach ($p in @('TIPO_VALIDACION','PERIODO','ORIGEN','SEDE')) { $pt2.PivotFields($p).Orientation = 3 }
  $d2 = $pt2.AddDataField($pt2.PivotFields('MONTO'), 'Monto pagado', -4157)
  $d2.NumberFormat = '#,##0.00'
  $pt2.TableStyle2 = 'PivotStyleMedium2'
  $ws2.Columns.Item('A').ColumnWidth = 22
  $ws2.Columns.Item('B:H').ColumnWidth = 15

  # ---- CONTRATADOS: ventas por mes de firma del cliente (tblVentas)
  $cacheV = $wb.PivotCaches().Create(1, 'tblVentas', 6)
  $ANIOF = 'A' + [char]0x00D1 + 'O_FIRMA'
  $ws3 = $wb.Worksheets.Item('CONTRATADOS')
  $ws3.Range('A2').Value2 = 'Ventas por mes de contratacion (Estatus 15). Filtre por estatus de venta, tipo de contrato o de donde salio la fecha (FUENTE_FIRMA).'
  $pt3 = $cacheV.CreatePivotTable($ws3.Range('A8'), 'ptContratados', $true, 6)
  $pt3.RowAxisLayout(1)
  $f = $pt3.PivotFields($ANIOF); $f.Orientation = 1; $f.Position = 1
  $f = $pt3.PivotFields('MES_FIRMA'); $f.Orientation = 1; $f.Position = 2
  $f = $pt3.PivotFields('ESTATUS_VENTA'); $f.Orientation = 2
  foreach ($p2 in @('TIPO_CONTRATO','FUENTE_FIRMA')) { $pt3.PivotFields($p2).Orientation = 3 }
  $d3 = $pt3.AddDataField($pt3.PivotFields('ID_UNICO'), 'Ventas', -4112)
  $pt3.TableStyle2 = 'PivotStyleMedium2'
  $ws3.Columns.Item('A:F').ColumnWidth = 16

  # ---- COMPARACION: control vs CRM
  $ws4 = $wb.Worksheets.Item('COMPARACION')
  $ws4.Range('A2').Value2 = 'CUADRA = mismo pagado en el control (sin Casas Premium) y en el CRM (IMPORTE COMISION PAGADA). En lotes con varias ventas se compara el total del lote. Detalle en VENTAS.'
  $pt4 = $cacheV.CreatePivotTable($ws4.Range('A7'), 'ptComparacion', $true, 6)
  $pt4.RowAxisLayout(1)
  $f = $pt4.PivotFields('COMPARACION'); $f.Orientation = 1
  foreach ($p2 in @('ESTATUS_VENTA','LOTE_CON_VARIAS_VENTAS')) { $pt4.PivotFields($p2).Orientation = 3 }
  $d4 = $pt4.AddDataField($pt4.PivotFields('ID_UNICO'), 'Ventas', -4112)
  foreach ($c in @('CONTROL_COMPARADO','PAGADO_CRM_COMPARABLE','DIFERENCIA_CONTROL_VS_CRM')) { $x = $pt4.AddDataField($pt4.PivotFields($c), ('Suma ' + $c), -4157); $x.NumberFormat = '#,##0.00' }
  $pt4.TableStyle2 = 'PivotStyleMedium2'
  $ws4.Columns.Item('A').ColumnWidth = 28
  $ws4.Columns.Item('B:E').ColumnWidth = 22

  $wb.Worksheets.Item('LEEME').Activate()
  $wb.Save(); $wb.Close($true)
  'OK tablas dinamicas creadas'
}
catch { 'ERROR: ' + $_.Exception.Message; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
