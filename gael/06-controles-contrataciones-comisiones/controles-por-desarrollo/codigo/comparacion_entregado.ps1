# Tabla dinámica de COMPARACION VS ENTREGADO (herramienta contra el reporte que entregó el especialista) en la hoja 3 del reporte por desarrollo.
param([string]$Ruta)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Ruta)
  $ws = $wb.Worksheets.Item('COMPARACION VS ENTREGADO')
  $ws.Range('B2').Value2 = 'COMPARACION: HERRAMIENTA CONTRA EL REPORTE ENTREGADO'
  $ws.Range('B2').Font.Size = 16; $ws.Range('B2').Font.Bold = $true; $ws.Range('B2').Font.Italic = $true; $ws.Range('B2').Font.Underline = 2
  $ws.Range('B3').Value2 = 'Diferencia = HERRAMIENTA menos ENTREGADO. 0 = cuadra. El detalle lote por lote está en DETALLE COMISIONES y DETALLE CONTRATADOS.'
  $pc = $wb.PivotCaches().Create(1, 'tblComparacion', 6)
  $pt = $pc.CreatePivotTable($ws.Range('B5'), 'ptComparacion', $true, 6)
  foreach ($f in 'HOJA','USO','CONCEPTO') { $pt.PivotFields($f).Orientation = 1 }
  $pt.PivotFields('FUENTE').Orientation = 2

  $d1 = $pt.AddDataField($pt.PivotFields('VALOR'), 'Total', -4157); $d1.NumberFormat = '#,##0.00'
  $d2 = $pt.AddDataField($pt.PivotFields('VALOR'), 'Diferencia contra entregado', -4157); $d2.Calculation = 2
  $d2.BaseField = 'FUENTE'
  $d2.BaseItem = 'ENTREGADO'
  $d2.NumberFormat = '#,##0.00'

  $pt.RowAxisLayout(1); $pt.RepeatAllLabels(2); $pt.ColumnGrand = $false; $pt.RowGrand = $false
  foreach ($f in 'HOJA','USO','CONCEPTO') { $pt.PivotFields($f).Subtotals(1) = $false }
  $pt.TableStyle2 = 'PivotStyleLight16'
  $ws.Columns.Item('B').ColumnWidth = 16; $ws.Columns.Item('C').ColumnWidth = 16; $ws.Columns.Item('D').ColumnWidth = 42; $ws.Range('E:J').ColumnWidth = 18
  $wb.Worksheets.Item(1).Activate()
  $wb.Save(); $wb.Close($true); 'OK comparacion ' + $Ruta
} catch { 'ERROR (linea ' + $_.InvocationInfo.ScriptLineNumber + '): ' + $_.Exception.Message; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
