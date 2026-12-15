param([string]$Archivo)
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Archivo, 0, $false)
  $conc = $wb.Worksheets.Item('CONCENTRADO'); $lo = $conc.ListObjects.Item('tblConcentrado')
  foreach ($f in @('FECHA DE SOLICITUD','FECHA DE PAGO','FECHA DE DISPERSION')) { $lo.ListColumns.Item($f).DataBodyRange.NumberFormatLocal = 'dd-mm-aaaa' }
  $conc.Columns('K').ColumnWidth = 16
  Log ('Fecha ejemplo: ' + $conc.Range('I6').Text + ' · K3: ' + $conc.Range('K3').Text)
  $wb.Worksheets.Item('REPORTE').Activate()
  $wb.Save()
  Log 'Guardado'
} catch { Log ('ERROR: ' + $_.Exception.Message) }
finally { try { $wb.Close($false) } catch {}; $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null }
