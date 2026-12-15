param([string]$Trabajo, [string]$Destino)
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open("$Trabajo\paso4.xlsx", 0, $false)
  $conc = $wb.Worksheets.Item('CONCENTRADO'); $cfg = $wb.Worksheets.Item('CONFIGURACION')
  $conc.Activate(); $xl.ActiveWindow.FreezePanes = $false; $conc.Range('A6').Select(); $xl.ActiveWindow.FreezePanes = $true
  $conc.Range('A1:V12').Columns.AutoFit() | Out-Null
  foreach ($c in @('F','O')) { $conc.Columns($c).ColumnWidth = 40 }
  $conc.PageSetup.Zoom = $false; $conc.PageSetup.FitToPagesWide = 1; $conc.PageSetup.FitToPagesTall = $false; $conc.PageSetup.Orientation = 2
  $conc.PageSetup.PrintArea = '$A$1:$V$25'
  $conc.ExportAsFixedFormat(0, "$Trabajo\vista_concentrado.pdf")
  $conc.PageSetup.PrintArea = ''
  $cfg.PageSetup.PrintArea = '$B$2:$E$46'
  $cfg.ExportAsFixedFormat(0, "$Trabajo\vista_config.pdf")
  $cfg.PageSetup.PrintArea = ''
  $wb.Worksheets.Item('REPORTE').Activate(); $wb.Worksheets.Item('REPORTE').Range('A1').Select()
  $wb.SaveAs($Destino, 51)
  Log ('Guardado ' + $Destino + ' · ' + [Math]::Round((Get-Item $Destino).Length / 1MB, 2) + ' MB')
} catch { Log ('ERROR: ' + $_.Exception.Message) }
finally { try { $wb.Close($false) } catch {}; $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null }
