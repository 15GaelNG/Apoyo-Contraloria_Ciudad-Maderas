param([string]$Archivo)
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Archivo, 0, $true)
  $wb.Worksheets.Item('CONCENTRADO').ListObjects.Item('tblConcentrado').QueryTable.Refresh($false) | Out-Null
  $wb.RefreshAll(); $xl.CalculateUntilAsyncQueriesDone(); $xl.CalculateFull()
  $rep = $wb.Worksheets.Item('REPORTE'); $cfg = $wb.Worksheets.Item('CONFIGURACION')
  Log ((@('E7','E10','I7','I10','M7','M10','P7','P10','G15','G18','J16','K18','H23','I26','N14','N16','M24') | % { $_ + '=' + $rep.Range($_).Text.Trim() }) -join ' | ')
  Log (((12..22) | % { $cfg.Range("C$_").Text }) -join ' | ')
  Log ('Aviso: [' + $rep.Range('D21').Text + ']')
} catch { Log ('ERROR: ' + $_.Exception.Message) }
finally { try { $wb.Close($false) } catch {}; $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null }
