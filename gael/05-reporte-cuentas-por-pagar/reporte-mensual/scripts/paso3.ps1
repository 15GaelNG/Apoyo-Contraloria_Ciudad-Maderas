param([string]$Trabajo)
$ErrorActionPreference = 'Stop'
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$cel = @('E7','E10','I7','I10','M7','M10','P7','P10','G15','G18','J16','K18','H23','I26','N14','N16','M24')
function Leer($wb) {
  $rep = $wb.Worksheets.Item('REPORTE'); $cfg = $wb.Worksheets.Item('CONFIGURACION')
  Log ('  ' + (($cel | % { $_ + '=' + $rep.Range($_).Value2 }) -join ' | '))
  Log ('  ' + (((14..22) | % { $cfg.Range("C$_").Text }) -join ' | '))
  Log ('  Aviso: ' + $rep.Range('D21').Text.Replace("`n", ' / ') + ' · Título: ' + $rep.Range('D1').Text.Replace("`n", ' / '))
}
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
$dl = [Environment]::GetFolderPath('UserProfile') + '\Downloads'
$prueba = "$dl\DATOS_REPORTE_CPP_2026-11_PRUEBA_CLAUDE.csv"
try {
  $wb = $xl.Workbooks.Open("$Trabajo\paso2.xlsx", 0, $false)
  $cfg = $wb.Worksheets.Item('CONFIGURACION')

  Log 'Prueba A: noviembre en la carpeta configurada, un solo Actualizar todo'
  Copy-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11.csv" "$Trabajo\DATOS_REPORTE_CPP_2026-11.csv" -Force
  (Get-Item "$Trabajo\DATOS_REPORTE_CPP_2026-11.csv").LastWriteTime = Get-Date
  $wb.RefreshAll(); $xl.CalculateUntilAsyncQueriesDone(); Leer $wb

  Log 'Prueba B: concepto desconocido'
  Copy-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11_desconocido.csv" "$Trabajo\DATOS_REPORTE_CPP_2026-11_desconocido.csv" -Force
  (Get-Item "$Trabajo\DATOS_REPORTE_CPP_2026-11_desconocido.csv").LastWriteTime = (Get-Date).AddMinutes(1)
  $wb.RefreshAll(); $xl.CalculateUntilAsyncQueriesDone(); Leer $wb
  Remove-Item "$Trabajo\DATOS_REPORTE_CPP_2026-11_desconocido.csv"

  Log 'Prueba C: carpeta vacía → busca en Descargas'
  $cfg.Range('C10').Value2 = ''
  Copy-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11.csv" $prueba -Force
  $wb.RefreshAll(); $xl.CalculateUntilAsyncQueriesDone(); Leer $wb
  Remove-Item $prueba
  $wb.Close($false)
} catch {
  Write-Output ("ERROR: " + $_.Exception.Message + " | " + $_.InvocationInfo.PositionMessage)
  if (Test-Path $prueba) { Remove-Item $prueba }
} finally {
  try { $wb.Close($false) } catch {}
  $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
