param([string]$Trabajo)
$ErrorActionPreference = 'Stop'
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$cel = @('E7','E10','I7','I10','M7','M10','P7','P10','G15','G18','J16','K18','H23','I26','N14','N16','M24')
function Leer($wb) {
  $rep = $wb.Worksheets.Item('REPORTE'); $cfg = $wb.Worksheets.Item('CONFIGURACION')
  Log ('  ' + (($cel | % { $_ + '=' + $rep.Range($_).Value2 }) -join ' | '))
  Log ('  ' + (((12..22) | % { $cfg.Range("C$_").Text }) -join ' | '))
}
function Actualizar($wb) { try { $wb.Worksheets.Item('CONCENTRADO').ListObjects.Item('tblConcentrado').QueryTable.Refresh($false) | Out-Null; $wb.RefreshAll(); $xl.CalculateUntilAsyncQueriesDone(); Log '  Actualizado' } catch { Log ('  ERROR al actualizar: ' + $_.Exception.Message) } }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
$dl = [Environment]::GetFolderPath('UserProfile') + '\Downloads'
$prueba = "$dl\DATOS_REPORTE_CPP_2026-11_PRUEBA_CLAUDE.csv"
$tmp = "$env:TEMP\REPORTE_PRUEBA_CLAUDE.xlsx"
try {
  $wb = $xl.Workbooks.Open("$Trabajo\paso2.xlsx", 0, $false)
  $cfg = $wb.Worksheets.Item('CONFIGURACION')
  $wb.Queries.Item('DatosReporte').Formula = [System.IO.File]::ReadAllText("$Trabajo\DatosReporte.m", [System.Text.Encoding]::UTF8)

  # Carpeta efectiva
  $cfg.Range('B12').Value2 = 'Carpeta que se usará'
  $cfg.Range('C12').Formula = '=IF(TRIM(C10)<>"",TRIM(C10),IF(LEFT(CELL("filename",A1),9)="C:\Users\",LEFT(CELL("filename",A1),FIND("\",CELL("filename",A1),10))&"Downloads",IF(LEFT(INFO("directory"),9)="C:\Users\",LEFT(INFO("directory"),FIND("\",INFO("directory"),10))&"Downloads","(escríbela en C10)")))'
  $cfg.Range('C12').Font.Color = 8421504
  $wb.Names.Item('CarpetaDatos').Delete(); $wb.Names.Add('CarpetaDatos', '=CONFIGURACION!$C$12') | Out-Null
  foreach ($n in @($wb.Names)) { if ($n.Name -match 'wvu\.FilterData') { Log ('Nombre eliminado: ' + $n.Name); $n.Delete() } }

  # Estilo
  $neg = 0; $rojo = 4411375; $gris = 8421504
  $t = $cfg.Range('B2:C2'); $t.Interior.Color = $neg; $t.Font.Color = 16777215; $t.Font.Bold = $true; $t.Font.Size = 15; $t.RowHeight = 34; $t.VerticalAlignment = -4108
  $cfg.Range('B2').IndentLevel = 1
  foreach ($c in @('B4','B13','B25')) { $cfg.Range($c).Font.Color = $rojo; $cfg.Range($c).Font.Size = 12; $cfg.Range($c).Font.Bold = $true }
  $cfg.Range('B4:C4').Borders.Item(9).LineStyle = 1; $cfg.Range('B4:C4').Borders.Item(9).Color = $rojo
  $cfg.Range('B13:C13').Borders.Item(9).LineStyle = 1; $cfg.Range('B13:C13').Borders.Item(9).Color = $rojo
  $cfg.Range('B25:C25').Borders.Item(9).LineStyle = 1; $cfg.Range('B25:C25').Borders.Item(9).Color = $rojo
  $cfg.Range('B10').Font.Bold = $true; $cfg.Range('B12').Font.Color = $gris
  $cfg.Range('B14:B22').Font.Color = $gris
  $cfg.Range('C16:C18').Font.Bold = $true
  $cfg.Range('E27').Font.Color = $rojo
  $cfg.Tab.Color = $rojo
  $wb.Worksheets.Item('REPORTE').Tab.Color = $neg

  Log 'Prueba A: carpeta escrita en C10 (noviembre)'
  $cfg.Range('C10').Value2 = "$Trabajo\csv_prueba"
  (Get-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11_desconocido.csv").LastWriteTime = (Get-Date).AddDays(-1)
  (Get-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11.csv").LastWriteTime = Get-Date
  Actualizar $wb; Leer $wb

  Log 'Prueba B: C10 vacía y el archivo fuera de C:\Users → debe pedir la carpeta'
  $cfg.Range('C10').Value2 = ''
  $xl.CalculateFull(); Log ('  C12 = ' + $cfg.Range('C12').Text)
  Actualizar $wb

  Log 'Prueba C: archivo guardado dentro del perfil → usa Descargas sola'
  $wb.SaveAs($tmp, 51)
  Copy-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11_desconocido.csv" $prueba -Force
  $xl.CalculateFull(); Log ('  C12 = ' + $cfg.Range('C12').Text)
  Actualizar $wb; Leer $wb
  Remove-Item $prueba

  Log 'Final: datos de septiembre (iguales al reporte de Víctor) y C10 vacía'
  New-Item -ItemType Directory -Force "$Trabajo\csv_sep" | Out-Null
  Copy-Item "$Trabajo\DATOS_REPORTE_CPP_2026-09.csv" "$Trabajo\csv_sep\" -Force
  $cfg.Range('C10').Value2 = "$Trabajo\csv_sep"
  Actualizar $wb; Leer $wb
  $cfg.Range('C10').Value2 = ''
  $wb.Worksheets.Item('REPORTE').Activate()
  $wb.SaveAs("$Trabajo\paso4.xlsx", 51)
  Log 'Guardado paso4.xlsx'
} catch {
  Write-Output ("ERROR: " + $_.Exception.Message + " | " + $_.InvocationInfo.PositionMessage)
} finally {
  if (Test-Path $prueba) { Remove-Item $prueba }
  try { $wb.Close($false) } catch {}
  if (Test-Path $tmp) { Remove-Item $tmp }
  $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
