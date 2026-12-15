param([string]$Trabajo)
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$dl = [Environment]::GetFolderPath('UserProfile') + '\Downloads'
$prueba = "$dl\DATOS_REPORTE_CPP_2026-11_PRUEBA_CLAUDE.csv"
try {
  $wb = $xl.Workbooks.Open("$Trabajo\paso2.xlsx", 0, $false)
  $wb.Worksheets.Item('CONFIGURACION').Range('C10').Value2 = ''
  Copy-Item "$Trabajo\csv_prueba\DATOS_REPORTE_CPP_2026-11.csv" $prueba -Force
  $lo = $wb.Worksheets.Item('CONCENTRADO').ListObjects.Item('tblConcentrado')
  try { $lo.QueryTable.Refresh($false) | Out-Null; Log 'Refresh OK' } catch { Log ('Refresh ERROR: ' + $_.Exception.Message) }
  Log ('Archivo: ' + $wb.Worksheets.Item('CONCENTRADO').Range('A6').Value2 + ' / ' + $lo.ListColumns.Item('ARCHIVO DE DATOS').DataBodyRange.Cells(1,1).Value2)
  # consulta de diagnóstico
  $wb.Queries.Add('Diag', 'let u = Folder.Contents("C:\Users")[Name], d = List.Transform(u, each [n=_, r = try Table.RowCount(Folder.Contents("C:\Users\" & _ & "\Downloads")) otherwise -1]) in Table.FromRecords(d)') | Out-Null
  $ws = $wb.Worksheets.Add()
  $lo2 = $ws.ListObjects.Add(0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Diag;Extended Properties=""', [System.Reflection.Missing]::Value, 1, $ws.Range('A1'))
  $lo2.QueryTable.CommandType = 2; $lo2.QueryTable.CommandText = 'SELECT * FROM [Diag]'
  try { $lo2.QueryTable.Refresh($false) | Out-Null; Log ('Diag: ' + (($ws.UsedRange.Value2 | % { $_ }) -join ' ')) } catch { Log ('Diag ERROR: ' + $_.Exception.Message) }
} catch { Log ('ERROR: ' + $_.Exception.Message) }
finally {
  if (Test-Path $prueba) { Remove-Item $prueba }
  try { $wb.Close($false) } catch {}
  $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
