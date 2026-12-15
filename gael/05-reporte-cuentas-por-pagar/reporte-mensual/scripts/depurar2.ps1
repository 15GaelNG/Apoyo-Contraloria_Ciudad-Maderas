param([string]$Trabajo)
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open("$Trabajo\paso4.xlsx", 0, $false)
  Log ('Name: ' + $wb.Names.Item('CarpetaDatos').RefersTo)
  $wb.Worksheets.Item('CONFIGURACION').Range('C10').Value2 = "$Trabajo\csv_prueba"
  $xl.CalculateFull()
  $wb.Queries.Add('Diag', 'let t = Excel.CurrentWorkbook(), r = Table.AddColumn(t, "V", each try Text.From([Content]{0}[Column1]) otherwise "ERR: " & (try Text.From([Content]{0}[Column1]))[Error][Message]) in Table.SelectColumns(r, {"Name","V"})') | Out-Null
  $ws = $wb.Worksheets.Add()
  $lo2 = $ws.ListObjects.Add(0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Diag;Extended Properties=""', [System.Reflection.Missing]::Value, 1, $ws.Range('A1'))
  $lo2.QueryTable.CommandType = 2; $lo2.QueryTable.CommandText = 'SELECT * FROM [Diag]'
  try { $lo2.QueryTable.Refresh($false) | Out-Null; foreach ($r in 1..$ws.UsedRange.Rows.Count) { Log ($ws.Cells($r,1).Text + ' = ' + $ws.Cells($r,2).Text) } } catch { Log ('Diag ERROR: ' + $_.Exception.Message) }
} catch { Log ('ERROR: ' + $_.Exception.Message) }
finally { try { $wb.Close($false) } catch {}; $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null }
