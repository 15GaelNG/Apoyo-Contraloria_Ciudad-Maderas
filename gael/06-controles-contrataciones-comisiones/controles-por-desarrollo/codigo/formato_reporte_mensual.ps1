# Da formato al REPORTE MENSUAL (formato del especialista): hoja CONTRATADOS (habitacional / comercial / total) y hoja COMISIONES (terreno / comercial) por sede.
param([string]$Ruta, [string]$Desarrollo = 'CDMAGS', [string]$Mes = 'SEPTIEMBRE', [string]$Anio = '2026')
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
function Titulo($ws, $rng, $txt) { $r = $ws.Range($rng); $r.Merge(); $r.Value2 = $txt; $r.HorizontalAlignment = -4108; $r.VerticalAlignment = -4108; $r.Font.Size = 18; $r.Font.Italic = $true; $r.Font.Underline = 2; $r.Interior.ThemeColor = 5; $r.Interior.TintAndShade = 0.6 }
function Sub($ws, $celda, $txt) { $c = $ws.Range($celda); $c.Value2 = $txt; $c.Font.Bold = $true; $c.HorizontalAlignment = -4108 }
function SinDatos($ws, $celda, $txt) { $c = $ws.Range($celda); $c.Value2 = $txt; $c.Font.Bold = $true; $c.Font.Italic = $true; $c.Font.Color = 8421504 }
function Piv($wb, $ws, $tabla, $celda, $nombre, $uso, $esConteo) {
  $base = $wb.Worksheets | Where-Object { $_.ListObjects.Count -gt 0 -and $_.ListObjects.Item(1).Name -eq $tabla } | Select-Object -First 1
  $lo = $base.ListObjects.Item(1); $n = 0
  if ($lo.ListRows.Count -gt 0) { $n = [int]$xl.WorksheetFunction.CountIf($lo.ListColumns.Item('USO').DataBodyRange, $uso) }
  if ($n -eq 0) { SinDatos $ws $celda $(if ($esConteo) { "Sin contratos firmados en $Mes $Anio" } else { "Sin comisiones pagadas en $Mes $Anio" }); return 0 }
  $pc = $wb.PivotCaches().Create(1, $tabla, 6); $pt = $pc.CreatePivotTable($ws.Range($celda), $nombre, $true, 6)
  $f = $pt.PivotFields('USO'); $f.Orientation = 3; $f.CurrentPage = $uso
  $campoSede = $(if ($esConteo) { 'SEDE REPORTE' } else { 'SEDE' })
  $pt.PivotFields($campoSede).Orientation = 1
  if ($esConteo) { $null = $pt.AddDataField($pt.PivotFields('LOTE'), 'Cuenta de contratos firmados', -4112) }
  else { $pt.PivotFields('VALIDACION').Orientation = 2; $d = $pt.AddDataField($pt.PivotFields('MONTO'), 'Comisión', -4157); $d.NumberFormat = '$#,##0.00' }
  $pt.CompactLayoutRowHeader = $(if ($esConteo) { 'Sede' } else { 'SEDE' }); if (-not $esConteo) { $pt.CompactLayoutColumnHeader = ('VALIDACI' + [char]0x00D3 + 'N') }
  $pt.TableStyle2 = 'PivotStyleLight16'
  return $pt
}
try {
  $wb = $xl.Workbooks.Open($Ruta)
  # ---- CONTRATADOS
  $wc = $wb.Worksheets.Item(1)
  Titulo $wc 'B2:K4' ("CONTRATADOS $Mes $Anio $Desarrollo")
  Sub $wc 'C6' 'HABITACIONAL'; Sub $wc 'H6' 'COMERCIAL'
  $p1 = Piv $wb $wc 'tblBaseContratados' 'B9' 'ptContHab' 'HABITACIONAL' $true
  $p2 = Piv $wb $wc 'tblBaseContratados' 'G9' 'ptContCom' 'COMERCIAL' $true
  $tot = 0; foreach ($p in @($p1, $p2)) { if ($p -isnot [int]) { $tot += [double]$p.GetPivotData('Cuenta de contratos firmados').Value2 } }
  $wc.Range('G20').Value2 = 'TOTAL'; $wc.Range('G20').Font.Bold = $true; $wc.Range('G20').Font.Size = 14; $wc.Range('G20').Font.Color = 255; $wc.Range('G20').HorizontalAlignment = -4152
  $ct = $wc.Range('H20')
  $ct.Value2 = [double]$tot
  $ct.Font.Bold = $true
  $ct.Font.Italic = $true
  $ct.Font.Underline = 2
  $ct.Font.Size = 14
  $ct.HorizontalAlignment = -4108
  $wc.Columns.Item('B').ColumnWidth = 28; $wc.Columns.Item('G').ColumnWidth = 28; $wc.Range('C:F').ColumnWidth = 16; $wc.Range('H:K').ColumnWidth = 16; $wc.Columns.Item('C').ColumnWidth = 27; $wc.Columns.Item('H').ColumnWidth = 27
  # ---- COMISIONES
  $wm = $wb.Worksheets.Item(2)
  Titulo $wm 'B2:M4' ("COMISIONES $Mes $Anio $Desarrollo")
  Sub $wm 'G6' 'TERRENO'
  $p3 = Piv $wb $wm 'tblBaseComisiones' 'B8' 'ptComHab' 'HABITACIONAL' $false
  $fila = 12; if ($p3 -isnot [int]) { $fila = $p3.TableRange2.Row + $p3.TableRange2.Rows.Count + 3 }
  Sub $wm ("G$fila") 'COMERCIAL'
  $null = Piv $wb $wm 'tblBaseComisiones' ("B" + ($fila + 2)) 'ptComCom' 'COMERCIAL' $false
  $wm.Columns.Item('B').ColumnWidth = 26; $wm.Range('C:Z').ColumnWidth = 16; $wm.Rows.Item(9).WrapText = $true
  $wc.Activate()
  $wb.Save(); $wb.Close($true); 'OK ' + $Ruta
} catch { 'ERROR (linea ' + $_.InvocationInfo.ScriptLineNumber + '): ' + $_.Exception.Message; if ($wb) { $wb.Close($false) } }
finally { $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
