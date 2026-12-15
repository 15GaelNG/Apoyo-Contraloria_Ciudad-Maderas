param([string]$Trabajo, [string]$Entrada = 'paso1.xlsx', [string]$SalidaNombre = 'paso2.xlsx')
$ErrorActionPreference = 'Stop'
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
try {
  $wb = $xl.Workbooks.Open("$Trabajo\$Entrada", 0, $false)
  $rep = $wb.Worksheets.Item('REPORTE'); $cfg = $wb.Worksheets.Item('CONFIGURACION')
  $TDM = "'TD DASHBOARD'!`$A`$20"; $TDR = "'TD DASHBOARD'!`$A`$3"

  # Título dinámico
  $rep.Range('D1').Formula = '="REPORTE DE PAGOS SOLICITADOS A CUENTAS POR PAGAR"&CHAR(10)&"Contraloria Corporativa - "&CONFIGURACION!$C$15'

  # Total solicitado: pesos y dólares por separado
  $rep.Range('N14:P17').UnMerge()
  $fmtN14 = $rep.Range('N14').NumberFormat; $fuente = $rep.Range('N14').Font
  Log ("Formato N14: " + $fmtN14 + " · " + $fuente.Name + " " + $fuente.Size)
  $rep.Range('N14:P15').Merge(); $rep.Range('N16:P16').Merge()
  $rep.Range('N14').Formula = "=IFERROR(GETPIVOTDATA(""Monto"",$TDM,""MONEDA"",""MXN""),0)"
  $rep.Range('N14').NumberFormat = '"$ "#,##0.00" MXN"'
  $rep.Range('N16').Formula = "=IFERROR(GETPIVOTDATA(""Monto"",$TDM,""MONEDA"",""USD""),0)"
  $rep.Range('N16').NumberFormat = '"US$ "#,##0.00" USD"'
  $rep.Range('N16').Font.Name = $fuente.Name; $rep.Range('N16').Font.Size = [Math]::Max(12, $fuente.Size - 6); $rep.Range('N16').Font.Bold = $true
  $rep.Range('N16').Font.Color = $fuente.Color; $rep.Range('N16').HorizontalAlignment = -4152; $rep.Range('N16').VerticalAlignment = -4108
  $rep.Range('N14').HorizontalAlignment = -4152; $rep.Range('N14').VerticalAlignment = -4108
  $r33 = $rep.Shapes.Item('Rectangle 33'); Log ("Rect33 top " + $r33.Top + " · N17 top " + $rep.Range('N17').Top)
  $r33.Top = $rep.Range('N17').Top + 2

  # Aviso de otros / por clasificar
  $av = $rep.Range('D21:F27'); $av.Merge()
  $av.Formula = '=IF(CONFIGURACION!$C$20=0,"","⚠ Otros / por clasificar"&CHAR(10)&TEXT(CONFIGURACION!$C$19,"#,##0.00")&" MXN · "&CONFIGURACION!$C$20&" pagos"&CHAR(10)&"Revisa la hoja CONFIGURACION")'
  $av.WrapText = $true; $av.HorizontalAlignment = -4108; $av.VerticalAlignment = -4108; $av.Font.Bold = $true; $av.Font.Color = 4409327; $av.Font.Size = 11

  # Control en CONFIGURACION
  $f = @{
    'C14' = '=IFERROR(INDEX(tblConcentrado[ARCHIVO DE DATOS],1),"(sin datos)")';
    'C15' = '=IFERROR(PROPER(INDEX(tblConcentrado[MES],1))&" "&INDEX(tblConcentrado[AÑO],1),"(sin datos)")';
    'C16' = '=COUNTA(tblConcentrado[No. SOLICITUD])';
    'C17' = '=SUMIFS(tblConcentrado[CANTIDAD],tblConcentrado[MONEDA],"MXN")';
    'C18' = '=SUMIFS(tblConcentrado[CANTIDAD],tblConcentrado[MONEDA],"USD")';
    'C19' = "=IFERROR(GETPIVOTDATA(""Monto"",$TDR,""RUBRO REPORTE"",""OTROS""),0)+IFERROR(GETPIVOTDATA(""Monto"",$TDR,""RUBRO REPORTE"",""POR CLASIFICAR""),0)";
    'C20' = "=IFERROR(GETPIVOTDATA(""Pagos"",$TDR,""RUBRO REPORTE"",""OTROS""),0)+IFERROR(GETPIVOTDATA(""Pagos"",$TDR,""RUBRO REPORTE"",""POR CLASIFICAR""),0)";
    'C21' = '=REPORTE!E7+REPORTE!I7+REPORTE!M7+REPORTE!P7+REPORTE!G15+REPORTE!J16+C19';
    'C22' = '=IF(AND(ABS(C21-REPORTE!N14)<0.01,REPORTE!E10+REPORTE!I10+REPORTE!M10+REPORTE!P10+REPORTE!G18+REPORTE!K18+REPORTE!I26+C20=REPORTE!M24),"✔ Cuadra: las tarjetas suman el total en pesos y el total de pagos","✖ No cuadra: revisa el catálogo de rubros")' }
  foreach ($k in $f.Keys) { $cfg.Range($k).Formula = $f[$k] }
  foreach ($k in @('C17','C18','C19','C21')) { $cfg.Range($k).NumberFormat = '#,##0.00' }
  $cfg.Range('C14:C22').HorizontalAlignment = -4131
  $cfg.Range('B14:C22').Borders.Item(12).LineStyle = 1; $cfg.Range('B14:C22').Borders.Item(12).Color = 14277081
  $cfg.Range('C22').Font.Bold = $true
  $fc = $cfg.Range('C22').FormatConditions; $fc.Delete()
  $c1 = $fc.Add(2, 0, '=LEFT($C$22,1)="✔"'); $c1.Font.Color = 3506772
  $c2 = $fc.Add(2, 0, '=LEFT($C$22,1)="✖"'); $c2.Font.Color = 255

  # Limpieza de nombres rotos y vistas personalizadas
  foreach ($n in @($wb.Names)) { if ($n.RefersTo -match '#REF!|#N/A') { Log ('Nombre eliminado: ' + $n.Name); $n.Delete() } }
  foreach ($v in @($wb.CustomViews)) { try { $v.Delete() } catch { Log ('Vista no eliminada: ' + $v.Name) } }

  $wb.RefreshAll(); $xl.CalculateUntilAsyncQueriesDone(); $xl.CalculateFull()
  $vals = @('E7','E10','I7','I10','M7','M10','P7','P10','G15','G18','J16','K18','H23','I26','N14','N16','M24') | % { $_ + '=' + $rep.Range($_).Value2 }
  Log ('REPORTE: ' + ($vals -join ' | '))
  Log ('CONTROL: ' + ((14..22) | % { $cfg.Range("C$_").Text }) -join ' | ')
  Log ('Título: ' + $rep.Range('D1').Text)
  $rep.Activate(); $rep.Range('A1').Select()
  $wb.SaveAs("$Trabajo\$SalidaNombre", 51)
  $rep.PageSetup.Zoom = $false; $rep.PageSetup.FitToPagesWide = 1; $rep.PageSetup.FitToPagesTall = 1; $rep.PageSetup.Orientation = 2
  $rep.ExportAsFixedFormat(0, "$Trabajo\vista_reporte.pdf")
  $cfg.PageSetup.Zoom = $false; $cfg.PageSetup.FitToPagesWide = 1; $cfg.PageSetup.FitToPagesTall = 1
  $cfg.ExportAsFixedFormat(0, "$Trabajo\vista_config.pdf")
  Log 'Listo'
} catch {
  Write-Output ("ERROR: " + $_.Exception.Message + " | " + $_.InvocationInfo.PositionMessage)
} finally {
  try { $wb.Close($false) } catch {}
  $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
