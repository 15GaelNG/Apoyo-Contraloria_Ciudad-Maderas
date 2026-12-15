param([string]$Trabajo, [string]$Salida)
$ErrorActionPreference = 'Stop'
$M = [System.Reflection.Missing]::Value
function Log($t) { Write-Output ("[" + (Get-Date -Format HH:mm:ss) + "] " + $t) }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $xl.ScreenUpdating = $false
try {
  $wb = $xl.Workbooks.Open("$Trabajo\sep.xlsm", 0, $false)
  $conc = $wb.Worksheets.Item('CONCENTRADO'); $td = $wb.Worksheets.Item('TD DASHBOARD'); $rep = $wb.Worksheets.Item('REPORTE')
  $hdrColor = $conc.Range('A5').Interior.Color; $hdrFont = $conc.Range('A5').Font.Color
  Log ("Encabezado CONCENTRADO color " + $hdrColor + " fuente " + $hdrFont)

  # ---------- 1. Hoja CONFIGURACION ----------
  $cfg = $wb.Worksheets.Add([Type]::Missing, $rep); $cfg.Name = 'CONFIGURACION'
  $xl.ActiveWindow.DisplayGridlines = $false
  $cfg.Columns('A').ColumnWidth = 3; $cfg.Columns('B').ColumnWidth = 34; $cfg.Columns('C').ColumnWidth = 62; $cfg.Columns('D').ColumnWidth = 3; $cfg.Columns('E').ColumnWidth = 26
  $cfg.Range('B2').Value2 = 'CONFIGURACIÓN DEL REPORTE DE PAGOS SOLICITADOS A CxP'
  $cfg.Range('B2').Font.Size = 16; $cfg.Range('B2').Font.Bold = $true
  $cfg.Range('B4').Value2 = 'Cómo actualizar el reporte cada mes'; $cfg.Range('B4').Font.Bold = $true; $cfg.Range('B4').Font.Size = 12
  $pasos = @(
    '1. En el Drive (SEGUIMIENTO DE FACTURAS TERRENOS): Cuentas por pagar → 5. Datos para el reporte mensual. Elige el mes y da clic en Descargar datos.',
    '2. En este Excel: pestaña Datos → Actualizar todo. Toma solo el archivo DATOS_REPORTE_CPP más reciente de tu carpeta Descargas.',
    '3. Revisa abajo el Control: los totales deben ser iguales a los que mostró el Drive y decir "Cuadra".',
    '4. Guarda una copia con el nombre del mes (Archivo → Guardar como) en la carpeta de reportes mensuales.')
  for ($i = 0; $i -lt $pasos.Count; $i++) { $c = $cfg.Range("B" + (5 + $i) + ":C" + (5 + $i)); $c.Merge(); $c.Value2 = $pasos[$i]; $c.WrapText = $true; $c.RowHeight = 30; $c.VerticalAlignment = -4108 }

  $cfg.Range('B10').Value2 = 'Carpeta de los datos (opcional)'
  $cfg.Range('C10').Value2 = $Trabajo
  $cfg.Range('C10').Interior.Color = 13431551; $cfg.Range('C10').Borders.LineStyle = 1
  $wb.Names.Add('CarpetaDatos', '=CONFIGURACION!$C$10') | Out-Null
  $cfg.Range('C11').Value2 = 'Déjala vacía para usar tu carpeta Descargas. Escribe otra ruta solo si guardas el archivo en otro lugar.'
  $cfg.Range('C11').Font.Italic = $true; $cfg.Range('C11').Font.Color = 8421504; $cfg.Range('C11').Font.Size = 9

  $cfg.Range('B13').Value2 = 'Control del reporte'; $cfg.Range('B13').Font.Bold = $true; $cfg.Range('B13').Font.Size = 12
  $etiquetas = @('Archivo de datos usado', 'Periodo', 'Solicitudes', 'Total MXN', 'Total USD', 'Otros / por clasificar (MXN)', 'Pagos en otros / por clasificar', 'Suma de las tarjetas en pesos', 'Resultado')
  for ($i = 0; $i -lt $etiquetas.Count; $i++) { $cfg.Range("B" + (14 + $i)).Value2 = $etiquetas[$i] }

  # ---------- 2. Catálogo de rubros ----------
  $cfg.Range('B25').Value2 = 'Catálogo de rubros (qué concepto va en qué tarjeta)'; $cfg.Range('B25').Font.Bold = $true; $cfg.Range('B25').Font.Size = 12
  $cfg.Range('B26').Value2 = 'Si un concepto nuevo sale como "Por clasificar", agrégalo al final de esta tabla con su rubro y vuelve a dar Actualizar todo.'
  $cfg.Range('B26').Font.Italic = $true; $cfg.Range('B26').Font.Size = 9; $cfg.Range('B26').Font.Color = 8421504
  $cat = @(
    @('SINDICATO','SINDICATO'), @('SINDICATO APOYO','SINDICATO'), @('REMANENTE','REMANENTE'), @('REMANENTE APOYO','REMANENTE'),
    @('FACTURA','FACTURA'), @('FACTURA APOYO','FACTURA'), @('ARQ RIGEL SILVA','RECURSOS ARQ RIGEL'),
    @('BONO DE RECOMPENSA','EFECTIVO'), @('PAGO EN EFECTIVO','EFECTIVO'),
    @('PENSION','TRANSFERENCIAS'), @('ROBERTH MARCELO COBA MIS','TRANSFERENCIAS'), @('BERTHA ALICIA GONZALEZ RAMOS','TRANSFERENCIAS'),
    @('ABRAHAM ALEXANDER JUAREZ','TRANSFERENCIAS'), @('ADRIANA PATRICIA MAÑAS ABASCAL','TRANSFERENCIAS'), @('GUSTAVO MANCILLA MALAGON','TRANSFERENCIAS'),
    @('PAGO EN DOLARES','FACTURA EXTRANJERO'), @('IAS','OTROS'), @('IAS APOYO','OTROS'))
  $cfg.Range('B27').Value2 = 'CONCEPTO / REGIMEN'; $cfg.Range('C27').Value2 = 'RUBRO'
  for ($i = 0; $i -lt $cat.Count; $i++) { $cfg.Range("B" + (28 + $i)).Value2 = $cat[$i][0]; $cfg.Range("C" + (28 + $i)).Value2 = $cat[$i][1] }
  $ult = 27 + $cat.Count
  $tr = $cfg.ListObjects.Add(1, $cfg.Range("B27:C$ult"), $M, 1); $tr.Name = 'tblRubros'; $tr.TableStyle = 'TableStyleLight15'
  $rubros = @('SINDICATO','REMANENTE','FACTURA','RECURSOS ARQ RIGEL','EFECTIVO','TRANSFERENCIAS','FACTURA EXTRANJERO','OTROS')
  $cfg.Range('E27').Value2 = 'Rubros válidos'; $cfg.Range('E27').Font.Bold = $true
  for ($i = 0; $i -lt $rubros.Count; $i++) { $cfg.Range("E" + (28 + $i)).Value2 = $rubros[$i] }
  $wb.Names.Add('ListaRubros', '=CONFIGURACION!$E$28:$E$35') | Out-Null
  $v = $tr.ListColumns.Item(2).DataBodyRange.Validation; $v.Delete(); $v.Add(3, 1, 1, '=ListaRubros') | Out-Null
  Log 'CONFIGURACION lista'

  # ---------- 3. Consulta de Power Query ----------
  $mText = [System.IO.File]::ReadAllText("$Trabajo\DatosReporte.m", [System.Text.Encoding]::UTF8)
  $wb.Queries.Add('DatosReporte', $mText, 'Lee el archivo DATOS_REPORTE_CPP_*.csv más reciente y asigna el rubro de cada solicitud') | Out-Null
  $wb.Queries.FastCombine = $true
  Log 'Consulta agregada'

  # ---------- 4. CONCENTRADO como tabla conectada ----------
  $conc.Rows('5:400').Delete() | Out-Null
  $conn = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=DatosReporte;Extended Properties=""'
  $lo = $conc.ListObjects.Add(0, $conn, $M, 1, $conc.Range('A5'))
  $lo.Name = 'tblConcentrado'
  $qt = $lo.QueryTable
  $qt.CommandType = 2; $qt.CommandText = 'SELECT * FROM [DatosReporte]'; $qt.BackgroundQuery = $false
  $qt.RefreshStyle = 1; $qt.AdjustColumnWidth = $false; $qt.PreserveFormatting = $true
  $qt.Refresh($false) | Out-Null
  $lo.TableStyle = 'TableStyleLight1'
  $lo.HeaderRowRange.Interior.Color = $hdrColor; $lo.HeaderRowRange.Font.Color = $hdrFont; $lo.HeaderRowRange.Font.Bold = $true
  $lo.ListColumns.Item('CANTIDAD').DataBodyRange.NumberFormat = '#,##0.00'
  foreach ($f in @('FECHA DE SOLICITUD','FECHA DE PAGO','FECHA DE DISPERSION')) { $lo.ListColumns.Item($f).DataBodyRange.NumberFormat = 'dd-mm-yyyy' }
  $conc.Range('K3').Formula = '=SUBTOTAL(109,tblConcentrado[CANTIDAD])'
  Log ("Tabla con " + $lo.ListRows.Count + " filas")

  # ---------- 5. Tablas dinámicas nuevas sobre la tabla ----------
  $scOld = $wb.SlicerCaches.Item(1); $slOld = $scOld.Slicers.Item(1)
  $sp = @{ Top = $slOld.Top; Left = $slOld.Left; Width = $slOld.Width; Height = $slOld.Height; Caption = $slOld.Caption; Style = $slOld.Style.Name; Cols = $slOld.NumberOfColumns; RowH = $slOld.RowHeight; Name = $slOld.Name }
  Log ("Segmentación anterior: " + $sp.Name + " · estilo " + $sp.Style + " · " + $sp.Caption)
  $scOld.Delete()
  foreach ($p in @($td.PivotTables())) { $p.TableRange2.Clear() | Out-Null }
  $td.Range('A1:I600').Clear() | Out-Null
  $pc = $wb.PivotCaches().Create(1, 'tblConcentrado', 6)
  function NuevaTD($nombre, $celda, $filas, $col) {
    $pt = $pc.CreatePivotTable($td.Range($celda), $nombre)
    $pt.PivotFields($filas).Orientation = 1
    if ($col) { $pt.PivotFields($col).Orientation = 2 }
    $d1 = $pt.AddDataField($pt.PivotFields('CANTIDAD'), 'Monto', -4157); $d1.NumberFormat = '#,##0.00'
    if (-not $col) { $pt.AddDataField($pt.PivotFields('No. SOLICITUD'), 'Pagos', -4112) | Out-Null }
    $pt.RowAxisLayout(1); $pt.TableStyle2 = 'PivotStyleLight16'
    return $pt
  }
  $ptR = NuevaTD 'TD_RUBROS' 'A3' 'RUBRO REPORTE' $null
  $ptM = NuevaTD 'TD_MONEDA' 'A20' 'MONEDA' $null
  $ptS = NuevaTD 'TD_SERVICIO' 'A30' 'SERVICIO /PARTIDA' 'MONEDA'
  $sc = $wb.SlicerCaches.Add2($ptR, 'SERVICIO /PARTIDA')
  $sc.PivotTables.AddPivotTable($ptM); $sc.PivotTables.AddPivotTable($ptS)
  $sl = $sc.Slicers.Add($rep, $M, $sp.Name, $sp.Caption, $sp.Top, $sp.Left, $sp.Width, $sp.Height)
  try { $sl.Style = $sp.Style } catch { Log ('No se pudo poner el estilo ' + $sp.Style) }
  $sl.NumberOfColumns = $sp.Cols; $sl.RowHeight = $sp.RowH
  $td.Range('A1').Value2 = 'Tablas dinámicas del reporte (las lee la hoja REPORTE). Se actualizan con Datos → Actualizar todo.'
  Log ("TD: " + $td.PivotTables().Count + " · segmentación conectada a " + $sc.PivotTables.Count)

  # ---------- 6. Fórmulas del tablero ----------
  function FormulaTD($campo, $rubro) { return "=IFERROR(GETPIVOTDATA(""$campo"",'TD DASHBOARD'!`$A`$3,""RUBRO REPORTE"",""$rubro""),0)" }
  $mapa = @{ 'E7'=@('Monto','SINDICATO'); 'E10'=@('Pagos','SINDICATO'); 'I7'=@('Monto','REMANENTE'); 'I10'=@('Pagos','REMANENTE');
             'M7'=@('Monto','FACTURA'); 'M10'=@('Pagos','FACTURA'); 'P7'=@('Monto','RECURSOS ARQ RIGEL'); 'P10'=@('Pagos','RECURSOS ARQ RIGEL');
             'G15'=@('Monto','EFECTIVO'); 'G18'=@('Pagos','EFECTIVO'); 'J16'=@('Monto','TRANSFERENCIAS'); 'K18'=@('Pagos','TRANSFERENCIAS');
             'H23'=@('Monto','FACTURA EXTRANJERO'); 'I26'=@('Pagos','FACTURA EXTRANJERO') }
  foreach ($k in $mapa.Keys) { $rep.Range($k).Formula = (FormulaTD ($mapa[$k][0]) ($mapa[$k][1])) }
  $rep.Range('M24').Formula = "=IFERROR(GETPIVOTDATA(""Pagos"",'TD DASHBOARD'!`$A`$3),0)"
  Log 'Fórmulas de tarjetas listas'

  $wb.SaveAs("$Trabajo\paso1.xlsx", 51)
  Log 'Guardado paso1.xlsx'
} catch {
  Write-Output ("ERROR: " + $_.Exception.Message + " | " + $_.InvocationInfo.PositionMessage)
} finally {
  try { $wb.Close($false) } catch {}
  $xl.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($xl) | Out-Null
}
