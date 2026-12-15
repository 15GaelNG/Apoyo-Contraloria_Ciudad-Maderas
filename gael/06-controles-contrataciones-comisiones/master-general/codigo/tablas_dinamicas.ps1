# Da al MASTER GENERAL DE CONTROLES el formato de reportes de Control Interno (modelo «Reporte Tickets Help Desk»):
# encabezado con logos, título y párrafo de explicación en cada hoja, segmentadores y escala de tiempo, tarjetas,
# gráficas con su frase de explicación y tablas dinámicas debajo. Usa el Excel instalado en el equipo.
param([Parameter(Mandatory = $true)][string]$Archivo, [string]$Pdf = '')
$ErrorActionPreference = 'Stop'
function Log($m) { Write-Output $m }

$xlDatabase = 1; $xlRow = 1; $xlColumn = 2; $xlPage = 3; $xlSum = -4157; $xlCount = -4112; $xlTabular = 1
$MON = '"$"#,##0.00'; $ENT = '#,##0'; $PCT = '0.00%'
function C($hex) { $r = [Convert]::ToInt32($hex.Substring(0, 2), 16); $g = [Convert]::ToInt32($hex.Substring(2, 2), 16); $b = [Convert]::ToInt32($hex.Substring(4, 2), 16); return $r + 256 * $g + 65536 * $b }
$OSC = C '222B35'; $TOT = C '06263A'; $TXT = C '262626'; $GRIS = C '7F7F7F'; $LIN = C 'D9D9D9'; $AZUL = C 'D9E1F2'; $DOR = C 'B4A169'; $BLANCO = C 'FFFFFF'
$PALETA = @((C '222B35'), (C 'C4BD97'), (C '95B7CD'), (C 'B4A169'), (C 'D6CEB7'), (C 'FFC000'), (C '44546A'), (C '8497B0'))
$SEMC = @{ 'VERDE' = (C '70AD47'); 'AMARILLO' = (C 'FFC000'); 'ROJO' = (C 'C62828'); 'GRIS' = (C 'A6A6A6') }
$FUENTE = 'Century Gothic'
$ANCHO = 1020          # ancho del contenido (puntos) desde la columna B
$REC = Join-Path $PSScriptRoot 'recursos'

$xl = $null; $wb = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
    $wb = $xl.Workbooks.Open($Archivo)
    $wsTD = $wb.Worksheets.Item('TD')
    try { $n = $wb.Styles.Item('Normal'); $n.Font.Name = $FUENTE; $n.Font.Size = 9 } catch {}

    # ---------------- textos (los escribe Python en la hoja TD)
    $TX = @{}
    for ($r = 3; $r -le 80; $r++) { $k = $wsTD.Cells.Item($r, 1).Text; if ($k) { $TX[$k] = [string]$wsTD.Cells.Item($r, 2).Value2 } }

    # ---------------- estilos: tablas, dinámicas, segmentadores y escala de tiempo
    foreach ($n in @('CM Tabla', 'CM Reporte', 'CM Segmentador', 'CM Escala', 'CM Dinamica')) { try { $wb.TableStyles.Item($n).Delete() } catch {} }
    $st = $wb.TableStyles.Add('CM Tabla'); $st.ShowAsAvailablePivotTableStyle = $false
    $e = $st.TableStyleElements.Item(1); $e.Interior.Color = $OSC; $e.Font.Color = $BLANCO; $e.Font.Bold = $true
    $e = $st.TableStyleElements.Item(5); $e.Interior.Color = C 'F2F2F2'
    $e = $st.TableStyleElements.Item(0); $b = $e.Borders.Item(12); $b.LineStyle = 1; $b.Color = $LIN; $b = $e.Borders.Item(9); $b.LineStyle = 1; $b.Color = $OSC
    $sp = $wb.TableStyles.Add('CM Reporte'); $sp.ShowAsAvailableTableStyle = $false
    $e = $sp.TableStyleElements.Item(1); $e.Interior.Color = $OSC; $e.Font.Color = $BLANCO; $e.Font.Bold = $true
    $e = $sp.TableStyleElements.Item(2); $e.Interior.Color = $TOT; $e.Font.Color = $BLANCO; $e.Font.Bold = $true
    $e = $sp.TableStyleElements.Item(4); $e.Font.Bold = $true
    $e = $sp.TableStyleElements.Item(16); $e.Interior.Color = $AZUL; $e.Font.Bold = $true; $e.Font.Color = $OSC
    $e = $sp.TableStyleElements.Item(23); $e.Font.Bold = $true; $e.Font.Color = $OSC
    $e = $sp.TableStyleElements.Item(0); $b = $e.Borders.Item(12); $b.LineStyle = 1; $b.Color = $LIN; $b = $e.Borders.Item(9); $b.LineStyle = 1; $b.Color = $OSC
    $segOK = $true
    try {
        $ss = $wb.TableStyles.Add('CM Segmentador'); $ss.ShowAsAvailableTableStyle = $false; $ss.ShowAsAvailablePivotTableStyle = $false; $ss.ShowAsAvailableSlicerStyle = $true
        $e = $ss.TableStyleElements.Item(0); $e.Interior.Color = $BLANCO; foreach ($k in 7, 8, 9, 10) { $b = $e.Borders.Item($k); $b.LineStyle = 1; $b.Color = $LIN }
        $e = $ss.TableStyleElements.Item(1); $e.Interior.Color = $OSC; $e.Font.Color = $BLANCO; $e.Font.Bold = $true
        $e = $ss.TableStyleElements.Item(30); $e.Interior.Color = $AZUL; $e.Font.Color = $OSC
        $e = $ss.TableStyleElements.Item(31); $e.Interior.Color = C 'EDEDED'; $e.Font.Color = C 'A6A6A6'
        $e = $ss.TableStyleElements.Item(28); $e.Interior.Color = $BLANCO; $e.Font.Color = $GRIS
        $e = $ss.TableStyleElements.Item(29); $e.Interior.Color = $BLANCO; $e.Font.Color = C 'BFBFBF'
        $e = $ss.TableStyleElements.Item(32); $e.Interior.Color = C 'EDEDED'
        $e = $ss.TableStyleElements.Item(33); $e.Interior.Color = C 'B4C6E7'; $e.Font.Color = $OSC
    } catch { $segOK = $false; Log "   (aviso) estilo de segmentador: $($_.Exception.Message)" }
    $escOK = $true
    try {
        $se = $wb.TableStyles.Add('CM Escala'); $se.ShowAsAvailableTableStyle = $false; $se.ShowAsAvailablePivotTableStyle = $false; $se.ShowAsAvailableTimelineStyle = $true
        $e = $se.TableStyleElements.Item(0); $e.Interior.Color = $BLANCO; foreach ($k in 7, 8, 9, 10) { $b = $e.Borders.Item($k); $b.LineStyle = 1; $b.Color = $LIN }
        $e = $se.TableStyleElements.Item(1); $e.Interior.Color = $OSC; $e.Font.Color = $BLANCO; $e.Font.Bold = $true
        $e = $se.TableStyleElements.Item(40); $e.Interior.Color = $OSC
        $e = $se.TableStyleElements.Item(42); $e.Interior.Color = $OSC
        $e = $se.TableStyleElements.Item(41); $e.Interior.Color = C 'F2F2F2'
    } catch { $escOK = $false; Log "   (aviso) estilo de escala de tiempo: $($_.Exception.Message)" }
    foreach ($w in $wb.Worksheets) { foreach ($lo in $w.ListObjects) { $lo.TableStyle = 'CM Tabla' } }
    try { $wb.ShowPivotTableFieldList = $false } catch {}

    $cV = $wb.PivotCaches().Create($xlDatabase, 'tVentas', 5)
    $cP = $wb.PivotCaches().Create($xlDatabase, 'tPagos', 5)

    # ---------------- utilerías de dibujo
    function Fija($sh) { try { $sh.Placement = 3 } catch {} }
    function Texto($ws, $texto, $l, $t, $w, $tam = 9, $negrita = $false, $color = $TXT, $alin = 1, $subrayado = $false, $italica = $false) {
        # Cuadro de texto sin borde; las partes entre ** ** van en negrita. Devuelve el cuadro (su alto se ajusta al texto).
        $partes = [regex]::Split([string]$texto, '\*\*'); $plano = ($partes -join '')
        $sh = $ws.Shapes.AddTextbox(1, $l, $t, $w, 20); Fija $sh
        $sh.Fill.Visible = 0; $sh.Line.Visible = 0
        $tf = $sh.TextFrame2; $tf.MarginLeft = 0; $tf.MarginRight = 0; $tf.MarginTop = 0; $tf.MarginBottom = 0; $tf.WordWrap = -1
        $tr = $tf.TextRange; $tr.Text = $plano
        $tr.Font.Name = $FUENTE; $tr.Font.Size = $tam; $tr.Font.Fill.ForeColor.RGB = $color; $tr.Font.Bold = [int]$negrita * -1
        if ($subrayado) { $tr.Font.UnderlineStyle = 1 }
        if ($italica) { $tr.Font.Italic = -1 }
        $tr.ParagraphFormat.Alignment = $alin
        $pos = 1
        for ($i = 0; $i -lt $partes.Count; $i++) {
            $len = $partes[$i].Length
            if ($i % 2 -eq 1 -and $len -gt 0) { $tr.Characters($pos, $len).Font.Bold = -1 }
            $pos += $len
        }
        # alto calculado (el autoajuste de Excel no es confiable con Excel oculto)
        $cw = $tam * 0.56; if ($negrita) { $cw = $tam * 0.6 }
        $lineas = 0
        foreach ($pp in ($plano -split "`n")) { $lineas += [Math]::Max([double]1, [Math]::Ceiling([double]($pp.Length * $cw) / ($w * 0.88))) }
        try { $tf.AutoSize = 0 } catch {}
        $alto = [double]$lineas * [double]$tam * 1.3 + 3
        try { $sh.Height = [single]$alto } catch { throw "alto de texto: lineas=$lineas tam=$tam ($($_.Exception.Message))" }
        return $sh
    }
    function Abajo($sh) { return $sh.Top + $sh.Height }
    function FilaEn($ws, $y) { $r = [Math]::Max(1, [int]($y / 12.75)); while ($ws.Rows.Item($r).Top -lt $y) { $r++ }; while ($r -gt 1 -and $ws.Rows.Item($r - 1).Top -ge $y) { $r-- }; return $r }
    function Encabezado($ws, $titulo, $parrafo, $nota) {
        # renglones 1-4: franja oscura a todo el ancho con los logos; título en el 6; párrafo y nota desde el 8
        for ($r = 1; $r -le 4; $r++) { $ws.Rows.Item($r).RowHeight = 15 }
        $ws.Range('A1:BZ4').Interior.Color = $OSC
        $x0 = $ws.Range('B1').Left
        $logos = @(,@('logo_cm_terrenos_casas.png', 34, 'izq'))   # solo el logo de Ciudad Maderas (sin Control Interno ni Análisis de Datos)
        foreach ($lg in $logos) {
            $f = Join-Path $REC $lg[0]; if (-not (Test-Path -LiteralPath $f)) { continue }
            $p = $ws.Shapes.AddPicture($f, 0, -1, $x0, 0, -1, -1); Fija $p; $p.LockAspectRatio = -1; $p.Height = $lg[1]; $p.Top = (60 - $p.Height) / 2
            if ($lg[2] -eq 'centro') { $p.Left = $x0 + $ANCHO / 2 - $p.Width / 2 } elseif ($lg[2] -eq 'der') { $p.Left = $x0 + $ANCHO - $p.Width }
        }
        $c = $ws.Range('B6'); $c.Value2 = $titulo; $c.Font.Name = $FUENTE; $c.Font.Size = 14; $c.Font.Bold = $true; $c.Font.Color = $OSC
        $ws.Rows.Item(6).RowHeight = 22
        $top = $ws.Rows.Item(8).Top
        if ($nota) { $a = Texto $ws $parrafo $x0 $top ($ANCHO * 0.6); $b = Texto $ws $nota ($x0 + $ANCHO * 0.66) $top ($ANCHO * 0.34) }
        else { $a = Texto $ws $parrafo $x0 $top ($ANCHO * 0.8); $b = $a }
        return ([Math]::Max((Abajo $a), (Abajo $b)) + 14)
    }
    function Subtitulo($ws, $titulo, $frase, $l, $t, $w) {
        $a = Texto $ws $titulo.ToUpper() $l $t $w 9 $true $OSC 1 $true
        if ($frase) { $b = Texto $ws $frase $l ((Abajo $a) + 3) $w 9; return (Abajo $b) + 6 }
        return (Abajo $a) + 6
    }

    # ---------------- utilerías de tablas dinámicas
    function Nueva($cache, $hoja, $celda, $nombre) {
        $pt = $cache.CreatePivotTable($hoja.Range($celda), $nombre, $true, 5)
        $pt.RowAxisLayout($xlTabular); $pt.TableStyle2 = 'CM Reporte'
        $pt.ShowDrillIndicators = $false; $pt.HasAutoFormat = $false; $pt.NullString = '0'
        $pt.GrandTotalName = 'Total General'; $pt.ShowTableStyleRowStripes = $false
        try { $pt.DisplayFieldCaptions = $true } catch {}
        return $pt
    }
    function F($pt, $campo) {
        foreach ($f in $pt.PivotFields()) { if ($f.SourceName -eq $campo -or $f.Name -eq $campo) { return $f } }
        return $pt.PivotFields($campo)
    }
    function Campo($pt, $campo, $orient, $pos, $titulo) {
        try { $f = $pt.PivotFields($campo); $f.Orientation = $orient; if ($pos) { $f.Position = $pos }; if ($titulo) { $f.Caption = $titulo }; return $f }
        catch { throw "No pude poner el campo $campo en la tabla $($pt.Name): $($_.Exception.Message)" }
    }
    function Dato($pt, $campo, $titulo, $func, $fmt) { $d = $pt.AddDataField($pt.PivotFields($campo), $titulo, $func); $d.NumberFormat = $fmt; return $d }
    function SinSubtotales($pt) { foreach ($f in $pt.RowFields) { try { $f.Subtotals(1) = $false } catch {} } }
    function SinBlancos($pt, $campo) { foreach ($n in @('(blank)', '(en blanco)', '(vacío)')) { try { (F $pt $campo).PivotItems($n).Visible = $false } catch {} } }
    function SoloUltimosAnios($pt, $campo) {
        $fa = F $pt $campo; $anios = @()
        foreach ($it in $fa.PivotItems()) { $n = 0; if ([int]::TryParse(($it.Name -replace '\.0$', ''), [ref]$n)) { $anios += $n } }
        if ($anios.Count -gt 0) {
            $max = ($anios | Measure-Object -Maximum).Maximum
            foreach ($it in $fa.PivotItems()) { $n = 0; $ok = [int]::TryParse(($it.Name -replace '\.0$', ''), [ref]$n); if (-not $ok -or $n -lt ($max - 1)) { try { $it.Visible = $false } catch {} } }
        }
    }
    function OrdenSemaforo($pt) { $k = 1; foreach ($n in @('VERDE', 'AMARILLO', 'ROJO', 'GRIS')) { try { (F $pt 'SEMÁFORO').PivotItems($n).Position = $k; $k++ } catch {} } }
    function Renombrar($pt, $campo, $de, $a) { try { (F $pt $campo).PivotItems($de).Caption = $a } catch {} }
    function Ajustar($ws, $pt, $minimo = 11) {
        $rng = $pt.TableRange2; $previo = @{}
        foreach ($col in $rng.Columns) { $previo[$col.Column] = [double]$col.ColumnWidth }
        [void]$rng.Columns.AutoFit()
        foreach ($col in $rng.Columns) {
            $nw = [double]$col.ColumnWidth; if ($nw -lt $minimo) { $nw = $minimo }; if ($nw -gt 42) { $nw = 42 }
            if ($previo[$col.Column] -gt $nw -and $previo[$col.Column] -le 42 -and $previo[$col.Column] -ne 8.43) { $nw = $previo[$col.Column] }
            $col.ColumnWidth = [double]$nw
        }
        $rng.Font.Name = $FUENTE; $rng.Font.Size = 9
    }
    $script:tdCol = 6
    function Apoyo($cache, $nombre) { $c = $wsTD.Cells.Item(3, $script:tdCol); $script:tdCol += 11; return (Nueva $cache $wsTD $c.Address($false, $false) $nombre) }

    # ---------------- segmentadores y escala de tiempo
    function Segmentador($origen, $campo, $nombre, $titulo, $ws, $l, $t, $w, $h, $cols, $conectar) {
        $sc = $wb.SlicerCaches.Add2($origen, $campo, ('SC_' + $nombre))
        foreach ($p in $conectar) { if ($p.Name -ne $origen.Name) { $sc.PivotTables.AddPivotTable($p) } }
        $sl = $sc.Slicers.Add($ws, [Type]::Missing, $nombre, $titulo, $t, $l, $w, $h)
        $sl.Style = $(if ($segOK) { 'CM Segmentador' } else { 'SlicerStyleDark1' })
        $sl.NumberOfColumns = $cols; $sl.RowHeight = 17
        try { $sl.Shape.Placement = 3 } catch {}
        try { $sc.SortItems = 1; $sc.CrossFilterType = 2 } catch {}
        return $sl
    }
    function Escala($origen, $campo, $nombre, $titulo, $ws, $l, $t, $w, $h, $conectar) {
        try {
            $sc = $wb.SlicerCaches.Add2($origen, $campo, ('TL_' + $nombre), 2)
            foreach ($p in $conectar) { if ($p.Name -ne $origen.Name) { $sc.PivotTables.AddPivotTable($p) } }
            $sl = $sc.Slicers.Add($ws, [Type]::Missing, $nombre, $titulo, $t, $l, $w, $h)
            if ($escOK) { $sl.Style = 'CM Escala' }
            try { $sl.TimelineViewState.Level = 2 } catch {}
            try { $sl.Shape.Placement = 3 } catch {}
            return $true
        } catch { Log "   (aviso) no pude crear la escala de tiempo $($titulo): $($_.Exception.Message)"; return $false }
    }

    # ---------------- gráficas
    function Grafica($ws, $pt, $tipo, $l, $t, $w, $h, $titulo) {
        $sh = $ws.Shapes.AddChart2(-1, $tipo, $l, $t, $w, $h); Fija $sh
        $ch = $sh.Chart; $ch.SetSourceData($pt.TableRange1)
        try { $ch.ShowAllFieldButtons = $false } catch {}
        $ch.HasTitle = $true; $ch.ChartTitle.Text = $titulo
        $f = $ch.ChartTitle.Format.TextFrame2.TextRange.Font; $f.Size = 10; $f.Bold = -1; $f.Name = $FUENTE; $f.Fill.ForeColor.RGB = $OSC
        $ch.ChartArea.Format.Line.Visible = 0
        $ch.ChartArea.Format.TextFrame2.TextRange.Font.Name = $FUENTE
        try { $ch.ChartArea.Font.Name = $FUENTE; $ch.ChartArea.Font.Size = 8; $ch.ChartArea.Font.Color = $TXT } catch {}
        try { $f.Size = 10 } catch {}
        return $ch
    }
    function Etiquetas($serie, $fmt) { try { $serie.HasDataLabels = $true; $dl = $serie.DataLabels(); $dl.Font.Size = 8; $dl.Font.Name = $FUENTE; if ($fmt) { $dl.NumberFormat = $fmt } } catch {} }
    function SinCuadricula($ch) { try { $ch.Axes(2).HasMajorGridlines = $false } catch {} }
    function Dona($ch, $colores) {
        $s = $ch.SeriesCollection(1); $i = 0; $xv = @(); try { $xv = @($s.XValues) } catch {}
        foreach ($pnt in $s.Points()) { $nom = ''; if ($i -lt $xv.Count) { $nom = ([string]$xv[$i]).Trim().ToUpper() }
            if ($colores -and $colores.ContainsKey($nom)) { $pnt.Format.Fill.ForeColor.RGB = $colores[$nom] } else { $pnt.Format.Fill.ForeColor.RGB = $PALETA[$i % $PALETA.Count] }
            $i++ }
        try { $s.HasDataLabels = $true; $dl = $s.DataLabels(); $dl.ShowPercentage = $true; $dl.ShowValue = $false; $dl.ShowCategoryName = $false; $dl.Font.Size = 8; $dl.Font.Name = $FUENTE; $dl.NumberFormat = '0.0%' } catch {}
        try { $ch.ChartGroups(1).DoughnutHoleSize = 55 } catch {}
        $ch.HasLegend = $true; $ch.Legend.Position = -4152; $ch.Legend.Font.Size = 8
    }

    $x0 = $null
    # =====================================================================================================
    # INFO GENERAL
    # =====================================================================================================
    Log '   INFO GENERAL: tarjetas, segmentadores y gráficas...'
    $ws = $wb.Worksheets.Item('INFO GENERAL'); $x0 = $ws.Range('B1').Left
    $y = Encabezado $ws $TX['GENERAL_T'] $TX['GENERAL_P'] $TX['GENERAL_N']
    # apoyo (hoja TD) para tarjetas y gráficas
    $hE = Apoyo $cV 'apGenEstatus'; Campo $hE 'ESTATUS' $xlRow | Out-Null
    Dato $hE 'ID ÚNICO' 'Ventas' $xlCount $ENT | Out-Null; Dato $hE 'COMISIÓN TOTAL (CRM)' 'Comisión total' $xlSum $MON | Out-Null
    Dato $hE 'PAGADO (CRM)' 'Pagado' $xlSum $MON | Out-Null; Dato $hE 'PENDIENTE (CRM)' 'Pendiente' $xlSum $MON | Out-Null
    $hM = Apoyo $cV 'apGenMesCorte'; Campo $hM 'CONTRATADA EN EL MES DE CORTE' $xlRow | Out-Null; Dato $hM 'ID ÚNICO' 'Contratadas' $xlCount $ENT | Out-Null
    $hS = Apoyo $cV 'apGenSemaforo'; Campo $hS 'SEMÁFORO' $xlRow | Out-Null; Dato $hS 'ID ÚNICO' 'Ventas por color' $xlCount $ENT | Out-Null; OrdenSemaforo $hS
    $hMes = Apoyo $cV 'apGenMes'; Campo $hMes 'AÑO DE CONTRATACIÓN' $xlRow 1 | Out-Null; Campo $hMes 'MES DE CONTRATACIÓN' $xlRow 2 | Out-Null
    Dato $hMes 'ID ÚNICO' 'Ventas contratadas' $xlCount $ENT | Out-Null; SinSubtotales $hMes; SoloUltimosAnios $hMes 'AÑO DE CONTRATACIÓN'
    $hC = Apoyo $cV 'apGenComision'; Campo $hC 'DESARROLLO' $xlRow | Out-Null
    Dato $hC 'PAGADO (CRM)' 'Pagado ' $xlSum $MON | Out-Null; Dato $hC 'PENDIENTE (CRM)' 'Pendiente ' $xlSum $MON | Out-Null
    # tarjetas: valores con formato en TD!D2:D9
    $refE = 'TD!' + $hE.TableRange1.Cells.Item(1, 1).Address($true, $true); $refM = 'TD!' + $hM.TableRange1.Cells.Item(1, 1).Address($true, $true); $refS = 'TD!' + $hS.TableRange1.Cells.Item(1, 1).Address($true, $true)
    $kpi = @(
        @(('=TEXT(IFERROR(GETPIVOTDATA("Ventas",' + $refE + '),0),"#,##0")'), 'Ventas', 'Activas + canceladas (ID ÚNICO)'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Ventas",' + $refE + ',"ESTATUS","ACTIVA"),0),"#,##0")'), 'Ventas activas', 'Vigentes en el CRM'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Ventas",' + $refE + ',"ESTATUS","CANCELADA"),0),"#,##0")'), 'Ventas canceladas', 'Con su propio ID ÚNICO'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Contratadas",' + $refM + ',"CONTRATADA EN EL MES DE CORTE","SÍ"),0),"#,##0")'), ('Contratadas en ' + $TX['MES_CORTE']), 'Por firma del cliente'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Comisión total",' + $refE + '),0),"$#,##0")'), 'Comisión total', 'Según el CRM'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Pagado",' + $refE + '),0),"$#,##0")'), 'Comisión pagada', 'Según el CRM'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Pendiente",' + $refE + '),0),"$#,##0")'), 'Comisión pendiente', 'Por pagar (ventas activas)'),
        @(('=TEXT(IFERROR(GETPIVOTDATA("Ventas por color",' + $refS + ',"SEMÁFORO","ROJO"),0),"#,##0")'), 'Ventas en ROJO', 'Base de pagos vs CRM: revisar'))
    for ($i = 0; $i -lt $kpi.Count; $i++) { try { $wsTD.Cells.Item(2 + $i, 4).Formula = $kpi[$i][0] } catch { Log ('   (aviso) tarjeta: ' + $kpi[$i][0]); throw } }
    # segmentadores (arriba, bajo el párrafo)
    $conGen = @($hE, $hM, $hS, $hMes, $hC)
    $hF = 104
    $okTL = Escala $hE 'FECHA PARA CONTAR LA VENTA' 'tlGeneral' 'Mes de contratación (firma del cliente)' $ws $x0 $y 330 $hF $conGen
    $l = $x0 + 344
    [void](Segmentador $hE 'DESARROLLO' 'sGenDesarrollo' 'Desarrollo' $ws $l $y 300 $hF 3 $conGen); $l += 314
    [void](Segmentador $hE 'SEDE' 'sGenSede' 'Sede' $ws $l $y 230 $hF 1 $conGen); $l += 244
    [void](Segmentador $hE 'ESTATUS' 'sGenEstatus' 'Estatus' $ws $l $y ($x0 + $ANCHO - $l) $hF 1 $conGen)
    $y += $hF + 16
    # tarjetas
    $gap = 12; $cw = ($ANCHO - 3 * $gap) / 4; $chh = 66
    for ($i = 0; $i -lt 8; $i++) {
        $l = $x0 + ($i % 4) * ($cw + $gap); $t = $y + [Math]::Floor($i / 4) * ($chh + $gap)
        $bg = $ws.Shapes.AddShape(1, $l, $t, $cw, $chh); Fija $bg; $bg.Fill.ForeColor.RGB = C 'F2F2F2'; $bg.Line.Visible = 0
        $bar = $ws.Shapes.AddShape(1, $l, $t + $chh - 3, $cw, 3); Fija $bar; $bar.Fill.ForeColor.RGB = $DOR; $bar.Line.Visible = 0
        $v = $ws.Shapes.AddTextbox(1, $l, $t + 6, $cw, 30); Fija $v; $v.Fill.Visible = 0; $v.Line.Visible = 0
        $v.DrawingObject.Formula = ('=TD!$D$' + (2 + $i))
        $tr = $v.TextFrame2.TextRange; $tr.Font.Name = $FUENTE; $tr.Font.Size = 22; $tr.Font.Bold = -1; $tr.ParagraphFormat.Alignment = 2
        $tr.Font.Fill.ForeColor.RGB = $(if ($i -eq 7) { C 'C62828' } else { $OSC })
        $v.TextFrame2.MarginTop = 0; $v.TextFrame2.MarginBottom = 0
        [void](Texto $ws $kpi[$i][1] $l ($t + 36) $cw 10 $true $OSC 2)
        [void](Texto $ws $kpi[$i][2] $l ($t + 50) $cw 8 $false $GRIS 2 $false $true)
    }
    $y += 2 * $chh + $gap + 20
    # gráficas
    $wl = $ANCHO * 0.6; $wr = $ANCHO - $wl - 20
    $y1 = Subtitulo $ws 'Ventas contratadas por mes' 'La siguiente gráfica muestra cuántas ventas se contrataron cada mes (últimos dos años), contadas por la **firma del cliente**.' $x0 $y $wl
    $y2 = Subtitulo $ws 'Semáforo de comisiones' 'La siguiente gráfica muestra la **participación** de las ventas en cada color del semáforo.' ($x0 + $wl + 20) $y $wr
    $yg = [Math]::Max($y1, $y2)
    $ch = Grafica $ws $hMes 4 $x0 $yg $wl 240 'Ventas contratadas por mes'
    $ch.HasLegend = $false; $s = $ch.SeriesCollection(1); $s.Format.Line.ForeColor.RGB = $OSC; $s.Format.Line.Weight = 2.25; $s.MarkerStyle = 8; $s.MarkerSize = 5
    try { $s.MarkerBackgroundColor = $OSC; $s.MarkerForegroundColor = $OSC } catch {}
    Etiquetas $s $null; try { $s.DataLabels().Position = 0 } catch {}
    $ch = Grafica $ws $hS -4120 ($x0 + $wl + 20) $yg $wr 240 'Ventas por color del semáforo'; Dona $ch $SEMC
    $y = $yg + 240 + 18
    $y = Subtitulo $ws 'Comisión pagada y pendiente por desarrollo' 'La siguiente gráfica compara, por desarrollo, la **comisión pagada** y la **comisión pendiente** según el CRM (en millones de pesos; las barras van lado a lado).' $x0 $y $ANCHO
    $ch = Grafica $ws $hC 51 $x0 $y $ANCHO 260 'Comisión pagada y pendiente por desarrollo'
    $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = $OSC; $ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = C 'C4BD97'
    Etiquetas $ch.SeriesCollection(1) '$#,##0.0,,"M"'; Etiquetas $ch.SeriesCollection(2) '$#,##0.0,,"M"'
    foreach ($k in 1, 2) { try { $ch.SeriesCollection($k).DataLabels().Position = 2 } catch {} }
    try { $ch.Axes(2).TickLabels.NumberFormat = '$#,##0,,"M"' } catch {}
    SinCuadricula $ch; $ch.HasLegend = $true; $ch.Legend.Position = -4107; try { $ch.ChartGroups(1).GapWidth = 60 } catch {}
    $y += 260 + 18
    $y = Subtitulo $ws 'Detalle por desarrollo' 'La siguiente tabla muestra, por desarrollo, las **ventas**, la **comisión total**, lo **pagado**, lo **pendiente** según el CRM y el **porcentaje pagado**.' $x0 $y $ANCHO
    $r = FilaEn $ws $y
    $pD = Nueva $cV $ws "B$r" 'tdGeneralDesarrollo'
    Campo $pD 'DESARROLLO' $xlRow 1 'Desarrollo' | Out-Null
    Dato $pD 'ID ÚNICO' 'Ventas' $xlCount $ENT | Out-Null
    Dato $pD 'COMISIÓN TOTAL (CRM)' 'Comisión total CRM' $xlSum $MON | Out-Null
    Dato $pD 'PAGADO (CRM)' 'Pagado CRM' $xlSum $MON | Out-Null
    Dato $pD 'PENDIENTE (CRM)' 'Pendiente CRM' $xlSum $MON | Out-Null
    try { [void]$pD.CalculatedFields().Add('PCT PAGADO', "='PAGADO (CRM)'/'COMISIÓN TOTAL (CRM)'", $true); Dato $pD 'PCT PAGADO' '% Pagado' $xlSum $PCT | Out-Null } catch { Log "   (aviso) % pagado: $($_.Exception.Message)" }
    Ajustar $ws $pD 16
    foreach ($sc in $wb.SlicerCaches) { if ($sc.Name -in @('SC_sGenDesarrollo', 'SC_sGenSede', 'SC_sGenEstatus', 'TL_tlGeneral')) { try { $sc.PivotTables.AddPivotTable($pD) } catch { Log "   (aviso) conectar detalle: $($_.Exception.Message)" } } }

    # =====================================================================================================
    # INFO CONTRATADOS (solo ventas activas)
    # =====================================================================================================
    Log '   INFO CONTRATADOS...'
    $ws = $wb.Worksheets.Item('INFO CONTRATADOS')
    $y = Encabezado $ws $TX['CONTRATADOS_T'] $TX['CONTRATADOS_P'] $TX['CONTRATADOS_N']
    function Activas($pt) { Campo $pt 'ESTATUS' $xlPage | Out-Null; try { (F $pt 'ESTATUS').CurrentPage = 'ACTIVA' } catch {} }
    $aMes = Apoyo $cV 'apConMes'; Activas $aMes
    Campo $aMes 'AÑO DE CONTRATACIÓN' $xlRow 1 | Out-Null; Campo $aMes 'MES DE CONTRATACIÓN' $xlRow 2 | Out-Null
    Dato $aMes 'ID ÚNICO' 'Contratadas' $xlCount $ENT | Out-Null; SinSubtotales $aMes; SinBlancos $aMes 'AÑO DE CONTRATACIÓN'; SoloUltimosAnios $aMes 'AÑO DE CONTRATACIÓN'
    $aCri = Apoyo $cV 'apConCriterio'; Activas $aCri; Campo $aCri 'CRITERIO DEL CONTEO' $xlRow | Out-Null; Dato $aCri 'ID ÚNICO' 'Ventas ' $xlCount $ENT | Out-Null
    Renombrar $aCri 'CRITERIO DEL CONTEO' 'Provisional: fecha de finalización (falta firma del cliente)' 'Provisional (finalización)'
    $conCon = @($aMes, $aCri)
    [void](Escala $aMes 'FECHA PARA CONTAR LA VENTA' 'tlContratados' 'Mes de contratación (firma del cliente)' $ws $x0 $y 330 $hF $conCon)
    $l = $x0 + 344
    [void](Segmentador $aMes 'DESARROLLO' 'sConDesarrollo' 'Desarrollo' $ws $l $y 300 $hF 3 $conCon); $l += 314
    [void](Segmentador $aMes 'SEDE' 'sConSede' 'Sede' $ws $l $y 230 $hF 1 $conCon); $l += 244
    [void](Segmentador $aMes 'USO' 'sConUso' 'Uso' $ws $l $y ($x0 + $ANCHO - $l) $hF 1 $conCon)
    $y += $hF + 16
    $y1 = Subtitulo $ws 'Ventas contratadas por mes' 'La siguiente gráfica muestra las ventas contratadas en cada mes de los **últimos dos años** (firma del cliente o, si falta, finalización provisional).' $x0 $y $wl
    $y2 = Subtitulo $ws 'Criterio del conteo' 'La siguiente gráfica muestra qué parte de las ventas activas se cuenta por **firma del cliente**, cuál es **provisional** y cuál **no tiene fecha**.' ($x0 + $wl + 20) $y $wr
    $yg = [Math]::Max($y1, $y2)
    $ch = Grafica $ws $aMes 51 $x0 $yg $wl 250 'Ventas contratadas por mes'
    $ch.HasLegend = $false; $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = $OSC; Etiquetas $ch.SeriesCollection(1) $null; SinCuadricula $ch; try { $ch.ChartGroups(1).GapWidth = 50 } catch {}
    $ch = Grafica $ws $aCri -4120 ($x0 + $wl + 20) $yg $wr 250 'Ventas activas por criterio'; Dona $ch $null
    $y = $yg + 250 + 18
    $y1 = Subtitulo $ws 'Detalle por mes' 'La siguiente tabla muestra las ventas contratadas por **año y mes**, separadas por criterio del conteo.' $x0 $y ($ANCHO * 0.48)
    $y2 = Subtitulo $ws 'Detalle por desarrollo' 'La siguiente tabla muestra las ventas activas de cada **desarrollo** por criterio del conteo.' ($x0 + $ANCHO * 0.52) $y ($ANCHO * 0.48)
    $r = FilaEn $ws ([Math]::Max($y1, $y2))
    $pM = Nueva $cV $ws "B$r" 'tdContratadosMes'; Activas $pM
    Campo $pM 'AÑO DE CONTRATACIÓN' $xlRow 1 'Año' | Out-Null; Campo $pM 'MES DE CONTRATACIÓN' $xlRow 2 'Mes' | Out-Null
    Campo $pM 'CRITERIO DEL CONTEO' $xlColumn 1 'Criterio' | Out-Null
    Dato $pM 'ID ÚNICO' 'Contratadas ' $xlCount $ENT | Out-Null
    SinBlancos $pM 'AÑO DE CONTRATACIÓN'; try { (F $pM 'AÑO DE CONTRATACIÓN').Subtotals(1) = $true } catch {}
    Renombrar $pM 'CRITERIO DEL CONTEO' 'Provisional: fecha de finalización (falta firma del cliente)' 'Provisional (finalización)'
    try { (F $pM 'AÑO DE CONTRATACIÓN').ShowDetail = $true } catch {}
    Ajustar $ws $pM 12
    $cIni = $pM.TableRange2.Column + $pM.TableRange2.Columns.Count + 1
    $cIni = [Math]::Max($cIni, $ws.Range('B1').Column + 6)
    $pDs = Nueva $cV $ws ($ws.Cells.Item($r, $cIni).Address($false, $false)) 'tdContratadosDesarrollo'; Activas $pDs
    Campo $pDs 'DESARROLLO' $xlRow 1 'Desarrollo' | Out-Null; Campo $pDs 'CRITERIO DEL CONTEO' $xlColumn 1 'Criterio' | Out-Null
    Dato $pDs 'ID ÚNICO' 'Ventas activas' $xlCount $ENT | Out-Null
    Renombrar $pDs 'CRITERIO DEL CONTEO' 'Provisional: fecha de finalización (falta firma del cliente)' 'Provisional (finalización)'
    Ajustar $ws $pDs 12
    foreach ($sc in $wb.SlicerCaches) { if ($sc.Name -in @('SC_sConDesarrollo', 'SC_sConSede', 'SC_sConUso', 'TL_tlContratados')) { foreach ($p in @($pM, $pDs)) { try { $sc.PivotTables.AddPivotTable($p) } catch {} } } }

    # =====================================================================================================
    # INFO COMISIONES (base de pagos)
    # =====================================================================================================
    Log '   INFO COMISIONES...'
    $ws = $wb.Worksheets.Item('INFO COMISIONES')
    $y = Encabezado $ws $TX['COMISIONES_T'] $TX['COMISIONES_P'] $TX['COMISIONES_N']
    $bMes = Apoyo $cP 'apComMes'; Campo $bMes 'AÑO' $xlRow 1 | Out-Null; Campo $bMes 'MES' $xlRow 2 | Out-Null
    Dato $bMes 'MONTO' 'Pagado' $xlSum $MON | Out-Null; SinSubtotales $bMes; SoloUltimosAnios $bMes 'AÑO'
    $bPue = Apoyo $cP 'apComPuesto'; Campo $bPue 'PUESTO' $xlRow | Out-Null; Dato $bPue 'MONTO' 'Pagado ' $xlSum $MON | Out-Null
    try { (F $bPue 'PUESTO').AutoSort(2, 'Pagado ') } catch {}
    $conCom = @($bMes, $bPue)
    [void](Escala $bMes 'FECHA DE PAGO' 'tlComisiones' 'Mes de pago' $ws $x0 $y 330 $hF $conCom)
    $l = $x0 + 344
    [void](Segmentador $bMes 'DESARROLLO' 'sComDesarrollo' 'Desarrollo' $ws $l $y 220 $hF 2 $conCom); $l += 234
    [void](Segmentador $bMes 'TIPO DE VALIDACIÓN' 'sComTipo' 'Tipo de validación' $ws $l $y 280 $hF 1 $conCom); $l += 294
    [void](Segmentador $bMes 'PUESTO' 'sComPuesto' 'Puesto' $ws $l $y ($x0 + $ANCHO - $l) $hF 1 $conCom)
    $y += $hF + 16
    $y1 = Subtitulo $ws 'Pagos de comisiones por mes' 'La siguiente gráfica muestra el **monto pagado** de comisiones en cada mes de los **últimos dos años** (millones de pesos).' $x0 $y $wl
    $y2 = Subtitulo $ws 'Participación por puesto' 'La siguiente gráfica muestra qué parte de lo pagado corresponde a cada **puesto**.' ($x0 + $wl + 20) $y $wr
    $yg = [Math]::Max($y1, $y2)
    $ch = Grafica $ws $bMes 51 $x0 $yg $wl 250 'Monto pagado por mes'
    $ch.HasLegend = $false; $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = $OSC; Etiquetas $ch.SeriesCollection(1) '$#,##0.0,,"M"'; SinCuadricula $ch
    try { $ch.Axes(2).TickLabels.NumberFormat = '$#,##0,,"M"'; $ch.ChartGroups(1).GapWidth = 50 } catch {}
    $ch = Grafica $ws $bPue -4120 ($x0 + $wl + 20) $yg $wr 250 'Pagado por puesto'; Dona $ch $null
    $y = $yg + 250 + 18
    $y1 = Subtitulo $ws 'Pagado por mes' 'La siguiente tabla muestra el **monto pagado** y el **número de pagos** por año y mes.' $x0 $y ($ANCHO * 0.42)
    $y2 = Subtitulo $ws 'Pagado por tipo de validación y por puesto' 'Las siguientes tablas muestran el monto pagado y el número de pagos por **tipo de validación** y por **puesto**.' ($x0 + $ANCHO * 0.46) $y ($ANCHO * 0.54)
    $r = FilaEn $ws ([Math]::Max($y1, $y2))
    $qM = Nueva $cP $ws "B$r" 'tdComisionesMes'
    Campo $qM 'AÑO' $xlRow 1 'Año' | Out-Null; Campo $qM 'MES' $xlRow 2 'Mes' | Out-Null
    Dato $qM 'MONTO' 'Monto pagado' $xlSum $MON | Out-Null; Dato $qM 'MONTO' 'Núm. de pagos' $xlCount $ENT | Out-Null
    try { (F $qM 'AÑO').Subtotals(1) = $true } catch {}
    Ajustar $ws $qM 12
    $cIni = [Math]::Max($qM.TableRange2.Column + $qM.TableRange2.Columns.Count + 1, $ws.Range('B1').Column + 5)
    $qT = Nueva $cP $ws ($ws.Cells.Item($r, $cIni).Address($false, $false)) 'tdComisionesTipo'
    Campo $qT 'TIPO DE VALIDACIÓN' $xlRow 1 'Tipo de validación' | Out-Null
    Dato $qT 'MONTO' 'Monto pagado ' $xlSum $MON | Out-Null; Dato $qT 'MONTO' 'Núm. de pagos ' $xlCount $ENT | Out-Null
    try { (F $qT 'TIPO DE VALIDACIÓN').AutoSort(2, 'Monto pagado ') } catch {}
    Ajustar $ws $qT 12
    $r2 = $qT.TableRange2.Row + $qT.TableRange2.Rows.Count + 2
    $qP = Nueva $cP $ws ($ws.Cells.Item($r2, $cIni).Address($false, $false)) 'tdComisionesPuesto'
    Campo $qP 'PUESTO' $xlRow 1 'Puesto' | Out-Null
    Dato $qP 'MONTO' 'Monto pagado  ' $xlSum $MON | Out-Null; Dato $qP 'MONTO' 'Núm. de pagos  ' $xlCount $ENT | Out-Null
    try { (F $qP 'PUESTO').AutoSort(2, 'Monto pagado  ') } catch {}
    Ajustar $ws $qP 12
    foreach ($sc in $wb.SlicerCaches) { if ($sc.Name -in @('SC_sComDesarrollo', 'SC_sComTipo', 'SC_sComPuesto', 'TL_tlComisiones')) { foreach ($p in @($qM, $qT, $qP)) { try { $sc.PivotTables.AddPivotTable($p) } catch {} } } }

    # =====================================================================================================
    # INFO SEMÁFORO
    # =====================================================================================================
    Log '   INFO SEMÁFORO...'
    $ws = $wb.Worksheets.Item('INFO SEMÁFORO')
    $y = Encabezado $ws $TX['SEMAFORO_T'] $TX['SEMAFORO_P'] $TX['SEMAFORO_N']
    # leyenda de colores
    $ley = @(@('VERDE', 'Cuadra: lo pagado según la base es igual a lo pagado en el CRM (o igual sin la parte de Empresa, 1%).', 'Nada'),
             @('AMARILLO', 'Diferencia menor: hasta 2% de lo pagado en el CRM.', 'Revisar si es redondeo o un corte pendiente'),
             @('ROJO', 'Diferencia mayor: la base tiene más o menos pago que el CRM.', 'Pedir al especialista que revise la venta'),
             @('GRIS', 'No se compara: venta cancelada que se revisa en la venta activa del lote, o sin dato de pagado en el CRM.', 'Nada; es informativo'))
    $yl = $y
    foreach ($q in $ley) {
        $chip = $ws.Shapes.AddShape(1, $x0, $yl, 90, 18); Fija $chip; $chip.Fill.ForeColor.RGB = $SEMC[$q[0]]; $chip.Line.Visible = 0
        $tr = $chip.TextFrame2.TextRange; $tr.Text = $q[0]; $tr.Font.Name = $FUENTE; $tr.Font.Size = 9; $tr.Font.Bold = -1; $tr.Font.Fill.ForeColor.RGB = $(if ($q[0] -eq 'AMARILLO') { $OSC } else { $BLANCO }); $tr.ParagraphFormat.Alignment = 2
        $chip.TextFrame2.VerticalAnchor = 3
        [void](Texto $ws $q[1] ($x0 + 100) ($yl + 3) 560 9)
        [void](Texto $ws ('**Qué hacer:** ' + $q[2]) ($x0 + 680) ($yl + 3) ($ANCHO - 680) 9)
        $yl += 24
    }
    $y = $yl + 14
    $sSem = Apoyo $cV 'apSemColor'; Campo $sSem 'SEMÁFORO' $xlRow | Out-Null; Dato $sSem 'ID ÚNICO' 'Ventas  ' $xlCount $ENT | Out-Null; OrdenSemaforo $sSem
    $sDes = Apoyo $cV 'apSemDesarrollo'; Campo $sDes 'DESARROLLO' $xlRow | Out-Null; Campo $sDes 'SEMÁFORO' $xlColumn | Out-Null; Dato $sDes 'ID ÚNICO' 'Ventas   ' $xlCount $ENT | Out-Null; OrdenSemaforo $sDes
    $conSem = @($sSem, $sDes)
    $l = $x0
    [void](Segmentador $sSem 'DESARROLLO' 'sSemDesarrollo' 'Desarrollo' $ws $l $y 330 $hF 3 $conSem); $l += 344
    [void](Segmentador $sSem 'SEDE' 'sSemSede' 'Sede' $ws $l $y 300 $hF 2 $conSem); $l += 314
    [void](Segmentador $sSem 'ESTATUS' 'sSemEstatus' 'Estatus' $ws $l $y 170 $hF 1 $conSem); $l += 184
    [void](Segmentador $sSem 'USO' 'sSemUso' 'Uso' $ws $l $y ($x0 + $ANCHO - $l) $hF 1 $conSem)
    $y += $hF + 16
    $y1 = Subtitulo $ws 'Semáforo por desarrollo' 'La siguiente gráfica muestra, por desarrollo, cuántas ventas quedan en cada **color del semáforo**.' $x0 $y $wl
    $y2 = Subtitulo $ws 'Participación por color' 'La siguiente gráfica muestra la **participación** de cada color en el total de ventas.' ($x0 + $wl + 20) $y $wr
    $yg = [Math]::Max($y1, $y2)
    $ch = Grafica $ws $sDes 58 $x0 $yg $wl 250 'Ventas por color y desarrollo'
    foreach ($s in $ch.SeriesCollection()) { if ($SEMC.ContainsKey($s.Name)) { $s.Format.Fill.ForeColor.RGB = $SEMC[$s.Name] } }
    $ch.HasLegend = $true; $ch.Legend.Position = -4107; SinCuadricula $ch; try { $ch.ChartGroups(1).GapWidth = 50 } catch {}
    $ch = Grafica $ws $sSem -4120 ($x0 + $wl + 20) $yg $wr 250 'Ventas por color'; Dona $ch $SEMC
    $y = $yg + 250 + 18
    $y = Subtitulo $ws 'Ventas por color y desarrollo' 'La siguiente tabla muestra el **número de ventas** de cada desarrollo en cada color del semáforo.' $x0 $y $ANCHO
    $r = FilaEn $ws $y
    $pS = Nueva $cV $ws "B$r" 'tdSemaforoDesarrollo'
    Campo $pS 'DESARROLLO' $xlRow 1 'Desarrollo' | Out-Null; Campo $pS 'SEMÁFORO' $xlColumn 1 'Semáforo' | Out-Null
    Dato $pS 'ID ÚNICO' 'Ventas    ' $xlCount $ENT | Out-Null; OrdenSemaforo $pS
    Ajustar $ws $pS 12
    $r2 = $pS.TableRange2.Row + $pS.TableRange2.Rows.Count + 2
    $yy = $ws.Rows.Item($r2).Top
    $yy = Subtitulo $ws 'Comparación de lo pagado por desarrollo y sede' 'La siguiente tabla compara, por desarrollo y sede, lo **pagado según el CRM** contra lo **pagado según la base de pagos**; la **diferencia** es base menos CRM.' $x0 $yy $ANCHO
    $r2 = FilaEn $ws $yy
    $pC = Nueva $cV $ws "B$r2" 'tdSemaforoComparacion'
    Campo $pC 'DESARROLLO' $xlRow 1 'Desarrollo' | Out-Null; Campo $pC 'SEDE' $xlRow 2 'Sede' | Out-Null
    Dato $pC 'ID ÚNICO' 'Ventas     ' $xlCount $ENT | Out-Null
    Dato $pC 'COMISIÓN TOTAL (CRM)' 'Comisión total CRM ' $xlSum $MON | Out-Null
    Dato $pC 'PAGADO (CRM)' 'Pagado CRM ' $xlSum $MON | Out-Null
    Dato $pC 'PAGADO SEGÚN BASE DE PAGOS' 'Pagado según base' $xlSum $MON | Out-Null
    Dato $pC 'DIFERENCIA BASE VS CRM' 'Diferencia (base menos CRM)' $xlSum $MON | Out-Null
    try { (F $pC 'DESARROLLO').Subtotals(1) = $true } catch {}
    Ajustar $ws $pC 14
    foreach ($sc in $wb.SlicerCaches) { if ($sc.Name -in @('SC_sSemDesarrollo', 'SC_sSemSede', 'SC_sSemEstatus', 'SC_sSemUso')) { foreach ($p in @($pS, $pC)) { try { $sc.PivotTables.AddPivotTable($p) } catch {} } } }

    # =====================================================================================================
    # hojas con tabla: encabezado, título y párrafo (la tabla ya viene desde el renglón 12)
    # =====================================================================================================
    Log '   Encabezados de las demás hojas...'
    foreach ($par in @(@('INFO DESARROLLOS', 'DESARROLLOS'), @('CALIDAD DE DATOS', 'CALIDAD'), @('ACERCA DEL REPORTE', 'ACERCA'), @('BITÁCORA', 'BITACORA'), @('GLOSARIO', 'GLOSARIO'))) {
        $ws = $wb.Worksheets.Item($par[0])
        $yb = Encabezado $ws $TX[$par[1] + '_T'] $TX[$par[1] + '_P'] $TX[$par[1] + '_N']
        # que el párrafo no tape la tabla: el renglón 11 crece lo necesario
        $falta = $yb - $ws.Rows.Item(12).Top
        if ($falta -gt 0) { $ws.Rows.Item(11).RowHeight = [Math]::Min(409, $ws.Rows.Item(11).RowHeight + $falta) }
    }

    # ---------------- terminar
    $xl.CalculateFull()
    foreach ($n in @('INFO GENERAL', 'INFO CONTRATADOS', 'INFO COMISIONES', 'INFO SEMÁFORO', 'INFO DESARROLLOS', 'CALIDAD DE DATOS', 'ACERCA DEL REPORTE', 'BITÁCORA', 'GLOSARIO')) {
        $w = $wb.Worksheets.Item($n); $w.Activate(); $xl.ActiveWindow.DisplayGridlines = $false; $xl.ActiveWindow.Zoom = 90; $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1; [void]$w.Range('A1').Select()
    }
    foreach ($n in @('BD VENTAS', 'BD PAGOS')) { $w = $wb.Worksheets.Item($n); $w.Activate(); $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1 }
    $wsTD.Visible = 0
    $wsG = $wb.Worksheets.Item('INFO GENERAL'); $wsG.Activate(); [void]$wsG.Range('A1').Select()
    $wb.Save()
    if ($Pdf) {
        $ult = $wsG.UsedRange.Row + $wsG.UsedRange.Rows.Count
        $colFin = 2; while ($wsG.Cells.Item(1, $colFin).Left -lt ($x0 + $ANCHO)) { $colFin++ }
        $ps = $wsG.PageSetup; $ps.PrintArea = $wsG.Range($wsG.Cells.Item(1, 1), $wsG.Cells.Item($ult + 1, $colFin)).Address()
        $ps.Orientation = 1; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false
        $ps.LeftMargin = $xl.InchesToPoints(0.3); $ps.RightMargin = $xl.InchesToPoints(0.3); $ps.TopMargin = $xl.InchesToPoints(0.4); $ps.BottomMargin = $xl.InchesToPoints(0.5)
        $wsG.ExportAsFixedFormat(0, $Pdf); Log "@@PDF=$Pdf"
        $wb.Save()
    }
    Log '@@DINAMICAS=OK'
}
catch {
    Log ("@@DINAMICAS=ERROR " + $_.Exception.Message + ' (línea ' + $_.InvocationInfo.ScriptLineNumber + ')'); Log ($_.ScriptStackTrace -replace '\r?\n', ' | ')
    try { if ($wb) { $wb.Close($false); $wb = $null } } catch {}
}
finally {
    try { if ($wb) { $wb.Close($true) } } catch {}
    try { if ($xl) { $xl.Quit() } } catch {}
    if ($xl) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
