# ASISTENTE · Controles de Contrataciones y Comisiones
# Ventana paso a paso. A la izquierda los pasos, al centro lo que hace el asistente y a la derecha
# un pequeño instructivo de cómo se hace hoy a mano, para familiarizarse con el proceso.
$ErrorActionPreference = 'Continue'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$BASEREAL = Split-Path -Parent $PSScriptRoot
# Unidad temporal para que Windows no se atore con rutas largas (se quita al cerrar)
$script:letra = $null; foreach ($l in 'W','V','U','T','S','R','Q','P','O','N') { if (-not (Test-Path "$($l):\")) { $script:letra = $l; break } }
$BASE = $BASEREAL; if ($script:letra) { subst "$($script:letra):" "$BASEREAL" | Out-Null; $BASE = "$($script:letra):\" }
$CRMDIR = Join-Path $BASE 'insumos\crm'

# ---------------- estilo Ciudad Maderas (colores de la plantilla de Procesos)
$MARINO = [Drawing.Color]::FromArgb(6, 38, 58)        # 06263A
$PETROLEO = [Drawing.Color]::FromArgb(3, 60, 84)      # 033C54
$AZUL = [Drawing.Color]::FromArgb(0, 102, 153)        # 006699
$DORADO = [Drawing.Color]::FromArgb(180, 161, 105)    # B4A169
$TEXTO = [Drawing.Color]::FromArgb(56, 66, 69)        # 384245
$GRIS = [Drawing.Color]::FromArgb(122, 130, 136)      # 7A8288
$VERDE = [Drawing.Color]::FromArgb(46, 125, 50); $ROJO = [Drawing.Color]::FromArgb(198, 40, 40); $AMBAR = [Drawing.Color]::FromArgb(191, 128, 0)
$FONDO = [Drawing.Color]::FromArgb(246, 248, 251); $TARJETA = [Drawing.Color]::FromArgb(238, 243, 248); $BORDE = [Drawing.Color]::FromArgb(208, 218, 230)
$CREMA = [Drawing.Color]::FromArgb(251, 248, 240)
$F = 'Arial'
$fTitulo = New-Object Drawing.Font($F, 15, [Drawing.FontStyle]::Bold)
$fSub = New-Object Drawing.Font($F, 11.5, [Drawing.FontStyle]::Bold)
$fTexto = New-Object Drawing.Font($F, 10)
$fNegrita = New-Object Drawing.Font($F, 10, [Drawing.FontStyle]::Bold)
$fChica = New-Object Drawing.Font($F, 9)
$fIcono = New-Object Drawing.Font('Segoe UI Symbol', 12, [Drawing.FontStyle]::Bold)

# ---------------- estado
$script:paso = 0; $script:des = ''; $script:mes = ''; $script:mesTexto = ''
$script:equipoOK = $false; $script:corriendo = $false; $script:resumen = @(); $script:archivosLista = ''
$MESES = 'ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'
$PASOS = 'Inicio', 'Revisar tu equipo', 'Copias de Contraloría', 'Descargas del CRM', 'Generar', 'Resultados'
function CargarCatalogo { $f = Join-Path $BASE 'DESARROLLOS.csv'; if (Test-Path -LiteralPath $f) { $script:catalogo = @(Import-Csv -LiteralPath $f -Encoding UTF8 | Where-Object { $_.DESARROLLO }) } else { $script:catalogo = @() } }
CargarCatalogo

# ---------------- ventana
$form = New-Object Windows.Forms.Form
$form.Text = 'Ciudad Maderas · Controles de Contrataciones y Comisiones'
$form.ClientSize = New-Object Drawing.Size(1240, 780); $form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedSingle'; $form.MaximizeBox = $false; $form.BackColor = $FONDO; $form.Font = $fTexto

# encabezado blanco con logo y línea dorada
$enc = New-Object Windows.Forms.Panel; $enc.SetBounds(0, 0, 1240, 84); $enc.BackColor = 'White'; $form.Controls.Add($enc)
$rutaLogo = Join-Path $PSScriptRoot 'recursos\logo.png'
if (Test-Path -LiteralPath $rutaLogo) { $pic = New-Object Windows.Forms.PictureBox; $pic.Image = [Drawing.Image]::FromFile($rutaLogo); $pic.SizeMode = 'Zoom'; $pic.SetBounds(18, 8, 105, 68); $enc.Controls.Add($pic) }
$sep = New-Object Windows.Forms.Panel; $sep.SetBounds(135, 16, 1, 52); $sep.BackColor = $DORADO; $enc.Controls.Add($sep)
$t1 = New-Object Windows.Forms.Label; $t1.Text = 'Controles de Contrataciones y Comisiones'; $t1.Font = New-Object Drawing.Font($F, 16, [Drawing.FontStyle]::Bold); $t1.ForeColor = $MARINO; $t1.SetBounds(150, 14, 700, 30); $enc.Controls.Add($t1)
$t2 = New-Object Windows.Forms.Label; $t2.Text = 'Contraloría · Área de Comisiones  |  Asistente para el master y el reporte mensual'; $t2.Font = $fChica; $t2.ForeColor = $GRIS; $t2.SetBounds(152, 46, 700, 20); $enc.Controls.Add($t2)
$lblDes = New-Object Windows.Forms.Label; $lblDes.Font = $fNegrita; $lblDes.ForeColor = $PETROLEO; $lblDes.TextAlign = 'MiddleRight'; $lblDes.SetBounds(880, 22, 340, 40); $enc.Controls.Add($lblDes)
$oro = New-Object Windows.Forms.Panel; $oro.SetBounds(0, 84, 1240, 3); $oro.BackColor = $DORADO; $form.Controls.Add($oro)

# lateral con los pasos
$lateral = New-Object Windows.Forms.Panel; $lateral.SetBounds(0, 87, 220, 693); $lateral.BackColor = $MARINO; $form.Controls.Add($lateral)
$lp = New-Object Windows.Forms.Label; $lp.Text = 'PASOS'; $lp.Font = $fNegrita; $lp.ForeColor = $DORADO; $lp.SetBounds(22, 22, 180, 20); $lateral.Controls.Add($lp)
$etiquetasPasos = @()
for ($i = 0; $i -lt $PASOS.Count; $i++) {
  $e = New-Object Windows.Forms.Label; $e.SetBounds(10, 52 + $i * 50, 200, 42); $e.Font = $fTexto; $e.TextAlign = 'MiddleLeft'
  $lateral.Controls.Add($e); $etiquetasPasos += $e
}
$lpie = New-Object Windows.Forms.Label; $lpie.Text = "Solo lee el servidor y el CRM.`nNunca modifica tus archivos:`ntrabaja sobre copias."; $lpie.Font = $fChica; $lpie.ForeColor = [Drawing.Color]::FromArgb(170, 185, 200); $lpie.SetBounds(22, 520, 190, 60); $lateral.Controls.Add($lpie)
$bMan = New-Object Windows.Forms.LinkLabel; $bMan.Text = 'Abrir manuales'; $bMan.Font = $fChica; $bMan.LinkColor = $DORADO; $bMan.ActiveLinkColor = 'White'; $bMan.SetBounds(22, 590, 190, 20)
$bMan.Add_LinkClicked({ Invoke-Item -LiteralPath (Join-Path $BASEREAL 'manuales') }); $lateral.Controls.Add($bMan)

# centro: lo que hace el asistente
$centro = New-Object Windows.Forms.Panel; $centro.SetBounds(232, 96, 620, 600); $centro.BackColor = $FONDO; $centro.AutoScroll = $true; $form.Controls.Add($centro)
# derecha: instructivo de cómo se hace hoy
$manual = New-Object Windows.Forms.Panel; $manual.SetBounds(864, 96, 364, 600); $manual.BackColor = $CREMA; $manual.AutoScroll = $true; $manual.BorderStyle = 'FixedSingle'; $form.Controls.Add($manual)

# barra inferior
$barra = New-Object Windows.Forms.Panel; $barra.SetBounds(220, 706, 1020, 74); $barra.BackColor = 'White'; $form.Controls.Add($barra)
$linea = New-Object Windows.Forms.Panel; $linea.SetBounds(0, 0, 1020, 1); $linea.BackColor = $BORDE; $barra.Controls.Add($linea)
function NuevoBoton($texto, $x, $y, $w, $h, $tipo) {
  $b = New-Object Windows.Forms.Button; $b.Text = $texto; $b.SetBounds($x, $y, $w, $h); $b.FlatStyle = 'Flat'; $b.Font = $fNegrita; $b.Cursor = 'Hand'
  switch ($tipo) {
    'principal' { $b.BackColor = $MARINO; $b.ForeColor = 'White'; $b.FlatAppearance.BorderSize = 0 }
    'verde'     { $b.BackColor = $VERDE; $b.ForeColor = 'White'; $b.FlatAppearance.BorderSize = 0 }
    default     { $b.BackColor = 'White'; $b.ForeColor = $MARINO; $b.FlatAppearance.BorderColor = $MARINO }
  }
  return $b
}
$lblAviso = New-Object Windows.Forms.Label; $lblAviso.SetBounds(20, 16, 480, 42); $lblAviso.ForeColor = $GRIS; $lblAviso.Font = $fChica; $lblAviso.TextAlign = 'MiddleLeft'; $barra.Controls.Add($lblAviso)
$btnAtras = NuevoBoton '‹  Atrás' 560 16 130 42 ''; $barra.Controls.Add($btnAtras)
$btnSig = NuevoBoton 'Siguiente  ›' 705 16 160 42 'principal'; $barra.Controls.Add($btnSig)
$btnCerrar = NuevoBoton 'Cerrar' 880 16 110 42 ''; $barra.Controls.Add($btnCerrar)

# ---------------- ayudantes para escribir en una "hoja" (centro, manual o dentro de una tarjeta)
function Hoja($panel, $ancho) { return @{ p = $panel; y = 14; w = $ancho; x = 14 } }
function Alto($t, $font, $w) { return ([Windows.Forms.TextRenderer]::MeasureText($t, $font, (New-Object Drawing.Size($w, 4000)), [Windows.Forms.TextFormatFlags]::WordBreak)).Height + 4 }
function Etiqueta($h, $t, $font, $color, $sangria = 0) {
  $l = New-Object Windows.Forms.Label; $l.Text = $t; $l.Font = $font; $l.ForeColor = $color; $l.BackColor = [Drawing.Color]::Transparent
  $w = $h.w - $sangria
  $l.Location = New-Object Drawing.Point(($h.x + $sangria), $h.y); $l.MaximumSize = New-Object Drawing.Size($w, 0); $l.AutoSize = $true
  $h.p.Controls.Add($l); $alto = $l.PreferredHeight; if ($l.Height -gt $alto) { $alto = $l.Height }
  $h.y += $alto + 6; return $l
}
function Titulo($h, $t) { [void](Etiqueta $h $t $fTitulo $MARINO); $h.y += 2 }
function Texto($h, $t) { [void](Etiqueta $h $t $fTexto $TEXTO) }
function Nota($h, $t, $color = $null) { if (-not $color) { $color = $GRIS }; [void](Etiqueta $h $t $fChica $color) }
function Fuerte($h, $t, $color = $null) { if (-not $color) { $color = $MARINO }; [void](Etiqueta $h $t $fNegrita $color) }
function Vineta($h, $t, $color = $null) {
  if (-not $color) { $color = $TEXTO }
  $p = New-Object Windows.Forms.Label; $p.Text = '•'; $p.Font = $fNegrita; $p.ForeColor = $DORADO; $p.BackColor = [Drawing.Color]::Transparent; $p.SetBounds($h.x, $h.y, 14, 18); $h.p.Controls.Add($p)
  [void](Etiqueta $h $t $fTexto $color 16); $h.y -= 2
}
function Circulo($h, $n, $color) {
  $c = New-Object Windows.Forms.Label; $c.Text = "$n"; $c.Font = $fNegrita; $c.ForeColor = 'White'; $c.BackColor = $color; $c.TextAlign = 'MiddleCenter'; $c.SetBounds($h.x, $h.y, 24, 24)
  $gp = New-Object Drawing.Drawing2D.GraphicsPath; $gp.AddEllipse(0, 0, 24, 24); $c.Region = New-Object Drawing.Region($gp); $h.p.Controls.Add($c)
}
function Numerado($h, $n, $t, $color = $null) {
  if (-not $color) { $color = $MARINO }
  Circulo $h $n $color; $y0 = $h.y; $h.y += 3
  [void](Etiqueta $h $t $fTexto $TEXTO 34); if ($h.y -lt $y0 + 30) { $h.y = $y0 + 30 }
}
function Semaforo($h, $estado, $nombre, $detalle) {
  $i = New-Object Windows.Forms.Label; $i.Font = $fIcono; $i.TextAlign = 'MiddleCenter'; $i.BackColor = [Drawing.Color]::Transparent; $i.SetBounds($h.x, $h.y, 26, 26)
  switch ($estado) { 'ok' { $i.Text = '✔'; $i.ForeColor = $VERDE } 'mal' { $i.Text = '✖'; $i.ForeColor = $ROJO } 'aviso' { $i.Text = '!'; $i.ForeColor = $AMBAR } default { $i.Text = '…'; $i.ForeColor = $GRIS } }
  $h.p.Controls.Add($i); $y0 = $h.y
  [void](Etiqueta $h $nombre $fNegrita $MARINO 34); $h.y -= 4
  if ($detalle) { [void](Etiqueta $h $detalle $fChica $TEXTO 34) }
  if ($h.y -lt $y0 + 32) { $h.y = $y0 + 32 }; $h.y += 2
}
function Boton($h, $texto, $w, $tipo) { $b = NuevoBoton $texto $h.x $h.y $w 38 $tipo; $h.p.Controls.Add($b); $h.y += 48; return $b }
function Botones($h, $lista) {
  # $lista: @(@(texto, ancho, tipo), ...) en una sola fila. Devuelve los botones.
  $x = $h.x; $res = @()
  foreach ($d in $lista) { $b = NuevoBoton $d[0] $x $h.y $d[1] 38 $d[2]; $h.p.Controls.Add($b); $res += $b; $x += $d[1] + 12 }
  $h.y += 48; return $res
}
function Caja($h, $alto) {
  $t = New-Object Windows.Forms.TextBox; $t.Multiline = $true; $t.ReadOnly = $true; $t.ScrollBars = 'Vertical'; $t.BackColor = 'White'
  $t.Font = New-Object Drawing.Font('Consolas', 9); $t.SetBounds($h.x, $h.y, $h.w, $alto); $h.p.Controls.Add($t); $h.y += $alto + 8; return $t
}
function Barra($h) { $pb = New-Object Windows.Forms.ProgressBar; $pb.Style = 'Marquee'; $pb.SetBounds($h.x, $h.y, $h.w, 8); $pb.Visible = $false; $h.p.Controls.Add($pb); $h.y += 14; return $pb }
function Tarjeta($h, $n, $titulo) {
  # Tarjeta numerada como en el Asignador de Dispersiones. Se cierra con FinTarjeta.
  $c = New-Object Windows.Forms.Panel; $c.BackColor = $TARJETA; $c.BorderStyle = 'FixedSingle'; $c.SetBounds($h.x, $h.y, $h.w, 40); $h.p.Controls.Add($c)
  $t = @{ p = $c; y = 12; w = $h.w - 28; x = 12; padre = $h }
  if ($n) { Circulo $t $n $MARINO; $l = New-Object Windows.Forms.Label; $l.Text = $titulo; $l.Font = $fSub; $l.ForeColor = $MARINO; $l.BackColor = [Drawing.Color]::Transparent; $l.SetBounds(46, 14, $t.w - 40, 22); $c.Controls.Add($l); $t.y = 44 }
  elseif ($titulo) { [void](Etiqueta $t $titulo $fSub $MARINO) }
  return $t
}
function FinTarjeta($t) { $t.p.Height = $t.y + 6; $t.padre.y += $t.p.Height + 12 }
function Limpiar { $centro.Controls.Clear(); $manual.Controls.Clear() }

# ---------------- instructivo de la derecha ("Así lo haces hoy")
function Instructivo($pasosHoy, $conAsistente, $donde) {
  $m = Hoja $manual 322
  $c = New-Object Windows.Forms.Label; $c.Text = 'INSTRUCTIVO'; $c.Font = $fChica; $c.ForeColor = $DORADO; $c.SetBounds(14, 12, 300, 16); $manual.Controls.Add($c); $m.y = 30
  [void](Etiqueta $m 'Así lo haces hoy (a mano)' $fSub $MARINO)
  $o = New-Object Windows.Forms.Panel; $o.BackColor = $DORADO; $o.SetBounds(14, $m.y, 60, 2); $manual.Controls.Add($o); $m.y += 10
  $k = 1; foreach ($p in $pasosHoy) { Numerado $m $k $p $DORADO; $k++ }
  if ($donde) { $m.y += 2; [void](Etiqueta $m 'Dónde lo consultas:' $fNegrita $PETROLEO); foreach ($d in $donde) { [void](Etiqueta $m $d $fChica $TEXTO) } }
  $m.y += 8
  [void](Etiqueta $m 'Con el asistente' $fSub $VERDE)
  $o2 = New-Object Windows.Forms.Panel; $o2.BackColor = $VERDE; $o2.SetBounds(14, $m.y, 60, 2); $manual.Controls.Add($o2); $m.y += 10
  foreach ($p in $conAsistente) { Vineta $m $p }
}

# ---------------- ejecutar el motor en segundo plano (la ventana no se congela)
$timer = New-Object Windows.Forms.Timer; $timer.Interval = 400
$script:proc = $null; $script:log = ''; $script:pos = 0; $script:caja = $null; $script:barraProg = $null; $script:alTerminar = $null; $script:enResumen = $false; $script:resumenTmp = @()
function Ejecutar($accion, $caja, $prog, $alTerminar) {
  $script:log = Join-Path $env:TEMP ('asistente_controles_' + [guid]::NewGuid().ToString('N') + '.log')
  Set-Content -LiteralPath $script:log -Value '' -Encoding UTF8
  $script:pos = 0; $script:caja = $caja; $script:barraProg = $prog; $script:alTerminar = $alTerminar; $script:resumenTmp = @(); $script:enResumen = $false
  $psi = New-Object Diagnostics.ProcessStartInfo; $psi.FileName = 'powershell.exe'
  $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'motor.ps1')`" -Accion $accion -Desarrollo $($script:des) -Mes `"$($script:mes)`" -Log `"$($script:log)`" -Salida `"$(CarpetaSalida)`""
  if ($script:archivosLista) { $psi.Arguments += " -Archivos `"$($script:archivosLista)`"" }
  $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
  $script:corriendo = $true; $prog.Visible = $true; ActualizarBotones
  $script:proc = [Diagnostics.Process]::Start($psi); $timer.Start()
  VerAvance
}
function VerAvance {
  # deja a la vista el cuadro de avance (solo se recorre lo necesario)
  if ($script:caja -and -not $script:caja.IsDisposed) { try { $centro.ScrollControlIntoView($script:caja) } catch {} }
}
function LeerLog {
  try {
    $fs = [IO.File]::Open($script:log, 'Open', 'Read', 'ReadWrite'); [void]$fs.Seek($script:pos, 'Begin')
    $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $nuevo = $sr.ReadToEnd(); $script:pos = $fs.Position; $sr.Close(); $fs.Close()
  } catch { return }
  foreach ($linea in ($nuevo -split "`r?`n")) {
    $linea = $linea.TrimStart([char]0xFEFF); if (-not $linea.Trim()) { continue }
    if ($linea -like '@@REPORTE=*' -or $linea -like '@@MASTER=*' -or $linea -like '@@GENERAL=*' -or $linea -like '@@FIN=*' -or $linea -eq '@@CRM_LISTO') { continue }
    if ($linea -eq '@@RESUMEN_INICIO') { $script:enResumen = $true; continue }
    if ($linea -eq '@@RESUMEN_FIN') { $script:enResumen = $false; $script:resumen = $script:resumenTmp; continue }
    if ($script:enResumen) { $script:resumenTmp += $linea }
    if ($script:caja -and -not $script:caja.IsDisposed) { $script:caja.AppendText($linea + "`r`n") }
  }
}
$timer.Add_Tick({
  LeerLog
  if ($script:proc -and $script:proc.HasExited) {
    $timer.Stop(); Start-Sleep -Milliseconds 200; LeerLog
    $codigo = $script:proc.ExitCode; $script:proc = $null; $script:corriendo = $false
    if ($script:barraProg -and -not $script:barraProg.IsDisposed) { $script:barraProg.Visible = $false }
    if ($script:alTerminar) { & $script:alTerminar $codigo }
    ActualizarBotones
    if ($script:caja -and -not $script:caja.IsDisposed -and $script:caja.Parent) { VerAvance } elseif ($btnSig.Enabled) { $btnSig.Focus() | Out-Null }
  }
})

# ---------------- revisiones
function Esperar($texto) { $lblAviso.Text = $texto; $form.Cursor = 'WaitCursor'; [Windows.Forms.Application]::DoEvents() }
function Listo { $form.Cursor = 'Default'; $lblAviso.Text = '' }
$RED = '\\192.168.16.5\contraloria\'
function RaizContraloria { if (Test-Path -LiteralPath (Join-Path $RED 'SOLICITUDES')) { return $RED }; return $null }
function RevisarEquipo {
  $r = @{}
  & python -c "import pandas, numpy, openpyxl, pyxlsb" 2>$null; $r.python = ($LASTEXITCODE -eq 0)
  $r.raiz = RaizContraloria
  $r.excel = [bool]([type]::GetTypeFromProgID('Excel.Application'))
  $script:equipoOK = ($r.python -and $r.raiz -and $r.excel); return $r
}
function FuentesValidaciones($raiz, [int]$anio) {
  # Carpetas del servidor con las validaciones del año del reporte. Las de Terrenos se llaman «N. COMISIONES <año>».
  $v = Join-Path $raiz 'SOLICITUDES\26. VALIDACION DE COMISIONES'
  $ter = Get-ChildItem -LiteralPath (Join-Path $v '00. COMISIONES TERRENOS') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match "COMISIONES\s+$anio$" } | Select-Object -First 1
  return @(@($(if ($ter) { $ter.FullName } else { Join-Path $v "00. COMISIONES TERRENOS\? COMISIONES $anio" }), 'validaciones', 'Validaciones de Terrenos'),
           @((Join-Path $v "00. COMISIONES UPGRADE\VALIDACION DE COMISIONES $anio"), 'upgrade', 'Validaciones de Upgrade'),
           @((Join-Path $v "00. COMISIONES CASAS PREMIUM\VALIDACION DE COMISIONES $anio"), 'casas', 'Validaciones de Casas Premium'))
}
function NombreLocal($nombre, [int]$anio) { if ($anio -eq 2026 -or $nombre -match "$anio") { return $nombre } else { return "$anio $nombre" } }   # 2026 conserva el nombre de las copias que ya existen
function Archivos($carpeta) { @(Get-ChildItem -LiteralPath $carpeta -Recurse -File -Filter '*.xlsx' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '~$*' }) }
function FamiliaControl([string]$n) {
  # nombre del control sin número inicial ni fecha: «2. Control Habitacional PENINSULA II 09-11-2026» -> «CONTROL HABITACIONAL PENINSULA II»
  $x = [IO.Path]::GetFileNameWithoutExtension($n).ToUpper()
  $x = $x -replace '^\s*\d+\s*[\.\-]\s*', ''
  $x = $x -replace '\d{1,2}\s*[-/\.]\s*\d{1,2}\s*[-/\.]\s*\d{2,4}', ' '
  $x = $x -replace '\b\d{1,2}\s*(DE\s+)?(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|SET|OCT|NOV|DIC)[A-Z]*\.?\s*(DEL?\s+)?(\d{2,4})?\b', ' '
  $x = $x -replace '\b(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|SET|OCT|NOV|DIC)[A-Z]*\.?\s*\d{4}\b', ' '
  $x = $x -replace '\b(ACTUALIZADO|ACTUALIZACION|CORTE)\b', ' '
  return (($x -replace '[\s_\-]+', ' ').Trim())
}
function UltimosControles($archivos, [string]$clave = '') {
  # el más reciente de cada control de la carpeta (habitacional, comercial, uno por etapa…)
  $c = @($archivos | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -like '.xls*' })
  $x = @($c | Where-Object { $_.Name -match '(?i)control' }); if ($x) { $c = $x }
  $x = @($c | Where-Object { $_.Name -notmatch '(?i)inventario|cluster' }); if ($x) { $c = $x }   # catálogos de lotes no son controles
  if ($clave) { $x = @($c | Where-Object { $_.Name.ToUpper().Contains($clave) }); if ($x) { $c = $x } }
  return @($c | Group-Object { FamiliaControl $_.Name } | ForEach-Object { $_.Group | Sort-Object LastWriteTime -Descending | Select-Object -First 1 } | Sort-Object Name)
}
function FilaDes { $script:catalogo | Where-Object { $_.DESARROLLO.Trim().ToUpper() -eq $script:des } | Select-Object -First 1 }
function EnServidor($raiz, $ruta) { return ([string]$ruta -replace '^[A-Za-z]:\\(?=SOLICITUDES)', $RED) }   # rutas viejas guardadas con letra de unidad -> carpeta de red
function CompararConServidor {
  # Compara lo que hay en el servidor contra las copias de la herramienta. Devuelve renglones para semáforos.
  $res = @(); $raiz = RaizContraloria
  $anio = [int]$script:mes.Substring(0, 4)
  $lista = $(if ($raiz) { FuentesValidaciones $raiz $anio } else { FuentesValidaciones '\\192.168.16.5\contraloria\' $anio })
  foreach ($f in $lista) {
    $local = Join-Path $BASE "insumos\$($f[1])"
    $cl = @(Get-ChildItem -LiteralPath $local -Directory -ErrorAction SilentlyContinue)
    if (-not $raiz) { $res += @{ e = $(if ($cl.Count) { 'aviso' } else { 'mal' }); n = $f[2]; d = "Sin conexión al servidor. Copias en la herramienta: $($cl.Count) carpetas." }; continue }
    $src = $f[0]
    $cs = @(Get-ChildItem -LiteralPath $src -Directory -ErrorAction SilentlyContinue)
    $faltan = @(); $nuevos = @()
    foreach ($d in $cs) {
      $ld = Join-Path $local (NombreLocal $d.Name $anio)
      if (-not (Test-Path -LiteralPath $ld)) { $faltan += $d.Name; continue }
      $as = Archivos $d.FullName; $al = Archivos $ld
      $nl = @{}; foreach ($a in $al) { $nl[$a.Name] = $a.LastWriteTime }
      foreach ($a in $as) { if (-not $nl.ContainsKey($a.Name) -or $a.LastWriteTime -gt $nl[$a.Name].AddSeconds(2)) { $nuevos += $d.Name; break } }
    }
    if ($cs.Count -eq 0) { $res += @{ e = 'aviso'; n = $f[2]; d = "No encontré carpetas de $anio en $src" } }
    elseif ($faltan.Count -eq 0 -and $nuevos.Count -eq 0) { $res += @{ e = 'ok'; n = $f[2]; d = "Ya copiaste las $($cs.Count) carpetas del servidor y están al día." } }
    else {
      $corto = { param($lista) if ($lista.Count -gt 3) { "$($lista.Count) carpetas" } else { ($lista | ForEach-Object { ($_ -replace '^\d+\.\s*-?', '') -replace '(?i)validaci[oó]n(es)? de comisiones\s*', '' }) -join ', ' } }
      if ($faltan.Count -eq $cs.Count) { $t = "Todavía no has copiado ninguna. En el servidor hay $($cs.Count) carpetas de $anio." }
      else {
        $t = "En el servidor hay $($cs.Count) carpetas; ya copiaste $($cs.Count - $faltan.Count)."
        if ($faltan) { $t += ' Falta copiar: ' + (& $corto $faltan) + '.' }
        if ($nuevos) { $t += ' Tienen archivos nuevos o cambiados: ' + (& $corto $nuevos) + '.' }
      }
      $res += @{ e = $(if ($cl.Count) { 'aviso' } else { 'mal' }); n = $f[2]; d = $t }
    }
  }
  $fila = FilaDes
  $dl = Join-Path $BASE "insumos\controles\$($script:des)"
  $locales = @(Get-ChildItem -LiteralPath $dl -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -like '.xls*' -and $_.Name -notlike '~$*' })
  $srv = @()
  if ($raiz -and $fila) {
    $sc = EnServidor $raiz $fila.CARPETA_CONTROLES_SERVIDOR
    $srv = UltimosControles (Get-ChildItem -LiteralPath $sc -File -ErrorAction SilentlyContinue) $script:des
  }
  if (-not $srv) { $res += @{ e = $(if ($locales) { 'aviso' } else { 'mal' }); n = "Tu control de $($script:des)"; d = $(if ($locales) { 'No pude revisar el servidor. Copia en la herramienta: ' + (($locales | ForEach-Object { $_.Name }) -join ', ') } else { 'No hay copia del control. Presiona "Copiar ahora".' }) } }
  else {
    $det = @(); $alDia = $true
    foreach ($x in $srv) {
      $l = $locales | Where-Object { $_.Name -eq $x.Name } | Select-Object -First 1
      if (-not $l) { $alDia = $false; $det += ("{0} (servidor, {1:dd/MM/yyyy}): falta copiarlo" -f $x.Name, $x.LastWriteTime) }
      elseif ($x.LastWriteTime -gt $l.LastWriteTime.AddSeconds(2)) { $alDia = $false; $det += ("{0}: en el servidor hay una versión más nueva ({1:dd/MM/yyyy HH:mm})" -f $x.Name, $x.LastWriteTime) }
      else { $det += ("{0} (guardado el {1:dd/MM/yyyy}): copiado y al día" -f $x.Name, $x.LastWriteTime) }
    }
    $res += @{ e = $(if ($alDia) { 'ok' } elseif ($locales) { 'aviso' } else { 'mal' }); n = "Tu control de $($script:des)"; d = ($det -join "`n") }
  }
  return $res
}
function TieneCopias {
  $v = @(Get-ChildItem -LiteralPath (Join-Path $BASE 'insumos\validaciones') -Directory -ErrorAction SilentlyContinue).Count
  $c = @(Get-ChildItem -LiteralPath (Join-Path $BASE "insumos\controles\$($script:des)") -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -like '.xls*' -and $_.Name -notlike '~$*' }).Count
  return ($v -gt 0 -and $c -gt 0)
}
$ARCHIVOS_CRM = @(
  @{ clave = 'LOTES_CONTRATADOS';     titulo = '1. Lotes contratados';    explica = 'Lotes contratados (favorito › Bases para Controles)' },
  @{ clave = 'COMISIONES_ACTIVAS';    titulo = '2. Comisiones activas';    explica = 'Comisiones activas (favorito › Bases para Controles)' },
  @{ clave = 'COMISIONES_LIQUIDADAS'; titulo = '3. Comisiones liquidadas'; explica = 'Comisiones liquidadas (favorito › Bases para Controles)' },
  @{ clave = 'COMISIONES_CANCELADAS'; titulo = '4. Comisiones canceladas'; explica = 'Comisiones canceladas (favorito › Bases para Controles)' })
function InfoCRM {
  $f = Join-Path $CRMDIR 'descargas_crm.json'
  if (-not (Test-Path -LiteralPath $f)) { return [pscustomobject]@{} }
  try { return (Get-Content -LiteralPath $f -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { return [pscustomobject]@{} }
}
function FaltanCRM { $i = InfoCRM; $k = 0; foreach ($a in $ARCHIVOS_CRM) { if (-not $i.($a.clave) -or -not (Test-Path -LiteralPath (Join-Path $CRMDIR ($a.clave + '.pkl')))) { $k++ } }; return $k }
# ---------------- carpeta donde se guardan los resultados (la elige cada especialista; se recuerda en su equipo)
$CFG_SALIDA = Join-Path $env:APPDATA 'AsistenteControlesComisiones\carpeta_resultados.txt'
function CarpetaSalida {
  if (Test-Path -LiteralPath $CFG_SALIDA) { $c = (Get-Content -LiteralPath $CFG_SALIDA -Encoding UTF8 -TotalCount 1); if ($c -and (Test-Path -LiteralPath $c)) { return $c } }
  return (Join-Path $BASEREAL 'reportes')
}
function GuardarCarpetaSalida($c) { New-Item -ItemType Directory -Force -Path (Split-Path -Parent $CFG_SALIDA) | Out-Null; Set-Content -LiteralPath $CFG_SALIDA -Value $c -Encoding UTF8 }


# ---------------- alta y edición de desarrollos desde la ventana (se guarda en DESARROLLOS.csv)
function VistaControl($ruta) {
  if (-not $ruta) { return @('aviso', 'Elige la carpeta donde está tu control.') }
  $raiz = RaizContraloria; $r = $(if ($raiz) { EnServidor $raiz $ruta } else { $ruta })
  if (-not (Test-Path -LiteralPath $r)) { return @('mal', 'No encuentro esa carpeta. Revisa la ruta o tu conexión a la carpeta de Contraloría (\\192.168.16.5\contraloria).') }
  $cl = ''; if ($script:dCampos -and $script:dCampos['des']) { $cl = $script:dCampos['des'].Text.Trim().ToUpper() }
  $el = UltimosControles (Get-ChildItem -LiteralPath $r -File -ErrorAction SilentlyContinue) $cl
  if (-not $el) { return @('mal', 'La carpeta no tiene archivos de Excel. Elige la carpeta donde está tu control vigente.') }
  # revisión rápida de compatibilidad (solo lee los encabezados)
  $estado = 'ok'; $lineas = @()
  $res = @(& python -W ignore (Join-Path $PSScriptRoot 'revisar_control.py') @($el | ForEach-Object { $_.FullName }) 2>$null)
  foreach ($x in $el) {
    $r = $res | Where-Object { $_ -like "*|$($x.Name)|*" } | Select-Object -First 1
    $p = $(if ($r) { $r -split '\|', 3 } else { @('aviso', $x.Name, 'No pude revisar el archivo.') })
    if ($p[0] -eq 'no') { $estado = 'mal' } elseif ($p[0] -eq 'aviso' -and $estado -eq 'ok') { $estado = 'aviso' }
    $lineas += ('{0} ({1:dd/MM/yyyy}): {2}' -f $x.Name, $x.LastWriteTime, $p[2])
  }
  return @($estado, ('Se usará el más reciente de cada control:' + "`n" + ($lineas -join "`n")))
}
function PintarVista($lbl, $res) {
  $lbl.Text = $(switch ($res[0]) { 'ok' { '✔  ' } 'mal' { '✖  ' } default { '!  ' } }) + $res[1]
  $lbl.ForeColor = $(switch ($res[0]) { 'ok' { $VERDE } 'mal' { $ROJO } default { $AMBAR } })
}
function DialogoDesarrollo($fila, $capturar = '') {
  $d = New-Object Windows.Forms.Form
  $d.Text = $(if ($fila) { 'Editar desarrollo' } else { 'Agregar desarrollo' })
  $d.ClientSize = New-Object Drawing.Size(660, 600); $d.StartPosition = 'CenterParent'; $d.FormBorderStyle = 'FixedDialog'; $d.MaximizeBox = $false; $d.MinimizeBox = $false
  $d.BackColor = $FONDO; $d.Font = $fTexto; $d.AutoScroll = $true
  $h = Hoja $d 620; $h.x = 20; $h.y = 16
  Titulo $h $d.Text
  Texto $h 'Llena estos datos una sola vez. Quedan guardados en la herramienta para ti y para el resto del equipo.'
  $script:dCampos = @{}
  function Campo($clave, $titulo, $ayuda, $valor, $ancho, $buscar) {
    Fuerte $h $titulo
    if ($ayuda) { Nota $h $ayuda }
    $tb = New-Object Windows.Forms.TextBox; $tb.Font = $fTexto; $tb.Text = $valor; $tb.SetBounds($h.x, $h.y, $ancho, 26); $d.Controls.Add($tb)
    if ($buscar) { $b = NuevoBoton 'Buscar carpeta…' ($h.x + $ancho + 10) ($h.y - 2) 150 30 ''; $b.Tag = $clave; $d.Controls.Add($b); $script:dCampos[$clave + '_btn'] = $b }
    $h.y += 34; $script:dCampos[$clave] = $tb; return $tb
  }
  $v = { param($c) if ($fila) { $fila.$c } else { '' } }
  $TERRENOS = 'SOLICITUDES\1.1 CONTRALORIA CORPORATIVA\2.-TERRENOS'
  if (-not $fila) {
    Fuerte $h 'Elige la carpeta de tu desarrollo en el servidor'
    Nota $h "Son las carpetas de \\192.168.16.5\contraloria\$TERRENOS. Al elegirla te propongo la clave y la carpeta del control; puedes cambiarlas."
    $cbD = New-Object Windows.Forms.ComboBox; $cbD.DropDownStyle = 'DropDownList'; $cbD.Font = $fTexto; $cbD.SetBounds($h.x, $h.y, 440, 28); $d.Controls.Add($cbD); $h.y += 40
    $raizT = RaizContraloria
    if ($raizT) { Get-ChildItem -LiteralPath (Join-Path $raizT $TERRENOS) -Directory -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object { [void]$cbD.Items.Add($_.Name) } }
    if (-not $cbD.Items.Count) { [void]$cbD.Items.Add('(sin conexión a la carpeta de Contraloría; captura los datos abajo)') }
    $script:dCbD = $cbD
  }
  [void](Campo 'des' '1. Clave del desarrollo' 'Como aparece en el CRM y en los lotes (ejemplos: CDMAGS, CMCQRO, CHPPUE). Se llena solo al elegir la carpeta de arriba; corrígela si hace falta.' (& $v 'DESARROLLO') 200 $false)
  if ($fila) { $script:dCampos['des'].ReadOnly = $true }
  [void](Campo 'resp' '2. Especialista responsable' 'Tu nombre, para que el equipo sepa quién lleva este desarrollo.' (& $v 'RESPONSABLE') 360 $false)
  [void](Campo 'ctl' '3. Carpeta de tu control en el servidor' 'La carpeta de Contraloría (\\192.168.16.5\contraloria) donde guardas tus controles vigentes (habitacional, comercial o uno por etapa). De cada control se toma siempre el más reciente.' (& $v 'CARPETA_CONTROLES_SERVIDOR') 440 $true)
  $script:dVistaCtl = Etiqueta $h ' ' $fChica $GRIS; $script:dVistaCtl.AutoSize = $false; $script:dVistaCtl.Size = New-Object Drawing.Size(600, 76); $h.y += 60
  [void](Campo 'id' '4. Número del residencial en el CRM (opcional)' 'Si no lo sabes, déjalo vacío; se completa después.' (& $v 'ID_RESIDENCIAL_CRM') 120 $false)
  $h.y += 6
  $bG = NuevoBoton 'Guardar' $h.x $h.y 160 40 'principal'; $d.Controls.Add($bG)
  $bC = NuevoBoton 'Cancelar' ($h.x + 172) $h.y 140 40 ''; $d.Controls.Add($bC); $h.y += 52
  $d.ClientSize = New-Object Drawing.Size(660, [Math]::Min(820, $h.y + 10))
  PintarVista $script:dVistaCtl (VistaControl $script:dCampos['ctl'].Text)
  $script:dCampos['ctl'].Add_Leave({ PintarVista $script:dVistaCtl (VistaControl $script:dCampos['ctl'].Text.Trim()) })
  $buscar = {
    $clave = $this.Tag; $tb = $script:dCampos[$clave]
    PintarVista $script:dVistaCtl @('aviso', 'Abriendo la carpeta de Contraloría… en la red puede tardar unos segundos.'); $script:dForm.Cursor = 'WaitCursor'; [Windows.Forms.Application]::DoEvents()
    $fb = New-Object Windows.Forms.FolderBrowserDialog
    $fb.Description = 'Elige, dentro de \\192.168.16.5\contraloria, la carpeta donde está tu control vigente'; $fb.ShowNewFolderButton = $false
    $ini = (EnServidor $RED $tb.Text.Trim()); if (-not $ini -or -not $ini.StartsWith('\\')) { $ini = $RED + 'SOLICITUDES\1.1 CONTRALORIA CORPORATIVA\2.-TERRENOS' }
    $fb.SelectedPath = $ini
    $ok = ($fb.ShowDialog($script:dForm) -eq 'OK')
    if ($ok) { $tb.Text = (EnServidor $RED $fb.SelectedPath) }
    PintarVista $script:dVistaCtl @('aviso', 'Revisando tu control… (solo lee los encabezados; en la red puede tardar unos segundos)'); [Windows.Forms.Application]::DoEvents()
    PintarVista $script:dVistaCtl (VistaControl $tb.Text); $script:dForm.Cursor = 'Default'
  }
  $script:dCampos['ctl_btn'].Add_Click($buscar)
  if (-not $fila) {
    $script:dCbD.Add_SelectedIndexChanged({
      $raiz = RaizContraloria; if (-not $raiz) { return }
      $carpeta = Join-Path (Join-Path $raiz 'SOLICITUDES\1.1 CONTRALORIA CORPORATIVA\2.-TERRENOS') $script:dCbD.SelectedItem
      if (-not (Test-Path -LiteralPath $carpeta)) { return }
      $form.Cursor = 'WaitCursor'; $script:dForm.Cursor = 'WaitCursor'; PintarVista $script:dVistaCtl @('aviso', 'Buscando tu control en la carpeta de la red… puede tardar unos segundos.'); [Windows.Forms.Application]::DoEvents()
      $clave = ([string]$script:dCbD.SelectedItem -split '[\s\-_]+')[0].ToUpper()
      if ($clave -match '^[A-Z0-9]{3,12}$') { $script:dCampos['des'].Text = $clave }
      # control sugerido: la carpeta con el Excel "control" más reciente (hasta 3 niveles, sin respaldos)
      $mejor = $null
      $pila = New-Object System.Collections.Queue; $pila.Enqueue(@($carpeta, 0))
      while ($pila.Count) {
        $it = $pila.Dequeue(); $dir = $it[0]; $niv = $it[1]
        Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -like '.xls*' -and $_.Name -match '(?i)control' } | ForEach-Object { if (-not $mejor -or $_.LastWriteTime -gt $mejor.LastWriteTime) { $mejor = $_ } }
        if ($niv -lt 3) { Get-ChildItem -LiteralPath $dir -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -notmatch '(?i)respaldo|anterior|historic|old|reporte|bkp|backup' } | ForEach-Object { $pila.Enqueue(@($_.FullName, $niv + 1)) } }
      }
      if ($mejor) { $script:dCampos['ctl'].Text = $mejor.DirectoryName -replace [regex]::Escape($raiz.TrimEnd('\')), '\\192.168.16.5\contraloria' } else { $script:dCampos['ctl'].Text = $carpeta -replace [regex]::Escape($raiz.TrimEnd('\')), '\\192.168.16.5\contraloria' }
      PintarVista $script:dVistaCtl (VistaControl $script:dCampos['ctl'].Text)
          $form.Cursor = 'Default'; $script:dForm.Cursor = 'Default'
    })
  }
  $bC.Add_Click({ $script:dForm.DialogResult = 'Cancel'; $script:dForm.Close() })
  $bG.Add_Click({
    $clave = $script:dCampos['des'].Text.Trim().ToUpper()
    $ctl = (EnServidor $RED $script:dCampos['ctl'].Text.Trim()).TrimEnd('\')
    $id = $script:dCampos['id'].Text.Trim(); $resp = $script:dCampos['resp'].Text.Trim()
    $err = @()
    if ($clave -notmatch '^[A-Z0-9]{3,12}$') { $err += '• La clave del desarrollo debe tener de 3 a 12 letras o números, sin espacios (ejemplo: CPCQRO).' }
    if (-not $script:dEditando -and ($script:catalogo | Where-Object { $_.DESARROLLO.Trim().ToUpper() -eq $clave })) { $err += "• $clave ya está dado de alta. Usa «Editar este desarrollo»." }
    if (-not $resp) { $err += '• Escribe el nombre del especialista responsable.' }
    $vc = VistaControl $ctl
    if ($vc[0] -eq 'mal') { $err += '• El control de esa carpeta no se puede usar todavía: ' + ($vc[1] -replace "`n", ' ') }
    if ($id -and $id -notmatch '^\d+$') { $err += '• El número del residencial solo lleva números.' }
    if ($err) { [void][Windows.Forms.MessageBox]::Show(($err -join "`n"), 'Falta completar', 'OK', 'Warning'); return }
    $nueva = [pscustomobject][ordered]@{ DESARROLLO = $clave; ID_RESIDENCIAL_CRM = $id; CARPETA_CONTROLES_SERVIDOR = $ctl; RESPONSABLE = $resp }
    $resto = @($script:catalogo | Where-Object { $_.DESARROLLO.Trim().ToUpper() -ne $clave } | ForEach-Object { [pscustomobject][ordered]@{ DESARROLLO = $_.DESARROLLO; ID_RESIDENCIAL_CRM = $_.ID_RESIDENCIAL_CRM; CARPETA_CONTROLES_SERVIDOR = (EnServidor $RED $_.CARPETA_CONTROLES_SERVIDOR); RESPONSABLE = $_.RESPONSABLE } })
    try { @($resto + $nueva) | Sort-Object DESARROLLO | Export-Csv -LiteralPath (Join-Path $BASE 'DESARROLLOS.csv') -NoTypeInformation -Encoding UTF8 -ErrorAction Stop }
    catch { [void][Windows.Forms.MessageBox]::Show('No pude guardar. Si tienes abierto DESARROLLOS.csv en Excel, ciérralo e intenta de nuevo.', 'No se guardó', 'OK', 'Error'); return }
    CargarCatalogo; $script:des = $clave
    $script:dForm.DialogResult = 'OK'; $script:dForm.Close()
  })
  $script:dForm = $d; $script:dEditando = [bool]$fila
  if ($capturar) {
    $d.Opacity = 0; $d.ShowInTaskbar = $false; $d.Show(); [Windows.Forms.Application]::DoEvents()
    $bmp = New-Object Drawing.Bitmap($d.Width, $d.Height); $d.DrawToBitmap($bmp, (New-Object Drawing.Rectangle(0, 0, $d.Width, $d.Height))); $bmp.Save($capturar, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose(); $d.Close(); return $false
  }
  return ($d.ShowDialog($form) -eq 'OK')
}

# ---------------- pantallas
function Pantalla0 {
  $h = Hoja $centro 575
  Titulo $h '¡Hola! Vamos a armar tu reporte del mes'
  Texto $h 'Este asistente te lleva paso a paso para generar el master de comisiones y el reporte mensual de contratados y comisiones pagadas por sede. En cada paso te explico qué se hace, de dónde sale la información y qué debes ver.'
  Texto $h 'A la derecha tienes un instructivo con la forma en que lo haces hoy a mano, para que reconozcas cada paso.'
  $h.y += 4
  $t = Tarjeta $h 1 '¿De qué desarrollo es el reporte?'
  $cb = New-Object Windows.Forms.ComboBox; $cb.DropDownStyle = 'DropDownList'; $cb.Font = $fTexto; $cb.SetBounds($t.x, $t.y, 330, 28)
  foreach ($c in $script:catalogo) { [void]$cb.Items.Add(('{0}   ·   responsable: {1}' -f $c.DESARROLLO.Trim().ToUpper(), $c.RESPONSABLE)) }
  $idx = 0; for ($k = 0; $k -lt $script:catalogo.Count; $k++) { if ($script:catalogo[$k].DESARROLLO.Trim().ToUpper() -eq $script:des) { $idx = $k } }
  if ($cb.Items.Count) { $cb.SelectedIndex = $idx; $script:des = $script:catalogo[$idx].DESARROLLO.Trim().ToUpper() }
  $cb.Add_SelectedIndexChanged({ $script:des = $script:catalogo[$this.SelectedIndex].DESARROLLO.Trim().ToUpper(); ActualizarBotones })
  $t.p.Controls.Add($cb); $t.y += 38
  if ($script:catalogo.Count -eq 0) { Nota $t 'Todavía no hay desarrollos dados de alta. Presiona «Agregar desarrollo».' $AMBAR }
  $bA = NuevoBoton '+  Agregar desarrollo' $t.x $t.y 200 34 'principal'; $t.p.Controls.Add($bA)
  $bE = NuevoBoton 'Editar este desarrollo' ($t.x + 212) $t.y 200 34 ''; $t.p.Controls.Add($bE); $t.y += 44
  $bE.Enabled = ($script:catalogo.Count -gt 0)
  $bA.Add_Click({ if (DialogoDesarrollo $null) { Mostrar 0 } })
  $bE.Add_Click({ $f = FilaDes; if ($f -and (DialogoDesarrollo $f)) { Mostrar 0 } })
  Nota $t '¿No aparece tu desarrollo? Presiona «Agregar desarrollo»: eliges la carpeta de tu control en \\192.168.16.5\contraloria y queda guardado para todo el equipo.'
  FinTarjeta $t
  $t = Tarjeta $h 2 '¿De qué mes es el reporte?'
  $dp = New-Object Windows.Forms.DateTimePicker; $dp.Format = 'Custom'; $dp.CustomFormat = 'MMMM yyyy'; $dp.ShowUpDown = $true; $dp.Font = $fTexto; $dp.SetBounds($t.x, $t.y, 220, 28)
  if ($script:mes) { $dp.Value = [datetime]::ParseExact($script:mes + '-01', 'yyyy-MM-dd', $null) } else { $dp.Value = (Get-Date).AddMonths(-1) }
  $script:mes = $dp.Value.ToString('yyyy-MM'); $script:mesTexto = "$($MESES[$dp.Value.Month - 1]) $($dp.Value.Year)"
  $dp.Add_ValueChanged({ $script:mes = $this.Value.ToString('yyyy-MM'); $script:mesTexto = "$($MESES[$this.Value.Month - 1]) $($this.Value.Year)"; ActualizarBotones })
  $t.p.Controls.Add($dp); $t.y += 38
  Nota $t 'El reporte es a mes vencido: el de un mes se entrega a más tardar el día 9 del mes siguiente.'
  FinTarjeta $t
  $t = Tarjeta $h 3 '¿Qué vas a hacer en este asistente?'
  Numerado $t 1 'Revisar que tu equipo tenga lo necesario.'
  Numerado $t 2 'Copiar de la carpeta de Contraloría las validaciones del mes y tu control. Te digo qué ya copiaste y qué falta.'
  Numerado $t 3 'Bajar las 4 bases del CRM con el favorito y seleccionarlas.'
  Numerado $t 4 'Generar el reporte del mes y el master.'
  Numerado $t 5 'Revisar los resultados: qué cuadra y qué no.'
  Nota $t 'Tiempo aproximado: 15 minutos la primera vez; después, de 3 a 5 minutos.'
  FinTarjeta $t
  Instructivo @(
    'Revisas en ciertas fechas el archivo de Solicitudes de ventanilla y das de alta los lotes nuevos en tu control (cliente, plazos, referencia, comisionistas).',
    'En reubicaciones buscas en Canceladas del CRM a los comisionistas de la venta original.',
    'Al cierre del mes descargas del CRM los Lotes contratados y cuadras tu control con BUSCARV (VERDADERO/FALSO).',
    'Cuando Comisiones (Víctor) avisa, pasas a tu control las comisiones pagadas, archivo por archivo.',
    'Copias tu control, armas las tablas dinámicas de CONTRATADOS y COMISIONES y entregas el reporte a más tardar el día 9.') @(
    'Los pasos 1 y 2 (altas desde Solicitudes y reubicaciones) siguen igual por ahora.',
    'Los pasos 3, 4 y 5 los hace el asistente en minutos y te dice qué no cuadra.') @(
    'Tus carpetas de trabajo en tu escritorio (por mes y por desarrollo)', '\\192.168.16.5\contraloria\SOLICITUDES 2021\SOLICITUDES 2026 (Solicitudes)', 'CRM Terrenos nuevo (crmterrenos.gphsis.com)')
}
function Pantalla1 {
  $h = Hoja $centro 575
  Titulo $h 'Paso 1 · Revisemos tu equipo'
  Texto $h 'Antes de empezar reviso tres cosas de tu computadora. Solo toma unos segundos.'
  Esperar 'Revisando tu equipo…'; $r = RevisarEquipo; Listo
  $t = Tarjeta $h $null ''
  $t.y = 12
  if ($r.python) { Semaforo $t 'ok' 'Programa de cálculo (Python)' 'Instalado y listo. Es el que lee los archivos y hace las cuentas.' } else { Semaforo $t 'mal' 'Programa de cálculo (Python)' 'Falta Python o alguna de sus librerías (pandas, numpy, openpyxl, pyxlsb). Pide apoyo a Gael Núñez (Control Interno).' }
  if ($r.raiz) { Semaforo $t 'ok' 'Carpeta de Contraloría' "La encontré en $($r.raiz). De ahí se copian las validaciones y tu control." } else { Semaforo $t 'mal' 'Carpeta de Contraloría' 'No la encuentro (\\192.168.16.5\contraloria). Revisa que estés conectado a la red de la oficina o a la VPN y presiona "Revisar de nuevo".' }
  if ($r.excel) { Semaforo $t 'ok' 'Excel' 'Instalado. Se usa para crear las tablas dinámicas con tu formato.' } else { Semaforo $t 'mal' 'Excel' 'No encontré Excel de escritorio en este equipo.' }
  FinTarjeta $t
  if ($script:equipoOK) { Fuerte $h '✔  Todo listo. Presiona "Siguiente".' $VERDE }
  else { $b = Boton $h 'Revisar de nuevo' 190 'principal'; $b.Add_Click({ Mostrar 1 }) }
  Instructivo @(
    'Trabajas en tu escritorio, en tus propias carpetas por mes (enero a septiembre y años anteriores).',
    'Nunca tocas el archivo original de Comisiones: haces una copia y trabajas sobre ella.') @(
    'Hace lo mismo que tú: trabaja sobre copias dentro de su propia carpeta (insumos).',
    'Antes de empezar revisa que tengas acceso a la carpeta de Contraloría (\\192.168.16.5\contraloria) y lo necesario para calcular.') $null
}
function Pantalla2 {
  $h = Hoja $centro 575
  Titulo $h 'Paso 2 · Copias de la carpeta de Contraloría'
  Texto $h 'Aquí revisamos si ya tienes copia de lo que se necesita de la carpeta de Contraloría y si está al día contra el servidor. Si algo falta o cambió, presiona "Copiar ahora".'
  Fuerte $h 'Antes de copiar, espera el correo de Víctor (Comisiones) que avisa que las validaciones del mes ya están en la carpeta.' $AMBAR
  Esperar 'Revisando qué ya copiaste y comparándolo contra el servidor…'
  $filas = CompararConServidor; Listo
  $t = Tarjeta $h $null '¿Qué ya copiaste?'
  foreach ($r in $filas) { Semaforo $t $r.e $r.n $r.d }
  FinTarjeta $t
  $bs = Botones $h @(@('Copiar ahora', 170, 'principal'), @('Volver a revisar', 170, ''))
  $script:b1 = $bs[0]; $script:b2 = $bs[1]; $script:pbP = Barra $h; $script:cajaP = Caja $h 150
  $script:b2.Add_Click({ Mostrar 2 })
  $script:b1.Add_Click({
    $script:cajaP.Clear(); $script:b1.Enabled = $false; $script:b2.Enabled = $false
    Ejecutar 'copiar' $script:cajaP $script:pbP { param($c) if ($c -eq 0) { $script:cajaP.AppendText("`r`n✔ Copia terminada. Presiona `"Volver a revisar`" para ver todo en verde, o `"Siguiente`".`r`n") } else { $script:cajaP.AppendText("`r`n✖ No se pudo terminar. Lee el mensaje de arriba.`r`n") }; $script:b1.Enabled = $true; $script:b2.Enabled = $true }
  })
  Nota $h 'Las copias quedan en la carpeta insumos de la herramienta. No se modifica nada en el servidor.'
  Instructivo @(
    'Esperas el correo de Víctor: "ya están las validaciones del mes en la carpeta".',
    'Entras a \\192.168.16.5\contraloria\SOLICITUDES\26. VALIDACION DE COMISIONES y abres la carpeta del mes (Terrenos, Upgrade, Casas Premium).',
    'Copias los archivos a tu escritorio (el concentrado original no se toca) y abres uno por uno.',
    'Tu control está en tu escritorio y en la carpeta de tu desarrollo: \\192.168.16.5\contraloria\SOLICITUDES\1.1 CONTRALORIA CORPORATIVA\2.-TERRENOS\<desarrollo>.') @(
    'Copia todas las carpetas del año del reporte de un jalón, solo las que cambiaron.',
    'Toma el control más reciente del servidor (habitacional y comercial).',
    'Te dice en verde lo que ya está al día y en amarillo lo que falta o cambió.') @(
    '\\192.168.16.5\contraloria\SOLICITUDES\26. VALIDACION DE COMISIONES\00. COMISIONES TERRENOS\7. COMISIONES 2026', '…\00. COMISIONES UPGRADE y …\00. COMISIONES CASAS PREMIUM')
}
function Pantalla3 {
  $h = Hoja $centro 575
  Titulo $h 'Paso 3 · Descargas del CRM'
  Texto $h 'Se usan 4 bases del CRM Terrenos nuevo (crmterrenos.gphsis.com): Activas, Liquidadas, Canceladas y Lotes contratados. Se bajan juntas con el favorito «Descargas CRM (v6)». Traen todos los desarrollos: la herramienta toma solo el tuyo, así que con una descarga al mes te sirven para todos tus desarrollos.'
  $ini = ([datetime]::ParseExact($script:mes + '-01', 'yyyy-MM-dd', $null)).AddMonths(-6); $fin = Get-Date
  $t = Tarjeta $h 1 'Descarga las 4 bases'
  Numerado $t 1 'Presiona "Abrir el CRM" e inicia sesión con tu usuario.'
  Numerado $t 2 'Da clic en el favorito «Descargas CRM (v6)» de tu barra de favoritos y elige «Comisiones › Bases para Controles».'
  Numerado $t 3 ("Deja marcadas las 4 bases. En Lotes contratados revisa que diga del {0:dd/MM/yyyy} al {1:dd/MM/yyyy} y presiona Descargar (tarda de 5 a 10 minutos; no cierres la pestaña)." -f $ini, $fin)
  Nota $t '   ¿Por qué desde esa fecha? El CRM filtra Lotes contratados por fecha de apartado y un contrato se firma hasta meses después del apartado. Así no se pierde ningún contrato del mes.'
  Nota $t '   Si Chrome pregunta si permites descargar varios archivos, elige «Permitir». ¿No tienes el favorito? Pídelo a Contraloría (archivo «Instalar Descargas CRM (v6)»).'
  Nota $t 'Los 4 archivos quedan en tu carpeta Descargas. No les cambies nada: el asistente los reconoce por sus columnas. También sirven los Excel del botón de exportar del CRM nuevo.'
  $b1 = NuevoBoton 'Abrir el CRM' $t.x $t.y 170 36 ''; $b1.Add_Click({ Start-Process 'https://crmterrenos.gphsis.com/' }); $t.p.Controls.Add($b1); $t.y += 46
  FinTarjeta $t
  $t = Tarjeta $h 2 'Selecciónalos aquí'
  Texto $t 'Presiona "Seleccionar archivos" y elige los 4 (márcalos juntos con la tecla Ctrl). Reviso que sean los reportes correctos y que traigan tu desarrollo; los archivos grandes tardan hasta un minuto en leerse.'
  $script:bSel = NuevoBoton 'Seleccionar archivos' $t.x $t.y 210 36 'principal'; $t.p.Controls.Add($script:bSel); $t.y += 46
  $script:pbC = New-Object Windows.Forms.ProgressBar; $script:pbC.Style = 'Marquee'; $script:pbC.SetBounds($t.x, $t.y, $t.w - 30, 8); $script:pbC.Visible = $false; $t.p.Controls.Add($script:pbC); $t.y += 14
  $script:cajaC = New-Object Windows.Forms.TextBox; $script:cajaC.Multiline = $true; $script:cajaC.ReadOnly = $true; $script:cajaC.ScrollBars = 'Vertical'; $script:cajaC.Font = $fChica; $script:cajaC.BackColor = 'White'
  $script:cajaC.SetBounds($t.x, $t.y, $t.w - 30, 90); $t.p.Controls.Add($script:cajaC); $t.y += 98
  $script:bSel.Add_Click({
    $dlg = New-Object Windows.Forms.OpenFileDialog; $dlg.Title = 'Elige los 4 reportes que bajaste del CRM'; $dlg.Multiselect = $true
    $dlg.Filter = 'Descargas del CRM (*.xlsx;*.csv)|*.xlsx;*.csv'; $dlg.InitialDirectory = (Join-Path $env:USERPROFILE 'Downloads')
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $script:archivosLista = Join-Path $env:TEMP ('asistente_crm_' + [guid]::NewGuid().ToString('N') + '.txt')
    [IO.File]::WriteAllLines($script:archivosLista, [string[]]$dlg.FileNames, (New-Object Text.UTF8Encoding($false)))
    $script:cajaC.Clear(); $script:bSel.Enabled = $false
    Ejecutar 'importar' $script:cajaC $script:pbC { param($c) $script:archivosLista = ''; Mostrar 3 }
  })
  FinTarjeta $t
  $t = Tarjeta $h 3 '¿Qué ya tienes?'
  $info = InfoCRM
  foreach ($a in $ARCHIVOS_CRM) {
    $x = $info.($a.clave)
    if (-not $x -or -not (Test-Path -LiteralPath (Join-Path $CRMDIR ($a.clave + '.pkl')))) { Semaforo $t 'mal' $a.titulo "$($a.explica). Falta."; continue }
    $fecha = [datetime]::ParseExact($x.descargado, 'yyyy-MM-dd HH:mm', $null); $dias = ((Get-Date) - $fecha).TotalDays
    $n = 0; if ($x.desarrollos.PSObject.Properties[$script:des]) { $n = [int]$x.desarrollos.($script:des) }
    $txt = ('{0}. Descargado el {1:dd/MM/yyyy HH:mm}: {2:N0} filas en total, {3:N0} de {4}.' -f $a.explica, $fecha, [int]$x.filas, $n, $script:des)
    $finMes = ([datetime]::ParseExact($script:mes + '-01', 'yyyy-MM-dd', $null)).AddMonths(1)
    if ($a.clave -eq 'LOTES_CONTRATADOS' -and $fecha -lt $finMes) { Semaforo $t 'aviso' $a.titulo ($txt + " Se descargó antes de terminar $($script:mesTexto): descárgalo de nuevo.") }
    elseif ($dias -gt 7) { Semaforo $t 'aviso' $a.titulo ($txt + ' Tiene más de 7 días; conviene descargarlo de nuevo.') }
    elseif ($n -eq 0 -and $a.clave -ne 'LOTES_CONTRATADOS') { Semaforo $t 'aviso' $a.titulo ($txt + ' No trae ventas de tu desarrollo; vuelve a bajarlo con el favorito (Bases para Controles).') }
    else { Semaforo $t 'ok' $a.titulo $txt }
  }
  FinTarjeta $t
  Instructivo @(
    'Entras al CRM › Reportes y descargas los Lotes contratados del mes.',
    'Para cada lote con dudas lo buscas en el CRM: Activas, Liquidadas o Canceladas (reubicaciones).',
    'Abres Documentación del lote para ver la corrida y la fecha de contrato.',
    'Cuadras tu control contra la descarga con BUSCARV y corriges lo que sale FALSO.') @(
    'Bajas las 4 bases juntas con el favorito Descargas CRM (v6) una vez al mes, en lugar de buscar lote por lote.',
    'Sirven para todos tus desarrollos: la herramienta filtra cada uno.',
    'El asistente reconoce cada archivo por sus columnas y te avisa si es viejo o no trae tu desarrollo.',
    'La revisión de Documentación (corrida y fecha del contrato) sigue igual.') @('CRM Terrenos nuevo: crmterrenos.gphsis.com')
}
function Pantalla4 {
  $h = Hoja $centro 575
  Titulo $h 'Paso 4 · Generar'
  Texto $h 'Ahora sí, a generar. Puedes hacer uno o los dos; cada botón te avisa cuando termina.'
  Fuerte $h 'Mientras trabaja: no cierres esta ventana y no toques Excel (se abre y se cierra solo, en segundo plano).' $AMBAR
  $t = Tarjeta $h $null '¿Dónde guardo tus archivos?'
  $script:lblSalida = Etiqueta $t (CarpetaSalida) $fNegrita $AZUL
  Nota $t 'Aquí quedan el reporte y el master (además de una copia dentro de la herramienta). Puedes elegir cualquier carpeta de tu equipo; se recuerda para la próxima vez.'
  $bc = NuevoBoton 'Cambiar carpeta' $t.x $t.y 170 34 ''; $t.p.Controls.Add($bc); $t.y += 44
  $bc.Add_Click({
    $fb = New-Object Windows.Forms.FolderBrowserDialog; $fb.Description = 'Elige la carpeta donde quieres guardar tus reportes y masters'; $fb.SelectedPath = (CarpetaSalida); $fb.ShowNewFolderButton = $true
    if ($fb.ShowDialog() -eq 'OK') { GuardarCarpetaSalida $fb.SelectedPath; Mostrar 4 }
  })
  FinTarjeta $t
  $t = Tarjeta $h 'A' "Reporte mensual de $($script:mesTexto)"
  Texto $t 'Arma tus tablas dinámicas de CONTRATADOS y COMISIONES por sede, habitacional y comercial, con tu formato. Los contratados salen de tu control (Fecha Contratación Sistema, Estatus 15) y las comisiones de las validaciones; además te dice, lote por lote, qué comisión no cuadra con tu control.'
  Nota $t 'Tarda de 2 a 3 minutos.'
  $script:b1 = NuevoBoton 'Generar reporte' $t.x $t.y 190 36 'principal'; $t.p.Controls.Add($script:b1); $t.y += 46
  FinTarjeta $t
  $t = Tarjeta $h 'B' "Master de $($script:des)"
  Texto $t 'Una fila por venta (incluidas las canceladas) con comisión total, pagada y pendiente; todos los pagos desde 2019 y la comparación contra el CRM. Es el control de tu desarrollo.'
  Nota $t 'La primera vez tarda varios minutos; después, menos.'
  $script:b2 = NuevoBoton 'Generar master' $t.x $t.y 190 36 ''; $t.p.Controls.Add($script:b2); $t.y += 46
  FinTarjeta $t
  $script:pbP = Barra $h; $script:cajaP = Caja $h 120
  $script:fin = { param($c) if ($c -eq 0) { $script:cajaP.AppendText("`r`n✔ Terminado. Presiona `"Siguiente`" para ver los resultados.`r`n") } else { $script:cajaP.AppendText("`r`n✖ Hubo un problema. Toma una captura de esta ventana y compártela con Gael Núñez (Control Interno).`r`n") }; $script:b1.Enabled = $true; $script:b2.Enabled = $true }
  $script:b1.Add_Click({ $script:cajaP.Clear(); $script:b1.Enabled = $false; $script:b2.Enabled = $false; Ejecutar 'reporte' $script:cajaP $script:pbP $script:fin })
  $script:b2.Add_Click({ $script:cajaP.Clear(); $script:b1.Enabled = $false; $script:b2.Enabled = $false; Ejecutar 'master' $script:cajaP $script:pbP $script:fin })
  Instructivo @(
    'Abres cada archivo de pago; si no trae tu desarrollo, lo saltas.',
    'Filtras tu desarrollo y haces una tabla dinámica por referencia.',
    'En tu control insertas una columna con el nombre del archivo y haces BUSCARV por referencia.',
    'Copias y pegas como valores, y revisas que el total de la columna sea igual al de la tabla.',
    'Repites con cada archivo y cada desarrollo.',
    'Copias tu control, filtras el mes y armas las tablas de CONTRATADOS (habitacional + comercial) y COMISIONES.') @(
    'Lee todos los archivos de pago del mes de un jalón y suma por lote y sede.',
    'No cuenta dos veces un archivo repetido entre carpetas.',
    'Arma las tablas dinámicas con tu formato en 2 a 3 minutos.') $null
}
function Pantalla5 {
  $h = Hoja $centro 575
  Titulo $h 'Paso 5 · Resultados'
  $sal = CarpetaSalida
  $script:rutaRep = Join-Path $sal ('REPORTE MENSUAL {0} {1}.xlsx' -f $script:des, $script:mesTexto)
  if (-not (Test-Path -LiteralPath $script:rutaRep)) { $script:rutaRep = Join-Path $BASEREAL ('reportes\REPORTE MENSUAL {0} {1}.xlsx' -f $script:des, $script:mesTexto) }
  $repL = Join-Path $BASE ('reportes\REPORTE MENSUAL {0} {1}.xlsx' -f $script:des, $script:mesTexto)
  $script:rutaMas = Join-Path $sal ('Master_Comisiones_{0}_prototipo.xlsx' -f $script:des)
  if (-not (Test-Path -LiteralPath $script:rutaMas)) { $script:rutaMas = Join-Path $BASEREAL ('Master_Comisiones_{0}_prototipo.xlsx' -f $script:des) }
  $masL = Join-Path $BASE ('Master_Comisiones_{0}_prototipo.xlsx' -f $script:des)
  $t = Tarjeta $h $null 'Lo que se generó'
  if (Test-Path -LiteralPath $repL) { Semaforo $t 'ok' "Reporte mensual de $($script:mesTexto)" ('Guardado el {0:dd/MM/yyyy HH:mm} en {1}' -f (Get-Item -LiteralPath $repL).LastWriteTime, (Split-Path -Parent $script:rutaRep)) } else { Semaforo $t 'aviso' "Reporte mensual de $($script:mesTexto)" 'Todavía no se genera. Regresa al paso anterior.' }
  if (Test-Path -LiteralPath $masL) { Semaforo $t 'ok' "Master de $($script:des)" ('Actualizado el {0:dd/MM/yyyy HH:mm}.' -f (Get-Item -LiteralPath $masL).LastWriteTime) } else { Semaforo $t 'aviso' "Master de $($script:des)" 'Todavía no se genera.' }
  FinTarjeta $t
  $lista = @(); if (Test-Path -LiteralPath $repL) { $lista += , @('Abrir reporte', 130, 'principal') }; if (Test-Path -LiteralPath $masL) { $lista += , @('Abrir master', 120, '') }; $lista += , @('Abrir carpeta', 120, '')
  $bs = Botones $h $lista; $k = 0
  if (Test-Path -LiteralPath $repL) { $bs[$k].Add_Click({ Invoke-Item -LiteralPath $script:rutaRep }); $k++ }
  if (Test-Path -LiteralPath $masL) { $bs[$k].Add_Click({ Invoke-Item -LiteralPath $script:rutaMas }); $k++ }
  $bs[$k].Add_Click({ Invoke-Item -LiteralPath (CarpetaSalida) })
  if ($script:resumen.Count) { Fuerte $h 'Resumen del reporte:'; $c = Caja $h 110; $c.Text = ($script:resumen -join "`r`n") }
  $t = Tarjeta $h $null '¿Qué revisar en el reporte?'
  Numerado $t 1 'Hojas CONTRATADOS y COMISIONES: tu reporte por sede, habitacional y comercial. Revisa que los totales sean los que esperas.'
  Numerado $t 2 'Hoja DETALLE COMISIONES: filtra RESULTADO distinto de CUADRA. Es la lista exacta de lotes cuyo pago no está igual en tu control.'
  Numerado $t 3 'Hoja DETALLE CONTRATADOS: filtra RESULTADO distinto de EN AMBOS (contratos de tu control que no están en el CRM, o al revés).'
  FinTarjeta $t
  Fuerte $h 'Si todo cuadra, ya puedes entregar el reporte. Si algo no cuadra, corrígelo en tu control o avisa a Comisiones, y vuelve a generar.' $VERDE
  Instructivo @(
    'Revisas a ojo que el total de cada columna de pago sea igual al de su archivo.',
    'Comparas los contratados del mes contra la descarga de Lotes contratados.',
    'Si hay saldo negativo, revisas el % de comisión (6%, 8%, 7% con empresa, 13% USA).',
    'Entregas el reporte a más tardar el día 9.') @(
    'Te dice exactamente qué lote no cuadra y por qué (no está en tu control, no está en las validaciones o el monto es distinto).',
    'El master marca las ventas con pago MAYOR o MENOR que el CRM para revisar el %.',
    'Tú revisas solo las diferencias y entregas.') $null
}

# ---------------- navegación
function PuedeAvanzar {
  switch ($script:paso) {
    0 { return [bool]$script:des }
    1 { return $script:equipoOK }
    2 { return (TieneCopias) }
    3 { return ((FaltanCRM) -eq 0) }
    default { return $true }
  }
}
function ActualizarBotones {
  $btnAtras.Enabled = (-not $script:corriendo) -and $script:paso -gt 0
  $btnCerrar.Enabled = -not $script:corriendo
  $ok = PuedeAvanzar
  $btnSig.Visible = $script:paso -lt ($PASOS.Count - 1)
  $btnSig.Enabled = (-not $script:corriendo) -and $ok
  if ($btnSig.Enabled) { $btnSig.BackColor = $MARINO; $btnSig.ForeColor = 'White' } else { $btnSig.BackColor = [Drawing.Color]::FromArgb(200, 207, 215); $btnSig.ForeColor = [Drawing.Color]::FromArgb(110, 120, 130) }
  $lblDes.Text = $(if ($script:des) { "$($script:des)  ·  $($script:mesTexto)" } else { '' })
  if ($script:corriendo) { $lblAviso.Text = 'Trabajando… espera a que termine. No cierres la ventana.' }
  elseif (-not $ok) { $lblAviso.Text = @('Elige el desarrollo.', 'Resuelve lo marcado en rojo para continuar.', 'Presiona "Copiar ahora" para tener las copias de Contraloría.', 'Faltan archivos del CRM para continuar.')[[Math]::Min($script:paso, 3)] }
  else { $lblAviso.Text = '' }
  for ($i = 0; $i -lt $etiquetasPasos.Count; $i++) {
    $e = $etiquetasPasos[$i]
    if ($i -eq $script:paso) { $e.Text = "   $($i + 1)   $($PASOS[$i])"; $e.BackColor = $PETROLEO; $e.ForeColor = 'White'; $e.Font = $fNegrita }
    elseif ($i -lt $script:paso) { $e.Text = "   ✔   $($PASOS[$i])"; $e.BackColor = $MARINO; $e.ForeColor = $DORADO; $e.Font = $fTexto }
    else { $e.Text = "   $($i + 1)   $($PASOS[$i])"; $e.BackColor = $MARINO; $e.ForeColor = [Drawing.Color]::FromArgb(160, 176, 192); $e.Font = $fTexto }
  }
}
function Mostrar($i) {
  # primero se regresa el scroll arriba: si se arma la pantalla con el panel desplazado, todo queda recorrido y con un hueco en blanco arriba
  $centro.AutoScrollPosition = New-Object Drawing.Point(0, 0); $manual.AutoScrollPosition = New-Object Drawing.Point(0, 0)
  $script:paso = $i; $centro.SuspendLayout(); $manual.SuspendLayout(); Limpiar
  switch ($i) { 0 { Pantalla0 } 1 { Pantalla1 } 2 { Pantalla2 } 3 { Pantalla3 } 4 { Pantalla4 } 5 { Pantalla5 } }
  $centro.ResumeLayout(); $manual.ResumeLayout()
  $centro.AutoScrollPosition = New-Object Drawing.Point(0, 0); $manual.AutoScrollPosition = New-Object Drawing.Point(0, 0)
  ActualizarBotones
}
$btnSig.Add_Click({ if (PuedeAvanzar) { Mostrar ($script:paso + 1) } })
$btnAtras.Add_Click({ Mostrar ($script:paso - 1) })
$btnCerrar.Add_Click({ $form.Close() })
$form.Add_FormClosing({ param($s, $e) if ($script:corriendo) { [void][Windows.Forms.MessageBox]::Show('Espera a que termine el proceso antes de cerrar.', 'Trabajando', 'OK', 'Information'); $e.Cancel = $true } })
$form.Add_FormClosed({ if ($script:letra) { subst "$($script:letra):" /D | Out-Null } })

function AjustarPantalla {
  # en laptops (1366x768, o 1920x1080 con escala 150%) la ventana no cabe: se acortan los paneles y la barra de botones sube, para que «Siguiente» siempre se vea
  $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
  $sobra = ($form.Height - $form.ClientSize.Height + 780) - $wa.Height
  if ($sobra -le 0) { return }
  $d = [Math]::Min($sobra + 4, 300)
  $form.ClientSize = New-Object Drawing.Size(1240, (780 - $d))
  $centro.Height -= $d; $manual.Height -= $d; $lateral.Height -= $d; $barra.Top -= $d
  foreach ($c in @($lpie, $bMan)) { $c.Top = [Math]::Max(52 + $PASOS.Count * 50 + 6, $c.Top - $d) }
  $form.Top = $wa.Top
}
# Modo de captura (solo para documentar): genera una imagen de cada paso sin mostrar la ventana
if ($env:ASISTENTE_CAPTURA) {
  $form.Opacity = 0; $form.ShowInTaskbar = $false; $form.Show()
  foreach ($i in 0..5) {
    Mostrar $i; [Windows.Forms.Application]::DoEvents()
    $bmp = New-Object Drawing.Bitmap($form.Width, $form.Height)
    $form.DrawToBitmap($bmp, (New-Object Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
    $bmp.Save((Join-Path $env:ASISTENTE_CAPTURA ("paso_$i.png")), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
  }
  [void](DialogoDesarrollo (FilaDes) (Join-Path $env:ASISTENTE_CAPTURA 'dialogo_editar.png'))
  [void](DialogoDesarrollo $null (Join-Path $env:ASISTENTE_CAPTURA 'dialogo_agregar.png'))
  $form.Close(); if ($script:letra) { subst "$($script:letra):" /D | Out-Null }; return
}
AjustarPantalla
Mostrar 0
[void]$form.ShowDialog()
