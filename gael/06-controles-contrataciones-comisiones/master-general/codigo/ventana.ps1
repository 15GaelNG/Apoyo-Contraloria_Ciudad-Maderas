# VENTANA · Master General de Controles (Lic. Mariela Sánchez, Dirección de Contraloría)
# Una sola ventana con 4 pasos: 1 revisar equipo / copiar del servidor, 2 cargar descargas del CRM,
# 3 elegir desarrollos, 4 elegir carpeta y GENERAR. El trabajo pesado lo hace motor.ps1 en segundo plano.
param([string]$Captura = '')   # solo para el manual: guarda una imagen de la ventana y se cierra
$ErrorActionPreference = 'Continue'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()

$BASE = Split-Path -Parent $PSScriptRoot
$PREF = Join-Path $BASE 'trabajo\ventana.json'

# ---------------- estilo Ciudad Maderas
$MARINO = [Drawing.Color]::FromArgb(6, 38, 58); $AZUL = [Drawing.Color]::FromArgb(0, 102, 153); $DORADO = [Drawing.Color]::FromArgb(180, 161, 105)
$TEXTO = [Drawing.Color]::FromArgb(56, 66, 69); $GRIS = [Drawing.Color]::FromArgb(122, 130, 136)
$VERDE = [Drawing.Color]::FromArgb(46, 125, 50); $ROJO = [Drawing.Color]::FromArgb(198, 40, 40); $AMBAR = [Drawing.Color]::FromArgb(191, 128, 0)
$FONDO = [Drawing.Color]::FromArgb(246, 248, 251); $TARJETA = [Drawing.Color]::FromArgb(238, 243, 248)
$F = 'Arial'
$fTitulo = New-Object Drawing.Font($F, 16, [Drawing.FontStyle]::Bold); $fSub = New-Object Drawing.Font($F, 11.5, [Drawing.FontStyle]::Bold)
$fTexto = New-Object Drawing.Font($F, 9.5); $fNegrita = New-Object Drawing.Font($F, 9.5, [Drawing.FontStyle]::Bold)
$fChica = New-Object Drawing.Font($F, 8.5); $fIcono = New-Object Drawing.Font('Segoe UI Symbol', 11, [Drawing.FontStyle]::Bold)

$form = New-Object Windows.Forms.Form
$form.Text = 'Ciudad Maderas · Master General de Controles'
$form.ClientSize = New-Object Drawing.Size(1180, 770); $form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedSingle'; $form.MaximizeBox = $false; $form.BackColor = $FONDO; $form.Font = $fTexto

# ---------------- encabezado
$enc = New-Object Windows.Forms.Panel; $enc.SetBounds(0, 0, 1180, 84); $enc.BackColor = 'White'; $form.Controls.Add($enc)
$rutaLogo = Join-Path $PSScriptRoot 'recursos\logo.png'
if (Test-Path -LiteralPath $rutaLogo) { $pic = New-Object Windows.Forms.PictureBox; $pic.Image = [Drawing.Image]::FromFile($rutaLogo); $pic.SizeMode = 'Zoom'; $pic.SetBounds(18, 8, 105, 68); $enc.Controls.Add($pic) }
$sep = New-Object Windows.Forms.Panel; $sep.SetBounds(135, 16, 1, 52); $sep.BackColor = $DORADO; $enc.Controls.Add($sep)
$t1 = New-Object Windows.Forms.Label; $t1.Text = 'Master General de Controles'; $t1.Font = $fTitulo; $t1.ForeColor = $MARINO; $t1.SetBounds(150, 14, 700, 30); $enc.Controls.Add($t1)
$t2 = New-Object Windows.Forms.Label; $t2.Text = 'Contraloría · Comisiones  |  Un solo control de contrataciones y comisiones para todos los desarrollos'; $t2.Font = $fChica; $t2.ForeColor = $GRIS; $t2.SetBounds(152, 48, 800, 20); $enc.Controls.Add($t2)
$oro = New-Object Windows.Forms.Panel; $oro.SetBounds(0, 84, 1180, 3); $oro.BackColor = $DORADO; $form.Controls.Add($oro)

# ---------------- lateral
$lat = New-Object Windows.Forms.Panel; $lat.SetBounds(0, 87, 205, 683); $lat.BackColor = $MARINO; $form.Controls.Add($lat)
function LatTexto($t, $y, $h, $font, $color) { $l = New-Object Windows.Forms.Label; $l.Text = $t; $l.Font = $font; $l.ForeColor = $color; $l.SetBounds(18, $y, 175, $h); $lat.Controls.Add($l); return $l }
[void](LatTexto 'CÓMO FUNCIONA' 22 18 $fNegrita $DORADO)
[void](LatTexto "1. Revise que el equipo esté listo y, si hay red, copie lo más reciente del servidor.`n`n2. Cargue las 4 descargas del CRM (favorito Descargas CRM v6).`n`n3. Elija los desarrollos o «Todos».`n`n4. Elija dónde guardar y presione GENERAR.`n`nAl terminar se abre el reporte: hojas INFO (gráficas, tablas y segmentadores), CALIDAD DE DATOS y las bases BD VENTAS y BD PAGOS." 48 300 $fChica 'White')
[void](LatTexto "El servidor y el CRM solo se leen: el programa nunca escribe ni borra nada ahí." 520 50 $fChica ([Drawing.Color]::FromArgb(170, 185, 200)))
$lnkMan = New-Object Windows.Forms.LinkLabel; $lnkMan.Text = 'Abrir manual de usuario'; $lnkMan.Font = $fChica; $lnkMan.LinkColor = $DORADO; $lnkMan.ActiveLinkColor = 'White'; $lnkMan.SetBounds(18, 590, 180, 18); $lat.Controls.Add($lnkMan)
$lnkMan.Add_LinkClicked({ $m = Get-ChildItem -LiteralPath (Join-Path $BASE 'manuales') -Filter '*.docx' -ErrorAction SilentlyContinue | Select-Object -First 1; if ($m) { Invoke-Item -LiteralPath $m.FullName } else { Invoke-Item -LiteralPath (Join-Path $BASE 'manuales') } })
$lnkSal = New-Object Windows.Forms.LinkLabel; $lnkSal.Text = 'Abrir carpeta de resultados'; $lnkSal.Font = $fChica; $lnkSal.LinkColor = $DORADO; $lnkSal.ActiveLinkColor = 'White'; $lnkSal.SetBounds(18, 614, 180, 18); $lat.Controls.Add($lnkSal)
$lnkSal.Add_LinkClicked({ Invoke-Item -LiteralPath (CarpetaSalida) })

# ---------------- ayudantes
function Boton($padre, $texto, $x, $y, $w, $h, $tipo) {
  $b = New-Object Windows.Forms.Button; $b.Text = $texto; $b.SetBounds($x, $y, $w, $h); $b.FlatStyle = 'Flat'; $b.Font = $fNegrita; $b.Cursor = 'Hand'
  switch ($tipo) {
    'principal' { $b.BackColor = $MARINO; $b.ForeColor = 'White'; $b.FlatAppearance.BorderSize = 0 }
    'verde' { $b.BackColor = $VERDE; $b.ForeColor = 'White'; $b.FlatAppearance.BorderSize = 0 }
    default { $b.BackColor = 'White'; $b.ForeColor = $MARINO; $b.FlatAppearance.BorderColor = $MARINO }
  }
  $padre.Controls.Add($b); return $b
}
function Tarjeta($n, $titulo, $x, $y, $w, $h) {
  $c = New-Object Windows.Forms.Panel; $c.BackColor = $TARJETA; $c.BorderStyle = 'FixedSingle'; $c.SetBounds($x, $y, $w, $h); $form.Controls.Add($c)
  $k = New-Object Windows.Forms.Label; $k.Text = "$n"; $k.Font = $fNegrita; $k.ForeColor = 'White'; $k.BackColor = $MARINO; $k.TextAlign = 'MiddleCenter'; $k.SetBounds(12, 12, 24, 24)
  $gp = New-Object Drawing.Drawing2D.GraphicsPath; $gp.AddEllipse(0, 0, 24, 24); $k.Region = New-Object Drawing.Region($gp); $c.Controls.Add($k)
  $l = New-Object Windows.Forms.Label; $l.Text = $titulo; $l.Font = $fSub; $l.ForeColor = $MARINO; $l.SetBounds(44, 14, $w - 60, 22); $c.Controls.Add($l)
  return $c
}
function Texto($padre, $t, $x, $y, $w, $h, $font = $null, $color = $null) {
  $l = New-Object Windows.Forms.Label; $l.Text = $t; $l.Font = $(if ($font) { $font } else { $fTexto }); $l.ForeColor = $(if ($color) { $color } else { $TEXTO }); $l.SetBounds($x, $y, $w, $h); $padre.Controls.Add($l); return $l
}
function Linea($padre, $y, $nombre) {
  # una línea de estado: icono + nombre + detalle
  $i = Texto $padre '…' 14 $y 24 22 $fIcono $GRIS; $i.TextAlign = 'MiddleCenter'
  $n = Texto $padre $nombre 42 ($y + 1) 160 20 $fNegrita $MARINO
  $d = Texto $padre '' 200 ($y + 2) 250 34 $fChica $TEXTO
  return @{ i = $i; d = $d }
}
function Pintar($l, $estado, $detalle) {
  switch ($estado) { 'ok' { $l.i.Text = '✔'; $l.i.ForeColor = $VERDE } 'mal' { $l.i.Text = '✖'; $l.i.ForeColor = $ROJO } 'aviso' { $l.i.Text = '!'; $l.i.ForeColor = $AMBAR } default { $l.i.Text = '…'; $l.i.ForeColor = $GRIS } }
  $l.d.Text = $detalle
}

# ---------------- tarjeta 1: equipo y servidor
$c1 = Tarjeta 1 'Revisar el equipo y copiar del servidor' 220 100 465 205
$rev = @{ python = (Linea $c1 46 'Programa de cálculo'); excel = (Linea $c1 80 'Excel'); servidor = (Linea $c1 114 'Carpeta Contraloría') }
$btnCopiar = Boton $c1 'Copiar lo más reciente del servidor' 14 156 270 34 ''
$lblCopiar = Texto $c1 'Copia las validaciones del año y los controles de los desarrollos del catálogo.' 292 154 160 44 $fChica $GRIS

# ---------------- tarjeta 2: descargas del CRM
$c2 = Tarjeta 2 'Cargar las descargas del CRM' 220 317 465 263
[void](Texto $c2 'En crmterrenos.gphsis.com use el favorito «Descargas CRM (v6)» › Bases para Controles y cargue aquí los archivos (pueden ser varios a la vez):' 14 42 440 32 $fChica $TEXTO)
$NOMBRES = [ordered]@{ COMISIONES_ACTIVAS = 'Comisiones activas'; COMISIONES_LIQUIDADAS = 'Comisiones liquidadas'; COMISIONES_CANCELADAS = 'Comisiones canceladas'; LOTES_CONTRATADOS = 'Lotes contratados'; ESTATUS_9 = 'Estatus 9 (opcional)' }
$crm = @{}; $y = 76
foreach ($k in $NOMBRES.Keys) { $crm[$k] = Linea $c2 $y $NOMBRES[$k]; $y += 30 }
$btnCRM = Boton $c2 'Cargar descargas del CRM (Excel)...' 14 224 300 30 'verde'

# ---------------- tarjeta 3: desarrollos
$c3 = Tarjeta 3 'Elegir desarrollos' 700 100 460 262
$chkTodos = New-Object Windows.Forms.CheckBox; $chkTodos.Text = 'Todos los desarrollos (control general completo)'; $chkTodos.Font = $fNegrita; $chkTodos.ForeColor = $MARINO; $chkTodos.SetBounds(14, 44, 430, 22); $c3.Controls.Add($chkTodos)
$lista = New-Object Windows.Forms.CheckedListBox; $lista.SetBounds(14, 70, 300, 178); $lista.CheckOnClick = $true; $lista.MultiColumn = $true; $lista.ColumnWidth = 145; $lista.Font = $fTexto; $c3.Controls.Add($lista)
$bTodo = Boton $c3 'Marcar todos' 324 70 120 30 ''
$bNada = Boton $c3 'Quitar todos' 324 106 120 30 ''
[void](Texto $c3 'Aparecen los desarrollos que vienen en las descargas del CRM.' 324 146 125 60 $fChica $GRIS)
$chkTodos.Add_CheckedChanged({ $lista.Enabled = -not $chkTodos.Checked; $bTodo.Enabled = $lista.Enabled; $bNada.Enabled = $lista.Enabled })
$bTodo.Add_Click({ for ($i = 0; $i -lt $lista.Items.Count; $i++) { $lista.SetItemChecked($i, $true) } })
$bNada.Add_Click({ for ($i = 0; $i -lt $lista.Items.Count; $i++) { $lista.SetItemChecked($i, $false) } })

# ---------------- tarjeta 4: carpeta de salida
$c4 = Tarjeta 4 'Carpeta donde se guarda el resultado' 700 374 460 100
$txtSal = New-Object Windows.Forms.TextBox; $txtSal.ReadOnly = $true; $txtSal.BackColor = 'White'; $txtSal.SetBounds(14, 50, 300, 24); $c4.Controls.Add($txtSal)
$btnSal = Boton $c4 'Elegir carpeta...' 324 46 120 30 ''
function CarpetaSalida { if ($txtSal.Text -and (Test-Path -LiteralPath $txtSal.Text)) { return $txtSal.Text } else { return (Join-Path $BASE 'salida') } }
$btnSal.Add_Click({
  $d = New-Object Windows.Forms.FolderBrowserDialog; $d.Description = 'Elija la carpeta donde se guardará el Master General de Controles'; $d.SelectedPath = (CarpetaSalida)
  if ($d.ShowDialog() -eq 'OK') { $txtSal.Text = $d.SelectedPath; GuardarPref }
})

# ---------------- generar y resultados
$btnGen = Boton $form 'GENERAR MASTER GENERAL' 700 486 460 48 'principal'; $btnGen.Font = New-Object Drawing.Font($F, 12, [Drawing.FontStyle]::Bold)
$btnXls = Boton $form 'Abrir el Excel' 700 542 148 32 ''; $btnPdf = Boton $form 'Abrir resumen PDF' 856 542 148 32 ''; $btnCar = Boton $form 'Abrir carpeta' 1012 542 148 32 ''
$btnXls.Enabled = $false; $btnPdf.Enabled = $false
$lblAv = Texto $form 'AVANCE' 220 590 200 18 $fNegrita $MARINO
$prog = New-Object Windows.Forms.ProgressBar; $prog.Style = 'Marquee'; $prog.SetBounds(300, 594, 860, 8); $prog.Visible = $false; $form.Controls.Add($prog)
$caja = New-Object Windows.Forms.TextBox; $caja.Multiline = $true; $caja.ReadOnly = $true; $caja.ScrollBars = 'Vertical'; $caja.BackColor = 'White'
$caja.Font = New-Object Drawing.Font('Consolas', 9); $caja.SetBounds(220, 612, 940, 148); $form.Controls.Add($caja)
$script:master = $null; $script:pdf = $null
$btnXls.Add_Click({ if ($script:master -and (Test-Path -LiteralPath $script:master)) { Invoke-Item -LiteralPath $script:master } })
$btnPdf.Add_Click({ if ($script:pdf -and (Test-Path -LiteralPath $script:pdf)) { Invoke-Item -LiteralPath $script:pdf } })
$btnCar.Add_Click({ Invoke-Item -LiteralPath (CarpetaSalida) })

# ---------------- preferencias (carpeta de salida y desarrollos elegidos)
function GuardarPref {
  $sel = @(); foreach ($x in $lista.CheckedItems) { $sel += ($x -split '\s')[0] }
  try { @{ salida = $txtSal.Text; todos = $chkTodos.Checked; desarrollos = $sel } | ConvertTo-Json | Set-Content -LiteralPath $PREF -Encoding UTF8 } catch {}
}
$script:pref = $null; try { if (Test-Path -LiteralPath $PREF) { $script:pref = Get-Content -LiteralPath $PREF -Raw -Encoding UTF8 | ConvertFrom-Json } } catch {}
if ($script:pref -and $script:pref.salida) { $txtSal.Text = $script:pref.salida } else { $txtSal.Text = (Join-Path $BASE 'salida') }
$chkTodos.Checked = $(if ($script:pref) { [bool]$script:pref.todos } else { $true })

# ---------------- ejecutar el motor en segundo plano (la ventana no se congela)
$timer = New-Object Windows.Forms.Timer; $timer.Interval = 400
$script:proc = $null; $script:log = ''; $script:pos = 0; $script:alTerminar = $null; $script:silencio = $false; $script:desTmp = @()
function Ocupado($si) { foreach ($b in @($btnCopiar, $btnCRM, $btnGen, $btnSal)) { $b.Enabled = -not $si }; $prog.Visible = $si; $form.Cursor = $(if ($si) { 'AppStarting' } else { 'Default' }) }
function Ejecutar($accion, $extra, $alTerminar, $silencio = $false) {
  $script:log = Join-Path $env:TEMP ('master_general_' + [guid]::NewGuid().ToString('N') + '.log')
  Set-Content -LiteralPath $script:log -Value '' -Encoding UTF8
  $script:pos = 0; $script:alTerminar = $alTerminar; $script:silencio = $silencio; $script:desTmp = @()
  $psi = New-Object Diagnostics.ProcessStartInfo; $psi.FileName = 'powershell.exe'
  $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'motor.ps1')`" -Accion $accion -Log `"$($script:log)`" $extra"
  $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
  Ocupado $true
  $script:proc = [Diagnostics.Process]::Start($psi); $timer.Start()
}
function LeerLog {
  try {
    $fs = [IO.File]::Open($script:log, 'Open', 'Read', 'ReadWrite'); [void]$fs.Seek($script:pos, 'Begin')
    $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8); $nuevo = $sr.ReadToEnd(); $script:pos = $fs.Position; $sr.Close(); $fs.Close()
  } catch { return }
  foreach ($linea in ($nuevo -split "`r?`n")) {
    $linea = $linea.TrimStart([char]0xFEFF); if (-not $linea.Trim()) { continue }
    if ($linea -like '@@REV=*') { $p = $linea.Substring(6) -split '\|', 3; if ($rev.ContainsKey($p[0])) { Pintar $rev[$p[0]] $p[1] $p[2] }; continue }
    if ($linea -match '^(COMISIONES_\w+|LOTES_CONTRATADOS|ESTATUS_9)\|') {
      $p = $linea -split '\|'
      if ($p[1] -eq 'OK') {
        $det = "Descargada el $($p[2]) · $('{0:N0}' -f [int]$p[3]) filas"
        if ($p[5]) { $det = "Contratados del $($p[5]) ($($p[6]) carga(s))" }
        Pintar $crm[$p[0]] 'ok' $det
      } else { Pintar $crm[$p[0]] $(if ($p[0] -eq 'ESTATUS_9') { 'aviso' } else { 'mal' }) $(if ($p[0] -eq 'ESTATUS_9') { 'No cargada (opcional): sin fecha de envío a RL' } else { 'Falta cargarla' }) }
      continue
    }
    if ($linea -match '^([A-Z0-9]{4,8})\|(\d+)$') { $script:desTmp += , @($Matches[1], [int]$Matches[2]); continue }
    if ($linea -like '@@MASTER=*') { $script:master = $linea.Substring(9).Trim(); continue }
    if ($linea -like '@@PDF=*') { $script:pdf = $linea.Substring(6).Trim(); continue }
    if ($linea -like '@@DINAMICAS=ERROR*') { $caja.AppendText("   ⚠ No se pudieron crear las tablas dinámicas en Excel; el archivo quedó con los datos y el formato.`r`n"); continue }
    if ($linea -like '@@*') { continue }
    if (-not $script:silencio) { $caja.AppendText($linea + "`r`n") }
  }
}
$timer.Add_Tick({
  LeerLog
  if ($script:proc -and $script:proc.HasExited) {
    $timer.Stop(); Start-Sleep -Milliseconds 200; LeerLog
    $codigo = $script:proc.ExitCode; $script:proc = $null
    Ocupado $false
    if ($script:alTerminar) { & $script:alTerminar $codigo }
  }
})
function LlenarLista {
  $marcados = @(); if ($script:pref -and $script:pref.desarrollos) { $marcados = @($script:pref.desarrollos) }
  foreach ($x in $lista.CheckedItems) { $marcados += ($x -split '\s')[0] }
  $lista.Items.Clear()
  foreach ($d in $script:desTmp) { $i = $lista.Items.Add(('{0}  ({1:N0})' -f $d[0], $d[1])); if ($marcados -contains $d[0]) { $lista.SetItemChecked($i, $true) } }
  $script:pref = $null
}
function Revisar { $caja.AppendText("Revisando el equipo y las descargas del CRM...`r`n"); Ejecutar 'revisar' '' { param($c) LlenarLista; $caja.AppendText("Listo.`r`n") } $true }

# ---------------- botones
$btnCopiar.Add_Click({
  $caja.Clear()
  $sel = $(if ($chkTodos.Checked) { 'TODOS' } else { (@($lista.CheckedItems | ForEach-Object { ($_ -split '\s')[0] }) -join ',') })
  if (-not $sel) { $sel = 'TODOS' }
  Ejecutar 'copiar' "-Desarrollos `"$sel`"" { param($c) if ($c -eq 0) { [void][Windows.Forms.MessageBox]::Show('Se copiaron las validaciones y los controles. No se modificó nada en el servidor.', 'Copias listas', 'OK', 'Information') }; Revisar }
})
$btnCRM.Add_Click({
  $d = New-Object Windows.Forms.OpenFileDialog; $d.Multiselect = $true; $d.Title = 'Elija las descargas del CRM (Activas, Liquidadas, Canceladas, Lotes contratados, Estatus 9)'
  $d.Filter = 'Excel o CSV (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Todos los archivos|*.*'; $d.InitialDirectory = [Environment]::GetFolderPath('UserProfile') + '\Downloads'
  if ($d.ShowDialog() -ne 'OK') { return }
  $lst = Join-Path $env:TEMP ('master_general_crm_' + [guid]::NewGuid().ToString('N') + '.txt')
  Set-Content -LiteralPath $lst -Value $d.FileNames -Encoding UTF8
  $caja.Clear()
  Ejecutar 'importar' "-Archivos `"$lst`"" { param($c) Revisar }
})
$btnGen.Add_Click({
  $sel = $(if ($chkTodos.Checked) { 'TODOS' } else { (@($lista.CheckedItems | ForEach-Object { ($_ -split '\s')[0] }) -join ',') })
  if (-not $sel) { [void][Windows.Forms.MessageBox]::Show('Marque al menos un desarrollo o elija «Todos los desarrollos».', 'Falta elegir', 'OK', 'Warning'); return }
  $faltan = @(); foreach ($k in @('COMISIONES_ACTIVAS', 'COMISIONES_LIQUIDADAS', 'COMISIONES_CANCELADAS', 'LOTES_CONTRATADOS')) { if ($crm[$k].i.Text -ne '✔') { $faltan += $NOMBRES[$k] } }
  if ($faltan) { [void][Windows.Forms.MessageBox]::Show("Antes de generar cargue estas descargas del CRM:`n`n- " + ($faltan -join "`n- "), 'Faltan descargas del CRM', 'OK', 'Warning'); return }
  GuardarPref
  $caja.Clear(); $script:master = $null; $script:pdf = $null; $btnXls.Enabled = $false; $btnPdf.Enabled = $false
  $caja.AppendText("Generando el Master General de Controles ($sel). Puede tardar varios minutos; la primera vez que se lee un control nuevo tarda más.`r`n")
  Ejecutar 'generar' "-Desarrollos `"$sel`" -Salida `"$(CarpetaSalida)`"" {
    param($c)
    if ($c -eq 0 -and $script:master) {
      $btnXls.Enabled = $true; $btnPdf.Enabled = [bool]$script:pdf
      $r = [Windows.Forms.MessageBox]::Show("El Master General de Controles quedó guardado en:`n`n$($script:master)`n`n¿Desea abrirlo ahora?", 'Listo', 'YesNo', 'Information')
      if ($r -eq 'Yes') { Invoke-Item -LiteralPath $script:master }
    } else { [void][Windows.Forms.MessageBox]::Show('No se pudo generar el master. Revise los mensajes del recuadro de avance; si no es claro, pida apoyo a Gael Núñez (Control Interno).', 'No se generó', 'OK', 'Error') }
  }
})

function Capturar {
  # imagen de la ventana con los pasos numerados en dorado (para el manual de usuario)
  $bmp = New-Object Drawing.Bitmap($form.ClientSize.Width, $form.ClientSize.Height)
  $form.DrawToBitmap($bmp, (New-Object Drawing.Rectangle(0, 0, $bmp.Width, $bmp.Height)))
  $g = [Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'
  $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(200, 40, 40), 3)
  $fn = New-Object Drawing.Font('Arial', 13, [Drawing.FontStyle]::Bold)
  foreach ($m in @(@(1, 524, 288), @(2, 556, 571), @(3, 1066, 174), @(4, 690, 456), @(5, 690, 529), @(6, 690, 573))) {
    $r = New-Object Drawing.Rectangle(($m[1] - 2), ($m[2] - 2), 30, 30)
    $g.FillEllipse((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(200, 40, 40))), $r)
    $sz = $g.MeasureString("$($m[0])", $fn); $g.DrawString("$($m[0])", $fn, [Drawing.Brushes]::White, ($m[1] + 13 - $sz.Width / 2), ($m[2] + 13 - $sz.Height / 2))
  }
  $g.Dispose(); $bmp.Save($Captura, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}
if ($Captura) {
  $chkTodos.Checked = $false
  $script:pref = [pscustomobject]@{ desarrollos = @('CDMAGS', 'CMCQRO', 'CPCQRO') }
  $t2 = New-Object Windows.Forms.Timer; $t2.Interval = 1200
  $t2.Add_Tick({ if (-not $script:proc -and $lista.Items.Count -gt 0) {
    $t2.Stop(); $caja.Clear()
    if (Test-Path -LiteralPath $Captura.Replace('.png', '.txt')) { $caja.Text = (Get-Content -LiteralPath $Captura.Replace('.png', '.txt') -Raw -Encoding UTF8) }
    [Windows.Forms.Application]::DoEvents(); Capturar; $form.Close() } })
  $form.Add_Shown({ $t2.Start() })
}

$form.Add_Shown({ Revisar })
$form.Add_FormClosing({ if ($script:proc -and -not $script:proc.HasExited) { $r = [Windows.Forms.MessageBox]::Show('El programa sigue trabajando. ¿Desea cerrarlo de todos modos?', 'Cerrar', 'YesNo', 'Warning'); if ($r -ne 'Yes') { $_.Cancel = $true } else { try { $script:proc.Kill() } catch {} } } })
[void]$form.ShowDialog()
