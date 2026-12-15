# MOTOR del Master General de Controles: hace el trabajo de cada botón de la ventana, sin preguntar nada.
# Uso: motor.ps1 -Accion revisar|copiar|importar|estado|generar [-Desarrollos "CDMAGS,CMCQRO" | TODOS] [-Archivos lista.txt] [-Salida carpeta] [-Anios "2026"] -Log archivo
# El servidor de Contraloría y el CRM SOLO SE LEEN: todo se copia y se trabaja en esta carpeta.
param([string]$Accion, [string]$Desarrollos = 'TODOS', [string]$Log, [string]$Archivos = '', [string]$Salida = '', [string]$Anios = '')
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$env:PYTHONIOENCODING = 'utf-8'
if (-not $Log) { $Log = Join-Path $env:TEMP 'master_general.log' }
function L([string]$m) { Add-Content -LiteralPath $Log -Value $m -Encoding UTF8 }

$baseReal = Split-Path -Parent $PSScriptRoot
# Unidad temporal para evitar las rutas largas de Windows (se quita al terminar)
$letra = $null; foreach ($l in 'M','N','O','P','Q','R','S','T','U','V','W') { if (-not (Test-Path "$($l):\")) { $letra = $l; break } }
$base = $baseReal; if ($letra) { subst "$($letra):" "$baseReal" | Out-Null; if (Test-Path "$($letra):\codigo") { $base = "$($letra):\" } else { $letra = $null } }
$env:MASTER_BASE = $base
function Salir([int]$c) { if ($letra) { subst "$($letra):" /D | Out-Null }; L "@@FIN=$c"; exit $c }

# ---------------- Python con sus librerías (el mismo requisito que la herramienta de controles por desarrollo)
function BuscarPython {
  $cand = @()
  if ($env:MASTER_PYTHON) { $cand += ,@($env:MASTER_PYTHON) }
  $txt = Join-Path $base 'codigo\python.txt'
  if (Test-Path -LiteralPath $txt) { $p = (Get-Content -LiteralPath $txt -TotalCount 1).Trim(); if ($p) { $cand += ,@($p) } }
  # ruta completa del lanzador y de python: así nunca se confunden con una función de este archivo
  foreach ($n in 'py', 'python') { $g = Get-Command $n -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1; if ($g) { if ($n -eq 'py') { $cand += ,@($g.Source, '-3') } else { $cand += ,@($g.Source) } } }
  foreach ($pat in "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe", "$env:LOCALAPPDATA\Python\pythoncore-3*\python.exe", "C:\Program Files\Python3*\python.exe",
                   "$env:USERPROFILE\anaconda3\python.exe", "$env:USERPROFILE\miniconda3\python.exe", "C:\ProgramData\anaconda3\python.exe") {
    Get-Item $pat -ErrorAction SilentlyContinue | ForEach-Object { $cand += ,@($_.FullName) }
  }
  foreach ($c in $cand) {
    $exe = $c[0]; $extra = @($c | Select-Object -Skip 1)
    if ($exe -like '*WindowsApps*') { continue }
    try { & $exe @extra -c "import pandas, numpy, openpyxl, pyxlsb" 2>$null | Out-Null; if ($LASTEXITCODE -eq 0) { return ,$c } } catch {}
  }
  return $null
}
$script:PY = $null
function EjecutarPython([string[]]$argumentos) {
  if (-not $script:PY) { $script:PY = BuscarPython }
  if (-not $script:PY) { L '✖ No encontré Python con sus librerías (pandas, numpy, openpyxl, pyxlsb). Pide apoyo a Gael Núñez (Control Interno).'; return 9 }
  $exe = $script:PY[0]; $extra = @($script:PY | Select-Object -Skip 1)
  & $exe @extra -u @argumentos 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  return $LASTEXITCODE
}
function RaizContraloria { $x = '\\192.168.16.5\contraloria\'; if (Test-Path -LiteralPath (Join-Path $x 'SOLICITUDES')) { return $x }; return $null }   # solo la carpeta de red (no se usan letras de unidad)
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
function FuentesValidaciones($raiz, [int]$anio) {
  $v = Join-Path $raiz 'SOLICITUDES\26. VALIDACION DE COMISIONES'
  $ter = Get-ChildItem -LiteralPath (Join-Path $v '00. COMISIONES TERRENOS') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match "COMISIONES\s+$anio$" } | Select-Object -First 1
  return @(@($(if ($ter) { $ter.FullName } else { Join-Path $v "00. COMISIONES TERRENOS\? COMISIONES $anio" }), 'validaciones', 'Validaciones de Terrenos'),
           @((Join-Path $v "00. COMISIONES UPGRADE\VALIDACION DE COMISIONES $anio"), 'upgrade', 'Validaciones de Upgrade'),
           @((Join-Path $v "00. COMISIONES CASAS PREMIUM\VALIDACION DE COMISIONES $anio"), 'casas', 'Validaciones de Casas Premium'))
}
function NombreLocal($nombre, [int]$anio) { if ($anio -eq 2026 -or $nombre -match "$anio") { return $nombre } else { return "$anio $nombre" } }
function Catalogo { $f = Join-Path $base 'DESARROLLOS.csv'; if (Test-Path -LiteralPath $f) { return @(Import-Csv -LiteralPath $f -Encoding UTF8 | Where-Object { $_.DESARROLLO }) } else { return @() } }

switch ($Accion) {
'revisar' {
  # revisa el equipo: Python, Excel, servidor y descargas del CRM. Devuelve líneas @@REV=clave|ok|detalle
  $p = BuscarPython
  if ($p) { L '@@REV=python|ok|Listo (Python con sus librerías)' } else { L '@@REV=python|mal|Falta Python con pandas, numpy, openpyxl y pyxlsb. Pide apoyo a Gael Núñez (Control Interno).' }
  $xl = $null; try { $xl = New-Object -ComObject Excel.Application; L ('@@REV=excel|ok|Excel ' + $xl.Version + ' instalado'); $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch { L '@@REV=excel|aviso|No encontré Excel: el archivo se genera, pero sin tablas dinámicas ni gráficas.' }
  $r = RaizContraloria
  if ($r) { L "@@REV=servidor|ok|Conectado a la carpeta de Contraloría ($r)" } else { L '@@REV=servidor|aviso|Sin conexión: se usan las últimas copias que ya están en el equipo.' }
  if ($p) { $script:PY = $p; EjecutarPython @((Join-Path $base 'codigo\crm_descargas.py'), 'estado') | Out-Null; EjecutarPython @((Join-Path $base 'codigo\crm_descargas.py'), 'desarrollos') | Out-Null }
  Salir 0
}
'copiar' {
  $raiz = RaizContraloria
  if (-not $raiz) { L '✖ No encontré la carpeta de Contraloría (\\192.168.16.5\contraloria). Revisa la red o la VPN. Puedes generar con las copias que ya tienes.'; Salir 1 }
  function EnServidor($ruta) { return ($ruta -replace '^[A-Za-z]:\\(?=SOLICITUDES)', '\\192.168.16.5\contraloria\') }   # una ruta vieja con letra de unidad se convierte a la carpeta de red
  $lista = @(); if ($Anios) { $lista = @($Anios -split ',' | ForEach-Object { [int]$_.Trim() }) } else { $lista = @((Get-Date).Year) }
  $paso = 1; $total = 2
  foreach ($anio in $lista) {
    L "$paso de $total · Copiando las validaciones de comisiones $anio (solo lectura del servidor)..."
    foreach ($par in (FuentesValidaciones $raiz $anio)) {
      $src = $par[0]; $n = 0
      if (-not (Test-Path -LiteralPath $src)) { L "   ⚠ $($par[2]) $($anio): no encontré la carpeta"; continue }
      Get-ChildItem -LiteralPath $src -Directory | ForEach-Object {
        robocopy $_.FullName (Join-Path $base "insumos\$($par[1])\$(NombreLocal $_.Name $anio)") *.xlsx /S /XF '~$*' /XO /R:1 /W:1 /NJH /NJS /NP /NFL /NDL | Out-Null; $n++ }
      L "   ✔ $($par[2]) $($anio): $n carpetas"
    }
  }
  $paso++
  $cat = Catalogo
  $elegidos = $(if ($Desarrollos.Trim().ToUpper() -eq 'TODOS') { $cat } else { $ds = @($Desarrollos.ToUpper() -split ',' | ForEach-Object { $_.Trim() }); $cat | Where-Object { $ds -contains $_.DESARROLLO.Trim().ToUpper() } })
  L "$paso de $total · Copiando los controles de los especialistas ($(@($elegidos).Count) desarrollo(s) del catálogo)..."
  foreach ($fila in $elegidos) {
    $des = $fila.DESARROLLO.Trim().ToUpper()
    if (-not $fila.CARPETA_CONTROLES_SERVIDOR) { L "   ⚠ $($des): el catálogo no tiene la carpeta de su control (se arma solo con CRM y validaciones)"; continue }
    $srcCtl = EnServidor $fila.CARPETA_CONTROLES_SERVIDOR; $dstCtl = Join-Path $base "insumos\controles\$des"
    New-Item -ItemType Directory -Force -Path $dstCtl | Out-Null
    if (-not (Test-Path -LiteralPath $srcCtl)) { L "   ⚠ $($des): no encontré la carpeta del control ($srcCtl)"; continue }
    $sel = @(UltimosControles (Get-ChildItem -LiteralPath $srcCtl -File) $des)   # el más reciente de cada control (habitacional, comercial o uno por etapa)
    if (-not $sel) { L "   ⚠ $($des): la carpeta del control no tiene archivos de Excel"; continue }
    foreach ($x in $sel) { robocopy $x.DirectoryName $dstCtl $x.Name /XO /R:1 /W:1 /NJH /NJS /NP /NFL /NDL | Out-Null; L ("   ✔ {0}: {1}  (guardado el {2:dd/MM/yyyy})" -f $des, $x.Name, $x.LastWriteTime) }
  }
  L 'Listo. No se modificó nada en el servidor; solo se hicieron copias en este equipo.'
  Salir 0
}
'importar' {
  L 'Revisando y guardando las descargas del CRM (los archivos grandes tardan hasta un minuto)...'
  $c = EjecutarPython @((Join-Path $base 'codigo\crm_descargas.py'), 'importar', '--lista', $Archivos)
  L '@@CRM_LISTO'
  Salir $c
}
'estado' { $c = EjecutarPython @((Join-Path $base 'codigo\crm_descargas.py'), 'estado'); Salir $c }
'desarrollos' { $c = EjecutarPython @((Join-Path $base 'codigo\crm_descargas.py'), 'desarrollos'); Salir $c }
'generar' {
  $dest = $(if ($Salida -and (Test-Path -LiteralPath $Salida)) { $Salida } else { Join-Path $base 'salida' })
  $tmp = Join-Path $base 'salida'
  New-Item -ItemType Directory -Force -Path $tmp | Out-Null
  $sal = New-Object Collections.ArrayList
  $exe = $null
  if (-not $script:PY) { $script:PY = BuscarPython }
  if (-not $script:PY) { L '✖ No encontré Python con sus librerías (pandas, numpy, openpyxl, pyxlsb). Pide apoyo a Gael Núñez (Control Interno).'; Salir 1 }
  $exe = $script:PY[0]; $extra = @($script:PY | Select-Object -Skip 1)
  $archivo = $null
  & $exe @extra -u (Join-Path $base 'codigo\master_general.py') $Desarrollos $tmp 2>&1 | ForEach-Object {
    $t = $_.ToString(); if ($t.Trim()) { L $t; if ($t -like '@@ARCHIVO=*') { $archivo = $t.Substring(10).Trim() } } }
  if ($LASTEXITCODE -ne 0 -or -not $archivo) { L '✖ Hubo un error al armar el master. Revisa los mensajes de arriba o pide apoyo a Gael Núñez (Control Interno).'; Salir 1 }
  L '4 de 4 · Creando tablas dinámicas, botones de filtro y gráficas en Excel (1 a 3 minutos)...'
  $pdf = [IO.Path]::ChangeExtension($archivo, $null).TrimEnd('.') -replace 'MASTER GENERAL DE CONTROLES', 'RESUMEN EJECUTIVO MASTER GENERAL'
  $pdf = $pdf + '.pdf'
  & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $base 'codigo\tablas_dinamicas.ps1') -Archivo $archivo -Pdf $pdf 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t; if ($t -like '@@DINAMICAS=ERROR*') { $script:errTD = $true } } }
  if ($script:errTD) { L '   ⚠ El Excel quedó con las bases y la calidad de datos, pero sin las gráficas y tablas dinámicas. Cierre Excel y vuelva a GENERAR; si se repite, avise a Gael Núñez (Control Interno).' }
  # entregar en la carpeta elegida (ruta real, sin la unidad temporal)
  $final = $archivo; $finalPdf = $(if (Test-Path -LiteralPath $pdf) { $pdf } else { $null })
  if ($dest -ne $tmp) {
    try {
      Copy-Item -LiteralPath $archivo -Destination $dest -Force -ErrorAction Stop; $final = Join-Path $dest ([IO.Path]::GetFileName($archivo))
      if ($finalPdf) { Copy-Item -LiteralPath $finalPdf -Destination $dest -Force -ErrorAction Stop; $finalPdf = Join-Path $dest ([IO.Path]::GetFileName($finalPdf)) }
    } catch { L "   ⚠ No pude guardar en $dest (¿está abierto el archivo?). Quedó en la carpeta salida de la herramienta." }
  }
  if ($letra) { $final = $final.Replace("$($letra):\", "$baseReal\"); if ($finalPdf) { $finalPdf = $finalPdf.Replace("$($letra):\", "$baseReal\") } }
  L "@@MASTER=$final"
  if ($finalPdf) { L "@@PDF=$finalPdf" }
  L 'Listo. El Master General de Controles quedó guardado.'
  Salir 0
}
default { L "Acción desconocida: $Accion"; Salir 1 }
}
