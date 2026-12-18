# MOTOR del asistente: hace el trabajo de cada paso sin preguntar nada.
# Uso: motor.ps1 -Accion copiar|importar|master|reporte -Desarrollo <CLAVE> [-Mes 2026-09] [-Archivos lista.txt] [-Salida carpeta] -Log <archivo de avance>
param([string]$Accion, [string]$Desarrollo, [string]$Mes = '', [string]$Log, [string]$Archivos = '', [string]$Salida = '')
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$env:PYTHONIOENCODING = 'utf-8'
function L([string]$m) { Add-Content -LiteralPath $Log -Value $m -Encoding UTF8 }

$baseReal = Split-Path -Parent $PSScriptRoot
# Unidad temporal para evitar las rutas largas de Windows (se quita al terminar)
$letra = $null; foreach ($l in 'M','N','O','P','Q','R','S','T','U','V','W') { if (-not (Test-Path "$($l):\")) { $letra = $l; break } }
$base = $baseReal; if ($letra) { subst "$($letra):" "$baseReal" | Out-Null; $base = "$($letra):\" }
$env:MASTER_BASE = $base
function Salir([int]$c) { if ($letra) { subst "$($letra):" /D | Out-Null }; L "@@FIN=$c"; exit $c }
function Entregar([string]$archivo) {
  # copia el resultado a la carpeta que eligió el especialista y devuelve la ruta final
  if ($Salida -and (Test-Path -LiteralPath $Salida) -and (Test-Path -LiteralPath $archivo)) {
    try { Copy-Item -LiteralPath $archivo -Destination $Salida -Force -ErrorAction Stop; $d = Join-Path $Salida ([IO.Path]::GetFileName($archivo)); L "   Copia guardada en: $d"; return $d }
    catch { L "   ⚠ No pude guardar la copia en $Salida (¿está abierto el archivo?). Quedó en la carpeta de la herramienta." }
  }
  return $archivo
}
function FuentesValidaciones($raiz, [int]$anio) {
  # Carpetas del servidor con las validaciones del año del reporte. Las de Terrenos se llaman «N. COMISIONES <año>».
  $v = Join-Path $raiz 'SOLICITUDES\26. VALIDACION DE COMISIONES'
  $ter = Get-ChildItem -LiteralPath (Join-Path $v '00. COMISIONES TERRENOS') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match "COMISIONES\s+$anio$" } | Select-Object -First 1
  return @(@($(if ($ter) { $ter.FullName } else { Join-Path $v "00. COMISIONES TERRENOS\? COMISIONES $anio" }), 'validaciones', 'Validaciones de Terrenos'),
           @((Join-Path $v "00. COMISIONES UPGRADE\VALIDACION DE COMISIONES $anio"), 'upgrade', 'Validaciones de Upgrade'),
           @((Join-Path $v "00. COMISIONES CASAS PREMIUM\VALIDACION DE COMISIONES $anio"), 'casas', 'Validaciones de Casas Premium'))
}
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
function NombreLocal($nombre, [int]$anio) { if ($anio -eq 2026 -or $nombre -match "$anio") { return $nombre } else { return "$anio $nombre" } }   # 2026 conserva el nombre de las copias que ya existen
function Py([string[]]$argumentos) {
  & python -u @argumentos 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  return $LASTEXITCODE
}

$des = $Desarrollo.Trim().ToUpper()
$cat = Import-Csv -LiteralPath (Join-Path $base 'DESARROLLOS.csv') -Encoding UTF8
$fila = $cat | Where-Object { $_.DESARROLLO.Trim().ToUpper() -eq $des } | Select-Object -First 1
if (-not $fila -and $Accion -notin @('importar')) { L "No encontré $des en DESARROLLOS.csv."; Salir 1 }

switch ($Accion) {
'copiar' {
  $raiz = '\\192.168.16.5\contraloria\'; if (-not (Test-Path -LiteralPath (Join-Path $raiz 'SOLICITUDES'))) { $raiz = $null }
  if (-not $raiz) { L 'No encontré la carpeta de Contraloría (\\192.168.16.5\contraloria). Revisa la red o la VPN.'; Salir 1 }
  function EnServidor($ruta) { return ($ruta -replace '^[A-Za-z]:\\(?=SOLICITUDES)', '\\192.168.16.5\contraloria\') }   # rutas viejas guardadas con letra de unidad -> carpeta de red
  $anio = $(if ($Mes -match '^(\d{4})-') { [int]$Matches[1] } else { (Get-Date).Year })
  L "1 de 2 · Copiando las validaciones de comisiones $anio..."
  foreach ($par in (FuentesValidaciones $raiz $anio)) {
    $src = $par[0]; $n = 0
    if (-not (Test-Path -LiteralPath $src)) { L "   ✖ $($par[2]): no encontré la carpeta $src"; continue }
    Get-ChildItem -LiteralPath $src -Directory | ForEach-Object {
      robocopy $_.FullName (Join-Path $base "insumos\$($par[1])\$(NombreLocal $_.Name $anio)") *.xlsx /S /XF '~$*' /XO /NJH /NJS /NP /NFL /NDL | Out-Null; $n++ }
    L "   ✔ $($par[2]): $n carpetas"
  }
  L "2 de 2 · Copiando tus controles de $des (el más reciente de cada uno)..."
  $srcCtl = EnServidor $fila.CARPETA_CONTROLES_SERVIDOR; $dstCtl = Join-Path $base "insumos\controles\$des"
  New-Item -ItemType Directory -Force -Path $dstCtl | Out-Null
  if (-not (Test-Path -LiteralPath $srcCtl)) { L "   ✖ No encontré la carpeta del control: $srcCtl"; Salir 1 }
  $elegidos = UltimosControles (Get-ChildItem -LiteralPath $srcCtl -File) $des
  if (-not $elegidos) { L '   ✖ La carpeta del control no tiene archivos de Excel.'; Salir 1 }
  foreach ($x in $elegidos) { robocopy $x.DirectoryName $dstCtl $x.Name /XO /NJH /NJS /NP /NFL /NDL | Out-Null; L ("   ✔ {0}  (guardado el {1:dd/MM/yyyy})" -f $x.Name, $x.LastWriteTime) }
  L 'Listo. No se modificó nada en el servidor; solo se hicieron copias.'
  Salir 0
}
'importar' {
  L 'Revisando y guardando las descargas del CRM (los archivos grandes tardan hasta un minuto)...'
  $c = Py @((Join-Path $base 'codigo\crm_exportes.py'), 'importar', '--lista', $Archivos)
  L '@@CRM_LISTO'
  Salir $c
}
'master' {
  L '1 de 3 · Leyendo las validaciones (solo las que cambiaron)...'
  if ((Py @((Join-Path $base 'codigo\preparar_insumos.py'), 'validaciones')) -ne 0) { L '✖ Hubo un error al leer las validaciones.'; Salir 1 }
  L "2 de 3 · Armando el master de $des (la primera vez tarda varios minutos)..."
  if ((Py @((Join-Path $base 'codigo\master_desarrollo.py'), $des)) -ne 0) { L '✖ Hubo un error al armar el master.'; Salir 1 }
  L '3 de 3 · Creando las tablas dinámicas en Excel...'
  & powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\crear_tablas_dinamicas.ps1') (Join-Path $base "Master_Comisiones_$($des)_prototipo.xlsx") 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  L ("@@MASTER=" + (Entregar (Join-Path $baseReal "Master_Comisiones_$($des)_prototipo.xlsx")))
  L 'Listo. El master quedó guardado.'
  Salir 0
}
'reporte' {
  if ($Mes -notmatch '^\d{4}-\d{2}$') { L 'Mes no válido.'; Salir 1 }
  $MESES = 'ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'
  $anio = $Mes.Substring(0,4); $nm = $MESES[[int]$Mes.Substring(5,2) - 1]
  L '1 de 3 · Leyendo las validaciones (solo las que cambiaron)...'
  if ((Py @((Join-Path $base 'codigo\preparar_insumos.py'), 'validaciones')) -ne 0) { L '✖ Hubo un error al leer las validaciones.'; Salir 1 }
  L "2 de 3 · Armando el reporte de $des $nm $anio..."
  L '@@RESUMEN_INICIO'
  $c = Py @((Join-Path $base 'codigo\reporte_desarrollo.py'), $des, $Mes)
  L '@@RESUMEN_FIN'
  if ($c -ne 0) { L '✖ Hubo un error al armar el reporte.'; Salir 1 }
  $rep = Join-Path $base "reportes\REPORTE MENSUAL $des $nm $anio.xlsx"
  L '3 de 3 · Dando formato (tablas dinámicas CONTRATADOS y COMISIONES)...'
  & powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\formato_reporte_mensual.ps1') $rep $des $nm $anio 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  L ("@@REPORTE=" + (Entregar (Join-Path $baseReal "reportes\REPORTE MENSUAL $des $nm $anio.xlsx")))
  L 'Listo. El reporte quedó guardado.'
  Salir 0
}
default { L "Acción desconocida: $Accion"; Salir 1 }
}
