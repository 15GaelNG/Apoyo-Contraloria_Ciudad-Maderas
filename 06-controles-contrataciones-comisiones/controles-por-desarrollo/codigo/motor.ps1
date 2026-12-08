# MOTOR del asistente: hace el trabajo de cada paso sin preguntar nada.
# Uso: motor.ps1 -Accion copiar|importar|master|reporte|general -Desarrollo <CLAVE> [-Mes 2026-09] [-Archivos lista.txt] [-Salida carpeta] -Log <archivo de avance>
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
function NombreLocal($nombre, [int]$anio) { if ($anio -eq 2026 -or $nombre -match "$anio") { return $nombre } else { return "$anio $nombre" } }   # 2026 conserva el nombre de las copias que ya existen
function Py([string[]]$argumentos) {
  & python -u @argumentos 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  return $LASTEXITCODE
}

$des = $Desarrollo.Trim().ToUpper()
$cat = Import-Csv -LiteralPath (Join-Path $base 'DESARROLLOS.csv') -Encoding UTF8
$fila = $cat | Where-Object { $_.DESARROLLO.Trim().ToUpper() -eq $des } | Select-Object -First 1
if (-not $fila -and $Accion -notin @('general','importar')) { L "No encontré $des en DESARROLLOS.csv."; Salir 1 }

switch ($Accion) {
'copiar' {
  $raiz = $null; foreach ($r in 'Z:\', '\\192.168.16.5\contraloria\') { if (Test-Path -LiteralPath (Join-Path $r 'SOLICITUDES')) { $raiz = $r; break } }
  if (-not $raiz) { L 'No encontré la carpeta de Contraloría. Revisa la red o la VPN.'; Salir 1 }
  function EnServidor($ruta) { if ($ruta -like 'Z:\*') { return (Join-Path $raiz $ruta.Substring(3)) } else { return $ruta } }
  $anio = $(if ($Mes -match '^(\d{4})-') { [int]$Matches[1] } else { (Get-Date).Year })
  L "1 de 3 · Copiando las validaciones de comisiones $anio..."
  foreach ($par in (FuentesValidaciones $raiz $anio)) {
    $src = $par[0]; $n = 0
    if (-not (Test-Path -LiteralPath $src)) { L "   ✖ $($par[2]): no encontré la carpeta $src"; continue }
    Get-ChildItem -LiteralPath $src -Directory | ForEach-Object {
      robocopy $_.FullName (Join-Path $base "insumos\$($par[1])\$(NombreLocal $_.Name $anio)") *.xlsx /S /XF '~$*' /XO /NJH /NJS /NP /NFL /NDL | Out-Null; $n++ }
    L "   ✔ $($par[2]): $n carpetas"
  }
  L "2 de 3 · Copiando tu control de $des (el más reciente)..."
  $srcCtl = EnServidor $fila.CARPETA_CONTROLES_SERVIDOR; $dstCtl = Join-Path $base "insumos\controles\$des"
  New-Item -ItemType Directory -Force -Path $dstCtl | Out-Null
  if (-not (Test-Path -LiteralPath $srcCtl)) { L "   ✖ No encontré la carpeta del control: $srcCtl"; Salir 1 }
  $todos = @(Get-ChildItem -LiteralPath $srcCtl -File | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -like '.xls*' })
  $suyos = @($todos | Where-Object { $_.Name.ToUpper().Contains($des) }); if ($suyos) { $todos = $suyos }   # carpeta con controles de varios desarrollos
  $elegidos = @()
  foreach ($p in 'HABITACIONAL','COMERCIAL') { $x = $todos | Where-Object { $_.Name.ToUpper().Contains($p) } | Sort-Object LastWriteTime -Descending | Select-Object -First 1; if ($x) { $elegidos += $x } }
  if (-not $elegidos) { $elegidos = @($todos | Sort-Object LastWriteTime -Descending | Select-Object -First 1) }
  if (-not $elegidos) { L '   ✖ La carpeta del control no tiene archivos de Excel.'; Salir 1 }
  foreach ($x in $elegidos) { robocopy $x.DirectoryName $dstCtl $x.Name /XO /NJH /NJS /NP /NFL /NDL | Out-Null; L ("   ✔ {0}  (guardado el {1:dd/MM/yyyy})" -f $x.Name, $x.LastWriteTime) }
  L '3 de 3 · Copiando tus reportes mensuales entregados (solo para comparar)...'
  $srcRep = EnServidor $fila.CARPETA_REPORTES_SERVIDOR; $otroAnio = $srcRep -replace '\\20\d\d(?=\\|$)', ('\' + $anio); if (Test-Path -LiteralPath $otroAnio) { $srcRep = $otroAnio }; $dstRep = Join-Path $base "insumos\reportes_entregados\$des"
  New-Item -ItemType Directory -Force -Path $dstRep | Out-Null
  if (-not (Test-Path -LiteralPath $srcRep)) { L "   ⚠ No encontré la carpeta de reportes: $srcRep (no es grave; solo no se podrá comparar)" }
  else {
    $k = 0
    Get-ChildItem -LiteralPath $srcRep -Recurse -File -Filter 'REPORTE*.xls*' | Where-Object { $_.Name -notlike '~$*' } | ForEach-Object {
      robocopy $_.DirectoryName $dstRep $_.Name /XO /NJH /NJS /NP /NFL /NDL | Out-Null; $k++ }
    L "   ✔ $k reportes"
  }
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
  L '1 de 4 · Leyendo las validaciones (solo las que cambiaron)...'
  if ((Py @((Join-Path $base 'codigo\preparar_insumos.py'), 'validaciones')) -ne 0) { L '✖ Hubo un error al leer las validaciones.'; Salir 1 }
  L "2 de 4 · Armando el reporte de $des $nm $anio y comparándolo contra el que entregaste..."
  L '@@RESUMEN_INICIO'
  $c = Py @((Join-Path $base 'codigo\reporte_desarrollo.py'), $des, $Mes)
  L '@@RESUMEN_FIN'
  if ($c -ne 0) { L '✖ Hubo un error al armar el reporte.'; Salir 1 }
  $rep = Join-Path $base "reportes\REPORTE MENSUAL $des $nm $anio.xlsx"
  L '3 de 4 · Dando formato (tablas dinámicas CONTRATADOS y COMISIONES)...'
  & powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\formato_reporte_mensual.ps1') $rep $des $nm $anio 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  L '4 de 4 · Tabla dinámica de comparación...'
  & powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\comparacion_entregado.ps1') $rep 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  L ("@@REPORTE=" + (Entregar (Join-Path $baseReal "reportes\REPORTE MENSUAL $des $nm $anio.xlsx")))
  L 'Listo. El reporte quedó guardado.'
  Salir 0
}
'general' {
  L '1 de 2 · Juntando los masters de todos los desarrollos en un solo archivo...'
  if ((Py @((Join-Path $base 'codigo\master_general.py'))) -ne 0) { L '✖ Hubo un error al armar el master general.'; Salir 1 }
  L '2 de 2 · Creando las tablas dinámicas en Excel...'
  & powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\crear_tablas_master_general.ps1') (Join-Path $base 'MASTER GENERAL DE CONTROLES.xlsx') 2>&1 | ForEach-Object { $t = $_.ToString(); if ($t.Trim()) { L $t } }
  L ("@@GENERAL=" + (Entregar (Join-Path $baseReal 'MASTER GENERAL DE CONTROLES.xlsx')))
  L 'Listo. El master general quedó guardado.'
  Salir 0
}
default { L "Acción desconocida: $Accion"; Salir 1 }
}
