# 0. COPIAR INSUMOS DEL SERVIDOR: copia (solo lectura) validaciones y el control del especialista.
$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8; $env:PYTHONIOENCODING = 'utf-8'
$baseReal = Split-Path -Parent $PSScriptRoot
# Unidad temporal para evitar rutas largas de Windows (se quita al terminar)
$letra = $null; foreach ($l in 'M','N','O','P','Q','R','S','T','U','V','W') { if (-not (Test-Path "$($l):\")) { $letra = $l; break } }
$base = $baseReal; if ($letra) { subst "$($letra):" "$baseReal" | Out-Null; $base = "$($letra):\" }
$env:MASTER_BASE = $base
function Fin($codigo) { if ($letra) { subst "$($letra):" /D | Out-Null }; Write-Host ''; Read-Host 'Presione ENTER para cerrar'; exit $codigo }
function Titulo($t) { Write-Host ''; Write-Host '==============================================' -ForegroundColor Cyan; Write-Host "  $t" -ForegroundColor Cyan; Write-Host '==============================================' -ForegroundColor Cyan }
function PedirDesarrollo {
  $cat = Import-Csv -LiteralPath (Join-Path $base 'DESARROLLOS.csv') -Encoding UTF8
  Write-Host ('Desarrollos dados de alta: ' + (($cat | ForEach-Object { $_.DESARROLLO }) -join ', '))
  $d = Read-Host 'Desarrollo (ENTER = CMCQRO)'; if (-not $d) { $d = 'CMCQRO' }; $d = $d.Trim().ToUpper()
  $fila = $cat | Where-Object { $_.DESARROLLO.Trim().ToUpper() -eq $d } | Select-Object -First 1
  if (-not $fila) { Write-Host "El desarrollo $d no esta en DESARROLLOS.csv. Agreguelo (se abre con Excel) y vuelva a intentar." -ForegroundColor Red; Fin 1 }
  return $fila
}
function RevisarCRM($d) {
  $faltan = @()
  foreach ($n in "CRMviejo_$d.json", "CRMviejo_$($d)_historial_lotes.json", "CRMviejo_HistorialComisiones_$d.csv") {
    if (-not (Test-Path -LiteralPath (Join-Path $base "insumos\crm\$n"))) { $faltan += $n } }
  return ,$faltan
}

Titulo '0. COPIAR INSUMOS DEL SERVIDOR (solo lectura)'
$fila = PedirDesarrollo; $des = $fila.DESARROLLO.Trim().ToUpper()

Write-Host ''; Write-Host '[1/4] Revisando que el equipo tenga lo necesario...' -ForegroundColor Yellow
python -c "import pandas, numpy, openpyxl, pyxlsb" 2>$null
if ($LASTEXITCODE -ne 0) { Write-Host '  FALTA: Python con pandas, numpy, openpyxl y pyxlsb. Ver LEEME, seccion Requisitos.' -ForegroundColor Red; Fin 1 }
Write-Host '  Python y librerias: OK' -ForegroundColor Green
$raiz = '\\192.168.16.5\contraloria\'; if (-not (Test-Path -LiteralPath (Join-Path $raiz 'SOLICITUDES'))) { $raiz = $null }
if (-not $raiz) { Write-Host '  No se encontro la carpeta de Contraloria (\\192.168.16.5\contraloria). Conectese a la red o VPN.' -ForegroundColor Red; Fin 1 }
Write-Host "  Carpeta de Contraloria: $raiz" -ForegroundColor Green
function EnServidor($ruta) { return ($ruta -replace '^[A-Za-z]:\\(?=SOLICITUDES)', '\\192.168.16.5\contraloria\') }

Write-Host ''; Write-Host '[2/4] Copiando validaciones de comisiones 2026 (Terrenos, Upgrade y Casas Premium)...' -ForegroundColor Yellow
$meses = 'ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'
$fuentes = @(@('SOLICITUDES\26. VALIDACION DE COMISIONES\00. COMISIONES TERRENOS\7. COMISIONES 2026','validaciones'),
             @('SOLICITUDES\26. VALIDACION DE COMISIONES\00. COMISIONES UPGRADE\VALIDACION DE COMISIONES 2026','upgrade'),
             @('SOLICITUDES\26. VALIDACION DE COMISIONES\00. COMISIONES CASAS PREMIUM\VALIDACION DE COMISIONES 2026','casas'))
foreach ($par in $fuentes) {
  $src = Join-Path $raiz $par[0]; $n = 0
  if (-not (Test-Path -LiteralPath $src)) { Write-Host "  No se encontro $src" -ForegroundColor Red; continue }
  Get-ChildItem -LiteralPath $src -Directory | Where-Object { $u = $_.Name.ToUpper(); ($meses | Where-Object { $u.Contains($_) }).Count -gt 0 } | ForEach-Object {
    robocopy $_.FullName (Join-Path $base "insumos\$($par[1])\$($_.Name)") *.xlsx /S /XF '~$*' /XO /NJH /NJS /NP /NFL /NDL | Out-Null; $n++ }
  Write-Host ("  {0,-13} {1} carpetas de mes  ->  insumos\{0}" -f $par[1], $n)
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
Write-Host ''; Write-Host "[3/4] Copiando los controles de $des (el mas reciente de cada uno)..." -ForegroundColor Yellow
$srcCtl = EnServidor $fila.CARPETA_CONTROLES_SERVIDOR; $dstCtl = Join-Path $base "insumos\controles\$des"
New-Item -ItemType Directory -Force -Path $dstCtl | Out-Null
if (-not (Test-Path -LiteralPath $srcCtl)) { Write-Host "  No se encontro $srcCtl" -ForegroundColor Red }
else {
  $elegidos = UltimosControles (Get-ChildItem -LiteralPath $srcCtl -File) $des
  foreach ($x in $elegidos) { robocopy $x.DirectoryName $dstCtl $x.Name /XO /NJH /NJS /NP /NFL /NDL | Out-Null; Write-Host ("  {0}  ({1:dd/MM/yyyy})" -f $x.Name, $x.LastWriteTime) }
}

Write-Host ''; Write-Host '[4/4] Revisando las descargas del CRM...' -ForegroundColor Yellow
$faltan = RevisarCRM $des
if ($faltan.Count -eq 0) { Get-ChildItem -LiteralPath (Join-Path $base 'insumos\crm') -File | Where-Object { $_.Name -like "*$des*" } | ForEach-Object { Write-Host ("  {0}  ({1:dd/MM/yyyy HH:mm})" -f $_.Name, $_.LastWriteTime) -ForegroundColor Green } }
else { Write-Host '  FALTAN estas descargas del CRM (ver LEEME, paso 2):' -ForegroundColor Red; $faltan | ForEach-Object { Write-Host "    $_" -ForegroundColor Red } }

Write-Host ''; Write-Host 'LISTO. Nada se modifico en el servidor; solo se hicieron copias en la carpeta insumos.' -ForegroundColor Green
Fin 0
