# 0. COPIAR INSUMOS DEL SERVIDOR: copia (solo lectura) validaciones, controles y reportes del especialista.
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

Write-Host ''; Write-Host '[1/5] Revisando que el equipo tenga lo necesario...' -ForegroundColor Yellow
python -c "import pandas, numpy, openpyxl, pyxlsb" 2>$null
if ($LASTEXITCODE -ne 0) { Write-Host '  FALTA: Python con pandas, numpy, openpyxl y pyxlsb. Ver LEEME, seccion Requisitos.' -ForegroundColor Red; Fin 1 }
Write-Host '  Python y librerias: OK' -ForegroundColor Green
$raiz = $null; foreach ($r in 'Z:\', '\\192.168.16.5\contraloria\') { if (Test-Path -LiteralPath (Join-Path $r 'SOLICITUDES')) { $raiz = $r; break } }
if (-not $raiz) { Write-Host '  No se encontro la carpeta de Contraloria (Z:\ ni \\192.168.16.5\contraloria). Conectese a la red o VPN.' -ForegroundColor Red; Fin 1 }
Write-Host "  Carpeta de Contraloria: $raiz" -ForegroundColor Green
function EnServidor($ruta) { if ($ruta -like 'Z:\*') { return (Join-Path $raiz $ruta.Substring(3)) } else { return $ruta } }

Write-Host ''; Write-Host '[2/5] Copiando validaciones de comisiones 2026 (Terrenos, Upgrade y Casas Premium)...' -ForegroundColor Yellow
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

Write-Host ''; Write-Host "[3/5] Copiando el control de $des (el mas reciente)..." -ForegroundColor Yellow
$srcCtl = EnServidor $fila.CARPETA_CONTROLES_SERVIDOR; $dstCtl = Join-Path $base "insumos\controles\$des"
New-Item -ItemType Directory -Force -Path $dstCtl | Out-Null
if (-not (Test-Path -LiteralPath $srcCtl)) { Write-Host "  No se encontro $srcCtl" -ForegroundColor Red }
else {
  $todos = Get-ChildItem -LiteralPath $srcCtl -File | Where-Object { $_.Name -notlike '~$*' -and $_.Extension -like '.xls*' }
  $elegidos = @()
  foreach ($p in 'HABITACIONAL','COMERCIAL') { $x = $todos | Where-Object { $_.Name.ToUpper().Contains($p) } | Sort-Object LastWriteTime -Descending | Select-Object -First 1; if ($x) { $elegidos += $x } }
  if (-not $elegidos) { $elegidos = @($todos | Sort-Object LastWriteTime -Descending | Select-Object -First 1) }
  foreach ($x in $elegidos) { robocopy $x.DirectoryName $dstCtl $x.Name /XO /NJH /NJS /NP /NFL /NDL | Out-Null; Write-Host ("  {0}  ({1:dd/MM/yyyy})" -f $x.Name, $x.LastWriteTime) }
}

Write-Host ''; Write-Host "[4/5] Copiando los reportes mensuales que entrego el especialista (para comparar)..." -ForegroundColor Yellow
$srcRep = EnServidor $fila.CARPETA_REPORTES_SERVIDOR; $dstRep = Join-Path $base "insumos\reportes_entregados\$des"
New-Item -ItemType Directory -Force -Path $dstRep | Out-Null
if (-not (Test-Path -LiteralPath $srcRep)) { Write-Host "  No se encontro $srcRep" -ForegroundColor Red }
else {
  Get-ChildItem -LiteralPath $srcRep -Recurse -File -Filter 'REPORTE MENSUAL*.xls*' | Where-Object { $_.Name -notlike '~$*' } | ForEach-Object {
    robocopy $_.DirectoryName $dstRep $_.Name /XO /NJH /NJS /NP /NFL /NDL | Out-Null; Write-Host "  $($_.Name)" }
}

Write-Host ''; Write-Host '[5/5] Revisando las descargas del CRM...' -ForegroundColor Yellow
$faltan = RevisarCRM $des
if ($faltan.Count -eq 0) { Get-ChildItem -LiteralPath (Join-Path $base 'insumos\crm') -File | Where-Object { $_.Name -like "*$des*" } | ForEach-Object { Write-Host ("  {0}  ({1:dd/MM/yyyy HH:mm})" -f $_.Name, $_.LastWriteTime) -ForegroundColor Green } }
else { Write-Host '  FALTAN estas descargas del CRM (ver LEEME, paso 2):' -ForegroundColor Red; $faltan | ForEach-Object { Write-Host "    $_" -ForegroundColor Red } }

Write-Host ''; Write-Host 'LISTO. Nada se modifico en el servidor; solo se hicieron copias en la carpeta insumos.' -ForegroundColor Green
Fin 0
