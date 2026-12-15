# 2. REPORTE MENSUAL POR DESARROLLO (formato del especialista) + comparacion contra el reporte que entrego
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

Titulo '2. REPORTE MENSUAL POR DESARROLLO'
$fila = PedirDesarrollo; $des = $fila.DESARROLLO.Trim().ToUpper()
$mes = Read-Host 'Mes del reporte en formato AAAA-MM (ejemplo 2026-09)'
if ($mes -notmatch '^\d{4}-\d{2}$') { Write-Host 'Formato no valido. Ejemplo: 2026-09' -ForegroundColor Red; Fin 1 }
$MESES = 'ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'
$anio = $mes.Substring(0,4); $nm = $MESES[[int]$mes.Substring(5,2) - 1]
$faltan = RevisarCRM $des
if ($faltan.Count -gt 0) { Write-Host 'Faltan descargas del CRM (ver LEEME, paso 2):' -ForegroundColor Red; $faltan | ForEach-Object { Write-Host "  $_" -ForegroundColor Red }; Fin 1 }
Write-Host '[1/4] Leyendo validaciones (solo las que cambiaron)...' -ForegroundColor Yellow
python (Join-Path $base 'codigo\preparar_insumos.py') validaciones
if ($LASTEXITCODE -ne 0) { Write-Host 'Hubo un error. Revise el mensaje de arriba.' -ForegroundColor Red; Fin 1 }
Write-Host "[2/4] Armando el reporte de $des $nm $anio y comparando contra el especialista..." -ForegroundColor Yellow
python (Join-Path $base 'codigo\reporte_desarrollo.py') $des $mes
if ($LASTEXITCODE -ne 0) { Write-Host 'Hubo un error. Revise el mensaje de arriba.' -ForegroundColor Red; Fin 1 }
$rep = Join-Path $base "reportes\REPORTE MENSUAL $des $nm $anio.xlsx"
Write-Host '[3/4] Dando formato (tablas dinamicas CONTRATADOS y COMISIONES)...' -ForegroundColor Yellow
& powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\formato_reporte_mensual.ps1') $rep $des $nm $anio
Write-Host '[4/4] Tabla dinamica de comparacion...' -ForegroundColor Yellow
& powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\comparacion_entregado.ps1') $rep
Write-Host ''; Write-Host 'LISTO.' -ForegroundColor Green
Write-Host "  Reporte: $(Join-Path $baseReal "reportes\REPORTE MENSUAL $des $nm $anio.xlsx")"
Fin 0
