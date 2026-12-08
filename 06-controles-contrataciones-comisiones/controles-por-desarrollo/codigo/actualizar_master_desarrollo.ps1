# 1. ACTUALIZAR MASTER POR DESARROLLO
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

Titulo '1. ACTUALIZAR MASTER POR DESARROLLO'
$fila = PedirDesarrollo; $des = $fila.DESARROLLO.Trim().ToUpper()
$faltan = RevisarCRM $des
if ($faltan.Count -gt 0) { Write-Host 'Faltan descargas del CRM (ver LEEME, paso 2):' -ForegroundColor Red; $faltan | ForEach-Object { Write-Host "  $_" -ForegroundColor Red }; Fin 1 }
if (-not (Get-ChildItem -LiteralPath (Join-Path $base "insumos\controles\$des") -File -ErrorAction SilentlyContinue)) { Write-Host "No hay control en insumos\controles\$des. Ejecute el boton 0." -ForegroundColor Red; Fin 1 }
Write-Host '[1/3] Leyendo validaciones (solo las que cambiaron)...' -ForegroundColor Yellow
python (Join-Path $base 'codigo\preparar_insumos.py') validaciones
if ($LASTEXITCODE -ne 0) { Write-Host 'Hubo un error. Revise el mensaje de arriba.' -ForegroundColor Red; Fin 1 }
Write-Host "[2/3] Armando el master de $des (la primera vez tarda unos minutos)..." -ForegroundColor Yellow
python (Join-Path $base 'codigo\master_desarrollo.py') $des
if ($LASTEXITCODE -ne 0) { Write-Host 'Hubo un error. Revise el mensaje de arriba.' -ForegroundColor Red; Fin 1 }
Write-Host '[3/3] Creando tablas dinamicas...' -ForegroundColor Yellow
& powershell -ExecutionPolicy Bypass -NoProfile -File (Join-Path $base 'codigo\crear_tablas_dinamicas.ps1') (Join-Path $base "Master_Comisiones_$($des)_prototipo.xlsx")
Write-Host ''; Write-Host 'LISTO.' -ForegroundColor Green
Write-Host "  Master: $(Join-Path $baseReal "Master_Comisiones_$($des)_prototipo.xlsx")"
Fin 0
