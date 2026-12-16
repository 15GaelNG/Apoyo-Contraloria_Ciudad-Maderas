param([string]$Project, [string]$Scratch)
$ErrorActionPreference = 'Stop'
$user = Join-Path $Project 'MACRO REPORTE DE ELECTRODOMESTICOS Y CERTIFICADO DE MTTO.xlsm'
$crm30 = 'C:\Users\CIUDAD MADERAS\Downloads\Reporte de clientes finalizados al 30112026_2026-11-30_v1796066204522.xlsx'
$code = [IO.File]::ReadAllText((Join-Path $Scratch 'modPreparar.bas'), [Text.Encoding]::UTF8)
$work = Join-Path $Scratch 'prueba_resp'
if (Test-Path $work) { Remove-Item -LiteralPath $work -Recurse -Force -Confirm:$false }
# Carpeta normal y carpeta profunda: el archivo abre, pero "Respaldos\<nombre> respaldo <fecha>" pasa de 218.
$normal = Join-Path $work 'normal'
$largo = Join-Path $work ('carpeta_muy_larga_' + ('x' * 60))
New-Item -ItemType Directory -Path $normal, $largo | Out-Null
$nombre = 'MACRO REPORTE DE ELECTRODOMESTICOS Y CERTIFICADO DE MTTO 08-12-26 2.0.xlsm'
$relleno = 205 - (Join-Path $largo $nombre).Length
if ($relleno -gt 0) { $largo = Join-Path $largo ('y' * $relleno); New-Item -ItemType Directory -Path $largo | Out-Null }

$antes = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xl = New-Object -ComObject Excel.Application
$mio = @(Get-Process EXCEL | Where-Object { $antes -notcontains $_.Id } | ForEach-Object { $_.Id })
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
    foreach ($dir in @($normal, $largo)) {
        $dest = Join-Path $dir $nombre
        Copy-Item -LiteralPath $user -Destination $dest
        "=== ruta archivo: " + $dest.Length + " caracteres"
        $wb = $xl.Workbooks.Open($dest)
        $comp = $wb.VBProject.VBComponents.Item('modPreparar')
        if ($dir -eq $normal) {
            $viejo = $comp.CodeModule.Lines(1, $comp.CodeModule.CountOfLines)
            [IO.File]::WriteAllText((Join-Path $work 'modulo_usuario.bas'), $viejo, [Text.Encoding]::UTF8)
        }
        $comp.CodeModule.DeleteLines(1, $comp.CodeModule.CountOfLines)
        $comp.CodeModule.AddFromString($code)
        $ok = $xl.Run("'" + $wb.Name + "'!GuardarRespaldo")
        "GuardarRespaldo directo: $ok"
        $res = $xl.Run("'" + $wb.Name + "'!EjecutarPreparacion", $crm30, $false)
        $res
        Get-ChildItem -LiteralPath (Join-Path $dir 'Respaldos') | ForEach-Object { "  respaldo: " + $_.Name + " (" + $_.Length + ")" }
        $wb.Close($false)
    }
}
finally {
    try { $xl.Quit() } catch {}
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    Start-Sleep -Milliseconds 500
    foreach ($p in $mio) { Stop-Process -Id $p -Force -ErrorAction SilentlyContinue }
}
