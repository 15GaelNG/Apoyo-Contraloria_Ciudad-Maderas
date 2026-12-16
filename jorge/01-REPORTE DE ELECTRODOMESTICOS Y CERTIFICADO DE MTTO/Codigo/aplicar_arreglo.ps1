param([string]$Target, [string]$Project, [string]$Scratch)
$ErrorActionPreference = 'Stop'
$s = [IO.File]::Open($Target, 'Open', 'ReadWrite', 'None'); $s.Close()
$resp = Join-Path $Project ('Respaldos\MACRO 08-12-26 2.0 antes ajuste respaldo ' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.xlsm')
Copy-Item -LiteralPath $Target -Destination $resp
"respaldo: $resp"
$code = [IO.File]::ReadAllText((Join-Path $Scratch 'modPreparar.bas'), [Text.Encoding]::UTF8)
function Norm($t) { ($t -replace "`r`n", "`n").TrimEnd() }
$refs = @{
    'antes_respaldo' = Norm ([IO.File]::ReadAllText((Join-Path $Scratch 'modPreparar_antes_respaldo.bas'), [Text.Encoding]::UTF8))
    'antes_crm'      = Norm ([IO.File]::ReadAllText((Join-Path $Scratch 'modPreparar_antes_crm.bas'), [Text.Encoding]::UTF8))
    'nueva'          = Norm $code
}
$antes = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$xl = New-Object -ComObject Excel.Application
$mio = @(Get-Process EXCEL | Where-Object { $antes -notcontains $_.Id } | ForEach-Object { $_.Id })
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3
    $wb = $xl.Workbooks.Open($Target)
    $comp = $wb.VBProject.VBComponents.Item('modPreparar')
    $actual = Norm ($comp.CodeModule.Lines(1, $comp.CodeModule.CountOfLines))
    [IO.File]::WriteAllText((Join-Path $Scratch 'modulo_ella.bas'), $actual, [Text.Encoding]::UTF8)
    $cual = ($refs.Keys | Where-Object { $refs[$_] -eq $actual }) -join ','
    "version encontrada: " + $(if ($cual) { $cual } else { 'DISTINTA (no se cambia)' })
    if ($cual -and $cual -ne 'nueva') {
        $comp.CodeModule.DeleteLines(1, $comp.CodeModule.CountOfLines)
        $comp.CodeModule.AddFromString($code)
        $n = $comp.CodeModule.CountOfLines
        "lineas: $n | CopiaRespaldo: " + $comp.CodeModule.Find('CopiaRespaldo', 1, 1, $n, 1000, $false, $false, $false)
        $wb.Save()
    }
    $wb.Close($false)
}
finally {
    try { $xl.Quit() } catch {}
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    Start-Sleep -Milliseconds 500
    foreach ($p in $mio) { Stop-Process -Id $p -Force -ErrorAction SilentlyContinue }
}
Get-Item -LiteralPath $Target | Select-Object Length, LastWriteTime | Format-List | Out-String
