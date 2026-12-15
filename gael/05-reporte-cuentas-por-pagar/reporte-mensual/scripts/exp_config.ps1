param([string]$Archivo, [string]$Salida)
$xl = New-Object -ComObject Excel.Application; $xl.Visible=$false; $xl.DisplayAlerts=$false
try {
  $wb = $xl.Workbooks.Open($Archivo, 0, $true); $cfg = $wb.Worksheets.Item('CONFIGURACION')
  $cfg.PageSetup.PrintArea = '$B$2:$E$46'; $cfg.PageSetup.Zoom = $false; $cfg.PageSetup.FitToPagesWide = 1; $cfg.PageSetup.FitToPagesTall = 1
  $cfg.ExportAsFixedFormat(0, $Salida); 'ok'
} catch { 'ERROR ' + $_.Exception.Message } finally { try { $wb.Close($false) } catch {}; $xl.Quit() }
