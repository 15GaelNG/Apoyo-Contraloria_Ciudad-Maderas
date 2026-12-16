@echo off
rem ===========================================================================================
rem  Instalador de la Bitacora: abre la ventana de instalacion (instalar.ps1, junto a este archivo).
rem  Doble clic y listo. No pide permisos de administrador. Se puede volver a correr para reparar.
rem
rem  Opciones (para Ayrton):  instalar.cmd -Raiz D:\BitacoraPrueba    instala en otra carpeta (ensayo)
rem                           instalar.cmd -Auto                      sin clics (pruebas automatizadas)
rem                           instalar.cmd -Captura C:\carpeta        guarda cada pantalla como PNG
rem ===========================================================================================
setlocal
if not exist "%~dp0instalar.ps1" (
  echo.
  echo  Falta instalar.ps1 junto a este archivo. Descarga otra vez la carpeta completa que te compartio Ayrton.
  echo.
  pause
  exit /b 1
)
where powershell >nul 2>nul || (
  echo  No se encontro PowerShell en esta computadora. Avisale a Ayrton.
  pause
  exit /b 1
)
rem "start": esta ventana negra se cierra de inmediato y solo queda la del instalador.
start "" powershell -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0instalar.ps1" %*
exit /b 0
