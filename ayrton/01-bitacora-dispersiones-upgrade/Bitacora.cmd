@echo off
rem Abre la app de la bitacora (http://127.0.0.1:8765) SIN ventana negra: corre con pythonw.exe.
rem Lo que se imprimiria va a salida\bitacora_app.log; si algo truena sale un aviso de Windows.
rem Para ver la consola (diagnostico):  Bitacora.cmd consola
rem Usa el Python instalado (firmado) para que Windows no lo bloquee.
chcp 65001 >nul
setlocal
set "AQUI=%~dp0"
set "PY="
if exist "%AQUI%tools\python_base.txt" set /p PY=<"%AQUI%tools\python_base.txt"
if not defined PY for /f "delims=" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PY=%%i"
if not defined PY set "PY=python"
for %%I in ("%PY%") do set "PYW=%%~dpIpythonw.exe"
if /i not "%~1"=="consola" if exist "%PYW%" (
  start "" "%PYW%" -X utf8 "%AQUI%tools\arranque.py" bitacora app
  exit /b 0
)
"%PY%" -X utf8 "%AQUI%tools\arranque.py" bitacora app
if errorlevel 1 (
  echo.
  echo Algo fallo. Toma captura de esta ventana y mandala a Ayrton.
  powershell -NoProfile -Command "Add-Type -AssemblyName PresentationFramework; [void][System.Windows.MessageBox]::Show('La Bitacora se cerro por un error. Abre la ventana negra de la barra de tareas, tomale captura y mandasela a Ayrton.','Bitacora')" >nul 2>nul
  pause
)
