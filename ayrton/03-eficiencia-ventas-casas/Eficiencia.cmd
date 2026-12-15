@echo off
rem Abre la app Eficiencia (http://127.0.0.1:8766) SIN ventana negra: corre con pythonw.exe.
rem Lo que se imprimiria va a salida\eficiencia_app.log; si algo truena sale un aviso de Windows.
rem Para ver la consola (diagnostico):  Eficiencia.cmd consola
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
  start "" "%PYW%" -X utf8 "%AQUI%tools\arranque.py" eficiencia app
  exit /b 0
)
"%PY%" -X utf8 "%AQUI%tools\arranque.py" eficiencia app
if errorlevel 1 (
  echo.
  echo Algo fallo. Toma captura de esta ventana y mandala a Ayrton.
  pause
)
