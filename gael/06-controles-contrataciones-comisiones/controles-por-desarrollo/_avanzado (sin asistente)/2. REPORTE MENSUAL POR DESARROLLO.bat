@echo off
title Reporte mensual por desarrollo
powershell -ExecutionPolicy Bypass -NoProfile -File "%~dp0..\codigo\reporte_desarrollo.ps1"
