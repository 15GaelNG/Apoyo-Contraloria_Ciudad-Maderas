@echo off
title Copiar insumos del servidor
powershell -ExecutionPolicy Bypass -NoProfile -File "%~dp0..\codigo\copiar_insumos.ps1"
