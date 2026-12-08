@echo off
title Actualizar master por desarrollo
powershell -ExecutionPolicy Bypass -NoProfile -File "%~dp0..\codigo\actualizar_master_desarrollo.ps1"
