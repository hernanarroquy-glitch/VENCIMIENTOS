@echo off
rem Genera los correos del mes como archivos, SIN enviarlos, para revisarlos
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0EnviarCalendarios.ps1" -Prueba
if exist "%~dp0envios_prueba" start "" "%~dp0envios_prueba"
pause
