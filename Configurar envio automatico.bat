@echo off
rem Configura la cuenta de correo y programa el envio mensual de calendarios
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ConfigurarEnvio.ps1"
pause
