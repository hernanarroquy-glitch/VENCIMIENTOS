# Activa en la PC que envía los correos la revisión de pedidos del equipo (cada 5 minutos, sin ventana visible).
# Los pedidos los dejan las otras PC en la carpeta "solicitudes" al pulsar los botones de envío de la aplicación.
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbs = Join-Path $dir 'ProcesarSolicitudes.vbs'
Set-Content -Path $vbs -Encoding ASCII -Value ('CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""' + (Join-Path $dir 'EnviarCalendarios.ps1') + '"" -ProcesarSolicitudes", 0, False')
$acc = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('"' + $vbs + '"') -WorkingDirectory $dir
$dis = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Days 3650)
$aj = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName 'Vencimientos PJ - Solicitudes' -Action $acc -Trigger $dis -Settings $aj -Description 'Procesa los pedidos de envio de las PC del equipo (cada 5 minutos).' -Force | Out-Null
Write-Host ''
Write-Host 'Listo: esta PC revisa cada 5 minutos los pedidos de envio del equipo.' -ForegroundColor Green
Write-Host 'Para desactivarlo: Programador de tareas > "Vencimientos PJ - Solicitudes" > Eliminar.'
Write-Host ''
