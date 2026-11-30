# Configuracion del envio automatico de calendarios de vencimientos.
# Se ejecuta una sola vez (o para cambiar la cuenta). Guarda la cuenta de correo cifrada para el usuario
# de Windows actual y programa la tarea diaria a las 8:00 (el script solo envia del dia 1 al 7, una vez por mes).
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $dir 'CorreoSMTP.ps1')
$cfgDir = Join-Path $env:APPDATA 'VencimientosPJ'
New-Item -ItemType Directory -Force $cfgDir | Out-Null
$cfgFile = Join-Path $cfgDir 'smtp.xml'

Write-Host ''
Write-Host '=== Envio automatico de calendarios de vencimientos ===' -ForegroundColor Cyan
Write-Host 'Con Gmail se necesita una CONTRASENA DE APLICACION (16 letras), no la contrasena normal.'
Write-Host 'Requiere la verificacion en dos pasos activa. Se crea en: https://myaccount.google.com/apppasswords'
Write-Host ''
$rem = Read-Host 'Correo remitente [hernanarroquy@gmail.com]'
if (-not $rem) { $rem = 'hernanarroquy@gmail.com' }
$rem = $rem.Trim().ToLower()
$srv = Read-Host 'Servidor SMTP [smtp.gmail.com]'
$srv = Normalizar-Servidor $srv
$nom = Read-Host 'Nombre que vera el cliente [ESTUDIO FERRARI - CALEND. DE VTOS.]'
if (-not $nom) { $nom = 'ESTUDIO FERRARI - CALEND. DE VTOS.' }

Write-Host "Probando conexion con $srv ..."
$port = Puerto-Disponible $srv
if (-not $port) { Write-Host "No hay conexion con $srv en los puertos 465 ni 587 (revise internet, antivirus o firewall)." -ForegroundColor Red; exit 1 }
Write-Host "Conexion OK por el puerto $port." -ForegroundColor Green

$esGmail = $srv -eq 'smtp.gmail.com'
while ($true) {
  $pw = Read-Host 'Contrasena de aplicacion (puede pegarla con o sin espacios)' -AsSecureString
  $plano = (New-Object System.Management.Automation.PSCredential('x', $pw)).GetNetworkCredential().Password -replace '\s', ''
  if ($esGmail -and $plano.Length -ne 16) {
    Write-Host "La contrasena ingresada tiene $($plano.Length) caracteres. La contrasena de aplicacion de Gmail tiene 16 letras." -ForegroundColor Yellow
    $r = Read-Host 'Ingresarla de nuevo? (S/N)'
    if ($r -match '^[sS]') { continue }
  }
  break
}
$cred = New-Object System.Management.Automation.PSCredential($rem, (ConvertTo-SecureString $plano -AsPlainText -Force))
$cfg = @{ Servidor = $srv; Puerto = [int]$port; Remitente = $rem; Nombre = $nom; Credencial = $cred }
$cfg | Export-Clixml -Path $cfgFile
Write-Host "Cuenta guardada (cifrada para este usuario de Windows)." -ForegroundColor Green
# para que la aplicacion muestre que cuenta esta configurada (sin contrasena)
$info = [ordered]@{ remitente = $rem; nombre = $nom; servidor = $srv; puerto = [int]$port; configurada = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME; usuario = $env:USERNAME; prueba = $false }
try { [IO.File]::WriteAllText((Join-Path $dir 'cuenta_envio.json'), ($info | ConvertTo-Json), (New-Object Text.UTF8Encoding($false))) } catch { }

$r = Read-Host "Enviar un correo de prueba a $rem ? (S/N)"
if ($r -match '^[sS]') {
  try {
    Enviar-Correo $cfg @($rem) 'Prueba - Envio de calendarios de vencimientos' 'La cuenta quedo configurada correctamente para el envio automatico de calendarios de vencimientos.'
    Write-Host 'Correo de prueba ENVIADO. Reviselo en su bandeja de entrada.' -ForegroundColor Green
  } catch {
    Write-Host ('NO se pudo enviar: ' + (Explicar-Error $_.Exception.Message)) -ForegroundColor Red
    Write-Host 'Corrija el dato y vuelva a ejecutar este configurador.'
  }
}

$tarea = 'Vencimientos PJ - Envio mensual'
$accion = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + (Join-Path $dir 'EnviarCalendarios.ps1') + '"') -WorkingDirectory $dir
$disparador = New-ScheduledTaskTrigger -Daily -At '08:00'
$ajustes = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName $tarea -Action $accion -Trigger $disparador -Settings $ajustes -Description 'Envia el calendario mensual de vencimientos (dias 1 a 7, una vez por cliente y mes).' -Force | Out-Null
Write-Host "Tarea programada: '$tarea' (todos los dias 08:00; envia del 1 al 7 de cada mes, una sola vez por cliente)." -ForegroundColor Green
Write-Host 'Si la PC esta apagada a esa hora, se ejecuta al encenderla.'
# Pedidos de las otras PC del equipo (carpeta "solicitudes"): se revisan cada 5 minutos, sin ventana visible
$vbs = Join-Path $dir 'ProcesarSolicitudes.vbs'
Set-Content -Path $vbs -Encoding ASCII -Value ('CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""' + (Join-Path $dir 'EnviarCalendarios.ps1') + '"" -ProcesarSolicitudes", 0, False')
$accS = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('"' + $vbs + '"') -WorkingDirectory $dir
$disS = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5) -RepetitionDuration (New-TimeSpan -Days 3650)
$ajS = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30)
Register-ScheduledTask -TaskName 'Vencimientos PJ - Solicitudes' -Action $accS -Trigger $disS -Settings $ajS -Description 'Procesa los pedidos de envio de las PC del equipo (cada 5 minutos).' -Force | Out-Null
Write-Host "Tarea 'Vencimientos PJ - Solicitudes' (cada 5 minutos): procesa los pedidos de envio de las otras PC." -ForegroundColor Green
# Boton "Enviar correo de prueba" de la aplicacion: enlace vencpj: asociado a este script (solo usuario actual)
$proto = 'HKCU:\Software\Classes\vencpj'
New-Item -Path "$proto\shell\open\command" -Force | Out-Null
Set-ItemProperty -Path $proto -Name '(default)' -Value 'URL:Vencimientos PJ - correo de prueba'
Set-ItemProperty -Path $proto -Name 'URL Protocol' -Value ''
Set-ItemProperty -Path "$proto\shell\open\command" -Name '(default)' -Value ('powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + (Join-Path $dir 'EnviarCalendarios.ps1') + '" -Url "%1"')
Write-Host 'Boton "Enviar correo de prueba" de la aplicacion habilitado en esta PC.' -ForegroundColor Green
Write-Host ''
