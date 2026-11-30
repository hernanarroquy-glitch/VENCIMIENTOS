# Funciones de correo compartidas por ConfigurarEnvio.ps1 y EnviarCalendarios.ps1.
# Puerto 465 (SSL directo): se usa el componente CDO de Windows, porque Send-MailMessage no lo soporta.
# Puerto 587 (STARTTLS): se usa Send-MailMessage.

function Normalizar-Servidor([string]$s) {
  $s = ($s + '').Trim().ToLower()
  if (-not $s -or $s -eq 'gmail.com' -or $s -eq 'gmail' -or $s -eq 'smtp.gmail') { return 'smtp.gmail.com' }
  return $s
}

function Puerto-Disponible([string]$servidor) {
  foreach ($p in 465, 587) {
    try {
      $c = New-Object System.Net.Sockets.TcpClient
      $ar = $c.BeginConnect($servidor, $p, $null, $null)
      $ok = $ar.AsyncWaitHandle.WaitOne(5000, $false) -and $c.Connected
      $c.Close()
      if ($ok) { return $p }
    } catch { }
  }
  return $null
}

function Enviar-Correo($cfg, [string[]]$para, [string]$asunto, [string]$cuerpo, [switch]$Html) {
  $de = if ($cfg.Nombre) { '"' + $cfg.Nombre + '" <' + $cfg.Remitente + '>' } else { $cfg.Remitente }
  if ([int]$cfg.Puerto -eq 465) {
    $msg = New-Object -ComObject CDO.Message
    $s = 'http://schemas.microsoft.com/cdo/configuration/'
    $f = $msg.Configuration.Fields
    $f.Item($s + 'sendusing') = 2
    $f.Item($s + 'smtpserver') = $cfg.Servidor
    $f.Item($s + 'smtpserverport') = 465
    $f.Item($s + 'smtpusessl') = $true
    $f.Item($s + 'smtpauthenticate') = 1
    $f.Item($s + 'sendusername') = $cfg.Credencial.UserName
    $f.Item($s + 'sendpassword') = $cfg.Credencial.GetNetworkCredential().Password
    $f.Item($s + 'smtpconnectiontimeout') = 60
    $f.Update()
    $msg.BodyPart.Charset = 'utf-8'
    $msg.From = $de
    $msg.To = ($para -join ', ')
    $msg.Subject = $asunto
    if ($Html) { $msg.HTMLBody = $cuerpo; $msg.HTMLBodyPart.Charset = 'utf-8' } else { $msg.TextBody = $cuerpo; $msg.TextBodyPart.Charset = 'utf-8' }
    $msg.Send()
  } else {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $p = @{ SmtpServer = $cfg.Servidor; Port = [int]$cfg.Puerto; UseSsl = $true; Credential = $cfg.Credencial; From = $de; To = $para; Subject = $asunto; Body = $cuerpo; Encoding = [Text.Encoding]::UTF8 }
    if ($Html) { $p.BodyAsHtml = $true }
    Send-MailMessage @p
  }
}

# Mensaje de error entendible para los casos más comunes
function Explicar-Error([string]$e) {
  if ($e -match '535|534|5\.7\.8|5\.7\.0|Username and Password|autentic|authentic|not accepted') { return "Gmail rechazo usuario/contrasena. Use una CONTRASENA DE APLICACION de 16 letras (no la contrasena normal): https://myaccount.google.com/apppasswords  ($e)" }
  if ($e -match 'transport|conectar|connect|timed out|tiempo') { return "No se pudo conectar con el servidor de correo (puerto bloqueado o sin internet). ($e)" }
  return $e
}
