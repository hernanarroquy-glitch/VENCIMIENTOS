# Ventana de configuracion de la cuenta de correo para el envio de calendarios.
# Se abre desde la aplicacion (pestana Envio > "Configurar cuenta en esta PC", enlace vencpj:cuenta?...).
# La contrasena se ingresa solo en esta ventana: se guarda cifrada para el usuario de Windows (smtp.xml)
# y nunca pasa por la aplicacion ni por la carpeta compartida. En la carpeta queda cuenta_envio.json
# (sin contrasena) para que la aplicacion muestre que cuenta esta configurada.
param([string]$Url)
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $dir 'CorreoSMTP.ps1')
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
$cfgDir = Join-Path $env:APPDATA 'VencimientosPJ'
$cfgFile = Join-Path $cfgDir 'smtp.xml'
$SERVIDORES = [ordered]@{ 'smtp.gmail.com' = 'Gmail'; 'smtp.office365.com' = 'Outlook / Hotmail / Microsoft 365'; 'smtp.mail.yahoo.com' = 'Yahoo' }

# Valores actuales (si ya hay una cuenta en esta PC)
$act = $null
if (Test-Path $cfgFile) { try { $act = Import-Clixml $cfgFile } catch { $act = $null } }
$rem = if ($act) { $act.Remitente } else { '' }
$nom = if ($act) { $act.Nombre } else { '' }
$srv = if ($act) { Normalizar-Servidor $act.Servidor } else { 'smtp.gmail.com' }

# Datos sugeridos por la aplicacion (sin contrasena). El servidor solo se toma si es uno de los conocidos.
if ($Url) {
  $q = @{}
  $qs = ($Url -split '\?', 2)[1]
  if ($qs) { foreach ($par in $qs.TrimEnd('/') -split '&') { $kv = $par -split '=', 2; if ($kv.Count -eq 2) { $q[$kv[0]] = [Uri]::UnescapeDataString($kv[1].Replace('+', ' ')) } } }
  if ($q.rem -and $q.rem -match '^[^@\s"<>,;]+@[^@\s"<>,;]+\.[A-Za-z]{2,}$') { $rem = $q.rem.ToLower() }
  if ($q.nom) { $nom = ($q.nom -replace '["<>\r\n\t]', '').Trim(); if ($nom.Length -gt 80) { $nom = $nom.Substring(0, 80) } }
  if ($q.srv -and $SERVIDORES.Contains($q.srv.ToLower())) { $srv = $q.srv.ToLower() }
}

$f = New-Object Windows.Forms.Form
$f.Text = 'Vencimientos PJ - Cuenta para el envío de calendarios'
$f.Size = New-Object Drawing.Size(560, 470); $f.StartPosition = 'CenterScreen'; $f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.TopMost = $true; $f.Font = New-Object Drawing.Font('Segoe UI', 9.5)
$y = 15
function Etiqueta([string]$t, [int]$alto = 20) { $l = New-Object Windows.Forms.Label; $l.Text = $t; $l.Location = New-Object Drawing.Point(18, $script:y); $l.Size = New-Object Drawing.Size(510, $alto); $f.Controls.Add($l); $script:y += $alto; $l }
function Campo([string]$v) { $t = New-Object Windows.Forms.TextBox; $t.Text = $v; $t.Location = New-Object Drawing.Point(18, $script:y); $t.Size = New-Object Drawing.Size(505, 24); $f.Controls.Add($t); $script:y += 34; $t }

$l0 = Etiqueta 'Esta cuenta envía los calendarios a los clientes y los correos de prueba. La contraseña se guarda cifrada solo en esta PC y para este usuario de Windows.' 40
$l0.ForeColor = [Drawing.Color]::DimGray
[void](Etiqueta 'Correo remitente')
$tRem = Campo $rem
[void](Etiqueta 'Nombre que verá el cliente')
$tNom = Campo $nom
[void](Etiqueta 'Proveedor / servidor SMTP')
$cSrv = New-Object Windows.Forms.ComboBox; $cSrv.Location = New-Object Drawing.Point(18, $y); $cSrv.Size = New-Object Drawing.Size(505, 24)
foreach ($k in $SERVIDORES.Keys) { [void]$cSrv.Items.Add($k + '  (' + $SERVIDORES[$k] + ')') }
$cSrv.Text = if ($SERVIDORES.Contains($srv)) { $srv + '  (' + $SERVIDORES[$srv] + ')' } else { $srv }
$f.Controls.Add($cSrv); $y += 34
$lPw = Etiqueta 'Contraseña de aplicación'
$tPw = Campo ''; $tPw.UseSystemPasswordChar = $true
$lAyuda = New-Object Windows.Forms.LinkLabel; $lAyuda.Location = New-Object Drawing.Point(18, ($y - 6)); $lAyuda.Size = New-Object Drawing.Size(505, 36)
$lAyuda.Text = 'Gmail: requiere verificación en dos pasos y una contraseña de aplicación de 16 letras. Crearla en myaccount.google.com/apppasswords'
$lAyuda.LinkArea = New-Object Windows.Forms.LinkArea(($lAyuda.Text.IndexOf('myaccount')), 34)
$lAyuda.add_LinkClicked({ Start-Process 'https://myaccount.google.com/apppasswords' })
$f.Controls.Add($lAyuda); $y += 34
if ($act) { $lPw.Text = 'Contraseña de aplicación (vacía = mantener la actual)' }
$chk = New-Object Windows.Forms.CheckBox; $chk.Text = 'Enviar un correo de prueba al remitente antes de guardar (recomendado)'; $chk.Checked = $true
$chk.Location = New-Object Drawing.Point(18, $y); $chk.Size = New-Object Drawing.Size(505, 24); $f.Controls.Add($chk); $y += 30
$lEst = New-Object Windows.Forms.Label; $lEst.Location = New-Object Drawing.Point(18, $y); $lEst.Size = New-Object Drawing.Size(505, 40); $f.Controls.Add($lEst); $y += 44
$bOk = New-Object Windows.Forms.Button; $bOk.Text = 'Guardar'; $bOk.Location = New-Object Drawing.Point(328, $y); $bOk.Size = New-Object Drawing.Size(95, 30)
$bNo = New-Object Windows.Forms.Button; $bNo.Text = 'Cancelar'; $bNo.Location = New-Object Drawing.Point(428, $y); $bNo.Size = New-Object Drawing.Size(95, 30); $bNo.DialogResult = 'Cancel'
$f.Controls.Add($bOk); $f.Controls.Add($bNo); $f.AcceptButton = $bOk; $f.CancelButton = $bNo

function Estado([string]$t, [string]$color) { $lEst.Text = $t; $lEst.ForeColor = [Drawing.Color]::$color; $f.Refresh() }

$bOk.add_Click({
  $r = $tRem.Text.Trim().ToLower(); $n = ($tNom.Text -replace '["<>\r\n\t]', '').Trim()
  $s = Normalizar-Servidor (($cSrv.Text -split '\s')[0])
  if ($r -notmatch '^[^@\s"<>,;]+@[^@\s"<>,;]+\.[A-Za-z]{2,}$') { Estado 'Ingrese un correo remitente valido.' 'Firebrick'; return }
  if ($s -notmatch '^[a-z0-9.\-]+$') { Estado 'Servidor SMTP invalido.' 'Firebrick'; return }
  $pw = $tPw.Text -replace '\s', ''
  if (-not $pw) {
    if ($act -and $act.Remitente -eq $r) { $pw = $act.Credencial.GetNetworkCredential().Password }
    else { Estado 'Ingrese la contrasena de aplicacion.' 'Firebrick'; return }
  }
  if ($s -eq 'smtp.gmail.com' -and $pw.Length -ne 16) { Estado "La contrasena tiene $($pw.Length) caracteres: la contrasena de aplicacion de Gmail tiene 16 letras." 'Firebrick'; return }
  $bOk.Enabled = $false
  try {
    Estado "Probando conexion con $s ..." 'DimGray'
    $port = Puerto-Disponible $s
    if (-not $port) { Estado "No hay conexion con $s en los puertos 465 ni 587 (internet, antivirus o firewall)." 'Firebrick'; return }
    $cred = New-Object System.Management.Automation.PSCredential($r, (ConvertTo-SecureString $pw -AsPlainText -Force))
    $cfg = @{ Servidor = $s; Puerto = [int]$port; Remitente = $r; Nombre = $n; Credencial = $cred }
    if ($chk.Checked) {
      Estado "Enviando correo de prueba a $r ..." 'DimGray'
      try { Enviar-Correo $cfg @($r) 'Prueba - Cuenta de envio de calendarios de vencimientos' ('La cuenta quedo configurada correctamente para el envio de calendarios de vencimientos.' + "`r`n`r`nRemitente: " + $n + ' <' + $r + '>') }
      catch { Estado ('No se guardo: la prueba fallo. ' + (Explicar-Error $_.Exception.Message)) 'Firebrick'; return }
    }
    New-Item -ItemType Directory -Force $cfgDir | Out-Null
    $cfg | Export-Clixml -Path $cfgFile
    $info = [ordered]@{ remitente = $r; nombre = $n; servidor = $s; puerto = [int]$port; configurada = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME; usuario = $env:USERNAME; prueba = [bool]$chk.Checked }
    try { [IO.File]::WriteAllText((Join-Path $dir 'cuenta_envio.json'), ($info | ConvertTo-Json), (New-Object Text.UTF8Encoding($false))) } catch { }
    [void][Windows.Forms.MessageBox]::Show(('Cuenta guardada: ' + $n + ' <' + $r + '>' + "`r`n" + 'Servidor ' + $s + ':' + $port + $(if ($chk.Checked) { "`r`n`r`nEl correo de prueba se envio correctamente." } else { '' })), 'Vencimientos PJ', 'OK', 'Information')
    $f.DialogResult = 'OK'; $f.Close()
  } catch { Estado ('Error: ' + $_.Exception.Message) 'Firebrick' }
  finally { $bOk.Enabled = $true }
})
$f.Add_Shown({ $f.Activate(); if ($tRem.Text) { $tPw.Focus() } else { $tRem.Focus() } })
if ($env:VPJ_CAPTURA) {   # pruebas automaticas: guarda una imagen de la ventana y la cierra sin guardar
  $f.Add_Shown({ $bm = New-Object Drawing.Bitmap($f.Width, $f.Height); $f.DrawToBitmap($bm, (New-Object Drawing.Rectangle(0, 0, $f.Width, $f.Height))); $bm.Save($env:VPJ_CAPTURA); $bm.Dispose(); $f.Close() })
}
[void]$f.ShowDialog()
