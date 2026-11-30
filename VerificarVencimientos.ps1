# Control de actualizacion de vencimientos (lo usan EnviarCalendarios.ps1 y el boton "Verificar ahora" de la aplicacion).
#  1) Feriados nacionales (API publica argentinadatos.com, datos oficiales): agrega a la aplicacion los que falten
#     del ano actual y el siguiente, asi las fechas de vencimiento se corren solas.
#  2) Calendario de ARBA (web.arba.gov.ar): si ARBA publica un calendario distinto al ultimo revisado, queda
#     PENDIENTE DE REVISION y se avisa por correo al estudio (el envio automatico se posterga hasta revisarlo).
#  3) Fechas fijadas a mano (tablas ARBA / COMARB / ajustes) que caen en feriado o fin de semana: se informan.
# Resultado: verificacion_vencimientos.json en la carpeta (la aplicacion lo muestra en la pestana Envio).
# Uso directo: VerificarVencimientos.ps1 [-Manual]   (sin bloque param: se carga con "." desde EnviarCalendarios.ps1
# sin pisar sus variables)

function Leer-Json([string]$p) { if (Test-Path $p) { try { return ([IO.File]::ReadAllText($p, [Text.Encoding]::UTF8).Trim([char]0xFEFF) | ConvertFrom-Json) } catch { } }; return $null }

function Invoke-VerificacionVencimientos([string]$dir, [string]$datosPath, $cfg) {
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  Add-Type -AssemblyName System.Web.Extensions
  $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer; $ser.MaxJsonLength = 100MB
  $estadoPath = Join-Path $dir 'verificacion_vencimientos.json'
  $prev = Leer-Json $estadoPath
  $hoy = Get-Date
  $res = [ordered]@{ ultima = $hoy.ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME; feriadosAgregados = @(); fijosEnFeriado = @(); errores = @(); arba = $null; ultimoAviso = $(if ($prev) { $prev.ultimoAviso } else { '' }) }

  # ---- datos actuales
  if (-not $datosPath) { $datosPath = Join-Path $dir 'datos_vencimientos.json' }
  $db = $ser.DeserializeObject([IO.File]::ReadAllText($datosPath, [Text.Encoding]::UTF8).Trim([char]0xFEFF))
  $fer = New-Object 'System.Collections.Generic.List[object]'; foreach ($f in $db['config']['feriados']) { $fer.Add([string]$f) }
  $tiene = @{}; foreach ($f in $fer) { if ($f -match '^(\d{1,2})/(\d{1,2})/(\d{4})') { $tiene[('{0:D2}/{1:D2}/{2}' -f [int]$matches[1], [int]$matches[2], $matches[3])] = $true } }

  # ---- 1) feriados nacionales
  $fechasApp = @($tiene.Keys | ForEach-Object { [datetime]::ParseExact($_, 'dd/MM/yyyy', $null) })
  foreach ($anio in @($hoy.Year, ($hoy.Year + 1))) {
    try {
      $resp = Invoke-WebRequest ('https://api.argentinadatos.com/v1/feriados/' + $anio) -UseBasicParsing -TimeoutSec 30
      $lista = [Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json   # UTF-8 (acentos)
      foreach ($x in @($lista)) {
        $d = [datetime]::ParseExact($x.fecha, 'yyyy-MM-dd', $null); $k = $d.ToString('dd/MM/yyyy')
        # feriado trasladable todavía en su fecha original (sin "(dd/mm)" en el nombre): si la aplicación ya tiene un
        # feriado a menos de 7 días, es el mismo ya trasladado y no se agrega (evita un día inhábil falso)
        if ($x.tipo -eq 'trasladable' -and $x.nombre -notmatch '\(\d{1,2}/\d{1,2}\)' -and ($fechasApp | Where-Object { [Math]::Abs(($_ - $d).TotalDays) -le 7 })) { continue }
        if (-not $tiene[$k]) {
          $txt = $k + ' ' + $x.nombre + $(if ($x.tipo -and $x.tipo -ne 'inamovible') { ' (' + $x.tipo + ')' } else { '' })
          $fer.Add($txt); $tiene[$k] = $true
          $res.feriadosAgregados += [ordered]@{ fecha = $x.fecha; nombre = [string]$x.nombre; tipo = [string]$x.tipo }
        }
      }
    } catch { $res.errores += "Feriados $anio no disponibles: $($_.Exception.Message)" }
  }
  # Los feriados nuevos NO se escriben en datos_vencimientos.json (esta PC puede tener una copia vieja si Drive
  # todavía no bajó los cambios del equipo, y la pisaría): quedan en verificacion_vencimientos.json
  # ("feriadosPendientes") y la aplicación de cada usuario los incorpora a los datos al abrirse.
  $yaEnDatos = @{}; foreach ($f0 in $fechasApp) { $yaEnDatos[$f0.ToString('yyyy-MM-dd')] = $true }   # fechas que ya tienen los datos
  $pend = @{}
  foreach ($x in @($(if ($prev -and $prev.feriadosPendientes) { $prev.feriadosPendientes } else { @() }))) { if ($x -and $x.fecha -and -not $yaEnDatos[$x.fecha]) { $pend[$x.fecha] = $x } }
  foreach ($x in $res.feriadosAgregados) { $pend[$x.fecha] = $x }
  $res.feriadosPendientes = @($pend.Values)

  # ---- 3) fechas fijas que caen en dia inhabil (desde hoy)
  $ov = $db['config']['overrides']
  if ($ov) { foreach ($k in $ov.Keys) {
    $p = $k -split '\|'; if ($p.Count -ne 2 -or $p[1] -notmatch '^(\d{4})-(\d{2})$') { continue }
    $y = [int]$matches[1]; $m = [int]$matches[2]
    foreach ($dia in @($ov[$k])) { if (-not $dia) { continue }
      $d = New-Object DateTime($y, $m, [Math]::Min([int]$dia, [DateTime]::DaysInMonth($y, $m)))
      if ($d -lt $hoy.Date) { continue }
      if ($d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday' -or $tiene[$d.ToString('dd/MM/yyyy')]) { $res.fijosEnFeriado += ($p[0] + ' ' + $d.ToString('dd/MM/yyyy')) } } } }

  # ---- 2) calendario de ARBA
  $arbaPrev = if ($prev) { $prev.arba } else { $null }
  try {
    $html = (Invoke-WebRequest 'https://web.arba.gov.ar/' -UseBasicParsing -TimeoutSec 40).Content
    $mm = [regex]::Match($html, 'href="([^"]*[Cc]alendario\d{4}[^"]*\.pdf)"')
    if (-not $mm.Success) { throw 'no se encontro el enlace al calendario en web.arba.gov.ar' }
    $url = $mm.Groups[1].Value; if ($url -notmatch '^https?:') { $url = 'https://web.arba.gov.ar' + $url }
    $tmp = Join-Path $env:TEMP 'VencimientosPJ_arba.pdf'
    try { Invoke-WebRequest $url -OutFile $tmp -UseBasicParsing -TimeoutSec 60 }
    catch { $res.arbaNoDisponible = $url; throw "el calendario publicado en web.arba.gov.ar no se puede descargar ($url): ARBA puede estar reemplazandolo por una version actualizada" }
    $hash = (Get-FileHash $tmp -Algorithm SHA256).Hash
    $arba = [ordered]@{ url = $url; sha256 = $hash; verificado = $res.ultima; pendiente = $false; detectado = ''; revisado = ''; revisadoPor = '' }
    if ($arbaPrev) {
      $arba.revisado = [string]$arbaPrev.revisado; $arba.revisadoPor = [string]$arbaPrev.revisadoPor
      if ($arbaPrev.sha256 -ne $hash) {
        $arba.pendiente = $true; $arba.detectado = $res.ultima
        $copia = Join-Path $dir ('ARBA - Calendario de vencimientos (version ' + $hoy.ToString('dd-MM-yyyy') + ').pdf')
        Copy-Item $tmp $copia -Force; $arba.copia = Split-Path $copia -Leaf
      } elseif ($arbaPrev.pendiente) { $arba.pendiente = $true; $arba.detectado = [string]$arbaPrev.detectado; $arba.copia = [string]$arbaPrev.copia }
    }
    $res.arba = $arba
  } catch { $res.errores += "Calendario ARBA no disponible: $($_.Exception.Message)"; if ($arbaPrev) { $res.arba = $arbaPrev } }

  # ---- aviso por correo al estudio (una sola vez por cada novedad)
  $nov = @()
  if ($res.feriadosAgregados.Count) { $nov += 'Se agregaron feriados nuevos (las fechas de vencimiento ya se corrieron automaticamente):<ul>' + (($res.feriadosAgregados | ForEach-Object { '<li>' + ([datetime]::ParseExact($_.fecha, 'yyyy-MM-dd', $null)).ToString('dd/MM/yyyy') + ' - ' + [Net.WebUtility]::HtmlEncode($_.nombre) + '</li>' }) -join '') + '</ul>' }
  if ($res.arba -and $res.arba.pendiente) { $nov += '<b>ARBA publico un calendario de vencimientos modificado.</b> Reviselo (<a href="' + $res.arba.url + '">' + $res.arba.url + '</a>; copia en la carpeta compartida) y actualice las fechas si cambiaron. Luego marque "Ya revise el calendario de ARBA" en la pestana Envio de la aplicacion. <b>Mientras tanto, el envio automatico a clientes queda en espera</b> (como maximo hasta el dia 7 del mes).' }
  if ($res.arbaNoDisponible) { $nov += 'No se pudo descargar el calendario de vencimientos de ARBA: el enlace publicado en web.arba.gov.ar no responde (' + $res.arbaNoDisponible + '). ARBA puede estar reemplazandolo por una version actualizada; conviene revisar las novedades en <a href="https://web.arba.gov.ar/">web.arba.gov.ar</a>. Cuando publique el nuevo calendario, la verificacion lo detectara y pedira revisarlo.' }
  if ($res.fijosEnFeriado.Count) { $nov +='Vencimientos con fecha fijada que caen en feriado o fin de semana (revisar si el organismo los corrio):<ul>' + (($res.fijosEnFeriado | ForEach-Object { '<li>' + $_ + '</li>' }) -join '') + '</ul>' }
  $firma = (($res.feriadosAgregados | ForEach-Object { $_.fecha }) -join ',') + '|' + $(if ($res.arba -and $res.arba.pendiente) { $res.arba.sha256 } else { '' }) + '|' + ($res.fijosEnFeriado -join ',') + '|' + [string]$res.arbaNoDisponible
  $res.avisoEnviado = $false
  if ($nov.Count -and $cfg -and $firma -ne $res.ultimoAviso -and -not $env:VPJ_SIN_CORREO) {   # VPJ_SIN_CORREO: pruebas
    try {
      $cuerpo = '<div style="font-family:Segoe UI,Arial;font-size:14px"><h3 style="margin:0 0 8px">Control de vencimientos - novedades</h3>' + (($nov | ForEach-Object { '<p>' + $_ + '</p>' }) -join '') + '<p style="color:#666;font-size:12px">Aviso automatico de la aplicacion Calendario de Vencimientos (' + $env:COMPUTERNAME + ').</p></div>'
      Enviar-Correo $cfg @($cfg.Remitente) 'Control de vencimientos: hay novedades para revisar' $cuerpo -Html
      $res.ultimoAviso = $firma; $res.avisoEnviado = $true
    } catch { $res.errores += 'No se pudo enviar el aviso: ' + $_.Exception.Message }
  }
  $res.ok = -not $res.errores.Count
  [IO.File]::WriteAllText($estadoPath, ($res | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding($false)))
  return $res
}

# Ejecucion directa (boton "Verificar ahora" de la aplicacion)
if ($MyInvocation.InvocationName -ne '.') {
  $ErrorActionPreference = 'Stop'
  $Manual = $args -contains '-Manual'; $Datos = $null
  $dir = Split-Path -Parent $MyInvocation.MyCommand.Path
  . (Join-Path $dir 'CorreoSMTP.ps1')
  $cfg = $null; $cf = Join-Path $env:APPDATA 'VencimientosPJ\smtp.xml'
  if (Test-Path $cf) { $cfg = Import-Clixml $cf; $cfg.Servidor = Normalizar-Servidor $cfg.Servidor }
  $r = $null
  try { $r = Invoke-VerificacionVencimientos $dir $Datos $cfg } catch { $msg = 'Error en la verificacion: ' + $_.Exception.Message }
  if ($r) {
    $msg = 'Verificacion de vencimientos ' + $(if ($r.ok) { 'completa.' } else { 'con advertencias.' }) + "`r`n`r`n" +
      'Feriados nuevos agregados: ' + $(if ($r.feriadosAgregados.Count) { ($r.feriadosAgregados | ForEach-Object { $_.fecha + ' ' + $_.nombre }) -join '; ' } else { 'ninguno' }) + "`r`n" +
      'Calendario de ARBA: ' + $(if ($r.arbaNoDisponible) { 'NO SE PUDO DESCARGAR (el enlace de web.arba.gov.ar no responde; ARBA puede estar actualizandolo)' } elseif (-not $r.arba) { 'no verificado' } elseif ($r.arba.pendiente) { 'MODIFICADO - pendiente de revision' } else { 'sin cambios' }) + "`r`n" +
      $(if ($r.fijosEnFeriado.Count) { 'Fechas fijas en dia inhabil: ' + ($r.fijosEnFeriado -join ', ') + "`r`n" } else { '' }) +
      $(if ($r.errores.Count) { "`r`nAdvertencias: " + ($r.errores -join '; ') } else { '' })
  }
  if ($Manual -and -not $env:VPJ_SIN_AVISO) { Add-Type -AssemblyName System.Windows.Forms; [void][Windows.Forms.MessageBox]::Show($msg, 'Vencimientos PJ - Control de vencimientos', 'OK', 'Information') } else { Write-Host $msg }
}
