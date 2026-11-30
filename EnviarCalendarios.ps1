# Envio mensual del calendario de vencimientos a los clientes con la caracterizacion
# "Envio de calendario de vencimientos". Usa la propia aplicacion (Vencimientos PJ.html) en un
# navegador oculto para armar cada correo, asi las fechas son las mismas que en el calendario.
#
#   Sin parametros (tarea programada): solo actua entre el dia 1 y el 7 del mes y envia una sola vez
#                                      por cliente y mes (ver envios_log.csv).
#   -Prueba   genera los correos como archivos .html en "envios_prueba" sin enviar nada.
#   -Mes AAAA-MM   mes a procesar (por defecto, el actual).
#   -Forzar   reenvia aunque ya figure enviado en el log o fuera del dia 1 al 7.
#   -Url "vencpj:prueba?mes=AAAA-MM&cliente=ID"   correo de prueba (boton de la aplicacion): envia el calendario
#             de ese cliente solo a la casilla del estudio (remitente), nunca al cliente, y muestra el resultado.
#   -Url "vencpj:cuenta?rem=..&nom=..&srv=.."   abre la ventana de configuracion de la cuenta (CuentaEnvio.ps1).
#   -Url "vencpj:enviar?mes=AAAA-MM&modo=todos|pendientes"   envio manual desde la aplicacion:
#             todos = reenvia el calendario a todos los clientes tildados y todas sus direcciones;
#             pendientes = solo clientes no enviados en el mes y direcciones agregadas despues del envio.
#   -Url "vencpj:rebotes?mes=AAAA-MM"   busca rebotes (correos no entregados) y los registra en el informe.
# El envio automatico (dias 1 a 7) funciona como "pendientes": completa clientes y direcciones nuevas.
# Despues de cada envio, y todos los dias, se leen los rebotes de la casilla que envia (Rebotes.ps1).
#   -ProcesarSolicitudes   procesa los pedidos que dejan las PC del equipo en la carpeta "solicitudes" (envío manual,
#             correo de prueba, rebotes, verificación). Lo corre cada 5 minutos la tarea "Vencimientos PJ - Solicitudes"
#             y, en la PC que envía, el enlace vencpj:procesar (inmediato).
param([switch]$Prueba, [switch]$Forzar, [string]$Mes, [string]$Datos, [string]$Salida, [string]$Url, [switch]$ProcesarSolicitudes)

$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $dir 'CorreoSMTP.ps1')
. (Join-Path $dir 'Rebotes.ps1')
# Con el envío en la nube activado (Google Apps Script), esta PC no envía ni procesa pedidos: evita envíos duplicados
$enNube = $false
try { $enNube = [bool](([IO.File]::ReadAllText((Join-Path $dir 'datos_vencimientos.json'), [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) | ConvertFrom-Json).config.envioNube) } catch { }
if ($enNube -and ($ProcesarSolicitudes -or (-not $Url -and -not $Mes -and -not $Prueba))) { Write-Host 'Envio en la nube activado: esta PC no envia.'; exit 0 }
$interactivo = $Url -match '^vencpj:/*procesar'   # pedido hecho en esta misma PC: se muestra el resultado
if ($interactivo) { $ProcesarSolicitudes = $true; $Url = '' }
if ($ProcesarSolicitudes) {
  $sd = Join-Path $dir 'solicitudes'; $hd = Join-Path $sd 'hechas'
  if (-not (Test-Path $sd)) { exit 0 }
  if ($interactivo) { Start-Sleep -Seconds 2 }   # que termine de escribirse el pedido
  $resumen = @()
  New-Item -ItemType Directory -Force $hd | Out-Null
  # pedidos que quedaron "procesando" (proceso interrumpido): los idempotentes se reintentan; los demás se informan
  foreach ($p in @(Get-ChildItem $sd -Filter '*.json.procesando' -File | Where-Object { $_.LastWriteTime -lt (Get-Date).AddMinutes(-20) })) {
    $orig = $p.FullName -replace '\.procesando$', ''
    $q0 = $null; try { $q0 = [IO.File]::ReadAllText($p.FullName, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) | ConvertFrom-Json } catch { }
    if ($q0 -and (($q0.tipo -eq 'enviar' -and $q0.modo -eq 'pendientes') -or $q0.tipo -in @('rebotes', 'verificar'))) { Rename-Item $p.FullName $orig -Force; (Get-Item $orig).LastWriteTime = Get-Date }
    else {
      $r0 = [ordered]@{ id = $(if ($q0) { $q0.id }); tipo = $(if ($q0) { $q0.tipo }); mes = $(if ($q0) { $q0.mes }); modo = $(if ($q0) { $q0.modo }); por = $(if ($q0) { $q0.por }); procesado = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME; estado = 'error'; resultado = 'El proceso se interrumpio. Vuelva a pedirlo desde la aplicacion.' }
      [IO.File]::WriteAllText((Join-Path $hd (Split-Path $orig -Leaf)), ($r0 | ConvertTo-Json), (New-Object Text.UTF8Encoding($false))); Remove-Item $p.FullName -Force
    }
  }
  New-Item -ItemType Directory -Force $hd | Out-Null
  foreach ($f in @(Get-ChildItem $sd -Filter '*.json' -File | Sort-Object Name)) {
    $q = $null; try { $q = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) | ConvertFrom-Json } catch { continue }   # todavía sincronizando
    # los datos de quien pidió tienen que haber llegado (revisión >= la del pedido); si no, se espera (máx. 30 min)
    if ($q.rev) {
      $revAct = 0; try { $revAct = [int](([IO.File]::ReadAllText((Join-Path $dir 'datos_vencimientos.json'), [Text.Encoding]::UTF8).TrimStart([char]0xFEFF) | ConvertFrom-Json).meta.rev) } catch { }
      if ($revAct -lt [int]$q.rev -and $f.LastWriteTime -gt (Get-Date).AddMinutes(-30)) { continue }
    }
    $lock = $f.FullName + '.procesando'
    try { Rename-Item $f.FullName $lock -ErrorAction Stop } catch { continue }   # otro proceso ya la tomó
    $u = $null
    if ($q.tipo -eq 'enviar' -and $q.mes -match '^\d{4}-\d{2}$' -and $q.modo -in @('todos', 'pendientes')) { $u = "vencpj:enviar?mes=$($q.mes)&modo=$($q.modo)" }
    elseif ($q.tipo -eq 'prueba' -and $q.mes -match '^\d{4}-\d{2}$' -and $q.cliente -match '^[\w\-]+$') { $u = "vencpj:prueba?mes=$($q.mes)&cliente=$($q.cliente)" }
    elseif ($q.tipo -eq 'rebotes' -and $q.mes -match '^\d{4}-\d{2}$') { $u = "vencpj:rebotes?mes=$($q.mes)" }
    elseif ($q.tipo -eq 'verificar') { $u = 'vencpj:verificar' }
    $res = [ordered]@{ id = $q.id; tipo = $q.tipo; mes = $q.mes; modo = $q.modo; cliente = $q.cliente; por = $q.por; pedido = $q.en; procesado = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); pc = $env:COMPUTERNAME }
    if (-not $u) { $res.estado = 'rechazada'; $res.resultado = 'Pedido no reconocido' }
    else {
      # el envío corre en un proceso aparte con la salida a archivos: los avisos técnicos del navegador oculto
      # (que salen por la salida de errores) ya no interrumpen el procesamiento
      $env:VPJ_SIN_AVISO = '1'
      $o1 = Join-Path $env:TEMP ('vpj_sol_' + $f.BaseName + '.out'); $o2 = $o1 + '.err'
      $pr = Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $PSCommandPath + '"'), '-Url', ('"' + $u + '"')) `
        -RedirectStandardOutput $o1 -RedirectStandardError $o2 -WindowStyle Hidden -Wait -PassThru
      $env:VPJ_SIN_AVISO = $null
      $txt = ''; foreach ($x in @($o1, $o2)) { if (Test-Path $x) { $txt += [IO.File]::ReadAllText($x) + "`n"; Remove-Item $x -Force -ErrorAction SilentlyContinue } }
      $lineas = @($txt -split "`r?`n" | Where-Object { $_.Trim() -and $_ -notmatch 'ERROR:(chrome|components)|^Datos:|^\s*En l|CategoryInfo|FullyQualified|^\s*\+|^\s*~' })
      $res.estado = if ($pr.ExitCode -eq 0) { 'hecha' } else { 'error' }
      $res.resultado = (($lineas | Select-Object -Last 14) -join "`n")
    }
    [IO.File]::WriteAllText((Join-Path $hd $f.Name), ($res | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
    Remove-Item $lock -Force -ErrorAction SilentlyContinue
    $resumen += ($res.estado.ToUpper() + "`r`n" + $res.resultado)
  }
  if ($interactivo -and $resumen -and -not $env:VPJ_SIN_AVISO) {
    Add-Type -AssemblyName System.Windows.Forms
    [void][Windows.Forms.MessageBox]::Show(($resumen -join "`r`n`r`n---`r`n`r`n"), 'Vencimientos PJ', 'OK', 'Information')
  }
  # se conservan los últimos 30 resultados
  Get-ChildItem $hd -Filter '*.json' | Sort-Object Name -Descending | Select-Object -Skip 30 | Remove-Item -Force -ErrorAction SilentlyContinue
  exit 0
}
# Boton "Configurar cuenta en esta PC" de la aplicacion
if ($Url -match '^vencpj:/*cuenta') { & (Join-Path $dir 'CuentaEnvio.ps1') -Url $Url; exit 0 }
# Boton "Verificar ahora" de la aplicacion (control de feriados y calendario de ARBA)
if ($Url -match '^vencpj:/*verificar') { & (Join-Path $dir 'VerificarVencimientos.ps1') -Manual; exit 0 }
if (-not $Salida) { $Salida = $dir }
$app = Join-Path $dir 'Vencimientos PJ.html'
$log = Join-Path $Salida 'envios_log.csv'
$Cliente = ''; $Modo = ''; $SoloRebotes = $false
$titulo = 'Vencimientos PJ - Correo de prueba'
function Avisar([string]$texto, [bool]$esError) {
  if ($env:VPJ_SIN_AVISO) { Write-Host $texto; return }   # pruebas automaticas: sin ventana
  Add-Type -AssemblyName System.Windows.Forms
  $icono = if ($esError) { [Windows.Forms.MessageBoxIcon]::Error } else { [Windows.Forms.MessageBoxIcon]::Information }
  [void][Windows.Forms.MessageBox]::Show($texto, $titulo, [Windows.Forms.MessageBoxButtons]::OK, $icono)
}
trap { if ($Url) { Avisar ("No se pudo completar:`r`n`r`n" + $_.Exception.Message) $true }; Write-Host $_; exit 1 }
if ($Url) {
  $qe = [regex]::Match($Url, '^vencpj:/*enviar/?\?mes=(\d{4}-\d{2})&modo=(todos|pendientes)/?$')
  $qr = [regex]::Match($Url, '^vencpj:/*rebotes/?\?mes=(\d{4}-\d{2})/?$')
  $qm = [regex]::Match($Url, '^vencpj:/*prueba/?\?mes=(\d{4}-\d{2})&cliente=([\w\-]+)/?$')
  if ($qe.Success) { $Mes = $qe.Groups[1].Value; $Modo = $qe.Groups[2].Value; $titulo = 'Vencimientos PJ - Envio manual de calendarios' }
  elseif ($qr.Success) { $Mes = $qr.Groups[1].Value; $SoloRebotes = $true; $titulo = 'Vencimientos PJ - Rebotes' }
  elseif ($qm.Success) { $Mes = $qm.Groups[1].Value; $Cliente = $qm.Groups[2].Value; $Forzar = $true }
  else { throw "Pedido no reconocido: $Url" }
}
$auto = -not $Mes
if (-not $Mes) { $Mes = (Get-Date).ToString('yyyy-MM') }
if ($Mes -notmatch '^\d{4}-\d{2}$') { throw "Mes invalido: $Mes (use AAAA-MM)" }

function Registrar([string]$cliente, [string]$para, [string]$estado, [string]$detalle) {
  if (-not (Test-Path $log)) { 'Mes;Cliente;Para;Estado;Fecha;Detalle' | Out-File -FilePath $log -Encoding utf8 }
  ('{0};{1};{2};{3};{4};{5}' -f $Mes, $cliente, $para, $estado, (Get-Date -Format 'yyyy-MM-dd HH:mm'), ($detalle -replace '[\r\n;]', ' ')) | Out-File -FilePath $log -Encoding utf8 -Append
  Write-Host ('{0,-10} {1} -> {2} {3}' -f $estado, $cliente, $para, $detalle)
  if ($Url -and $Cliente -and $estado -eq 'ERROR') { Avisar ("No se pudo enviar la prueba:`r`n`r`n" + $detalle) $true }
}
function Leer-Log { if (Test-Path $log) { @(Get-Content $log -Encoding UTF8 | Select-Object -Skip 1 | ForEach-Object { $p = $_ -split ';'; if ($p.Count -ge 4) { [pscustomobject]@{ mes = $p[0]; cliente = $p[1]; para = $p[2]; estado = $p[3]; detalle = $(if ($p.Count -ge 6) { $p[5] } else { '' }) } } }) } else { @() } }
# Rebotes del mes: cada direccion que rebota se registra (una vez) para los clientes del mes a los que se le envio
function Registrar-Rebotes($cfg) {
  if (-not $cfg) { return 0 }
  $l = Leer-Log
  # una dirección que rebota se marca (una vez) en cada cliente del mes que la tiene
  $vistos = @{}; $l | Where-Object { $_.estado -eq 'REBOTE' -and $_.mes -eq $Mes } | ForEach-Object { $vistos[$_.cliente + '|' + $_.para.ToLower()] = $true }
  $okMes = @($l | Where-Object { $_.mes -eq $Mes -and $_.estado -eq 'OK' })
  $desde = [datetime]::ParseExact($Mes + '-01', 'yyyy-MM-dd', $null)
  $n = 0
  foreach ($r in @(Leer-Rebotes $cfg $desde)) {
    $clis = @($okMes | Where-Object { @($_.para -split ',' | ForEach-Object { $_.Trim().ToLower() }) -contains $r.para } | ForEach-Object { $_.cliente } | Select-Object -Unique)
    foreach ($c in $clis) {
      if ($vistos[$c + '|' + $r.para]) { continue }
      Registrar $c $r.para 'REBOTE' ('uid=' + $r.uid + ' ' + $r.motivo); $vistos[$c + '|' + $r.para] = $true; $n++
    }
  }
  return $n
}
function Cfg-Correo { $cf = Join-Path $env:APPDATA 'VencimientosPJ\smtp.xml'; if (Test-Path $cf) { $x = Import-Clixml $cf; $x.Servidor = Normalizar-Servidor $x.Servidor; return $x }; return $null }

# Boton "Buscar rebotes" de la aplicacion
if ($SoloRebotes) {
  $c0 = Cfg-Correo; if (-not $c0) { throw 'Falta configurar la cuenta de correo en esta PC.' }
  $nr = Registrar-Rebotes $c0
  Avisar ("Busqueda de rebotes del mes " + $Mes + " terminada.`r`n`r`nRebotes nuevos registrados: " + $nr + "`r`n`r`nActualice el informe en la pestana Envio para ver el detalle.") $false
  exit 0
}

# 0) Control de vencimientos (todos los dias con la tarea programada, y siempre antes de enviar): agrega feriados
#    nacionales nuevos y detecta cambios en el calendario de ARBA (ver VerificarVencimientos.ps1)
$verif = $null
if ($auto -and -not $Prueba -and (Test-Path (Join-Path $dir 'datos_vencimientos.json'))) {
  . (Join-Path $dir 'VerificarVencimientos.ps1')
  $cfgV = $null; $cfV = Join-Path $env:APPDATA 'VencimientosPJ\smtp.xml'
  if (Test-Path $cfV) { $cfgV = Import-Clixml $cfV; $cfgV.Servidor = Normalizar-Servidor $cfgV.Servidor }
  try {
    $verif = Invoke-VerificacionVencimientos $dir (Join-Path $dir 'datos_vencimientos.json') $cfgV
    Write-Host ('Control de vencimientos: feriados agregados=' + $verif.feriadosAgregados.Count + ' ARBA pendiente=' + [bool]($verif.arba -and $verif.arba.pendiente) + ' errores=' + ($verif.errores -join '; '))
  } catch { Write-Host "Control de vencimientos no realizado: $($_.Exception.Message)" }
  # rebotes de los envios del mes (todos los dias)
  try { $nr = Registrar-Rebotes $cfgV; Write-Host "Rebotes nuevos: $nr" } catch { Write-Host "Rebotes no revisados: $($_.Exception.Message)" }
}

if ($auto -and -not $Forzar -and -not $Prueba -and (Get-Date).Day -gt 7) {
  Write-Host 'Fuera del periodo de envio automatico (dias 1 a 7). Nada que hacer.'; exit 0
}
# Calendario de ARBA modificado y todavia no revisado: el envio automatico espera la revision (como maximo hasta el dia 7)
if ($auto -and -not $Forzar -and -not $Prueba -and $verif -and $verif.arba -and $verif.arba.pendiente -and (Get-Date).Day -lt 7) {
  Registrar '-' '-' 'POSTERGADO' 'ARBA publico un calendario modificado: revise las fechas y marque "Ya revise el calendario de ARBA" en la pestana Envio'
  exit 0
}

# 1) Datos: el archivo mas reciente entre el sincronizado en la carpeta y los exportados en Descargas
if (-not $Datos) {
  $cands = @()
  $cands += Join-Path $dir 'datos_vencimientos.json'
  $desc = Join-Path $env:USERPROFILE 'Downloads'
  if (Test-Path $desc) {
    $cands += @(Get-ChildItem $desc -Filter 'datos_vencimientos*.json' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    $cands += @(Get-ChildItem $desc -Filter 'Respaldo_Vencimientos_PJ_*.json' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
  }
  $f = $cands | Where-Object { $_ -and (Test-Path $_) } | ForEach-Object { Get-Item $_ } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
  if (-not $f) { Registrar '-' '-' 'ERROR' 'No se encontro datos_vencimientos.json: vincule la carpeta o exporte los datos desde la aplicacion'; exit 1 }
  $Datos = $f.FullName
}
Write-Host "Datos: $Datos (modificado $((Get-Item $Datos).LastWriteTime))"

# 2) Armar los correos con la aplicacion en un navegador oculto
$navs = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
          "$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe")
$nav = $navs | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $nav) { Registrar '-' '-' 'ERROR' 'No se encontro Edge ni Chrome'; exit 1 }

$json = [IO.File]::ReadAllText($Datos, [Text.Encoding]::UTF8).Trim([char]0xFEFF).Replace('</', '<\/')
$html = [IO.File]::ReadAllText($app, [Text.Encoding]::UTF8)
$y = [int]$Mes.Substring(0, 4); $m = [int]$Mes.Substring(5, 2)
$cfgFile = Join-Path $env:APPDATA 'VencimientosPJ\smtp.xml'
$cfg = $null
if (Test-Path $cfgFile) { $cfg = Import-Clixml $cfgFile; $cfg.Servidor = Normalizar-Servidor $cfg.Servidor }
elseif (-not $Prueba) { Registrar '-' '-' 'ERROR' 'Falta configurar la cuenta de correo: ejecute "Configurar envio automatico.bat"'; exit 1 }
# direccion a la que el boton "Confirmar recepcion" del correo envia la confirmacion
$resp = ''; if ($cfg -and $cfg.Remitente) { $resp = ($cfg.Remitente -replace '[^\w@.\-+]', '') }
$inj = '<script>window.__DATOS__=' + $json + ';</script>'
$runner = '<script>(function(){var o=document.createElement("pre");o.id="__envios";try{o.textContent=JSON.stringify({ok:true,envios:generarEnvios(' + $y + ',' + $m + ',"' + $resp + '"' + $(if ($Cliente) { ',"' + $Cliente + '"' } else { '' }) + ')});}catch(e){o.textContent=JSON.stringify({ok:false,error:String(e&&e.stack||e)});}document.body.appendChild(o);})();</script>'
$tmp = Join-Path $env:TEMP 'VencimientosPJ_envio'
New-Item -ItemType Directory -Force $tmp | Out-Null
$pag = Join-Path $tmp 'envio.html'
[IO.File]::WriteAllText($pag, $html.Replace('<meta charset="utf-8">', '<meta charset="utf-8">' + $inj).Replace('</body>', $runner + '</body>'), (New-Object Text.UTF8Encoding($false)))
$out = Join-Path $tmp 'salida.txt'
Start-Process -FilePath $nav -ArgumentList @('--headless=new', '--disable-gpu', '--no-first-run', "--user-data-dir=$tmp\perfil", '--virtual-time-budget=15000', '--dump-dom', ([Uri]$pag).AbsoluteUri) `
  -RedirectStandardOutput $out -Wait -WindowStyle Hidden
$dom = [IO.File]::ReadAllText($out, [Text.Encoding]::UTF8)
$mm = [regex]::Match($dom, '<pre id="__envios">([\s\S]*?)</pre>')
if (-not $mm.Success) { Registrar '-' '-' 'ERROR' 'La aplicacion no genero los correos'; exit 1 }
$res = [System.Net.WebUtility]::HtmlDecode($mm.Groups[1].Value) | ConvertFrom-Json
if (-not $res.ok) { Registrar '-' '-' 'ERROR' $res.error; exit 1 }

# Correo de prueba pedido desde la aplicacion: solo a la casilla del estudio
if ($Url -and $Cliente) {
  $e = @($res.envios) | Select-Object -First 1
  if (-not $e) { throw "El cliente no figura en el archivo de datos mas reciente ($Datos, guardado el $((Get-Item $Datos).LastWriteTime.ToString('dd/MM/yyyy HH:mm'))). La aplicacion no esta guardando en la carpeta compartida: pulse 'Vincular carpeta compartida' (arriba a la derecha) y elija la carpeta CALENDARIO DE VENCIMIENTOS." }
  $para = @($cfg.Remitente)
  $orig = (@($e.para) | Where-Object { $_ }) -join '; '
  $aviso = '<p style="font:12px Segoe UI,Arial;color:#8a5a00;background:#fff4d6;border:1px solid #f0d58a;padding:8px 10px;border-radius:6px">CORREO DE PRUEBA - enviado solo a ' + [System.Net.WebUtility]::HtmlEncode($cfg.Remitente) + '. En el envio real va a: ' + [System.Net.WebUtility]::HtmlEncode($(if ($orig) { $orig } else { '(el cliente no tiene correos cargados)' })) + '</p>'
  $cuerpo = '<!doctype html><html><head><meta charset="utf-8"></head><body>' + $aviso + $e.html + '</body></html>'
  try { Enviar-Correo $cfg $para ('[PRUEBA] ' + $e.asunto) $cuerpo -Html } catch { throw (Explicar-Error $_.Exception.Message) }
  Registrar $e.cliente ($para -join ',') 'PRUEBA-ENVIO' ''
  Avisar ("Correo de prueba enviado a " + $cfg.Remitente + "`r`n`r`nCliente: " + $e.cliente + "`r`nMes: " + $Mes + "`r`nVencimientos incluidos: " + $e.cantidad) $false
  exit 0
}

# 3) Enviar (o guardar en modo prueba)
# direcciones que ya recibieron el calendario del mes, por cliente
$enviadas = @{}
foreach ($x in (Leer-Log | Where-Object { $_.mes -eq $Mes -and $_.estado -eq 'OK' })) {
  if (-not $enviadas[$x.cliente]) { $enviadas[$x.cliente] = @{} }
  foreach ($a in ($x.para -split ',')) { if ($a.Trim()) { $enviadas[$x.cliente][$a.Trim().ToLower()] = $true } }
}
$todos = $Forzar -or $Modo -eq 'todos'
$dirPrueba = Join-Path $Salida ('envios_prueba\' + $Mes)
$n = 0; $cont = @{ OK = 0; ERROR = 0; OMITIDO = 0; COMPLETO = 0 }
foreach ($e in @($res.envios)) {
  $para = @($e.para) | Where-Object { $_ }
  if (-not $para) { Registrar $e.cliente '-' 'OMITIDO' 'sin correo valido'; $cont.OMITIDO++; continue }
  if ([int]$e.cantidad -eq 0) { Registrar $e.cliente ($para -join ',') 'OMITIDO' 'sin vencimientos en el mes'; $cont.OMITIDO++; continue }
  if (-not $todos -and -not $Prueba -and $enviadas[$e.cliente]) {
    # ya enviado este mes: solo a las direcciones agregadas despues
    $para = @($para | Where-Object { -not $enviadas[$e.cliente][$_.ToLower()] })
    if (-not $para) { Write-Host "Ya enviado este mes a todas sus direcciones: $($e.cliente)"; $cont.COMPLETO++; continue }
  }
  $cuerpo = '<!doctype html><html><head><meta charset="utf-8"></head><body>' + $e.html + '</body></html>'
  if ($Prueba) {
    New-Item -ItemType Directory -Force $dirPrueba | Out-Null
    $arch = Join-Path $dirPrueba (($e.cliente -replace '[^\w\- ]', '').Trim() + '.html')
    $cab = '<!-- Para: ' + ($para -join '; ') + ' | Asunto: ' + $e.asunto + ' -->'
    [IO.File]::WriteAllText($arch, $cab + "`r`n" + $cuerpo.Replace('<body>', '<body><p style="font:12px Segoe UI,Arial;color:#666;border-bottom:1px solid #ccc;padding-bottom:6px">PRUEBA (no enviado) - Para: ' + [System.Net.WebUtility]::HtmlEncode($para -join '; ') + '<br>Asunto: ' + [System.Net.WebUtility]::HtmlEncode($e.asunto) + '</p>'), (New-Object Text.UTF8Encoding($true)))
    Registrar $e.cliente ($para -join ',') 'PRUEBA' $arch; $n++
    continue
  }
  try {
    # ante un error momentáneo de conexión con el servidor de correo, se reintenta una vez
    try { Enviar-Correo $cfg $para $e.asunto $cuerpo -Html } catch { Start-Sleep -Seconds 8; Enviar-Correo $cfg $para $e.asunto $cuerpo -Html }
    Registrar $e.cliente ($para -join ',') 'OK' $(if ($Modo) { 'envio manual (' + $Modo + ')' } else { '' }); $n++; $cont.OK++
  } catch { Registrar $e.cliente ($para -join ',') 'ERROR' (Explicar-Error $_.Exception.Message); $cont.ERROR++ }
}
Write-Host "Listo: $n correo(s) $(if ($Prueba) { 'generados en ' + $dirPrueba } else { 'enviados' })."
# rebotes: los servidores devuelven el aviso en segundos o pocos minutos
$nr = 0
if (-not $Prueba -and $n -gt 0) { Start-Sleep -Seconds 60; try { $nr = Registrar-Rebotes $cfg } catch { Write-Host "Rebotes no revisados: $($_.Exception.Message)" } }
if ($Modo) {
  Avisar ("Envio manual de calendarios de " + $Mes + " (" + $(if ($Modo -eq 'todos') { 'todos los clientes' } else { 'solo pendientes' }) + ") terminado.`r`n`r`n" +
    "Enviados correctamente: " + $cont.OK + "`r`nCon error: " + $cont.ERROR + "`r`nOmitidos (sin correo o sin vencimientos): " + $cont.OMITIDO +
    $(if ($cont.COMPLETO) { "`r`nYa estaban completos: " + $cont.COMPLETO } else { '' }) + "`r`nRebotes detectados: " + $nr +
    "`r`n`r`nEl detalle por cliente esta en el informe de la pestana Envio (pulse 'Actualizar informe').") ($cont.ERROR -gt 0 -or $nr -gt 0)
}
