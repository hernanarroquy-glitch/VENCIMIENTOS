# Lectura de rebotes (avisos "no se pudo entregar") en la casilla que envía, por IMAP (solo lectura: EXAMINE + BODY.PEEK).
# Devuelve una lista de @{ uid; fecha; para; motivo } con las direcciones que rebotaron desde la fecha indicada.
function Leer-Rebotes($cfg, [datetime]$desde) {
  $srv = if ($cfg.Servidor -match 'gmail') { 'imap.gmail.com' } elseif ($cfg.Servidor -match 'office365|outlook') { 'outlook.office365.com' } elseif ($cfg.Servidor -match 'yahoo') { 'imap.mail.yahoo.com' } else { $cfg.Servidor -replace '^smtp\.', 'imap.' }
  $tcp = New-Object Net.Sockets.TcpClient
  $ar = $tcp.BeginConnect($srv, 993, $null, $null); if (-not $ar.AsyncWaitHandle.WaitOne(15000)) { throw "Sin conexion con $srv:993" }; $tcp.EndConnect($ar)
  $ssl = New-Object Net.Security.SslStream($tcp.GetStream(), $false); $ssl.ReadTimeout = 30000
  $ssl.AuthenticateAsClient($srv)
  $rd = New-Object IO.StreamReader($ssl, [Text.Encoding]::UTF8); $wr = New-Object IO.StreamWriter($ssl, (New-Object Text.UTF8Encoding($false))); $wr.NewLine = "`r`n"; $wr.AutoFlush = $true
  [void]$rd.ReadLine()
  $script:imapN = 0
  function Cmd([string]$c) {
    $script:imapN++; $tag = 'A' + $script:imapN; $wr.WriteLine("$tag $c")
    $sb = New-Object Text.StringBuilder
    while ($true) { $l = $rd.ReadLine(); if ($l -eq $null) { break }; [void]$sb.AppendLine($l); if ($l.StartsWith("$tag ")) { break } }
    $t = $sb.ToString(); if ($t -notmatch "(?m)^$tag OK") { throw ("IMAP: " + ($t -split "`n" | Select-Object -Last 1)) }; return $t
  }
  $out = @()
  try {
    $pw = $cfg.Credencial.GetNetworkCredential().Password -replace '"', ''
    [void](Cmd ('LOGIN "' + $cfg.Credencial.UserName + '" "' + $pw + '"'))
    [void](Cmd 'EXAMINE INBOX')   # solo lectura
    $f = $desde.ToString('dd-MMM-yyyy', [Globalization.CultureInfo]::InvariantCulture)
    $s = Cmd ('UID SEARCH SINCE ' + $f + ' OR FROM "mailer-daemon" FROM "postmaster"')
    $uids = @(([regex]::Match($s, '(?m)^\* SEARCH([\d ]*)').Groups[1].Value.Trim() -split '\s+') | Where-Object { $_ })
    foreach ($u in $uids) {
      $b = Cmd ('UID FETCH ' + $u + ' (INTERNALDATE BODY.PEEK[TEXT]<0.60000>)')
      $fecha = [regex]::Match($b, 'INTERNALDATE "([^"]+)"').Groups[1].Value
      $dirs = @([regex]::Matches($b, '(?im)^Final-Recipient:\s*rfc822;\s*<?([^\s>]+@[^\s>]+)') | ForEach-Object { $_.Groups[1].Value.ToLower() })
      if (-not $dirs) { $dirs = @([regex]::Matches($b, "(?i)(?:wasn't delivered to|no se ha entregado a|no se entreg\S* a)\s+<?([\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+)") | ForEach-Object { $_.Groups[1].Value.ToLower() }) }
      $motivo = [regex]::Match($b, '(?im)^Diagnostic-Code:\s*(.+)$').Groups[1].Value.Trim()
      if (-not $motivo) { $motivo = [regex]::Match($b, '(?i)(address not found|no se encontr\S* la direcci\S*|mailbox (?:full|unavailable)|user unknown|does not exist)').Value }
      foreach ($d in ($dirs | Select-Object -Unique)) { $out += [pscustomobject]@{ uid = $u; fecha = $fecha; para = $d.TrimEnd('.'); motivo = ($motivo -replace '[\r\n;]', ' ') } }
    }
    try { [void](Cmd 'LOGOUT') } catch { }
  } finally { $ssl.Dispose(); $tcp.Close() }
  return $out
}
