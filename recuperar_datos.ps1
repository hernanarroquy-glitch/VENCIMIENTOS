param([string]$Base, [string[]]$Recuperar, [string]$Actual, [switch]$Aplicar)
# Recupera cambios perdidos: compara cada versión a recuperar con la BASE (la copia vieja que pisó los cambios) y
# aplica sobre la versión ACTUAL solo lo que se modificó en esa versión, campo por campo, sin borrar lo cargado después.
Add-Type -AssemblyName System.Web.Extensions
$ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer; $ser.MaxJsonLength = 100MB
function Leer($p) { $ser.DeserializeObject([IO.File]::ReadAllText($p, [Text.Encoding]::UTF8).TrimStart([char]0xFEFF)) }
function J($x) { $ser.Serialize($x) }
$b = Leer $Base; $act = Leer $Actual
$bMap = @{}; foreach ($c in $b['clientes']) { $bMap[$c['id']] = $c }
$aList = New-Object 'System.Collections.Generic.List[object]'; foreach ($c in $act['clientes']) { $aList.Add($c) }
function BuscarAct($id) { foreach ($c in $aList) { if ($c['id'] -eq $id) { return $c } }; return $null }
function NomN([string]$s) { ($s.ToUpper() -replace '[^A-Z0-9Ñ]', '') }
$rep = @(); $conflictos = @()
foreach ($rp in $Recuperar) {
  $r = Leer $rp
  $rep += "== Versión: $rp (rev $($r['meta']['rev']) por $($r['meta']['por']) $($r['meta']['en']))"
  foreach ($c in $r['clientes']) {
    $bc = $bMap[$c['id']]; $ac = BuscarAct $c['id']
    if (-not $bc) {   # cliente nuevo cargado en esa versión
      if ($ac) { continue }
      if ($aList | Where-Object { (NomN $_['nombre']) -eq (NomN $c['nombre']) }) { continue }
      $aList.Add($c); $rep += "  + cliente nuevo: $($c['nombre'])"; continue
    }
    if ((J $c) -eq (J $bc)) { continue }   # sin cambios en esa versión
    if (-not $ac) { $rep += "  ! $($c['nombre']): fue borrado después; no se restaura"; continue }
    foreach ($k in @($c.Keys + $bc.Keys | Select-Object -Unique)) {
      $vr = if ($c.ContainsKey($k)) { J $c[$k] } else { '<no>' }; $vb = if ($bc.ContainsKey($k)) { J $bc[$k] } else { '<no>' }; $va = if ($ac.ContainsKey($k)) { J $ac[$k] } else { '<no>' }
      if ($vr -eq $vb) { continue }          # ese campo no cambió en la versión a recuperar
      if ($va -eq $vr) { continue }          # ya está igual
      if ($va -ne $vb -and $k -notin @('ganancias', 'bienes', 'bpAnt', 'mens', 'insc', 'sisa_', 'rips_')) { $conflictos += "  ? $($c['nombre']).$k cambió también después: se conserva el valor actual"; continue }
      if ($va -ne $vb) {
        # estructuras por período (ganancias, bienes, mensuales...): se combinan clave por clave
        $dr = $c[$k]; $db0 = $bc[$k]; $da = $ac[$k]
        foreach ($sk in @($dr.Keys)) { if ((J $dr[$sk]) -ne (J $db0[$sk])) { if ((J $da[$sk]) -eq (J $db0[$sk])) { $da[$sk] = $dr[$sk]; $rep += "  ~ $($c['nombre']).$k[$sk]" } else { $conflictos += "  ? $($c['nombre']).$k[$sk] cambió también después: se conserva el actual" } } }
        continue
      }
      if ($c.ContainsKey($k)) { $ac[$k] = $c[$k] } else { [void]$ac.Remove($k) }
      $rep += "  ~ $($c['nombre']).$k"
    }
  }
  # configuración, clave por clave
  foreach ($k in @($r['config'].Keys)) {
    $vr = J $r['config'][$k]; $vb = J $b['config'][$k]; $va = J $act['config'][$k]
    if ($vr -eq $vb -or $va -eq $vr) { continue }
    if ($va -ne $vb) { $conflictos += "  ? config.$k cambió también después: se conserva el actual"; continue }
    $act['config'][$k] = $r['config'][$k]; $rep += "  ~ config.$k"
  }
}
$act['clientes'] = $aList.ToArray()
$rep; if ($conflictos) { 'Conflictos (se dejó el valor actual):'; $conflictos }
if ($Aplicar) {
  Copy-Item $Actual ($Actual + '.antes_recuperacion_' + (Get-Date -Format 'yyyyMMdd_HHmm') + '.bak') -Force
  $act['meta'] = @{ rev = [int]$act['meta']['rev'] + 5; por = 'Recuperacion'; en = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ') }
  [IO.File]::WriteAllText($Actual, $ser.Serialize($act), (New-Object Text.UTF8Encoding($false)))
  "APLICADO: rev $($act['meta']['rev']) · clientes $($aList.Count)"
}
