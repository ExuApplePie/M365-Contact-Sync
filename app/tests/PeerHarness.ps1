# Shared test harness: fake single-mailbox Graph clients, a file-based exchange, and helpers. Dot-source after declaring $Seed.
$ErrorActionPreference = 'Stop'
$global:ErrorActionPreference = 'Stop'      # as on GitHub: the modules then stop at any error, which shows what a run from a script would hide
if (-not $env:CONTACTSYNC_HOME) { $env:CONTACTSYNC_HOME = Join-Path ([IO.Path]::GetTempPath()) "peer-home-$([guid]::NewGuid().ToString('n'))" }      # never the real settings and data of the person running the tests
$env:CONTACTSYNC_TEST = '1'      # no Windows notifications from anything a test starts
Import-Module (Join-Path $PSScriptRoot '..\src\ContactMerge.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\Store.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\SyncEngine.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\PeerEngine.psm1') -Force
$script:pass = 0; $script:fail = 0
function Check($ok, [string]$name, $detail = '') { if ($ok) { $script:pass++ } else { $script:fail++; Write-Host "FAIL: $name $detail" -ForegroundColor Red } }
$rnd = New-Object System.Random($Seed)

# ---- a fake single-mailbox Graph client per person. Built from text so each person gets private state without closures.
$Template = @'
@{
  ListAll = { param($s) , @($global:M['@@'].items.Values | ForEach-Object { Copy-Contact $_ }) }
  Get     = { param($s, $id) if ($global:M['@@'].items.ContainsKey($id)) { Copy-Contact $global:M['@@'].items[$id] } else { $null } }
  Create  = { param($s, $c, $sid) $m = $global:M['@@']; $m.ver++; $m.seq++; $n = Copy-Contact $c
              $n['_id'] = "@@$($m.seq)"; $n['_etag'] = "W/$($m.ver)"; $n['_syncId'] = $sid; $n['_private'] = $false; $n['_created'] = (Get-Date).AddSeconds($m.seq).ToString('o'); $n['_modified'] = $n['_created']
              $m.items[$n['_id']] = $n; $m.writes++; Copy-Contact $n }
  Patch   = { param($s, $id, $c, $fields, $etag, $desired) $m = $global:M['@@']
              if ($m.beforePatch) { $h = $m.beforePatch; $m.beforePatch = $null; & $h }
              $t = $m.items[$id]; if ($t['_etag'] -ne $etag) { throw 'PRECONDITION: changed' }
              $m.ver++; foreach ($f in $fields) { $t[$f] = if ($c[$f] -is [array]) { @($c[$f]) } else { $c[$f] } }
              if ($null -ne $desired) { if (-not $desired -and $t['_syncId']) { $t['_wasLinked'] = $true }; $t['_syncId'] = $desired; if ($c['_from']) { $t['_from'] = $c['_from'] } }; $t['_etag'] = "W/$($m.ver)"; $m.writes++; Copy-Contact $t }
  Delete  = { param($s, $id) $m = $global:M['@@']; [void]$m.items.Remove($id); $m.writes++ }
}
'@
$global:M = @{}
function New-Person([string]$Key) {
  $global:M[$Key] = @{ items = @{}; ver = 0; seq = 0; writes = 0; beforePatch = $null }
  [scriptblock]::Create($Template.Replace('@@', $Key)).Invoke()[0]
}
function H-Add($k, $c) { $m = $global:M[$k]; $m.ver++; $m.seq++; $n = Copy-Contact $c; $n['_id'] = "$k$($m.seq)"; $n['_etag'] = "W/$($m.ver)"; $n['_syncId'] = ''; $n['_private'] = [bool]$c['_private']
  $n['_created'] = (Get-Date).AddSeconds($m.seq).ToString('o'); $n['_modified'] = $n['_created']; $m.items[$n['_id']] = $n; $n['_id'] }
function H-Edit($k, $id, $ch) { $m = $global:M[$k]; $t = $m.items[$id]; $m.ver++; foreach ($x in $ch.Keys) { $t[$x] = $ch[$x] }; $t['_etag'] = "W/$($m.ver)" }
# A deliberate delete = the "Deleted" category next to "Shared". Contacts that are not shared are simply removed in Outlook.
function H-Del($k, $id) { $t = $global:M[$k].items[$id]; if (-not $t) { return }; if (Test-Shared $t) { H-Edit $k $id @{ categories = @(@($t['categories']) + 'Deleted') } } else { [void]$global:M[$k].items.Remove($id) } }
# The contact just disappears from the default folder (deleted in Outlook, moved to another folder, mailbox accident)
function H-Vanish($k, $id) { [void]$global:M[$k].items.Remove($id) }
function Find-By($k, $name) { @($global:M[$k].items.Values | Where-Object { $_['displayName'] -eq $name })[0] }
function Count($k) { $global:M[$k].items.Count }
function Ann($extra = @{}) { $c = @{ displayName = 'Ann Lee'; jobTitle = 'CFO'; mobilePhone = '07700 900123'; emailAddresses = @('ann@x.com'); categories = @('Shared') }; foreach ($k in $extra.Keys) { $c[$k] = $extra[$k] }; $c }

function New-World {
  $w = @{}
  $w.dirA = Join-Path ([IO.Path]::GetTempPath()) ("peer-" + [guid]::NewGuid().ToString('n'))
  $w.cA = New-Person 'a'; $w.cB = New-Person 'b'
  $w.sA = New-FileStore (Join-Path $w.dirA 'dataA'); $w.sB = New-FileStore (Join-Path $w.dirA 'dataB'); $w.ex = New-FileStore (Join-Path $w.dirA 'exchange')
  foreach ($s in $w.sA, $w.sB) { Set-StoreJson $s 'control.json' @{ enabled = $true; dryRun = $false } }
  $w
}
function RunA($w, [switch]$Live, $Max = 50, [switch]$SendOnly, [switch]$Hold) { Invoke-PeerSync -Client $w.cA -Store $w.sA -Exchange $w.ex -Me 'a@f.com' -Peer 'b@f.com' -Live:$Live -MaxWrites $Max -SendOnly:$SendOnly -TakeDeletes:(-not $Hold) }
function RunB($w, [switch]$Live, $Max = 50, [switch]$SendOnly, [switch]$Hold) { Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live:$Live -MaxWrites $Max -SendOnly:$SendOnly -TakeDeletes:(-not $Hold) }
function Round($w) { [void](RunA $w -Live); [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live) }
