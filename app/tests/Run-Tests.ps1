<#
  Self-contained tests (no Pester, no installs). Runs on Windows PowerShell 5.1 and PowerShell 7.
      .\tests\Run-Tests.ps1 [-Iterations 2000] [-Seed 42]
  Exit code 0 = all passed. Property tests use a seeded generator, so any failure is reproducible with the printed seed.
#>
param([int]$Iterations = 2000, [int]$Seed = 42)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..\src\ContactMerge.psm1') -Force
$script:fail = 0; $script:pass = 0
function Check([bool]$ok, [string]$name, $detail = '') {
  if ($ok) { $script:pass++ } else { $script:fail++; Write-Host "FAIL: $name $detail" -ForegroundColor Red }
}
$rnd = New-Object System.Random($Seed)
function Pick($arr) { $arr[$rnd.Next($arr.Count)] }

$Scalars = @{ displayName = @('', 'Ann Lee', 'Bob Ray'); jobTitle = @('', 'CFO', 'Director', 'Partner'); companyName = @('', 'Acme', 'Bolt Ltd')
              mobilePhone = @('', '07700 900123', '07700 900456'); personalNotes = @('', 'vip', 'late payer') }
$EmailPool = @('a@x.com', 'b@x.com', 'c@y.com', 'd@y.com')
function New-Random-Contact {
  $c = @{}
  foreach ($k in $Scalars.Keys) { $c[$k] = Pick $Scalars[$k] }
  $c['emailAddresses'] = @($EmailPool | Where-Object { $rnd.Next(3) -eq 0 })
  $c['categories'] = @('Shared') + @(if ($rnd.Next(2)) { 'Red' })
  $c
}
function Mutate($c) {
  $n = Copy-Contact $c
  foreach ($k in $Scalars.Keys) { if ($rnd.Next(4) -eq 0) { $n[$k] = Pick $Scalars[$k] } }
  foreach ($e in $EmailPool) { if ($rnd.Next(6) -eq 0) { $has = @($n['emailAddresses']) -contains $e; $n['emailAddresses'] = if ($has) { @($n['emailAddresses'] | Where-Object { $_ -ne $e }) } else { @($n['emailAddresses']) + $e } } }
  $n
}
function Canon-Set($c, $f) { @($c[$f] | ForEach-Object { "$_".ToLower() } | Sort-Object -Unique) -join '|' }

# ---------------------------------------------------------------- property tests
for ($i = 0; $i -lt $Iterations; $i++) {
  $base = New-Random-Contact; $a = Mutate $base; $b = Mutate $base
  $r = Invoke-SyncPair $base $a $b
  $tag = "seed=$Seed iter=$i"

  # convergence: all non-conflicting fields identical on both sides; with no conflicts the contacts are equal
  if ($r.Conflicts.Count -eq 0) { Check (Test-ContactEqual $r.A $r.B) 'convergence' $tag }
  foreach ($f in ($Scalars.Keys + 'emailAddresses')) {
    if ($f -notin $r.Conflicts) { Check ((Canon-Set @{ x = $r.A[$f] } 'x') -eq (Canon-Set @{ x = $r.B[$f] } 'x')) "convergence field $f" $tag }
  }
  # idempotence: syncing the result again changes nothing
  $r2 = Invoke-SyncPair $r.Base $r.A $r.B $r.Tomb
  Check ((Test-ContactEqual $r.A $r2.A) -and (Test-ContactEqual $r.B $r2.B) -and (Test-ContactEqual $r.Base $r2.Base)) 'idempotence' $tag
  Check (-not ($r2.Actions -match '^update|create|delete')) 'idempotence: no writes on 2nd run' "$tag $($r2.Actions)"

  # no lost edits (scalars): a field changed on exactly one side takes that side's value
  foreach ($f in $Scalars.Keys) {
    $ca = (Copy-Contact $a)[$f]; $cb = $b[$f]; $b0 = $base[$f]
    if ($ca -ne $b0 -and $cb -eq $b0) { Check ($r.A[$f] -eq $ca -and $r.B[$f] -eq $ca) "lost edit (A) $f" $tag }
    if ($cb -ne $b0 -and $ca -eq $b0) { Check ($r.A[$f] -eq $cb -and $r.B[$f] -eq $cb) "lost edit (B) $f" $tag }
    if ($ca -ne $b0 -and $cb -ne $b0 -and $ca -ne $cb) { Check ($f -in $r.Conflicts) "same-field conflict flagged $f" $tag; Check ($r.A[$f] -eq $ca -and $r.B[$f] -eq $cb) "conflict leaves both values" $tag }
  }
  # no lost edits (sets): additions survive, removals survive, nothing else appears
  foreach ($e in $EmailPool) {
    $inB0 = @($base['emailAddresses']) -contains $e; $inA = @($a['emailAddresses']) -contains $e; $inB = @($b['emailAddresses']) -contains $e
    $expect = if (-not $inB0) { $inA -or $inB } else { $inA -and $inB }
    Check ((@($r.A['emailAddresses']) -contains $e) -eq $expect) "set merge $e" $tag
  }

  # deletes stay deleted: A deleted, B untouched => both gone and tombstoned; a further run stays that way
  $d = Invoke-SyncPair $base $null (Copy-Contact $base)
  Check ($null -eq $d.A -and $null -eq $d.B -and $d.Tomb) 'delete propagates' $tag
  $d2 = Invoke-SyncPair $d.Base $d.A $d.B $d.Tomb
  Check ($null -eq $d2.A -and $null -eq $d2.B -and $d2.Tomb -and $d2.Actions.Count -eq 0) 'delete stays deleted' $tag
  # ...but a delete never destroys an edit
  $e = Invoke-SyncPair $base $null $b
  if (-not (Test-ContactEqual $base $b)) { Check ($e.A -and $e.B -and (Test-ContactEqual $e.A $b)) 'edit beats delete' $tag }

  # unshare keeps both copies, links dropped, nobody still tagged
  $u = Copy-Contact $a; $u['categories'] = @('Red')
  $ur = Invoke-SyncPair $base $u $b
  Check ($ur.A -and $ur.B -and $null -eq $ur.Base -and $ur.Unlinked -and -not (Test-Shared $ur.A) -and -not (Test-Shared $ur.B)) 'unshare keeps both' $tag
  # unlinked + untagged copies are never touched again
  $ur2 = Invoke-SyncPair $ur.Base $ur.A $ur.B $false
  Check ($ur2.Actions.Count -eq 0) 'untagged untouched after unshare' "$tag $($ur2.Actions)"
}

# ---------------------------------------------------------------- replay of Power Automate failure modes
$c0 = @{ displayName = 'Ann Lee'; jobTitle = 'CFO'; mobilePhone = '07700 900123'; emailAddresses = @('a@x.com'); categories = @('Shared') }

# 1. Infinite loop / echo: after our write comes back through delta, nothing more is written
$r = Invoke-SyncPair $null $c0 $null
Check ($r.Actions -contains 'create-B') 'replay echo: first run creates counterpart'
$back = Invoke-SyncPair $r.Base $r.A $r.B
Check ($back.Actions.Count -eq 0) 'replay echo: converged pair is a no-op (loop ends)'
Check (Test-IsEcho 'CK123' 'CK123') 'replay echo: own changeKey recognised'
Check (-not (Test-IsEcho 'CK124' 'CK123')) 'replay echo: genuine edit not suppressed'

# 2. Duplicate-on-create race: two overlapping runs from the same stale input produce the same answer, and a run after either is a no-op
$run1 = Invoke-SyncPair $null $c0 $null; $run2 = Invoke-SyncPair $null $c0 $null
Check (Test-ContactEqual $run1.B $run2.B) 'replay duplicate race: deterministic result (SyncId stamping makes retry idempotent)'
Check ((Invoke-SyncPair $run1.Base $run1.A $run1.B).Actions.Count -eq 0) 'replay duplicate race: no second create'

# 3. Simultaneous edit, different fields: merged, no conflict
$a = Copy-Contact $c0; $a['jobTitle'] = 'Director'; $b = Copy-Contact $c0; $b['mobilePhone'] = '07700 900456'
$m = Invoke-SyncPair $c0 $a $b
Check ($m.Conflicts.Count -eq 0 -and $m.A['jobTitle'] -eq 'Director' -and $m.B['jobTitle'] -eq 'Director' -and $m.A['mobilePhone'] -eq '07700 900456') 'replay simultaneous edit: both edits kept'

# 4. Simultaneous edit, same field: conflict, nothing silently overwritten, base unchanged so it persists until resolved
$b2 = Copy-Contact $c0; $b2['jobTitle'] = 'Partner'
$m = Invoke-SyncPair $c0 $a $b2
Check ($m.Conflicts -contains 'jobTitle' -and $m.A['jobTitle'] -eq 'Director' -and $m.B['jobTitle'] -eq 'Partner' -and $m.Base['jobTitle'] -eq 'CFO') 'replay same-field edit: conflict flagged, values kept'
$res = Copy-Contact $b2; $res['jobTitle'] = 'Director'   # a person resolves by editing one copy to match
Check ((Invoke-SyncPair $m.Base $m.A $res).Conflicts.Count -eq 0) 'replay conflict: resolved by editing a copy'

# 5. Stale overwrite: an older copy equal to base must never overwrite a newer edit
$m = Invoke-SyncPair $c0 $a (Copy-Contact $c0)
Check ($m.B['jobTitle'] -eq 'Director') 'replay stale overwrite: stale side receives the edit, not vice versa'

# 6. Format ping-pong: phone/case/whitespace differences are not edits
$f = Copy-Contact $c0; $f['mobilePhone'] = '+44 7700 900123'; $f['displayName'] = '  ann   lee '
$m = Invoke-SyncPair $c0 $f (Copy-Contact $c0)
Check ($m.Actions.Count -eq 0) 'replay format ping-pong: formatting-only differences cause no write' "$($m.Actions)"

# 6b. a set field holding an object printed as text ("System.Collections.Hashtable") is junk, not an edit
$j = Copy-Contact $c0; $j['imAddresses'] = @('System.Collections.Hashtable'); $k = Copy-Contact $c0; $k['imAddresses'] = @()
Check ((Test-ContactEqual $j $k) -and @(Get-ChangedFields $j $k).Count -eq 0) 'junk set item is ignored'

# 7. Delete then recreate: tombstoned id that reappears is NOT silently re-synced
$m = Invoke-SyncPair $null $c0 $null $true
Check ($m.Actions -contains 'tombstoned-but-present:needs-human' -and $null -eq $m.B) 'replay delete-recreate: tombstone blocks silent resurrection'

# 8. Untagged contacts are never touched, even if they look identical
$u1 = @{ displayName = 'Ann Lee'; emailAddresses = @('a@x.com'); categories = @() }; $u2 = Copy-Contact $u1; $u2['jobTitle'] = 'x'
$m = Invoke-SyncPair $null $u1 $u2
Check ($m.Actions.Count -eq 0 -and $null -eq $m.Base) 'untagged contacts untouched'

# 9. Private flag overrides tag
$p = Copy-Contact $c0; $p['_private'] = $true
$m = Invoke-SyncPair $null $p $null
Check ($m.Actions.Count -eq 0 -and $null -eq $m.B) 'private contact never shared'
$m = Invoke-SyncPair $c0 $p (Copy-Contact $c0)
Check ($m.Unlinked) 'tagged contact later marked private => unshared'

# Graph omits empty properties: a partial address / email entry must not throw under StrictMode
Import-Module (Join-Path $PSScriptRoot '..\src\GraphClient.psm1') -Force
$g = '{"id":"X1","displayName":"Card","homeAddress":{"city":"Leeds"},"businessAddress":{},"emailAddresses":[{"address":"a@x.com"},{"name":"no address"}],"categories":["Shared"]}' | ConvertFrom-Json
$conv = $null; $threw = $false
try { $conv = ConvertFrom-GraphContact $g } catch { $threw = $true; $detailMsg = $_.Exception.Message }
Check (-not $threw) 'partial Graph contact converts without error' $detailMsg
if ($conv) {
  Check ((($conv['homeAddress'] | ConvertFrom-Json).city) -eq 'Leeds' -and (($conv['homeAddress'] | ConvertFrom-Json).street) -eq '') 'partial address keeps city, blank street'
  Check ($conv['businessAddress'] -eq '') 'empty address object gives empty value'
  Check (@($conv['emailAddresses']).Count -eq 1) 'email without address is skipped'
}

# A one-page Graph answer has no @odata.nextLink (and a delta answer has no nextLink either): paging must not throw under StrictMode
$gm = Get-Module GraphClient
& $gm { function script:Invoke-GraphRest { param($m, $u, $t) '{"value":[{"id":"X1","displayName":"Card"}]}' | ConvertFrom-Json }; function script:Get-DefaultFolderId { 'F1' } }
$cl = & $gm { New-GraphClient -Token { 'tok' } -MailboxA 'a@x.com' }
$threw = $false; $got = $null
try { $listed = & $cl.ListAll 'A'; $got = @($listed) } catch { $threw = $true; $detailMsg = $_.Exception.Message }
Check (-not $threw -and $got.Count -eq 1) 'one-page list has no nextLink and still works' $detailMsg
$threw = $false
try { [void](& $gm { Get-ContactDelta 'A' '' }) } catch { $threw = $true; $detailMsg = $_.Exception.Message }
Check (-not $threw) 'one-page delta without nextLink/deltaLink does not throw' $detailMsg
Import-Module (Join-Path $PSScriptRoot '..\src\GraphClient.psm1') -Force

# Connection-level failures are retried; real HTTP answers (401/403/404/...) are not
$tr1 = [Management.Automation.ErrorRecord]::new([Net.WebException]::new('The underlying connection was closed: An unexpected error occurred on a send.'), 'x', 'NotSpecified', $null)
Check (& (Get-Module GraphClient) { param($e) Test-TransientNetworkError $e } $tr1) 'connection closed on send counts as a transient network error'
$tr2 = [Management.Automation.ErrorRecord]::new([Exception]::new('Response status code does not indicate success: 403 (Forbidden).'), 'x', 'NotSpecified', $null)
Check (-not (& (Get-Module GraphClient) { param($e) Test-TransientNetworkError $e } $tr2)) 'a 403 is not retried'

Write-Host "`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations)"
if ($script:fail) { exit 1 }
