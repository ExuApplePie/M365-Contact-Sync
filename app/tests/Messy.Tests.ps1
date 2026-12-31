<#  People whose mailboxes already overlap, with different emails, phone formats and notes, doing whatever they like.
    Rules that must hold whatever they do.   .\tests\Messy.Tests.ps1 [-Iterations 8] [-Seed 1]        Exit code 0 = all passed.  #>
param([int]$Iterations = 8, [int]$Seed = 1)
. (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'GroupHarness.ps1')
$rnd = New-Object Random($Seed); $script:checked = 0
function Pick($list) { $l = @($list); if ($l.Count) { $l[$rnd.Next($l.Count)] } }
# the same number, written the ways people write it: it is what makes two entries the same person here, so it is never removed or changed
function Phone([int]$p) { Pick "(403) 555-000$p", "+1 (403) 555-000$p", "403-555-000$p", "403555000$p" }
function HomeAt([int]$n) { "{`"street`":`"$n Elm St\r\nFlat 2`",`"city`":`"York`",`"state`":`"`",`"postalCode`":`"`",`"countryOrRegion`":`"`"}" }
function Make([int]$p) {
  $mail = @("p$p@x.com", "p$p.work@x.com", "p$p.old@x.com" | Where-Object { $rnd.Next(2) })
  $c = @{ displayName = "Person $p"; emailAddresses = $mail; mobilePhone = (Phone $p); categories = @(if ($rnd.Next(3)) { 'Shared' }) }
  if ($rnd.Next(2)) { $c.jobTitle = "J$($rnd.Next(3))" }; if ($rnd.Next(2)) { $c.personalNotes = "note $($rnd.Next(3))`r`nsecond line" }; if (-not $rnd.Next(3)) { $c.homeAddress = (HomeAt $rnd.Next(3)) }
  if (-not $rnd.Next(12)) { $c._private = $true }
  $c
}
function Mine($k) { @($global:M[$k].items.Values) }
function Published($g, $k) {
  $t = $g.ex.GetText; $text = & $t "snapshot-$k@f.com.json"; $h = @{}; if (-not $text) { return $h }
  $p = ([string]($text | ConvertFrom-Json).payload) | ConvertFrom-Json
  foreach ($x in $p.contacts.PSObject.Properties) { $c = @{}; foreach ($f in $x.Value.PSObject.Properties) { $c[$f.Name] = $f.Value }; $h[$x.Name] = $c }
  $h
}
function Differs($a, $b) { if (@($a.Keys).Count -ne @($b.Keys).Count) { return 'other contacts are in the file' }; foreach ($s in $a.Keys) { if (-not $b.ContainsKey($s)) { return 'other contacts are in the file' }; $d = @(Get-ChangedFields $a[$s] $b[$s]); if ($d.Count) { return "$($a[$s]['displayName']): $($d -join ',')" } }; '' }
function Fail($what, $detail) { if (-not $script:broken) { $script:broken = $true; Check $false $what "$detail :: seed=$Seed iter=$script:iter people=$($script:g.keys.Count) :: $($script:hist -join ' ; ')" } }

# An address may only leave a mailbox because somebody removed it (or chose to replace theirs); a contact only because somebody deleted it.
function Gone-Key($c, $a) { "$($c['displayName'])|$a".ToLowerInvariant() }
function Guarded($g, $k, $x) {
  $had = @{}; foreach ($c in Mine $k) { $had[$c['_id']] = Copy-Contact $c }
  $r = Sync $g $k $x
  if ($r.Status -notin 'ok', 'needs-approval') { Fail 'a sync ends well' "$k $($r.Status)" }
  foreach ($id in $had.Keys) {
    $was = $had[$id]; $now = $global:M[$k].items[$id]
    if (-not $now) { if (-not $script:deleted[$was['displayName']]) { Fail 'no contact disappears that nobody deleted' "$k $($was['displayName'])" }; continue }
    foreach ($a in @($was['emailAddresses'] | Where-Object { $_ })) { if (@($now['emailAddresses']) -notcontains $a -and -not $script:removed[(Gone-Key $was $a)]) { Fail 'no address disappears that nobody removed' "$k $($was['displayName']) lost $a" } }
    foreach ($f in 'jobTitle', 'personalNotes', 'homeAddress', 'mobilePhone', 'displayName') { if ([string]$was[$f] -and -not [string]$now[$f]) { Fail 'nothing is emptied that nobody emptied' "$k $($was['displayName']) $f" } }
  }
  $r
}

# one sync by one person, the way the window does it: look at the list first, then make the changes
function Step-Sync($g, $k, $x = @{}) {
  $o = @{ Live = $false }; foreach ($n in $x.Keys) { if ($n -ne 'Live') { $o[$n] = $x[$n] } }
  [void](Sync $g $k $o); $v = GView $g $k
  foreach ($d in @($v.attention.duplicates | Where-Object { $_ })) { if ($script:said["$k $($d.sid)"]) { Fail 'an answered question stays answered' "$k is asked again about $($d.theirs.name)" } }
  $listed = @($v.changes | Where-Object { $_ -and $_.kind -ne 'kept' }).Count
  $writes = $global:M[$k].writes; $before = Published $g $k
  [void](Guarded $g $k $x)
  if (-not $listed) { if ($global:M[$k].writes -ne $writes) { Fail 'what is not listed is not written' "$k's mailbox changed" }; $d = Differs $before (Published $g $k); if ($d) { Fail 'what is not listed is not sent' "$k $d" } }
  foreach ($c in Mine $k) { if (@($c['emailAddresses'] | Where-Object { $_ }).Count -gt 3) { Fail 'never more addresses than Outlook keeps (three)' "$k $($c['displayName']): $(@($c['emailAddresses']) -join ' ')" } }
  foreach ($q in @(Mine $k | Group-Object { $_['displayName'] })) { if ($q.Count -gt 1) { Fail 'nobody ends up twice' "$k has $($q.Count) of $($q.Name)" } }
}
function Answer-All($g, $k) {
  $v = GView $g $k; if (-not $v) { return }
  foreach ($d in @($v.attention.duplicates | Where-Object { $_ })) {
    if (-not $script:calm -and -not $rnd.Next(3)) { continue }
    $to = (Pick $d.candidates).id; Set-PeerDecision $g.s[$k] "dup:$($d.sid)" "same:$to"; if (-not $rnd.Next(3)) { Set-PeerDecision $g.s[$k] "use:$($d.sid)" 'theirs'; $mine_ = @(Mine $k | Where-Object { $_['_id'] -eq $to })[0]; if ($mine_) { foreach ($a in @($mine_['emailAddresses'] | Where-Object { $_ })) { $script:removed[(Gone-Key $mine_ $a)] = 1 } } }
    $script:said["$k $($d.sid)"] = 1; $script:hist += "$k says same: $($d.theirs.name)" }
  foreach ($c in @(GConf $g $k)) { $p = Pick (@('mine') + @((@($v.attention.conflicts) | Where-Object { $_ -and $_.sid -eq $c.sid -and $_.field -eq $c.field }).options | ForEach-Object { $_.pick } | Where-Object { $_ })); Set-PeerDecision $g.s[$k] "conflict:$($c.sid):$($c.field)" $p }
}
function Settle($g) { $script:calm = $true; try { Settle-Now $g } finally { $script:calm = $false } }
function Settle-Now($g) { foreach ($i in 1..4) { foreach ($k in $g.keys) { [void](Sync $g $k @{ Live = $false }); Answer-All $g $k; Step-Sync $g $k; if ($script:broken) { return } } } }
function Linked($g) { $by = @{}; foreach ($k in $g.keys) { foreach ($c in Mine $k) { if ($c['_syncId'] -and (Test-Shared $c) -and -not $c['_private'] -and @($c['categories']) -notcontains 'Deleted') { if (-not $by[$c['_syncId']]) { $by[$c['_syncId']] = @() }; $by[$c['_syncId']] += , @($k, $c) } } }; $by }

for ($iter = 0; $iter -lt $Iterations; $iter++) {
  $script:iter = $iter; $script:g = $g = New-GroupWorld (2 + $rnd.Next(3)); $script:hist = @(); $script:said = @{}; $script:removed = @{}; $script:deleted = @{}; $script:broken = $false; $script:calm = $false; $n = 0
  foreach ($k in $g.keys) { foreach ($p in 1..3) { if ($rnd.Next(3)) { $c = Make $p; [void](H-Add $k $c); $script:hist += "$k has P$p [$(@($c.emailAddresses) -join ' ')] $($c.mobilePhone) $(if (-not @($c.categories).Count) { 'unshared' })$(if ($c['_private']) { ' private' })" } } }
  for ($step = 0; $step -lt 24 -and -not $script:broken; $step++) {
    $k = Pick $g.keys; $t = Pick (Mine $k); $nm = if ($t) { $t['displayName'] -replace 'Person ', 'P' }
    switch ($rnd.Next(17)) {
      0 { if ($t) { $mail = @($t['emailAddresses'] | Where-Object { $_ }); if ($mail.Count -lt 3) { $n++; $a = "new$n@x.com"; $script:hist += "$k adds $a to $nm"; H-Edit $k $t['_id'] @{ emailAddresses = @($mail + $a) } } } }
      1 { if ($t) { $mail = @($t['emailAddresses'] | Where-Object { $_ }); if ($mail.Count) { $a = Pick $mail; $script:removed[(Gone-Key $t $a)] = 1; $script:hist += "$k removes $a from $nm"; H-Edit $k $t['_id'] @{ emailAddresses = @($mail | Where-Object { $_ -ne $a }) } } } }
      2 { if ($t) { $p = [int]($nm -replace '\D', ''); $script:hist += "$k retypes the number of $nm"; H-Edit $k $t['_id'] @{ mobilePhone = (Phone $p) } } }
      3 { if ($t) { $f = Pick 'jobTitle', 'personalNotes', 'homeAddress'; $v = if ($f -eq 'homeAddress') { HomeAt $rnd.Next(5) } else { "$f $($rnd.Next(5))" }; $script:hist += "$k edits $nm $f"; H-Edit $k $t['_id'] @{ $f = $v } } }
      4 { if ($t) { $on = -not (Test-Shared $t); $script:hist += "$k $(if ($on) { 'shares' } else { 'unshares' }) $nm"; H-Edit $k $t['_id'] @{ categories = @(if ($on) { 'Shared' }) } } }
      5 { if ($t -and -not $rnd.Next(3)) { $script:hist += "$k private $nm $(-not $t['_private'])"; H-Edit $k $t['_id'] @{ _private = (-not $t['_private']) } } }
      { $_ -in 6, 7 } { $script:hist += "$k answers"; [void](Sync $g $k @{ Live = $false }); Answer-All $g $k }
      8 { $script:hist += "send$k"; [void](Guarded $g $k @{ SendOnly = $true }) }
      9 { $script:hist += "auto$k"; [void](Guarded $g $k @{ Auto = $true; TakeDeletes = $false }) }
      { $_ -in 10, 11 } {      # everything calm, then ONE change: it has to arrive everywhere
        $script:hist += 'SETTLE'; Settle $g; if ($script:broken) { break }
        $by = Linked $g; $sid = Pick (@($by.Keys | Where-Object { $by[$_].Count -gt 1 } | Sort-Object)); if (-not $sid) { break }
        $script:checked++; $who, $c = Pick $by[$sid]; $name = $c['displayName']; $mail = @($c['emailAddresses'] | Where-Object { $_ })
        if ($rnd.Next(2) -and $mail.Count -gt 1) {
          $a = Pick $mail; $script:removed[(Gone-Key $c $a)] = 1; $script:hist += "$who removes $a from $name, calmly"; H-Edit $who $c['_id'] @{ emailAddresses = @($mail | Where-Object { $_ -ne $a }) }; Settle $g
          foreach ($pair in $by[$sid]) { if (@($global:M[$pair[0]].items[$pair[1]['_id']]['emailAddresses']) -contains $a) { Fail 'a removed address is gone for everybody' "$($pair[0]) still has $a on $name" } }
        } else {
          $n++; $v = "set $n"; $f = Pick 'jobTitle', 'personalNotes'; $script:hist += "$who sets $name $f to $v, calmly"; H-Edit $who $c['_id'] @{ $f = $v }; Settle $g
          foreach ($pair in $by[$sid]) { $now = $global:M[$pair[0]].items[$pair[1]['_id']]; if ([string]$now[$f] -ne $v) { Fail 'an edit reaches everybody' "$($pair[0]) has '$($now[$f])' on $name" } }
        }
      }
      16 { if ($t -and (Test-Shared $t) -and -not $rnd.Next(2)) { $script:deleted[$t['displayName']] = 1; $script:hist += "$k DELETES $nm"; H-Del $k $t['_id'] } }
      default { $script:hist += "sync$k"; Step-Sync $g $k }
    }
  }
  if (-not $script:broken) { $script:hist += 'END'; Settle $g }
  if (-not $script:broken) {
    $open = @{}; foreach ($k in $g.keys) { foreach ($c in GConf $g $k) { $open["$($c.sid) $($c.field)"] = 1 } }
    $by = Linked $g; foreach ($sid in $by.Keys) { $l = $by[$sid]; foreach ($o in @($l | Select-Object -Skip 1)) {
      $x = $l[0][1]; $y = $o[1]; $d = @(Get-ChangedFields (Remove-Meta $x) (Remove-Meta $y) | Where-Object { $_ -notin 'categories', 'fileAs', 'emailAddresses' -and -not $open.ContainsKey("$sid $_") })
      if ($d.Count) { Fail 'linked copies end up equal' "$($x['displayName']): $($l[0][0]) and $($o[0]) differ in $($d -join ',')" }
      foreach ($p in @($x, $y), @($y, $x)) { $has = @($p[1]['emailAddresses'] | Where-Object { $_ }); $lacks = @($p[0]['emailAddresses'] | Where-Object { $_ -and $has -notcontains $_ }); if ($lacks.Count -and $has.Count -lt 3) { Fail 'an address is missing only where there is no room for it' "$($x['displayName']): $($l[0][0]) [$(@($x['emailAddresses']) -join ' ')] $($o[0]) [$(@($y['emailAddresses']) -join ' ')]" } } } }
    $w = Writes $g; foreach ($k in $g.keys) { [void](Guarded $g $k @{}) }; if ((Writes $g) -ne $w) { Fail 'it settles' 'another round still writes' }
  }
  if (-not $script:broken) { $script:pass++ }
  Remove-Item -LiteralPath $g.dir -Recurse -Force -ErrorAction SilentlyContinue
}
if (-not $script:checked) { Check $false "the calm checks really happen" "seed=$Seed" }
"`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations, $script:checked calm checks)"
if ($script:fail) { exit 1 }
