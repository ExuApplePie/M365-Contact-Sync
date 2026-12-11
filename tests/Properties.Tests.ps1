<#
  Property tests for the peer engine (two fake mailboxes, one exchange folder). Random histories, then rules that must ALWAYS hold.
  Every past bug is a rule here, so it cannot silently come back:
    R1  isolation        a run never writes to the other person's mailbox
    R2  dry-run purity   a test run writes nothing and publishes nothing
    R3  privacy          Private-flag and untagged contacts never reach the other mailbox
    R4  convergence      after settling, linked copies are equal (except fields in an open conflict); no duplicate sync IDs
    R5  idempotence      once settled, another round writes nothing
    R6  no ping-pong     case, spacing, phone-format, blank-vs-missing, server-added "File as" and junk set items are NOT edits
    R7  deletes          a delete reaches the other side, even if the other copy only changed in non-edit ways
    R8  edit beats delete a real edit on the other side survives a concurrent delete (on both sides, with the edit)
    R9  edits propagate  a one-sided real edit reaches the other side, whichever PC runs first
    R10 damaged input    a damaged/missing colleague file never causes deletes or writes
      .\tests\Properties.Tests.ps1 [-Iterations 40] [-Seed 1]        Exit code 0 = all rules held.
#>
param([int]$Iterations = 40, [int]$Seed = 1)
. (Join-Path $PSScriptRoot 'PeerHarness.ps1')

function Pick($arr) { $arr[$rnd.Next($arr.Count)] }
function Snap-Items($k) { (@($global:M[$k].items.Values | Sort-Object { $_['_id'] } | ForEach-Object { "$($_['_id'])|$($_['_etag'])" }) -join ';') }
function Run-Side($w, [string]$side, [switch]$Live) { if ($side -eq 'a') { RunA $w -Live:$Live } else { RunB $w -Live:$Live } }
function Other([string]$s) { if ($s -eq 'a') { 'b' } else { 'a' } }
function Settle($w) { Round $w; Round $w }
# changes that are NOT edits (the sync and the delete decision must both ignore them)
function Noise($k, $id) {
  $t = $global:M[$k].items[$id]; if (-not $t) { return '' }
  switch ($rnd.Next(6)) {
    0 { H-Edit $k $id @{ companyName = ([string]$t['companyName']).ToUpper() }; 'upper-case' }
    1 { H-Edit $k $id @{ companyName = '  ' + ([string]$t['companyName']).Replace(' ', '   ') + ' ' }; 'spacing' }
    2 { $dg = ([string]$t['mobilePhone']) -replace '\D', ''; H-Edit $k $id @{ mobilePhone = '+44 ' + $dg.Substring(1) }; 'phone-format' }
    3 { H-Edit $k $id @{ fileAs = 'Lee, Ann' }; 'server-fileAs' }
    4 { H-Edit $k $id @{ imAddresses = @('System.Collections.Hashtable') }; 'junk-im' }
    default { H-Edit $k $id @{ department = '' }; 'blank-vs-missing' }
  }
}
function ConfOpen($w) { $c = 0; foreach ($d in 'dataA', 'dataB') { $c += @((Get-StoreJson (New-FileStore (Join-Path $w.dirA $d)) 'conflicts/open.json').conflicts | Where-Object { $_ }).Count }; $c }
function Mk($n, $k) { Ann @{ displayName = "P$n"; emailAddresses = @("p$n@x.com"); mobilePhone = ('07700 900{0:000}' -f (100 + $n)); companyName = 'Bubble Gum Testing Ltd' } }

for ($i = 0; $i -lt $Iterations; $i++) {
  $tag = "seed=$Seed iter=$i"

  # ---------- Phase 1: random chaos; R1 R2 R3 R4 R5 ----------
  $w = New-World; $n = 0; $hist = @(); $secret = @{}
  for ($step = 0; $step -lt 16; $step++) {
    $k = Pick @('a', 'b'); $items = @($global:M[$k].items.Values)
    switch ($rnd.Next(9)) {
      0 { $n++; $hist += "$k add P$n"; [void](H-Add $k (Mk $n $k)) }
      1 { $n++; $hist += "$k add PRIVATE P$n"; $c = Mk $n $k; $c['_private'] = $true; [void](H-Add $k $c); $secret["p$n@x.com"] = $k }
      2 { $n++; $hist += "$k add UNTAGGED P$n"; $c = Mk $n $k; $c['categories'] = @(); [void](H-Add $k $c); $secret["p$n@x.com"] = $k }
      3 { if ($items.Count) { $t = Pick $items; $v = Pick @('CFO', 'Director', 'Partner', ''); $hist += "$k edit $($t['displayName']).jobTitle='$v'"; H-Edit $k $t['_id'] @{ jobTitle = $v } } }
      4 { if ($items.Count) { $t = Pick $items; if (-not $secret.ContainsKey(($t['emailAddresses'] | Select-Object -First 1))) { $hist += "$k delete $($t['displayName'])"; H-Del $k $t['_id'] } } }
      5 { if ($items.Count) { $t = Pick $items; $hist += "$k noise $($t['displayName']) $(Noise $k $t['_id'])" } }
      6 { # R2: a dry run changes nothing
          $before = "$(Snap-Items 'a')|$(Snap-Items 'b')|$($global:M['a'].writes)|$($global:M['b'].writes)|$(& $w.ex.GetText "snapshot-a@f.com.json")|$(& $w.ex.GetText "snapshot-b@f.com.json")"
          $hist += "$k dry-run"; [void](Run-Side $w $k)
          $after = "$(Snap-Items 'a')|$(Snap-Items 'b')|$($global:M['a'].writes)|$($global:M['b'].writes)|$(& $w.ex.GetText "snapshot-a@f.com.json")|$(& $w.ex.GetText "snapshot-b@f.com.json")"
          Check ($before -eq $after) 'R2 dry-run writes and publishes nothing' "$tag :: $($hist -join ' ; ')" }
      default { # R1: a live run by one person writes only to that person's mailbox
          $o = Other $k; $ow = $global:M[$o].writes; $oi = Snap-Items $o
          $hist += "run$k"; [void](Run-Side $w $k -Live)
          Check ($global:M[$o].writes -eq $ow -and (Snap-Items $o) -eq $oi) "R1 run$k never touches the other mailbox" "$tag :: $($hist -join ' ; ')" }
    }
  }
  Settle $w
  $h = $hist -join ' ; '
  # R3 privacy
  foreach ($em in $secret.Keys) {
    $o = Other $secret[$em]
    Check (-not @($global:M[$o].items.Values | Where-Object { @($_['emailAddresses']) -contains $em }).Count) "R3 private/untagged $em never reaches the other mailbox" "$tag :: $h"
  }
  # R4 convergence + no duplicate IDs
  $conf = @{}; foreach ($d in 'dataA', 'dataB') { foreach ($c in @((Get-StoreJson (New-FileStore (Join-Path $w.dirA $d)) 'conflicts/open.json').conflicts)) { if ($c) { $conf[$c.sid] = 1 } } }
  foreach ($k in 'a', 'b') { $ids = @($global:M[$k].items.Values | Where-Object { $_['_syncId'] } | ForEach-Object { $_['_syncId'] }); Check (@($ids | Select-Object -Unique).Count -eq $ids.Count) 'R4 no duplicate sync IDs' "$tag :: $h" }
  foreach ($x in @($global:M['a'].items.Values | Where-Object { $_['_syncId'] })) {
    $y = @($global:M['b'].items.Values | Where-Object { $_['_syncId'] -eq $x['_syncId'] })[0]
    if ($y -and -not $conf.ContainsKey($x['_syncId'])) { Check (Test-ContactEqual $x $y) 'R4 linked copies are equal' "$tag $((Get-ChangedFields $x $y) -join ',') :: $h" }
    if (-not $y -and (Test-Shared $x)) { Check $false 'R4 shared contact missing on the other side' "$tag :: $h" }
  }
  # R5 idempotence
  $wa = $global:M['a'].writes; $wb = $global:M['b'].writes; Round $w
  Check ($global:M['a'].writes -eq $wa -and $global:M['b'].writes -eq $wb) 'R5 settled: another round writes nothing' "$tag :: $h"

  # ---------- Phase 2: deletes; R6 R7 ----------
  $w = New-World; $N = 3; $ids = @{}
  for ($j = 1; $j -le $N; $j++) { $ids[$j] = H-Add 'a' (Mk $j 'a') }
  Settle $w
  $d = Pick @('a', 'b'); $o = Other $d
  $mine = @{}; for ($j = 1; $j -le $N; $j++) { $mine[$j] = if ($d -eq 'a') { $ids[$j] } else { (Find-By 'b' "P$j")['_id'] } }
  $theirs = @{}; for ($j = 1; $j -le $N; $j++) { $theirs[$j] = if ($o -eq 'a') { $ids[$j] } else { (Find-By 'b' "P$j")['_id'] } }
  $del = @(1..$N | Where-Object { $rnd.Next(2) }); if (-not $del.Count) { $del = @(1) }
  $log = @()
  foreach ($j in 1..$N) { if ($rnd.Next(2)) { $log += "noise P$j on $o $(Noise $o $theirs[$j])" } }                 # R6: non-edits on the other side
  if ($rnd.Next(2)) { $log += "run$o"; [void](Run-Side $w $o -Live) }                                              # ... which may or may not be published first
  if ($rnd.Next(2)) { $log += "run$d"; [void](Run-Side $w $d -Live) }
  foreach ($j in $del) { $log += "delete P$j on $d"; H-Del $d $mine[$j] }
  $order = Pick @(@($d, $o, $d, $o), @($d, $d, $o, $o), @($o, $d, $o, $d)); foreach ($s in $order) { [void](Run-Side $w $s -Live) }
  Settle $w
  $lg = "$tag d=$d :: $($log -join ' ; ') :: order=$($order -join '')"
  foreach ($j in 1..$N) {
    $gone = ($del -contains $j)
    foreach ($k in 'a', 'b') { $has = [bool](Find-By $k "P$j"); Check ($has -ne $gone) "R7 P$j on $k $(if ($gone) { 'deleted' } else { 'kept' })" $lg }
  }

  # ---------- Phase 3: edit vs delete, and one-sided edits; R8 R9 ----------
  $w = New-World; $a1 = H-Add 'a' (Mk 1 'a'); [void](H-Add 'a' (Mk 2 'a')); Settle $w
  $d = Pick @('a', 'b'); $o = Other $d
  $id = @{ a = (Find-By 'a' 'P1')['_id']; b = (Find-By 'b' 'P1')['_id'] }; $id2 = @{ a = (Find-By 'a' 'P2')['_id']; b = (Find-By 'b' 'P2')['_id'] }
  $newTitle = Pick @('Director', 'Partner', 'Manager')
  H-Edit $o $id[$o] @{ jobTitle = $newTitle }; H-Del $d $id[$d]                                                   # R8: real edit on one side, delete on the other
  $pre = Pick @('none', 'runo', 'rund'); if ($pre -eq 'runo') { [void](Run-Side $w $o -Live) } elseif ($pre -eq 'rund') { [void](Run-Side $w $d -Live) }
  foreach ($s in (Pick @(@($d, $o, $d, $o), @($o, $d, $o, $d)))) { [void](Run-Side $w $s -Live) }
  Settle $w
  foreach ($k in 'a', 'b') { $c = Find-By $k 'P1'; Check ($c -and $c['jobTitle'] -eq $newTitle) "R8 edit beats delete on $k" "$tag d=$d pre=$pre title=$newTitle" }
  $e = Pick @('a', 'b'); $t2 = Pick @('Counsel', 'Auditor')                                                         # R9: one-sided edit, with noise on the other side
  H-Edit $e $id2[$e] @{ personalNotes = $t2 }; if ($rnd.Next(2)) { [void](Noise (Other $e) $id2[(Other $e)]) }
  foreach ($s in (Pick @(@('a', 'b', 'a', 'b'), @('b', 'a', 'b', 'a')))) { [void](Run-Side $w $s -Live) }
  Settle $w
  foreach ($k in 'a', 'b') { Check ((Find-By $k 'P2')['personalNotes'] -eq $t2) "R9 one-sided edit reaches $k" "$tag e=$e" }

  # ---------- Phase 4: damaged / missing colleague file; R10 ----------
  $w = New-World; [void](H-Add 'a' (Mk 1 'a')); [void](H-Add 'a' (Mk 2 'a')); Settle $w
  $dmg = Pick @('garbage', 'empty', 'truncated', 'missing')
  $full = & $w.ex.GetText 'snapshot-b@f.com.json'
  switch ($dmg) { 'garbage' { & $w.ex.PutText 'snapshot-b@f.com.json' 'not json {{{' } 'empty' { & $w.ex.PutText 'snapshot-b@f.com.json' '' } 'truncated' { & $w.ex.PutText 'snapshot-b@f.com.json' $full.Substring(0, [int]($full.Length / 2)) } 'missing' { & $w.ex.PutText 'snapshot-b@f.com.json' '' } }
  $ca = Count 'a'; $wa = $global:M['a'].writes; [void](RunA $w -Live)
  Check ((Count 'a') -eq $ca -and $global:M['a'].writes -eq $wa) "R10 $dmg colleague file: no deletes, no writes" $tag

  # ---------- Phase 5: edit made before the creator has heard back (no confirmed base yet); R9 R4 ----------
  $w = New-World; $cr = Pick @('a', 'b'); $ot = Other $cr
  [void](H-Add $cr (Mk 1 $cr)); [void](Run-Side $w $cr -Live); [void](Run-Side $w $ot -Live)                       # creator shared it, the other person imported it; creator has not run since
  $ie = (Find-By $ot 'P1')['_id']; $nv = Pick @('Director', 'Partner', ''); H-Edit $ot $ie @{ jobTitle = $nv }
  foreach ($s2 in (Pick @(@($cr, $ot, $cr, $ot), @($ot, $cr, $ot, $cr), @($cr, $cr, $ot, $cr)))) { [void](Run-Side $w $s2 -Live) }
  Settle $w
  foreach ($k in 'a', 'b') { Check ((Find-By $k 'P1')['jobTitle'] -eq $nv) "R9 edit made before the creator confirmed reaches $k, no stuck conflict" "$tag creator=$cr" }
  Check ((ConfOpen $w) -eq 0) 'R4 no conflict left for a one-sided edit' "$tag creator=$cr"
}

Write-Host "`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations)"
if ($script:fail) { exit 1 }
