<#  People doing unpredictable things in Outlook: the Shared category removed or renamed, contacts moved to Deleted Items and back, copied, made Private,
    colleagues taken off the list and put back. First the named situations, then random histories with rules that must hold whatever happened.
    .\tests\Chaos.Tests.ps1 [-Seed 1] [-Iterations 25]  #>
param([int]$Seed = 1, [int]$Iterations = 25)
. (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'GroupHarness.ps1')
$Hold = @{ TakeDeletes = $false }      # as the app does: a colleague's delete waits for a person
function Mk($i, $cats = @('Shared')) { Ann @{ displayName = "P$i"; emailAddresses = @("p$i@x.com"); mobilePhone = ''; categories = $cats } }
function Held($g, $k) { @((GView $g $k).attention.deletes | Where-Object { $_ }) }
function Names($k) { @($global:M[$k].items.Values | ForEach-Object { $_['displayName'] } | Sort-Object) -join ',' }
function Cats($k, $name) { @((Find-By $k $name)['categories'] | Where-Object { $_ } | Sort-Object) -join '+' }
function Set-All($k, $cats) { foreach ($c in @($global:M[$k].items.Values)) { H-Edit $k $c['_id'] @{ categories = $cats } } }

# ---- the Shared category itself
foreach ($how in 'removed', 'renamed') {
  $g = New-GroupWorld 3; 1..30 | ForEach-Object { [void](H-Add 'a' (Mk $_ @('Shared', 'Golf'))) }; GRound $g 3 $Hold
  Set-All 'a' $(if ($how -eq 'removed') { @('Golf') } else { @('Golf', 'Shared with team') }); GRound $g 2 $Hold
  Check ($global:M['a'].items.Count -eq 30 -and $global:M['b'].items.Count -eq 30 -and $global:M['c'].items.Count -eq 30) "category $how on every contact: nobody loses one"
  Check (-not (Held $g 'b').Count -and (Cats 'a' 'P1') -notmatch '(^|\+)Shared(\+|$)' -and (Cats 'a' 'P1') -match 'Golf') "category ${how}: it counts as stop sharing, not delete, and is not put back"
  Set-All 'a' @('Golf', 'Shared'); GRound $g 2 $Hold
  H-Edit 'a' (Find-By 'a' 'P1')['_id'] @{ jobTitle = 'Back' }; GRound $g 2 $Hold
  Check ((Job $g 'P1') -eq 'Back,Back,Back' -and $global:M['b'].items.Count -eq 30 -and $global:M['c'].items.Count -eq 30) "category $how, then put back: linked again with no doubles" "$(Job $g 'P1') $($global:M['b'].items.Count)"
}
$g = New-GroupWorld 2; [void](H-Add 'a' (Mk 1 @('shared'))); [void](H-Add 'a' (Mk 2 @(' SHARED '))); [void](H-Add 'a' (Mk 3 @('Shared ones'))); GRound $g 2 $Hold
Check ((Names 'b') -eq 'P1,P2') 'capitals and spaces in the category do not matter; a different word does' (Names 'b')
$g = New-GroupWorld 2; [void](H-Add 'a' (Mk 1 @('Deleted'))); [void](H-Add 'a' (Mk 2 @())); GRound $g 2 $Hold
Check ($global:M['a'].items.Count -eq 2 -and $global:M['b'].items.Count -eq 0) 'the Deleted category without Shared does nothing'

# ---- Deleted Items and back
foreach ($answer in 'none', 'approve', 'keep') {
  $g = New-GroupWorld 2; 1..2 | ForEach-Object { [void](H-Add 'a' (Mk $_)) }; GRound $g 2 $Hold; $trash = @{}; foreach ($k in @($global:M['a'].items.Keys)) { $trash[$k] = $global:M['a'].items[$k] }
  $global:M['a'].items.Clear(); GRound $g 2 $Hold
  Check ((Names 'b') -eq 'P1,P2' -and (Held $g 'b').Count -eq 2) "removed in Outlook (answer: $answer): the colleague is asked, nothing is deleted"
  if ($answer -ne 'none') { foreach ($d in Held $g 'b') { Set-PeerDecision $g.s['b'] "delete:$($d.sid)" $answer }; GRound $g 2 $Hold }
  foreach ($k in $trash.Keys) { $global:M['a'].items[$k] = $trash[$k] }; GRound $g 3 $Hold
  Check ((Names 'a') -eq 'P1,P2') "taken back out of Deleted Items (answer: $answer): the restored contacts stay" (Names 'a')
  if ($answer -eq 'none') { Check (-not (Held $g 'b').Count -and (Names 'b') -eq 'P1,P2') '... and the question on the other side goes away' }
}

# ---- taking somebody off the list: it only stops MY side from reading theirs. Whoever still lists me keeps receiving from me.
$g = New-GroupWorld 3; [void](H-Add 'a' (Mk 1)); GRound $g 2 $Hold
$drop = @{ Peer = @('b@f.com'); TakeDeletes = $false }; [void](H-Add 'c' (Mk 2)); [void](Sync $g 'c' $Hold); [void](Sync $g 'a' $drop)
Check ((Names 'a') -eq 'P1') 'a person taken off the list: nothing more comes from them, unless a third passes it on'
[void](H-Add 'a' (Mk 3)); [void](Sync $g 'a' $drop); [void](Sync $g 'c' $Hold)
Check ((Names 'c') -match 'P3') 'a person taken off the list still receives from whoever they list: access is ended on SharePoint, not here'

# ---- random histories
$known = 'ok', 'needs-approval'
for ($i = 0; $i -lt $Iterations; $i++) {
  $g = New-GroupWorld (2 + $i % 3); $n = 0; $hist = @(); $trash = @{}; $off = @{}; $copied = @{}
  foreach ($step in 1..40) {
    $k = $g.keys[$rnd.Next($g.keys.Count)]; $items = @($global:M[$k].items.Values); $t = if ($items.Count) { $items[$rnd.Next($items.Count)] }; $nm = if ($t) { $t['displayName'] }
    $act = $rnd.Next(17); $cats = if ($t) { @($t['categories'] | Where-Object { $_ }) }
    switch ($act) {
      0 { $n++; $hist += "$k add P$n"; [void](H-Add $k (Mk $n $(if ($rnd.Next(4)) { @('Shared', 'Golf') } else { @('Golf') }))) }
      1 { if ($t) { $hist += "$k edit $nm"; H-Edit $k $t['_id'] @{ jobTitle = "T$($rnd.Next(5))" } } }
      2 { if ($t) { $hist += "$k category off $nm"; H-Edit $k $t['_id'] @{ categories = @($cats | Where-Object { $_.Trim() -ne 'Shared' }) } } }
      3 { if ($t) { $hist += "$k category on $nm"; H-Edit $k $t['_id'] @{ categories = @(@($cats | Where-Object { $_.Trim() -ne 'Shared' }) + @('Shared', 'shared', ' Shared ')[$rnd.Next(3)]) } } }
      4 { if (-not $rnd.Next(3)) { $hist += "$k EVERY category off"; foreach ($c in $items) { H-Edit $k $c['_id'] @{ categories = @() } } } }
      5 { if ($t) { $hist += "$k add Deleted $nm"; H-Edit $k $t['_id'] @{ categories = @($cats + 'Deleted') } } }
      6 { if ($t) { $hist += "$k to trash $nm"; $trash["$k $($t['_id'])"] = @($k, $t); H-Vanish $k $t['_id'] } }
      7 { $back = @($trash.Keys | Where-Object { $trash[$_][0] -eq $k } | Sort-Object); if ($back.Count) { $x = $back[$rnd.Next($back.Count)]; $hist += "$k from trash"; $global:M[$k].items[$trash[$x][1]['_id']] = $trash[$x][1]; $trash.Remove($x) } }
      8 { if ($t) { $hist += "$k copies $nm"; $copied[[string]$t['_syncId']] = 1; $c = Copy-Contact $t; $id = H-Add $k $c; $global:M[$k].items[$id]['_syncId'] = $t['_syncId'] } }
      9 { if ($t) { $hist += "$k private $nm"; H-Edit $k $t['_id'] @{ _private = (-not $t['_private']) } } }
      10 { if ($t) { $hist += "$k rename $nm"; H-Edit $k $t['_id'] @{ displayName = "$nm x" } } }
      11 { foreach ($d in Held $g $k) { $a_ = @('approve', 'keep')[$rnd.Next(2)]; $hist += "$k $a_ delete $($d.name)"; Set-PeerDecision $g.s[$k] "delete:$($d.sid)" $a_ } }
      12 { foreach ($m in @((GView $g $k).attention.missing | Where-Object { $_ })) { $a_ = @('restore', 'delete', 'unshare')[$rnd.Next(3)]; $hist += "$k $a_ missing $($m.name)"; Set-PeerDecision $g.s[$k] "missing:$($m.sid)" $a_ } }
      13 { $q = @($g.keys | Where-Object { $_ -ne $k }); if ($off[$k]) { $hist += "$k lists all again"; $off.Remove($k) } elseif ($q.Count -gt 1) { $off[$k] = $q[$rnd.Next($q.Count)]; $hist += "$k takes $($off[$k]) off the list" } }
      default {
        $x = @{ TakeDeletes = $false; Peer = @($g.keys | Where-Object { $_ -ne $k -and $_ -ne $off[$k] } | ForEach-Object { "$_@f.com" }) }; if ($act -eq 14) { $x.Auto = $true; $x.MaxWrites = 20 }; if ($act -eq 15) { $x.SendOnly = $true }
        $hist += "run$k$(if ($act -eq 14) { ' auto' } elseif ($act -eq 15) { ' send' })"; $tag = "seed=$Seed iter=$i :: $($hist -join ' ; ')"
        $was = @{}; foreach ($q in $g.keys) { $was[$q] = @{}; foreach ($c in @($global:M[$q].items.Values)) { $was[$q][$c['_id']] = Copy-Contact $c } }
        $said = Get-StoreJson $g.s[$k] 'decisions.json'; if (-not $said) { $said = @{} }
        try { $r = Sync $g $k $x } catch { Check $false 'a sync never breaks' "$($_.Exception.Message) $tag"; continue }
        Check ($r.Status -in $known -or $r.Status -like 'peer-*') 'a sync ends in a known way' "$($r.Status) $tag"
        foreach ($id in @($was[$k].Keys)) {
          $b = $was[$k][$id]; $a = $global:M[$k].items[$id]
          if (-not $a) {      # gone: only if its owner tagged it for deletion, said so, or it was a marked copy of one of those
            $asked = @($b['categories']) -contains 'Deleted' -or ($b['_syncId'] -and ($said["delete:$($b['_syncId'])"] -eq 'approve' -or $said["missing:$($b['_syncId'])"] -eq 'delete' -or @($was[$k].Values | Where-Object { $_['_syncId'] -eq $b['_syncId'] -and @($_['categories']) -contains 'Deleted' }).Count))
            Check $asked 'a contact only disappears when its owner asked for it' "$k $($b['displayName']) $tag"; continue }
          $own = { param($c) @($c['categories'] | Where-Object { $_ -and $_.Trim() -notin 'Shared', 'Deleted' } | Sort-Object) -join '+' }
          Check ((& $own $a) -eq (& $own $b)) "a person's own categories are never touched" "$k $($b['displayName']) $tag"
          if ($b['_private']) {      # the link may be taken off (that is "stop sharing"); nothing a person typed may change
            $typed = { param($c) @($c.Keys | Where-Object { $_ -notlike '_*' } | Sort-Object | ForEach-Object { "$_=$(@($c[$_]) -join '+')" }) -join '|' }
            Check ((& $typed $a) -ceq (& $typed $b) -and $a['_private']) 'what is in a Private contact is never changed' "$k $($b['displayName']) [$(& $typed $b)] -> [$(& $typed $a)] $tag" }
        }
      }
    }
  }
  # quiet: everybody lists everybody again and syncs until nothing moves
  GRound $g 5 $Hold; $w = Writes $g; GRound $g 1 $Hold
  Check ((Writes $g) -eq $w) 'left alone, it settles: nothing more is written' "seed=$Seed iter=$i :: $($hist -join ' ; ')"
  $open = @{}; foreach ($q in $g.keys) { foreach ($c in GConf $g $q) { $open[$c.sid] = 1 } }; $seen = @{}
  foreach ($q in $g.keys) { $mine = @{}; foreach ($c in @($global:M[$q].items.Values)) { $sid = [string]$c['_syncId']; if (-not $sid -or $copied[$sid]) { continue }
      Check (-not $mine[$sid]) 'nobody has a contact twice' "$q $($c['displayName']) seed=$Seed iter=$i :: $($hist -join ' ; ')"; $mine[$sid] = 1
      if ($c['_private'] -or $open[$sid] -or -not (Test-Shared $c) -or @($c['categories']) -contains 'Deleted') { continue }
      if (-not $seen.ContainsKey($sid)) { $seen[$sid] = @($q, [string]$c['jobTitle']) } else { Check ($seen[$sid][1] -ceq [string]$c['jobTitle']) 'what is shared is the same for everybody' "$($c['displayName']): $($seen[$sid][0])=$($seen[$sid][1]) $q=$($c['jobTitle']) seed=$Seed iter=$i :: $($hist -join ' ; ')" } } }
}

Write-Host "`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations)"
if ($script:fail) { exit 1 }
