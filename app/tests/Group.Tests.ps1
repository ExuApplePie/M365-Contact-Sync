<#  Three to five people syncing with each other: what every one of them ends up with, whoever syncs when.
      .\tests\Group.Tests.ps1 [-Iterations 25] [-Seed 1]        Exit code 0 = all passed.  #>
param([int]$Iterations = 25, [int]$Seed = 1)
. (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'GroupHarness.ps1')
$Hold = @{ TakeDeletes = $false }

# ---- sharing, editing, merging
$g = New-GroupWorld 5; $id = H-Add 'a' (Ann); [void](H-Add 'c' (Ann @{ displayName = 'Bob Ray'; emailAddresses = @('bob@x.com'); mobilePhone = '' })); GRound $g 2
Check (@($g.keys | Where-Object { (Count $_) -eq 2 }).Count -eq 5) 'five people: everybody gets everybody''s contacts, once' (@($g.keys | ForEach-Object { Count $_ }) -join ',')
$w1 = Writes $g; GRound $g 2; Check ((Writes $g) -eq $w1) 'five people: then nothing more is written'
$f1 = & $g.ex.GetText 'snapshot-a@f.com.json'; GRound $g; Check ((& $g.ex.GetText 'snapshot-a@f.com.json') -ceq $f1) '... and the shared files stay as they are'
H-Edit 'e' (Find-By 'e' 'Ann Lee')['_id'] @{ jobTitle = 'Judge' }; [void](Sync $g 'e'); [void](Sync $g 'b'); Check ((Find-By 'b' 'Ann Lee')['jobTitle'] -eq 'Judge') 'an edit reaches the next person directly'
Check (@((GView $g 'b').changes | Where-Object { $_.dir -eq 'out' }).Count -eq 0 -and (& $g.s['b'].GetText 'logs/latest.txt') -match 'Changed by e@f\.com') '... who is told who made it, and does not announce it as their own'
GRound $g; H-Edit 'a' $id @{ companyName = 'Acme' }; H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ department = 'Tax' }; H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ emailAddresses = @('ann@x.com', 'ann@home.com') }; H-Edit 'd' (Find-By 'd' 'Ann Lee')['_id'] @{ personalNotes = 'vip' }; GRound $g 2
Check (@($g.keys | Where-Object { $x = Find-By $_ 'Ann Lee'; $x['companyName'] -eq 'Acme' -and $x['department'] -eq 'Tax' -and $x['personalNotes'] -eq 'vip' -and @($x['emailAddresses']).Count -eq 2 }).Count -eq 5) 'four people edit different fields: all edits survive everywhere'

# ---- old copies going round must never bring an old value back
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); GRound $g 2; H-Edit 'a' $id @{ jobTitle = 'Wrong' }; [void](Sync $g 'a'); [void](Sync $g 'b')      # c has not heard of it; b lists the wrong title
H-Edit 'a' $id @{ jobTitle = 'CFO' }; [void](Sync $g 'a'); [void](Sync $g 'c'); Check ((Find-By 'c' 'Ann Lee')['jobTitle'] -eq 'CFO') 'changed and changed back: the old value in another file is not taken for news'
GRound $g; Check ((Job $g) -eq 'CFO,CFO,CFO') '... and everybody ends with the last value' (Job $g)
$g = New-GroupWorld 4; $id = H-Add 'a' (Ann); GRound $g 2; foreach ($t in 'One', 'Two', 'Three') { H-Edit 'a' $id @{ jobTitle = $t }; [void](Sync $g 'a'); [void](Sync $g $(switch ($t) { 'One' { 'b' } 'Two' { 'c' } default { 'd' } })) }      # b, c and d each stopped at another version
[void](Sync $g 'b'); Check ((Find-By 'b' 'Ann Lee')['jobTitle'] -eq 'Three' -and -not (GConf $g 'b').Count) 'three versions in four files: the newest wins, no conflict'
$g = New-GroupWorld 3; [void](H-Add 'a' (Ann)); GRound $g 2; H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ emailAddresses = @() }; [void](Sync $g 'c'); [void](Sync $g 'b'); GRound $g; Check (-not @($g.keys | Where-Object { @((Find-By $_ 'Ann Lee')['emailAddresses'] | Where-Object { $_ }).Count }).Count -and (& $g.ex.GetText 'snapshot-a@f.com.json') -notmatch 'ann@x') 'a removed email address does not come back from an older file, and cannot be read there any more'

# ---- conflicts
$g = New-GroupWorld 4; [void](H-Add 'a' (Ann)); GRound $g 2; foreach ($p in @('a', 'Alpha'), @('b', 'Beta'), @('c', 'Gamma')) { H-Edit $p[0] (Find-By $p[0] 'Ann Lee')['_id'] @{ jobTitle = $p[1] } }; GRound $g 2
$cf = @((GView $g 'a').attention.conflicts); Check ((Find-By 'a' 'Ann Lee')['jobTitle'] -eq 'Alpha' -and $cf.Count -eq 1 -and @($cf[0].options).Count -eq 2 -and (@($cf[0].options | ForEach-Object { "$($_.by)=$($_.value)" } | Sort-Object) -join ',') -eq 'b@f.com=Beta,c@f.com=Gamma') 'three values for one field: nobody is overwritten, one question with all the values and who they are from' ($cf | ConvertTo-Json -Depth 5 -Compress)
Set-PeerDecision $g.s['a'] "conflict:$($cf[0].sid):jobTitle" @($cf[0].options | Where-Object { $_.value -eq 'Gamma' })[0].pick; GRound $g 2
Check ((Job $g) -eq 'Gamma,Gamma,Gamma,Gamma' -and -not @($g.keys | Where-Object { (GConf $g $_).Count }).Count) 'one answer by one person settles it for everybody' (Job $g)
foreach ($pick in 'mine', 'other') {
  $g = New-GroupWorld 3; [void](H-Add 'a' (Ann)); GRound $g 2; foreach ($p in @('a', 'Alpha'), @('b', 'Beta'), @('c', 'Gamma')) { H-Edit $p[0] (Find-By $p[0] 'Ann Lee')['_id'] @{ jobTitle = $p[1] } }; GRound $g 2
  foreach ($k in $g.keys) { $c = (GView $g $k).attention.conflicts[0]; Set-PeerDecision $g.s[$k] "conflict:$($c.sid):jobTitle" $(if ($pick -eq 'mine') { 'mine' } else { @($c.options)[0].pick }) }; GRound $g 3
  Check (@((Job $g) -split ',' | Select-Object -Unique).Count -eq 1 -and -not @($g.keys | Where-Object { (GConf $g $_).Count }).Count) "everybody answers '$pick' at the same time: still one value, nothing left open" (Job $g)
}
$g = New-GroupWorld 3; [void](H-Add 'a' (Ann)); GRound $g 2; foreach ($k in $g.keys) { H-Edit $k (Find-By $k 'Ann Lee')['_id'] @{ jobTitle = 'Same' } }; GRound $g 2; Check (-not @($g.keys | Where-Object { (GConf $g $_).Count }).Count) 'the same edit by everybody is no conflict'

# ---- deletes: everybody decides for their own copy
$g = New-GroupWorld 4; $id = H-Add 'a' (Ann); GRound $g 2; H-Del 'a' $id; GRound $g 1 $Hold
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 1 -and (Count 'c') -eq 1 -and @((GView $g 'c').attention.deletes)[0].by -eq 'a@f.com') 'a delete: everybody else keeps their copy and is asked, with the name of who deleted it'
[void](Sync $g 'a' $Hold); Check ((@((GView $g 'a').sentDeletes)[0].who -join ',') -eq 'b@f.com,c@f.com,d@f.com') 'the one who deleted sees who has not decided'
$sid = @((GView $g 'b').attention.deletes)[0].sid; Set-PeerDecision $g.s['b'] "delete:$sid" 'approve'; Set-PeerDecision $g.s['c'] "delete:$sid" 'keep'; GRound $g 3 $Hold
Check ((Count 'b') -eq 0 -and (Count 'c') -eq 1 -and -not (Test-Shared (Find-By 'c' 'Ann Lee')) -and (Count 'd') -eq 1 -and (Count 'a') -eq 0 -and @((GView $g 'd').attention.deletes).Count -eq 1) 'one deletes, one keeps it privately, one has not answered: nothing comes back to the others'
$g = New-GroupWorld 4; $id = H-Add 'a' (Ann); GRound $g 2; H-Del 'a' $id; H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ jobTitle = 'Newer' }; [void](Sync $g 'a'); [void](Sync $g 'b'); Check ((Count 'b') -eq 0) '(b has deleted it too)'; [void](Sync $g 'c'); GRound $g 2
Check ((Job $g) -eq 'Newer,Newer,Newer,Newer') 'an edit somebody made at the same time beats the delete, for everybody' (Job $g)
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); [void](Sync $g 'a'); [void](Sync $g 'b'); H-Del 'a' $id; [void](Sync $g 'a'); [void](Sync $g 'c'); Check ((Count 'c') -eq 0) 'somebody who joins later does not get a contact that is on its way out'
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); GRound $g 2; H-Vanish 'a' $id; GRound $g 2 $Hold; Check ((Count 'b') -eq 1 -and (Count 'c') -eq 1 -and @((GView $g 'a').attention.missing).Count -eq 1 -and @((GView $g 'b').attention.deletes).Count -eq 1 -and @((GView $g 'c').attention.deletes).Count -eq 1) 'a contact that merely disappears stays with the others, who are each asked'

# ---- leaving and joining
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); GRound $g 2; H-Edit 'a' $id @{ categories = @() }; GRound $g 2; H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ jobTitle = 'Later' }; GRound $g 2
Check ((Job $g) -eq 'CFO,Later,Later' -and (Test-Shared (Find-By 'b' 'Ann Lee')) -and (Count 'a') -eq 1) 'one person stops sharing: they keep their copy, the other two go on' (Job $g)
H-Edit 'a' $id @{ categories = @('Shared') }; GRound $g 2; Check (@($g.keys | Where-Object { (Count $_) -eq 1 }).Count -eq 3 -and (Find-By 'a' 'Ann Lee')['_syncId'] -eq (Find-By 'b' 'Ann Lee')['_syncId']) 'sharing it again joins the others again, without a second copy' (@($g.keys | ForEach-Object { Count $_ }) -join ',')
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); GRound $g 2; foreach ($k in 'a', 'b') { H-Edit $k (Find-By $k 'Ann Lee')['_id'] @{ categories = @() } }; GRound $g 2
Check (@($g.keys | Where-Object { (Count $_) -eq 1 -and -not (Test-Shared (Find-By $_ 'Ann Lee')) }).Count -eq 3) 'everybody but one has stopped sharing: the last one is no longer shared either'
$g = New-GroupWorld 2; [void](H-Add 'a' (Ann)); GRound $g 2; $n = New-GroupWorld 3; $n.c['a'] = $g.c['a']; foreach ($k in 'a', 'b') { $n.s[$k] = $g.s[$k] }; $n.ex = $g.ex
$global:M['a'].items = @{}; $global:M['b'].items = @{}; [void](H-Add 'a' (Ann)); [void](H-Add 'c' (Ann @{ mobilePhone = ''; department = 'Tax' })); GRound $n 3
Check (@($n.keys | Where-Object { @($global:M[$_].items.Values | Where-Object { $_['department'] -eq 'Tax' -and $_['mobilePhone'] }).Count -eq 1 }).Count -ge 2) 'a third person joins who already has the contact: linked and merged' (@($n.keys | ForEach-Object { Count $_ }) -join ',')

# ---- the list of colleagues changes, or is not the same for everybody
$g = New-GroupWorld 4; $id = H-Add 'a' (Ann); $id2 = H-Add 'a' (Ann @{ displayName = 'Bob Ray'; emailAddresses = @('bob@x.com'); mobilePhone = '' }); GRound $g 2; H-Edit 'd' (Find-By 'd' 'Ann Lee')['_id'] @{ jobTitle = 'Last' }; [void](Sync $g 'd'); [void](Sync $g 'a'); H-Edit 'd' (Find-By 'd' 'Bob Ray')['_id'] @{ categories = @() }; [void](Sync $g 'd')
$g.keys = @('a', 'b', 'c'); GRound $g 2; Check ((Job $g) -eq 'Last,Last,Last' -and (Count 'd') -eq 2 -and @($g.keys | Where-Object { (Count $_) -eq 2 -and (Test-Shared (Find-By $_ 'Bob Ray')) }).Count -eq 3) 'somebody is taken off the list: everybody keeps everything, and the last edit still gets round' (Job $g)
$w1 = Writes $g; GRound $g; H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ jobTitle = 'After' }; GRound $g 2; Check ((Job $g) -eq 'After,After,After' -and (Find-By 'd' 'Ann Lee')['jobTitle'] -eq 'Last' -and $w1) '... the rest go on without them'
H-Del 'a' $id; GRound $g 2; Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and (Count 'c') -eq 1 -and (Count 'd') -eq 2 -and -not @((GView $g 'a').sentDeletes | Where-Object { $_ }).Count) '... and a delete does not wait for the one who left'
$g.keys = @('a', 'b'); GRound $g 2; Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and (Test-Shared (Find-By 'a' 'Bob Ray')) -and (Test-Shared (Find-By 'b' 'Bob Ray'))) '... down to two: still shared'
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); GRound $g 2; function Uneven { foreach ($k in 'a', 'b', 'c') { [void](Sync $g $k $(if ($k -eq 'a') { @{} } else { @{ Peer = @('a@f.com') } })) } }      # b and c list only a
H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ jobTitle = 'Via a' }; H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ department = 'Tax' }; Uneven; Uneven; Uneven; Check ((Job $g) -eq 'Via a,Via a,Via a' -and (Find-By 'c' 'Ann Lee')['department'] -eq 'Tax' -and @($g.keys | Where-Object { (GConf $g $_).Count -or (Count $_) -ne 1 }).Count -eq 0) 'an incomplete list: changes still arrive through the others, once' (Job $g)

# ---- one bad file does not hold up the rest
foreach ($bad in 'damaged', 'version 2', 'version 9', 'older') {
  $g = New-GroupWorld 3; $id = H-Add 'a' (Ann); GRound $g 2; $old = & $g.ex.GetText 'snapshot-c@f.com.json'; H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ department = 'X' }; GRound $g 2; H-Edit 'a' $id @{ jobTitle = 'Chair' }; [void](Sync $g 'a')
  $now = & $g.ex.GetText 'snapshot-c@f.com.json'; & $g.ex.PutText 'snapshot-c@f.com.json' $(switch ($bad) { 'damaged' { $now.Substring(0, 200) } 'version 2' { $now -replace '("version":\s*)3', '${1}2' } 'version 9' { $now -replace '("version":\s*)3', '${1}9' } default { $old } })
  $r = Sync $g 'b' $Hold; $v = GView $g 'b'; $want = @{ 'damaged' = 'peer-snapshot-invalid'; 'version 2' = 'peer-snapshot-outdated'; 'version 9' = 'peer-snapshot-newer'; 'older' = 'peer-snapshot-old' }[$bad]
  Check ($r.Status -eq $want -and $v.partial -and $v.message -match 'c@f\.com' -and (Find-By 'b' 'Ann Lee')['jobTitle'] -eq 'Chair' -and (Count 'b') -eq 1) "one $bad file: the others are synced, and it says whose file it is" "$($r.Status) $($v.message)"
}
$g = New-GroupWorld 3; $id = H-Add 'a' (Ann); [void](Sync $g 'a'); $r = Sync $g 'b'; Check ($r.Status -eq 'ok' -and (Count 'b') -eq 1) 'somebody who has never synced is no problem'

# ---- from the version for two people: the memory of version 2 has no versions, only what was agreed on last
function To-Old($s, $ex, $k) {
  $st = Get-StoreJson $s 'state.json'; foreach ($x in 'items', 'pc', 'peerGenerations') { $st.Remove($x) }; $st['peerGeneration'] = 1; foreach ($p in $st.pairs.Values) { $p['seen'] = 'x' }; $st.published['resolved'] = @{}; Set-StoreJson $s 'state.json' $st
  $o = & $ex.GetText "snapshot-$k@f.com.json" | ConvertFrom-Json; $p = $o.payload | ConvertFrom-Json; $pl = @{ contacts = $p.contacts; unshared = @(); deleted = @{}; confirmed = @{}; resolved = @{} } | ConvertTo-Json -Depth 20 -Compress
  $sha = ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($pl))) -replace '-', '').ToLower(); & $ex.PutText "snapshot-$k@f.com.json" (@{ version = 2; owner = "$k@f.com"; generation = $o.generation; generated = $o.generated; count = $o.count; sha256 = $sha; payload = $pl } | ConvertTo-Json -Depth 5)
}
$g = New-GroupWorld 2; $id = H-Add 'a' (Ann); $id2 = H-Add 'a' (Ann @{ displayName = 'Cy Fox'; emailAddresses = @('cy@x.com'); mobilePhone = '' }); GRound $g 2; foreach ($k in 'a', 'b') { To-Old $g.s[$k] $g.ex $k }
H-Edit 'a' $id @{ jobTitle = 'Edited by a' }; H-Edit 'b' (Find-By 'b' 'Cy Fox')['_id'] @{ jobTitle = 'Edited by b' }
$r = Sync $g 'a'; Check ($r.Status -eq 'peer-snapshot-outdated' -and (Count 'a') -eq 2 -and @((GView $g 'a').attention.missing).Count -eq 0) 'update: the first to update waits for the other, nothing is lost' $r.Status
GRound $g 2; Check ((Job $g) -eq 'Edited by a,Edited by a' -and (Job $g 'Cy Fox') -eq 'Edited by b,Edited by b' -and -not (GConf $g 'a').Count -and -not (GConf $g 'b').Count) 'update: edits made around it arrive, and no conflicts appear out of nothing' "$(Job $g) / $(Job $g 'Cy Fox')"

# ---- random histories: edits, deletes, leaving, accidents and runs that are cut off, in any order, by 3 to 5 people
$Pool = @{ jobTitle = @('', 'CFO', 'Director', 'Partner'); personalNotes = @('', 'vip', 'late'); emailAddresses = @(@(), @('x1@x.com'), @('x2@x.com', 'x1@x.com')) }
$global:boom = 0; $global:RealPut = @{}
for ($i = 0; $i -lt $Iterations; $i++) {
  $g = New-GroupWorld (3 + $i % 3); $n = 0; $hist = @(); $gone = @{}; $all = @{}
  foreach ($st in @($g.s.Values) + $g.ex) { $global:RealPut[$st.Root] = $st.PutText; $st.PutText = [scriptblock]::Create('param($f, $t) if ($global:boom -gt 0) { $global:boom--; if ($global:boom -eq 0) { throw "cut off" } }; & $global:RealPut["' + $st.Root + '"] $f $t') }
  for ($step = 0; $step -lt 34; $step++) {
    $k = $g.keys[$rnd.Next($g.keys.Count)]; $items = @($global:M[$k].items.Values | Where-Object { -not (@($_['categories']) -contains 'Deleted') }); $t = if ($items.Count) { $items[$rnd.Next($items.Count)] } else { $null }; $nm = if ($t) { $t['displayName'] } else { '' }
    switch ($rnd.Next(14)) {
      0 { $n++; $hist += "$k add P$n"; $all["P$n"] = 1; [void](H-Add $k (Ann @{ displayName = "P$n"; emailAddresses = @("p$n@x.com"); mobilePhone = ('07700 9{0:000}00' -f $n) })) }
      { $_ -in 1, 2, 3 } { if ($t) { $f = @($Pool.Keys)[$rnd.Next(3)]; $v = $Pool[$f][$rnd.Next($Pool[$f].Count)]; if ($f -eq 'emailAddresses') { $v = @("$nm@x.com") + @($v | ForEach-Object { "$nm-$_" }) }; $hist += "$k edit $nm.$f=$($v -join '+')"; H-Edit $k $t['_id'] @{ $f = $v } } }
      4 { if ($t -and (Test-Shared $t)) { $hist += "$k DELETE $nm"; $gone[$nm] = 1; H-Del $k $t['_id'] } }
      5 { if ($t -and $rnd.Next(2)) { $hist += "$k untag $nm"; $gone["left $nm"] = 1; H-Edit $k $t['_id'] @{ categories = @() } } }
      6 { if ($t -and $rnd.Next(2)) { $hist += "$k VANISH $nm"; $gone["left $nm"] = 1; H-Vanish $k $t['_id'] } }
      7 { $hist += "run$k CUT OFF"; $global:boom = 1 + $rnd.Next(6); try { [void](Sync $g $k) } catch {}; $global:boom = 0 }
      8 { $hist += "send$k"; [void](Sync $g $k @{ SendOnly = $true }) }
      9 { $c = @((GView $g $k).attention.conflicts | Where-Object { $_ })[0]; if ($c) { $p = @('mine') + @($c.options | ForEach-Object { $_.pick }); $p = $p[$rnd.Next($p.Count)]; $hist += "$k answers $($c.name).$($c.field) $p"; Set-PeerDecision $g.s[$k] "conflict:$($c.sid):$($c.field)" $p } }
      default { $hist += "run$k"; $was = @($g.keys | Where-Object { $_ -ne $k } | ForEach-Object { $global:M[$_].writes }) -join ','; [void](Sync $g $k); if ((@($g.keys | Where-Object { $_ -ne $k } | ForEach-Object { $global:M[$_].writes }) -join ',') -ne $was) { Check $false 'a run writes only to its own mailbox' } }
    }
  }
  $order = @($g.keys | Sort-Object { $rnd.Next() }); for ($t_ = 0; $t_ -lt 4; $t_++) { foreach ($k in $order) { [void](Sync $g $k) } }
  $tag = "seed=$Seed iter=$i people=$($g.keys.Count) :: $($hist -join ' ; ') ; settle $($order -join '')"
  $by = @{}; $conf = @{}
  foreach ($k in $g.keys) {
    foreach ($c in GConf $g $k) { $conf["$($c.sid) $($c.field)"] = 1 }; $ids = @{}
    foreach ($x in $global:M[$k].items.Values) { if ($x['_syncId']) { if ($ids[$x['_syncId']]) { Check $false 'no contact twice' "$k $($x['displayName']) $tag" }; $ids[$x['_syncId']] = 1; if (-not $by.ContainsKey($x['_syncId'])) { $by[$x['_syncId']] = @() }; $by[$x['_syncId']] += , @($k, $x) } }
    foreach ($q in @($global:M[$k].items.Values | Group-Object { $_['displayName'] })) { Check ($q.Count -eq 1) 'nobody ends up twice' "$k $($q.Name) $tag" }
  }
  foreach ($sid in $by.Keys) { $l = $by[$sid]; foreach ($o in @($l | Select-Object -Skip 1)) { $d = @(Get-ChangedFields $l[0][1] $o[1] | Where-Object { -not $conf.ContainsKey("$sid $_") }); Check (-not $d.Count) 'all copies are equal, except where a conflict is open' "$($l[0][0])/$($o[0]) $($l[0][1]['displayName']) $($d -join ',') $tag" } }
  foreach ($p in $all.Keys) { if (-not $gone[$p] -and -not $gone["left $p"]) { $have = @($g.keys | Where-Object { Find-By $_ $p }); Check ($have.Count -eq $g.keys.Count) 'a contact nobody touched otherwise is with everybody' "$p only $($have -join '') $tag" } }
  $w1 = Writes $g; foreach ($k in $order) { [void](Sync $g $k) }; Check ((Writes $g) -eq $w1) 'settled: another round writes nothing' $tag
}

Write-Host "`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations)"
if ($script:fail) { exit 1 }
