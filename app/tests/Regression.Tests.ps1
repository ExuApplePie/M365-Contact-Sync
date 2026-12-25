<#  One test per bug that lost or mixed up contacts, plus the rules that replaced the old behaviour.
      .\tests\Regression.Tests.ps1 [-Iterations 25] [-Seed 1]        Exit code 0 = all passed.  #>
param([int]$Iterations = 25, [int]$Seed = 1)
. (Join-Path $PSScriptRoot 'PeerHarness.ps1')
function Office($name, $extra = @{}) { $c = @{ displayName = $name; businessPhones = @('020 7946 0000'); emailAddresses = @("$(($name -split ' ')[0].ToLower())@client.com"); categories = @('Shared') }; foreach ($k in $extra.Keys) { $c[$k] = $extra[$k] }; $c }
function Preview($s) { Get-StoreJson $s 'reports/preview.json' }
function Emails($k, $name) { @((Find-By $k $name)['emailAddresses']) -join ',' }

# ---- 1. a shared switchboard number or info@ address does not make two people one
$w = New-World; [void](H-Add 'a' (Office 'Ann Lee')); [void](H-Add 'b' (Office 'Bob Ray')); Round $w
Check ((Emails 'a' 'Ann Lee') -eq 'ann@client.com' -and (Emails 'b' 'Bob Ray') -eq 'bob@client.com') '1 same switchboard: two people are not merged'
Check ((Count 'a') -eq 2 -and (Count 'b') -eq 2) '1 same switchboard: both people reach both sides'
$w = New-World; foreach ($n in 'Ann Lee', 'Amy Poe') { [void](H-Add 'a' (Office $n)) }; [void](H-Add 'b' (Office 'Bob Ray')); Round $w
Check ((Count 'a') -eq 3 -and (Count 'b') -eq 3 -and (Emails 'b' 'Bob Ray') -eq 'bob@client.com') '1 two people cannot both claim one contact'
$w = New-World; [void](H-Add 'a' (Office 'Ann Lee' @{ emailAddresses = @('info@client.com') })); $bob = H-Add 'b' (Office 'Bob Ray' @{ emailAddresses = @('info@client.com') }); Round $w
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and @((Preview $w.sB).attention.duplicates).Count -eq 1) '1 same info@ address, other name: a person is asked'
$sid = (Preview $w.sB).attention.duplicates[0].sid
Set-PeerDecision $w.sB "dup:$sid" 'different'; [void](RunB $w -Live); Round $w
Check ((Count 'a') -eq 2 -and (Count 'b') -eq 2 -and -not (Find-By 'b' 'Bob Ray')['_syncId'].Equals((Find-By 'b' 'Ann Lee')['_syncId'])) '1 decision "different people": both exist on both sides'
$w = New-World; [void](H-Add 'a' (Office 'Ann Lee')); $u = H-Add 'b' (Office 'Annie Lee' @{ emailAddresses = @('ann@client.com'); categories = @('Golf') }); Round $w
$d = (Preview $w.sB).attention.duplicates[0]; Set-PeerDecision $w.sB "dup:$($d.sid)" "same:$($d.candidates[0].id)"; Round $w
Check ((Count 'b') -eq 1 -and $global:M['b'].items[$u]['_syncId'] -eq $d.sid -and (@($global:M['b'].items[$u]['categories']) -join ',') -match 'Shared' -and (@($global:M['b'].items[$u]['categories']) -join ',') -match 'Golf') '1 decision "same person": linked, tagged Shared, own category kept'
$w = New-World; [void](H-Add 'a' (Office 'Ann Lee')); [void](H-Add 'b' (Office 'Lee, Ann' @{ jobTitle = 'CFO' })); Round $w
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1) '1 "Lee, Ann" with the same details is Ann Lee'

# ---- 2. copying a linked contact in Outlook (the hidden sync ID is copied too)
foreach ($order in 0..5) {
  $w = New-World; $id = H-Add 'a' (Ann); Round $w
  $cid = H-Add 'a' (Copy-Contact $global:M['a'].items[$id]); $global:M['a'].items[$cid]['_syncId'] = $global:M['a'].items[$id]['_syncId']; $global:M['a'].items[$cid]['_created'] = '2000-01-01'   # even if the copy looks older
  Round $w; Check ((Count 'b') -eq 1) '2 an unedited copy is not shared twice'
  H-Edit 'a' $cid @{ displayName = 'Zed Fox'; emailAddresses = @('zed@x.com'); jobTitle = 'Clerk' }; Round $w
  Check ((Emails 'a' 'Ann Lee') -eq 'ann@x.com' -and (Emails 'b' 'Ann Lee') -eq 'ann@x.com' -and (Find-By 'b' 'Zed Fox') -and (Count 'a') -eq 2 -and (Count 'b') -eq 2) '2 an edited copy is a new contact; the original is untouched'
}

# ---- 3. a run that is cut off
$w = New-World; $id = H-Add 'a' (Ann); Round $w; H-Edit 'a' $id @{ categories = @() }
$good = $w.ex.PutText; $w.ex.PutText = { throw 'network down' }; try { [void](RunA $w -Live) } catch {}; $w.ex.PutText = $good
Round $w; Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and -not (Test-Shared (Find-By 'b' 'Ann Lee'))) '3 unshare, network drops while publishing: colleague keeps their copy'
$w = New-World; $id = H-Add 'a' (Ann); Round $w; H-Edit 'a' $id @{ categories = @() }
$global:real = $w.sA.PutText; $global:n = 0; $w.sA.PutText = { param($f, $t) if ($f -eq 'state.json') { $global:n++; if ($global:n -ge 2) { throw 'killed' } }; & $global:real $f $t }
try { [void](RunA $w -Live) } catch {}; $w.sA.PutText = $global:real
Check (-not (Find-By 'a' 'Ann Lee')['_syncId']) '3 (test is valid: Outlook was changed, the memory was not saved)'
Round $w; Check ((Count 'b') -eq 1 -and -not (Find-By 'b' 'Ann Lee')['_syncId'] -and @((Preview $w.sA).attention.missing).Count -eq 0) '3 unshare, killed before saving: finished correctly next time'
$w = New-World; $id = H-Add 'a' (Ann); Round $w; H-Del 'a' $id
$global:real = $w.sA.PutText; $global:n = 0; $w.sA.PutText = { param($f, $t) if ($f -eq 'state.json') { $global:n++; if ($global:n -ge 2) { throw 'killed' } }; & $global:real $f $t }
try { [void](RunA $w -Live) } catch {}; $w.sA.PutText = $global:real; Round $w
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) '3 delete, killed before saving: still reaches the colleague'

# ---- an edit that the colleague receives and then changes back
$w = New-World; $id = H-Add 'a' (Ann); Round $w; H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ jobTitle = 'Wrong' }; [void](RunB $w -Live); [void](RunA $w -Live)
H-Edit 'a' $id @{ jobTitle = 'CFO' }; [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Find-By 'b' 'Ann Lee')['jobTitle'] -eq 'CFO') 'changing a received edit back reaches the colleague (copies do not silently stay different)'

# ---- 4. unshare while the colleague is away for months
$w = New-World; $id = H-Add 'a' (Ann); Round $w; H-Edit 'a' $id @{ categories = @() }; [void](RunA $w -Live)
$st = Get-StoreJson $w.sA 'state.json'; foreach ($k in @($st.published.unshared.Keys)) { $st.published.unshared[$k] = (Get-Date).AddDays(-200).ToUniversalTime().ToString('o') }; Set-StoreJson $w.sA 'state.json' $st
[void](RunA $w -Live); Round $w
Check ((Count 'b') -eq 1 -and -not (Test-Shared (Find-By 'b' 'Ann Lee'))) '4 unshare reaches a colleague who was away 200 days, as an unshare'

# ---- 5. a contact that merely disappears never deletes the colleague's copy
$w = New-World; $ids = 1..12 | ForEach-Object { H-Add 'a' (Office "P$_ X" @{ businessPhones = @() }) }; Round $w
foreach ($i in $ids) { H-Vanish 'a' $i }; Round $w; Round $w
$p = Preview $w.sA; Check ((Count 'b') -eq 12 -and @($p.attention.missing).Count -eq 12) '5 all contacts vanish: colleague keeps every one, I am asked'
$gone = @($p.attention.missing); Set-PeerDecision $w.sA "missing:$($gone[0].sid)" 'restore'; Set-PeerDecision $w.sA "missing:$($gone[1].sid)" 'delete'; Set-PeerDecision $w.sA "missing:$($gone[2].sid)" 'unshare'
Round $w
Check ((Find-By 'a' $gone[0].name) -and (Find-By 'b' $gone[0].name)) '5 "put it back" restores my copy'
Check (-not (Find-By 'a' $gone[1].name) -and -not (Find-By 'b' $gone[1].name)) '5 "delete for both" deletes it there too'
Check ((Find-By 'b' $gone[2].name) -and -not (Find-By 'a' $gone[2].name) -and -not (Test-Shared (Find-By 'b' $gone[2].name))) '5 "stop sharing" leaves the colleague their copy'
Check (@((Preview $w.sA).attention.missing).Count -eq 9 -and (Get-StoreJson $w.sA 'decisions.json').Count -eq 0) '5 decisions are carried out once'
$w = New-World; $ids = 1..12 | ForEach-Object { H-Add 'a' (Office "P$_ X" @{ businessPhones = @() }) }; Round $w; foreach ($i in $ids) { H-Del 'a' $i }
$r = RunA $w -Live; Check ($r.Status -eq 'aborted-write-cap' -and (Count 'a') -eq 12) '5 more than 10 deletes at once are not done without a person'
$r = Invoke-PeerSync -Client $w.cA -Store $w.sA -Exchange $w.ex -Me 'a@f.com' -Peer 'b@f.com' -Live -Approve { $true }; $rb = RunB $w -Live
Check ((Count 'a') -eq 0 -and $rb.Status -eq 'aborted-write-cap' -and (Count 'b') -eq 12) '5 the colleague gets the same protection'

# ---- 6. one contact that cannot be written does not stop the rest
$w = New-World; [void](H-Add 'a' (Ann)); [void](RunA $w -Live); [void](H-Add 'b' (Office 'New Client'))
$c = $w.cB.Create; $w.cB.Create = { param($s, $c, $sid) throw '400 Bad Request' }; $r = RunB $w -Live; [void](RunA $w -Live)
Check ($r.Status -eq 'errors' -and (Find-By 'a' 'New Client')) '6 the healthy contacts are published although one failed'
$w.cB.Create = $c; Round $w; Check ((Count 'b') -eq 2) '6 the failed contact arrives once the problem is gone'

# ---- 7. a second PC, or a lost data folder
$w = New-World; $id = H-Add 'a' (Ann); $id2 = H-Add 'a' (Office 'Bob Ray'); Round $w
$fresh = { $s = New-FileStore (Join-Path $w.dirA ([guid]::NewGuid().ToString('n'))); Set-StoreJson $s 'control.json' @{ enabled = $true; dryRun = $false }; $s }
$pc1 = $w.sA; $w.sA = & $fresh; H-Vanish 'a' $id; [void](RunA $w -Live)
Check ((Count 'a') -eq 1 -and @((Preview $w.sA).attention.missing).Count -eq 1) '7 lost memory: a contact I removed does not come back by itself'
$w.sA = & $fresh; H-Edit 'a' $id2 @{ jobTitle = 'Boss' }; Round $w
Check ((Find-By 'b' 'Bob Ray')['jobTitle'] -eq 'Boss' -and @((Get-StoreJson $w.sA 'conflicts/open.json').conflicts).Count -eq 0) '7 lost memory: a one-sided edit is still just an edit, not a conflict'
$pc2 = $w.sA; H-Del 'a' $id2; [void](RunA $w -Live); $w.sA = $pc1; Round $w; $w.sA = $pc2; Round $w
Check (-not (Find-By 'a' 'Bob Ray') -and -not (Find-By 'b' 'Bob Ray')) '7 two PCs taking turns: a delete on one is not undone by the other'

# ---- Shared + Deleted
$w = New-World; $id = H-Add 'a' (Ann @{ categories = @('Shared', 'Golf') }); Round $w; H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ jobTitle = 'New' }; [void](RunB $w -Live); H-Del 'a' $id; [void](RunA $w -Live)
$a = Find-By 'a' 'Ann Lee'; Check ($a -and $a['jobTitle'] -eq 'New' -and (@($a['categories']) -join ',') -notmatch 'Deleted' -and (@($a['categories']) -join ',') -match 'Golf') 'tagged Deleted, but the colleague had just changed it: kept, change added, tag removed'
H-Del 'a' $id; Round $w; Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) '... and tagging it again deletes it'
$w = New-World; $id = H-Add 'a' (Ann @{ categories = @('Deleted') }); Round $w; Check ((Count 'a') -eq 1) 'the Deleted category alone (not Shared) does nothing'
$w = New-World; $id = H-Add 'a' (Ann); Round $w; H-Del 'a' $id; $bin = Copy-Contact $global:M['a'].items[$id]; Round $w
$bin['_id'] = 'back'; $global:M['a'].items['back'] = $bin; Round $w; Round $w
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and -not (@((Find-By 'a' 'Ann Lee')['categories']) -contains 'Deleted')) 'taken back out of Deleted Items: shared again, not deleted again'

# ---- conflicts settled by choosing
foreach ($pick in 'mine', 'theirs') {
  $w = New-World; $id = H-Add 'a' (Ann); Round $w; $bid = (Find-By 'b' 'Ann Lee')['_id']; H-Edit 'a' $id @{ jobTitle = 'Alpha' }; H-Edit 'b' $bid @{ jobTitle = 'Beta' }; Round $w
  $cf = (Preview $w.sA).attention.conflicts[0]; Set-PeerDecision $w.sA "conflict:$($cf.sid):jobTitle" $pick; Round $w
  $want = if ($pick -eq 'mine') { 'Alpha' } else { 'Beta' }
  Check ((Find-By 'a' 'Ann Lee')['jobTitle'] -eq $want -and (Find-By 'b' 'Ann Lee')['jobTitle'] -eq $want) "conflict: one person choosing '$pick' settles it on both sides"
  Check (@((Get-StoreJson $w.sA 'conflicts/open.json').conflicts).Count + @((Get-StoreJson $w.sB 'conflicts/open.json').conflicts).Count -eq 0) "conflict: closed on both sides after '$pick'"
}
foreach ($pick in 'mine', 'theirs') {
  $w = New-World; $id = H-Add 'a' (Ann); Round $w; $bid = (Find-By 'b' 'Ann Lee')['_id']; H-Edit 'a' $id @{ jobTitle = 'Alpha' }; H-Edit 'b' $bid @{ jobTitle = 'Beta' }; Round $w
  $k = "conflict:$((Preview $w.sA).attention.conflicts[0].sid):jobTitle"; Set-PeerDecision $w.sA $k $pick; Set-PeerDecision $w.sB $k $pick; Round $w; Round $w
  $x = (Find-By 'a' 'Ann Lee')['jobTitle']; $y = (Find-By 'b' 'Ann Lee')['jobTitle']
  Check ($x -eq $y) "conflict: both choosing '$pick' at the same time still ends equal" "$x / $y"
}
$w = New-World; [void](H-Add 'a' (Ann @{ fileAs = 'Lee, Ann' })); [void](H-Add 'b' (Ann @{ fileAs = 'Ann Lee' })); Round $w
Check (@((Get-StoreJson $w.sB 'conflicts/open.json').conflicts).Count -eq 0 -and (Find-By 'a' 'Ann Lee')['fileAs'] -eq (Find-By 'b' 'Ann Lee')['fileAs']) '"File as" never becomes a conflict'

# ---- messages, preview, automatic mode
function Say($o) { (@($o | Where-Object { $_ -isnot [hashtable] }) | ForEach-Object { "$_" }) -join "`n" }
$w = New-World; 1..60 | ForEach-Object { [void](H-Add 'a' (Office "P$_ X" @{ businessPhones = @() })) }
$r = RunA $w -Live 6>$null; Check ($r.Status -eq 'ok' -and $r.Published) 'sharing 60 contacts the first time is not blocked by the limit'
$o = RunB $w -Live 6>&1; $r = @($o | Where-Object { $_ -is [hashtable] })[0]
Check ($r.Status -eq 'aborted-write-cap' -and (Say $o) -notmatch 'already match' -and (Say $o) -match 'WOULD CREATE the contact "P17 X"' -and (& $w.sB.GetText 'logs/latest.txt') -match 'P17 X') 'over the limit: no false success message, and the planned changes are listed'
$pv = RunB $w; $r = Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live -ApprovedHash $pv.PreviewHash
Check ($r.Status -eq 'ok' -and (Count 'b') -eq 60) 'approving the preview does exactly that, whatever the limit'
$pv = RunB $w; H-Edit 'a' (Find-By 'a' 'P1 X')['_id'] @{ jobTitle = 'Changed' }; [void](RunA $w -Live)
$r = Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live -ApprovedHash $pv.PreviewHash
Check ($r.Status -eq 'plan-changed' -and -not (Find-By 'b' 'P1 X')['jobTitle']) 'if something changed after the preview, nothing is done'
$r = Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live -Approve { $false }
Check ($r.Status -eq 'cancelled' -and -not (Find-By 'b' 'P1 X')['jobTitle']) 'answering No changes nothing'
$w = New-World; $id = H-Add 'a' (Ann); Round $w; $bid = (Find-By 'b' 'Ann Lee')['_id']; H-Edit 'a' $id @{ jobTitle = 'Alpha' }; H-Edit 'b' $bid @{ jobTitle = 'Beta' }; Round $w
$o = RunA $w -Live 6>&1; Check ((Say $o) -notmatch 'already match' -and (Say $o) -match 'need you to decide') 'open conflict: no "already match" message'
$w = New-World; $id = H-Add 'a' (Ann); $id2 = H-Add 'a' (Office 'Bob Ray'); Round $w; H-Del 'a' $id; H-Edit 'a' $id2 @{ jobTitle = 'Boss' }; [void](RunA $w -Live)
$auto = { Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live -Auto -MaxWrites 20 }; $r = & $auto; $r = & $auto
Check ((Count 'b') -eq 2 -and $r.Held -eq 1 -and (Find-By 'b' 'Bob Ray')['jobTitle'] -eq 'Boss') 'automatic sync: updates arrive, the colleague''s delete waits for a person'
$sid = (Preview $w.sB).attention.deletes[0].sid; Set-PeerDecision $w.sB "delete:$sid" 'keep'; Round $w
Check ((Find-By 'b' 'Ann Lee') -and -not (Test-Shared (Find-By 'b' 'Ann Lee')) -and (Count 'a') -eq 1) '"keep my copy" keeps it, no longer shared, and it does not come back to the other person'

# ---- privacy and tampering
$w = New-World; $id = H-Add 'a' (Ann @{ categories = @('Shared', 'Difficult client') }); $x = H-Add 'a' (Office 'Bob Ray'); Round $w; H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ categories = @('Shared', 'Golf') }; Round $w
Check ((& $w.ex.GetText 'snapshot-a@f.com.json') -notmatch 'Difficult' -and (@((Find-By 'b' 'Ann Lee')['categories']) -join ',') -eq 'Shared,Golf' -and (@((Find-By 'a' 'Ann Lee')['categories']) -join ',') -match 'Difficult client') 'personal categories are never published and never lost'
H-Del 'a' $id; Round $w; Check ((Count 'b') -eq 1 -and (& $w.ex.GetText 'snapshot-a@f.com.json') -notmatch 'ann@x\.com|07700' -and (& $w.ex.GetText 'snapshot-b@f.com.json') -notmatch 'ann@x\.com|07700|7700900123') 'a deleted contact is no longer readable in the shared files'
$w = New-World; $id = H-Add 'a' (Ann); Round $w; $old = & $w.ex.GetText 'snapshot-a@f.com.json'; H-Edit 'a' $id @{ jobTitle = 'CEO' }; Round $w; & $w.ex.PutText 'snapshot-a@f.com.json' $old; $r = RunB $w -Live
Check ($r.Status -eq 'peer-snapshot-old' -and (Find-By 'b' 'Ann Lee')['jobTitle'] -eq 'CEO') 'an old version of the colleague''s file is not used'
Round $w; $r = RunB $w -Live; Check ($r.Status -eq 'ok') '... and the owner''s next sync repairs the file'
$h = "EDIT AND DELETION HISTORY`n`n=== 2020-01-01 10:00:00 | x | run 1 ===`nold secret`n`n=== $((Get-Date).ToString('yyyy-MM-dd')) 10:00:00 | x | run 2 ===`nrecent`n"; & $w.ex.PutText 'history-a@f.com.txt' $h; H-Edit 'a' $id @{ jobTitle = 'Chair' }; [void](RunA $w -Live)
$h = & $w.ex.GetText 'history-a@f.com.txt'; Check ($h -notmatch 'old secret' -and $h -match 'recent' -and $h -match 'Chair') 'history older than the retention period is dropped'
$bk = Join-Path $w.dirA 'dataA\backups'; 1..8 | ForEach-Object { $f = Join-Path $bk "old$_.json"; 'x' | Set-Content $f; (Get-Item $f).LastWriteTime = (Get-Date).AddDays(-100 - $_) }; [void](RunA $w -Live)
Check (@(Get-ChildItem $bk -Filter 'old*.json').Count -lt 8 -and @(Get-ChildItem $bk).Count -ge 5) 'old backups are cleaned up, the newest five always stay'

# ---- formatting is not an edit. Every kind of formatting difference x everything that asks "did you change it since you received it?"
$nb = [string][char]0xA0; $keep = $null
$Fmt = [ordered]@{      # name = what the first person has, how the same thing looks on the second PC, a really different value, field
  'capitals in the name'      = @('Una Mark', 'UNA MARK', 'Una Marks', 'displayName'); 'spaces in the company'   = @('Acme Ltd', '  Acme   Ltd ', 'Apex Ltd', 'companyName'); 'non-breaking space' = @('Head of Tax', "Head${nb}of Tax", 'Head of Law', 'jobTitle')
  'mobile with +44'           = @('07700 900123', '+44 7700 900123', '07700 900999', 'mobilePhone'); 'office number brackets'  = @(@('020 7946 0011'), @('+44 (0)20-7946-0011'), @('020 7946 0099'), 'businessPhones')
  'email capitals'            = @(@('una@x.com'), @('Una@X.com'), @('una@y.com'), 'emailAddresses'); 'email order and repeat'  = @(@('u1@x.com', 'u2@x.com'), @('U2@x.com', 'u1@x.com', 'U1@x.com'), @('u1@x.com', 'u3@x.com'), 'emailAddresses')
  'line endings in the notes' = @("one`ntwo", "one`r`ntwo`r`n", "one`nthree", 'personalNotes'); 'empty instead of missing' = @($keep, '', 'Tax', 'department'); 'capitals in the category' = @(@('Shared'), @('SHARED', 'Golf'), $keep, 'categories')
}
function Fmt-World([switch]$Touch) {      # both have every contact; the second copy then differs in formatting only, and nobody meant to edit it
  $w = New-World; $w.idA = @{}; $w.idB = @{}; $i = 0
  foreach ($n in $Fmt.Keys) { $i++; $c = @{ displayName = "Fmt $i"; emailAddresses = @("fmt$i@x.com"); categories = @('Shared') }; if ($null -ne $Fmt[$n][0]) { $c[$Fmt[$n][3]] = $Fmt[$n][0] }; $w.idA[$n] = H-Add 'a' $c }
  Round $w; foreach ($n in $Fmt.Keys) { $sid = $global:M['a'].items[$w.idA[$n]]['_syncId']; $w.idB[$n] = @($global:M['b'].items.Values | Where-Object { $_['_syncId'] -eq $sid })[0]['_id'] }
  if ($Touch) { foreach ($n in $Fmt.Keys) { H-Edit 'b' $w.idB[$n] @{ $Fmt[$n][3] = $Fmt[$n][1] } } }
  $w
}
foreach ($synced in $false, $true) {      # the second PC did / did not sync between the formatting difference and the first person's action
  $t = "formatting ($(if ($synced) { 'already synced' } else { 'not synced yet' }))"
  $w = Fmt-World -Touch; $wa = $global:M['a'].writes; $wb = $global:M['b'].writes; if ($synced) { Round $w }
  [void](RunB $w); $p = Preview $w.sB; Check ($p.status -eq 'ok' -and @($p.changes).Count -eq 0 -and $global:M['a'].writes -eq $wa -and $global:M['b'].writes -eq $wb) "${t}: is not listed as a change and nothing is written" (@($p.changes | ForEach-Object { $_.name }) -join ',')
  foreach ($n in $Fmt.Keys) { H-Del 'a' $w.idA[$n] }; [void](RunA $w -Live); [void](RunB $w -Live); $p = Preview $w.sB
  foreach ($n in $Fmt.Keys) { Check (-not $global:M['b'].items.ContainsKey($w.idB[$n])) "${t}: $n does not count as an edit, so a delete goes through" }
  Check (@($p.changes | Where-Object { $_.kind -eq 'kept' }).Count -eq 0) "${t}: nothing is reported as kept"
  $w = Fmt-World -Touch; if ($synced) { [void](RunB $w -Live) }; foreach ($n in $Fmt.Keys) { H-Del 'b' $w.idB[$n] }; [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live)
  Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) "${t}: the person with the reformatted copy can delete it for both" "a=$(Count 'a') b=$(Count 'b')"
  $w = Fmt-World -Touch; if ($synced) { Round $w }; foreach ($n in $Fmt.Keys) { if ($null -ne $Fmt[$n][2]) { H-Edit 'a' $w.idA[$n] @{ $Fmt[$n][3] = $Fmt[$n][2] } } }; [void](RunA $w -Live); [void](RunB $w -Live); $p = Preview $w.sB
  Check (@($p.attention.conflicts).Count -eq 0) "${t}: a real edit by the other person is no conflict" (@($p.attention.conflicts | ForEach-Object { "$($_.name) $($_.label)" }) -join ',')
  foreach ($n in $Fmt.Keys) { if ($null -ne $Fmt[$n][2]) { $f = $Fmt[$n][3]; $v = @($global:M['b'].items[$w.idB[$n]][$f]); Check (((@($v) | Sort-Object) -join '|') -eq ((@($Fmt[$n][2]) | Sort-Object) -join '|')) "${t}: $n, the real edit arrives" ($v -join '|') } }
}
# the opposite must stay true: a real edit is never mistaken for formatting
$w = Fmt-World; foreach ($n in $Fmt.Keys) { if ($null -ne $Fmt[$n][2]) { H-Edit 'b' $w.idB[$n] @{ $Fmt[$n][3] = $Fmt[$n][2] } } }; foreach ($n in $Fmt.Keys) { H-Del 'a' $w.idA[$n] }; [void](RunA $w -Live); [void](RunB $w -Live)
foreach ($n in $Fmt.Keys) { $has = $global:M['b'].items.ContainsKey($w.idB[$n]); Check ($has -eq ($null -ne $Fmt[$n][2])) "formatting: a real edit of the same field ($n) does protect the contact" }

# ---- the lock of a window that was closed does not block the next run; a live one does
$s = $w.sA; [IO.File]::WriteAllText((Join-Path $s.Root 'run.lock'), '999999'); Check ((& $s.Lock 'run.lock' 30) -eq $true) 'lock left by a dead process is ignored'
Check ((& $s.Lock 'run.lock' 30) -eq $false) 'lock of a running process holds'; & $s.Unlock 'run.lock'

# ---- random histories with accidents: contacts vanish, runs are cut off at random points, PCs lose their memory.
# Whatever happens: a contact nobody tagged Deleted still exists on the other side. Nobody answers a delete request during the history
# (-Hold): a vanished contact asks the other person, and only their yes may remove their copy.
$global:boom = 0
for ($i = 0; $i -lt $Iterations; $i++) {
  $w = New-World; $n = 0; $deleted = @{}; $everBoth = @{}; $hist = @()
  foreach ($nm in 'sA', 'sB', 'ex') { $w[$nm]['Real'] = $w[$nm].PutText }
  $mk = { param($store) $store.PutText = [scriptblock]::Create('param($f, $t) if ($global:boom -gt 0) { $global:boom--; if ($global:boom -eq 0) { throw "cut off" } }; & $global:RealPut["' + $store.Root + '"] $f $t') }
  $global:RealPut = @{}; foreach ($nm in 'sA', 'sB', 'ex') { $global:RealPut[$w[$nm].Root] = $w[$nm].Real; & $mk $w[$nm] }
  for ($step = 0; $step -lt 22; $step++) {
    $k = if ($rnd.Next(2)) { 'a' } else { 'b' }; $items = @($global:M[$k].items.Values | Where-Object { -not (@($_['categories']) -contains 'Deleted') }); $t = if ($items.Count) { $items[$rnd.Next($items.Count)] } else { $null }
    switch ($rnd.Next(12)) {
      0 { $n++; $hist += "$k add P$n"; [void](H-Add $k (Office "P$n X")) }
      1 { if ($t) { $hist += "$k edit $($t['displayName'])"; H-Edit $k $t['_id'] @{ jobTitle = "T$($rnd.Next(4))" } } }
      2 { if ($t) { $hist += "$k VANISH $($t['displayName'])"; H-Vanish $k $t['_id'] } }
      3 { if ($t -and (Test-Shared $t)) { $hist += "$k DELETE $($t['displayName'])"; $deleted[$t['displayName']] = 1; H-Del $k $t['_id'] } }
      4 { if ($t) { $hist += "$k untag $($t['displayName'])"; H-Edit $k $t['_id'] @{ categories = @() } } }
      5 { $hist += "run$k CUT OFF"; $global:boom = 1 + $rnd.Next(6); try { if ($k -eq 'a') { [void](RunA $w -Live -Hold) } else { [void](RunB $w -Live -Hold) } } catch {}; $global:boom = 0 }
      { $_ -in 6, 7 } { $hist += "send$k"; if ($k -eq 'a') { [void](RunA $w -Live -SendOnly) } else { [void](RunB $w -Live -SendOnly) } }
      default { $hist += "run$k"; if ($k -eq 'a') { [void](RunA $w -Live -Hold) } else { [void](RunB $w -Live -Hold) } }
    }
    foreach ($z in @($global:M['a'].items.Values)) { if (Find-By 'b' $z['displayName']) { $everBoth[$z['displayName']] = 1 } }
    # someone's own accident may remove their own copy, but never the last one through a sync
    foreach ($z in @($everBoth.Keys)) { if (-not $deleted.ContainsKey($z) -and -not (Find-By 'a' $z) -and -not (Find-By 'b' $z) -and -not (@($hist | Where-Object { $_ -like "* VANISH $z" }).Count -ge 2)) { Check $false 'accidents never delete the other copy' "seed=$Seed iter=$i $z :: $($hist -join ' ; ')"; [void]$everBoth.Remove($z) } }
  }
  Round $w; Round $w; $script:pass++
  foreach ($k in 'a', 'b') { $ids = @($global:M[$k].items.Values | Where-Object { $_['_syncId'] } | ForEach-Object { $_['_syncId'] }); Check (@($ids | Select-Object -Unique).Count -eq $ids.Count) 'accidents: no duplicate sync IDs' "seed=$Seed iter=$i :: $($hist -join ' ; ')"
    foreach ($g in @($global:M[$k].items.Values | Group-Object { $_['displayName'] })) { Check ($g.Count -eq 1) 'accidents: nobody ends up twice' "seed=$Seed iter=$i $k $($g.Name) :: $($hist -join ' ; ')" } }
  $wa = $global:M['a'].writes; $wb = $global:M['b'].writes; Round $w; Check ($global:M['a'].writes -eq $wa -and $global:M['b'].writes -eq $wb) 'accidents: settles down' "seed=$Seed iter=$i :: $($hist -join ' ; ')"
}

Write-Host "`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations)"
if ($script:fail) { exit 1 }
