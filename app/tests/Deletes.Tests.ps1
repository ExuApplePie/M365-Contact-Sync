<#  A delete made by the colleague waits for a decision: approve it, or keep the contact privately.   .\tests\Deletes.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
function Mk($n, $x = @{}) { Ann (@{ displayName = $n; emailAddresses = @("$($n.Replace(' ', '.'))@x.com"); mobilePhone = '' } + $x) }
function View($s) { Get-StoreJson $s 'reports/preview.json' }
function SyncA { @(RunA $w -Live -Hold 6>$null)[-1] }
function SyncB($x = @{}) { @(Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live @x 6>$null)[-1] }
function Sid($n) { @((View $w.sB).attention.deletes | Where-Object { $_.name -eq $n })[0].sid }
$w = New-World; $id = @{}; foreach ($n in 'Go Away', 'Keep Me', 'Not Yet', 'Edit One', 'Van Ish', 'Later On') { $id[$n] = H-Add 'a' (Mk $n) }; [void](SyncA); [void](SyncB); [void](SyncA); [void](SyncB)
foreach ($n in 'Go Away', 'Keep Me', 'Not Yet', 'Later On') { H-Del 'a' $id[$n] }; H-Edit 'a' $id['Edit One'] @{ jobTitle = 'Judge' }; [void](SyncA)

# every way of syncing leaves the deletes alone, everything else goes on
$pv = @(RunB $w -Hold 6>$null)[-1]; $v = View $w.sB
Check ($pv.Held -eq 4 -and -not @($v.changes | Where-Object { $_.kind -eq 'delete' }).Count -and @($v.changes | Where-Object { $_.kind -eq 'edit' }).Count -eq 1) 'the list of changes has no deletes, they are listed apart' "held=$($pv.Held)"
$r = SyncB @{ ApprovedHash = $pv.PreviewHash }; Check ($r.Status -eq 'ok' -and $r.Held -eq 4 -and (Count 'b') -eq 6 -and (Find-By 'b' 'Edit One')['jobTitle'] -eq 'Judge') 'approving the list does not delete anything'
[void](SyncB @{ Approve = { $true } }); [void](SyncB @{ Auto = $true }); [void](SyncB); Check ((Count 'b') -eq 6) 'neither does the console, the automatic sync or an unattended run'
$v = View $w.sB; $x = @($v.attention.deletes | Where-Object { $_.name -eq 'Go Away' })[0]; Check ($x.since -and @($x.card.emails)[0] -eq 'Go.Away@x.com') 'what is waiting has a date and details'; $since = $x.since
[void](SyncA); $v = View $w.sA; Check (@($v.sentDeletes).Count -eq 4 -and @($v.attention.missing).Count -eq 0) 'the one who deleted sees that it is waiting'

# decide about two; nothing else may happen with it
H-Edit 'a' $id['Edit One'] @{ department = 'Tax' }; [void](H-Add 'a' (Mk 'New Theirs')); [void](SyncA); H-Vanish 'b' (Find-By 'b' 'Van Ish')['_id']
Set-PeerDecision $w.sB "delete:$(Sid 'Go Away')" 'approve'; Set-PeerDecision $w.sB "delete:$(Sid 'Keep Me')" 'keep'; Set-PeerDecision $w.sB 'dup:zzz' 'different'
$n0 = @([IO.Directory]::GetFiles((Join-Path $w.sB.Root 'backups'))).Count; $r = SyncB @{ DeletesOnly = $true }; $k = Find-By 'b' 'Keep Me'
Check ($r.Status -eq 'ok' -and -not (Find-By 'b' 'Go Away') -and $k -and -not (Test-Shared $k) -and (Find-By 'b' 'Not Yet') -and $r.Held -eq 2) 'approved is deleted, kept stays as my own private contact, the rest waits on' "held=$($r.Held) $($r.Status)"
Check (-not (Find-By 'b' 'Edit One')['department'] -and -not (Find-By 'b' 'New Theirs') -and $r.Waiting -ge 2) 'nothing I have not seen comes in with it'
Check (@([IO.Directory]::GetFiles((Join-Path $w.sB.Root 'backups'))).Count -gt $n0) 'a backup is made first'
$d = Get-StoreJson $w.sB 'decisions.json'; Check ($d.Count -eq 1 -and $d['dup:zzz'] -eq 'different') 'carried out once; other answers stay'
Check (@((View $w.sB).attention.deletes | Where-Object { $_.name -eq 'Not Yet' })[0].since -eq $since) 'the date it started waiting stays'
[void](SyncA); [void](SyncB); [void](SyncA); [void](SyncB)
Check (@((View $w.sA).sentDeletes).Count -eq 2 -and -not (Find-By 'a' 'Keep Me') -and -not (Find-By 'a' 'Go Away') -and (Find-By 'b' 'Keep Me')) 'the kept contact does not go back to the colleague'
H-Edit 'b' (Find-By 'b' 'Keep Me')['_id'] @{ jobTitle = 'Mine now' }; [void](SyncB); [void](SyncA); Check (-not (Find-By 'a' 'Keep Me')) 'later edits of a kept contact stay private'

# vanished on my side: the same page, the same way
$van = @((View $w.sB).attention.missing)[0]; Set-PeerDecision $w.sB "missing:$($van.sid)" 'restore'; $r = SyncB @{ DeletesOnly = $true }; Check ($van.name -eq 'Van Ish' -and (Find-By 'b' 'Van Ish')) 'a vanished contact can be put back'
H-Vanish 'b' (Find-By 'b' 'Van Ish')['_id']; [void](SyncB); Set-PeerDecision $w.sB "missing:$($van.sid)" 'delete'; [void](SyncB @{ DeletesOnly = $true }); [void](SyncA); Check ((Find-By 'a' 'Van Ish') -and @((View $w.sA).attention.deletes)[0].name -eq 'Van Ish') 'a vanished contact deleted for both: now the colleague is asked'

# an OK that could not be carried out must not hit a later delete
$s = Sid 'Not Yet'; Set-PeerDecision $w.sB "delete:$s" 'approve'; H-Edit 'b' (Find-By 'b' 'Not Yet')['_id'] @{ jobTitle = 'Changed since' }; $r = SyncB @{ DeletesOnly = $true }
Check ((Find-By 'b' 'Not Yet')) 'changed after the OK: not deleted'
$sid2 = Sid 'Later On'; Set-PeerDecision $w.sB 'delete:gone-long-ago' 'approve'; [void](SyncB); Check (-not (Get-StoreJson $w.sB 'decisions.json').ContainsKey('delete:gone-long-ago')) 'an old OK is forgotten'
# an answer given while a sync is busy is not lost
$global:hook = { Set-PeerDecision $w.sB "delete:$sid2" 'keep' }; $e = (Find-By 'a' 'Edit One')['_id']; H-Edit 'a' $e @{ jobTitle = 'Dean' }; [void](SyncA); $global:M['b'].beforePatch = $global:hook; [void](SyncB)
Check ((Get-StoreJson $w.sB 'decisions.json')["delete:$sid2"] -eq 'keep') 'an answer given while a sync is running is kept'; [void](SyncB @{ DeletesOnly = $true }); Check (-not (Test-Shared (Find-By 'b' 'Later On'))) '... and carried out next time'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
