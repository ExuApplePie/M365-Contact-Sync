<#  Sending right after a save (-SendOnly) and the once-a-minute check.   .\tests\Send.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); Import-Module (Join-Path $PSScriptRoot '..\src\Watch.psm1') -Force
function Mk($n, $x = @{}) { Ann (@{ displayName = $n; emailAddresses = @("$($n.Replace(' ', '.'))@x.com"); mobilePhone = '' } + $x) }
function View($s) { Get-StoreJson $s 'reports/preview.json' }
$w = New-World; $ed = H-Add 'a' (Mk 'Ed One'); $two = H-Add 'a' (Mk 'Two Both'); $del = H-Add 'a' (Mk 'Del Mine'); $dl2 = H-Add 'a' (Mk 'Del Theirs'); $un = H-Add 'a' (Mk 'Un Share'); Round $w *> $null
# the colleague has things waiting for me: a new contact, an edit, a delete
[void](H-Add 'b' (Mk 'New Theirs')); H-Edit 'b' (Find-By 'b' 'Two Both')['_id'] @{ department = 'Tax' }; H-Del 'b' (Find-By 'b' 'Del Theirs')['_id']; [void](RunB $w -Live *> $null)
# and I save some things
H-Edit 'a' $ed @{ jobTitle = 'Judge' }; H-Edit 'a' $two @{ jobTitle = 'Chair' }; $nw = H-Add 'a' (Mk 'New Mine'); H-Del 'a' $del; H-Edit 'a' $un @{ categories = @() }
Set-PeerDecision $w.sA 'missing:x' 'delete'; $r = @(RunA $w -Live -SendOnly 6>$null)[-1]
Check ($r.Status -eq 'ok' -and $r.Published -and $r.Waiting -eq 3) 'send-only: published, and it says how much is waiting' "waiting=$($r.Waiting)"
Check (-not (Find-By 'a' 'New Theirs') -and -not (Find-By 'a' 'Two Both')['department'] -and (Find-By 'a' 'Del Theirs') -and -not (Find-By 'a' 'Del Mine')) 'send-only: nothing comes in; only my own delete is carried out'
Check ((Get-StoreJson $w.sA 'decisions.json')['missing:x'] -eq 'delete') 'send-only: answers are kept for the normal sync'; Set-PeerDecision $w.sA 'missing:x' ''
[void](RunB $w -Live *> $null)
Check ((Find-By 'b' 'Ed One')['jobTitle'] -eq 'Judge' -and (Find-By 'b' 'New Mine') -and (Find-By 'b' 'Two Both')['jobTitle'] -eq 'Chair' -and (Find-By 'b' 'Two Both')['department'] -eq 'Tax' -and -not (Find-By 'b' 'Del Mine') -and -not (Test-Shared (Find-By 'b' 'Un Share'))) 'the colleague gets the edit, the new contact, the unshare and the delete (approved by the harness); their own edit survives'
Round $w *> $null
Check ((Find-By 'a' 'Two Both')['department'] -eq 'Tax' -and (Find-By 'a' 'New Theirs') -and -not (Find-By 'a' 'Del Theirs') -and -not (Find-By 'a' 'Del Mine') -and -not (Find-By 'b' 'Del Mine') -and @((View $w.sA).attention.conflicts).Count -eq 0) 'the next normal sync does everything that waited'
$x = $global:M['a'].writes; $r = @(RunA $w -Live -SendOnly 6>$null)[-1]; Check (-not $r.Published -and $r.Waiting -eq 0 -and $global:M['a'].writes -eq $x) 'nothing to send: nothing written'
# both edit the same field, I send first: still a question, nothing overwritten
H-Edit 'a' $ed @{ jobTitle = 'Mine' }; H-Edit 'b' (Find-By 'b' 'Ed One')['_id'] @{ jobTitle = 'Theirs' }; [void](RunA $w -Live -SendOnly *> $null); [void](RunB $w -Live *> $null); [void](RunA $w -Live *> $null)
Check ((Find-By 'a' 'Ed One')['jobTitle'] -eq 'Mine' -and (Find-By 'b' 'Ed One')['jobTitle'] -eq 'Theirs' -and @((View $w.sB).attention.conflicts).Count -eq 1) 'a clash is still a question for a person'
# the first contact ever, colleague not there yet
$w = New-World; [void](H-Add 'a' (Mk 'Solo One')); $r = @(RunA $w -Live -SendOnly 6>$null)[-1]; Round $w *> $null; Check ($r.Published -and (Count 'b') -eq 1 -and (Count 'a') -eq 1) 'send-only works before the colleague has ever synced'

# ---- the check
$global:dl = @{ Changed = @('1', '2'); Removed = @(); Link = 'L1' }; $cl = @{ Delta = { param($s, $l) $global:asked = $l; $global:dl } }; $st = @{ peer = $null; mine = 0; link = $null }
Check ((Update-WatchState $cl $w.ex 'b@f.com' $st -Mine) -and $st.mine -eq 0 -and $st.link -eq 'L1') 'first look: a starting point, not a change of mine'
$global:dl = @{ Changed = @(); Removed = @(); Link = 'L2' }; Check (-not (Update-WatchState $cl $w.ex 'b@f.com' $st -Mine) -and $global:asked -eq 'L1') 'nothing new: no signal'
$global:dl = @{ Changed = @('1'); Removed = @(); Link = 'L3' }; Check ((Update-WatchState $cl $w.ex 'b@f.com' $st -Mine) -and $st.mine -eq 1) 'a change in my own Outlook is noticed'
$global:dl = $null; Check (-not (Update-WatchState $cl $w.ex 'b@f.com' $st)) 'my mailbox is not asked every time'
H-Edit 'b' (Find-By 'b' 'Solo One')['_id'] @{ jobTitle = 'New' }; [void](RunB $w -Live *> $null); Check (Update-WatchState $cl $w.ex 'b@f.com' $st) 'a new file from the colleague is noticed'
Check (-not (Update-WatchState $cl $w.ex 'nobody@f.com' @{ peer = ''; mine = 0; link = $null })) 'no file from the colleague: no signal, no error'
# ---- what the window may call sent: nothing held back, and an upload that was really accepted
$w = New-World; $rj = @{ displayName = 'Robert Jones'; emailAddresses = @('rj@x.com'); categories = @('Shared') }
[void](H-Add 'a' $rj); [void](RunA $w -Live 6>$null); [void](H-Add 'b' @{ displayName = 'Bobby J'; emailAddresses = @('rj@x.com'); categories = @('Shared') })
$r = @(RunB $w -Live -SendOnly 6>$null)[-1]
Check ($r.Uploaded -and $r.NotSent -eq 1) 'a contact held for a question is counted as not sent' "notsent=$($r.NotSent)"
[void](RunB $w 6>$null); Check ((& $w.sB.GetText 'notsent.txt') -eq '1') 'a mere check does not forget it'
$bj = (Find-By 'b' 'Bobby J')['_id']; H-Edit 'b' $bj @{ categories = @() }; [void](RunB $w 6>$null); Check ((& $w.sB.GetText 'notsent.txt') -eq '0') 'solved in Outlook: a check clears it'

# ---- has the other person received it? Only once their PC has taken it in, not when they merely sent something
$w = New-World; [void](H-Add 'a' (Ann)); Round $w *> $null; $id = @($global:M['a'].items.Keys)[0]
function Got($w) { [string]@((Get-StoreJson $w.sA 'reports/preview.json').people)[0]['got'] }
H-Edit 'a' $id @{ jobTitle = 'Judge' }; [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'no') 'just sent: not received yet' (Got $w)
[void](RunB $w -Live -SendOnly 6>$null); [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'no') 'a mere send by the other person is not receipt' (Got $w)
[void](RunB $w -Live 6>$null); [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'yes') 'after their sync it is received' (Got $w)
H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ department = 'Tax' }; [void](RunB $w -Live 6>$null); [void](RunA $w -Live 6>$null); [void](RunA $w 6>$null)
Check ((Got $w) -eq 'yes') 'their own edits do not make mine unreceived' (Got $w)
[void](H-Add 'a' (@{ displayName = 'Del Me'; emailAddresses = @('del@x.com'); categories = @('Shared') })); [void](H-Add 'a' (@{ displayName = 'Un Me'; emailAddresses = @('un@x.com'); categories = @('Shared') })); Round $w *> $null
H-Del 'a' (Find-By 'a' 'Del Me')['_id']; [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'delete') 'a delete they have not seen is not called received' (Got $w)
[void](RunB $w -Live 6>$null); [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'yes') 'once they have decided it is' (Got $w)
H-Edit 'a' (Find-By 'a' 'Un Me')['_id'] @{ categories = @() }; [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'no') 'stopping to share is not received before their sync' (Got $w)
[void](RunB $w -Live 6>$null); [void](RunA $w -Live 6>$null)
Check ((Got $w) -eq 'yes') 'and is after it' (Got $w)

# ---- the upload fails after Outlook was changed: it is recorded as owed, not as nothing done
$w = New-World; [void](H-Add 'a' (Ann)); [void](RunA $w -Live 6>$null); $put = $w.ex.PutText; $w.ex.PutText = { param($n, $t) throw 'No connection to Microsoft 365.' }
$threw = $false; try { [void](RunB $w -Live 6>$null) } catch { $threw = $true }
$v = Get-StoreJson $w.sB 'reports/preview.json'
Check ($threw -and (Find-By 'b' 'Ann Lee') -and $v.applied -and $v.notUploaded -and (& $w.sB.GetText 'unsent.txt')) 'failed upload: Outlook changed, and that is on record'
$w.ex.PutText = $put; $r = @(RunB $w -Live 6>$null)[-1]
Check ($r.Uploaded -and (& $w.ex.GetText 'snapshot-b@f.com.json')) 'and the next run sends it'

# who a contact came from stays on it
$w = New-World; [void](H-Add 'a' (Mk 'Mine Once')); Round $w *> $null
Check ((Find-By 'b' 'Mine Once')['_from'] -eq 'a@f.com' -and (Find-By 'a' 'Mine Once')['_from'] -eq 'me') 'a received contact says from whom, my own says it is mine' "$((Find-By 'b' 'Mine Once')['_from']) / $((Find-By 'a' 'Mine Once')['_from'])"
H-Edit 'b' (Find-By 'b' 'Mine Once')['_id'] @{ jobTitle = 'Judge' }; Round $w *> $null
Check ((Find-By 'b' 'Mine Once')['_from'] -eq 'a@f.com' -and (Find-By 'a' 'Mine Once')['_from'] -eq 'me') 'a later edit does not change who made it'
# stopping to share must not turn a received contact into one of mine
H-Edit 'b' (Find-By 'b' 'Mine Once')['_id'] @{ categories = @() }; $x = Find-By 'b' 'Mine Once'; $x.Remove('_from'); Round $w *> $null; $x = Find-By 'b' 'Mine Once'
Check ($x['_wasLinked'] -and $x['_from'] -eq 'unknown') 'an unshared contact from before is not claimed as mine'
H-Edit 'b' $x['_id'] @{ categories = @('Shared') }; Round $w *> $null
Check ((Find-By 'b' 'Mine Once')['_from'] -ne 'me') 'nor when it is shared again'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
