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
"$pass passed, $fail failed"; if ($fail) { exit 1 }
