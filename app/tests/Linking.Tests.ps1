<#  Linking a copy somebody already has: Private ones, differing emails, and phone numbers written differently.   .\tests\Linking.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'GroupHarness.ps1')
function Jo($x = @{}) { $c = @{ displayName = 'Jo Park'; emailAddresses = @('jo@x.com'); mobilePhone = '(403) 555-0164'; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
function Start-With($theirs, $mine) { $g = New-GroupWorld 3; [void](H-Add 'b' (Jo $theirs)); [void](Sync $g 'b'); [void](H-Add 'a' (Jo $mine)); [void](Sync $g 'a' @{ Live = $false }); $g }
function Asked($g) { @((GView $g 'a').attention.duplicates | Where-Object { $_ }) }
function Same($g) { $d = @(Asked $g)[0]; Set-PeerDecision $g.s['a'] "dup:$($d.sid)" "same:$($d.candidates[0].id)"; $d }
function Mine($f = 'emailAddresses') { @((Find-By 'a' 'Jo Park')[$f]) -join ' ' }
function Jos($k) { @($global:M[$k].items.Values | Where-Object { $_['displayName'] -eq 'Jo Park' }).Count }

# mine is marked Private in Outlook: the answer has to be taken, or it is asked for ever
$g = Start-With @{} @{ categories = @(); _private = $true }
$d = Same $g; Check ($d.candidates[0].private) 'the question knows that mine is private'
foreach ($i in 1..3) { [void](Sync $g 'a') }
Check (-not (Asked $g).Count -and (Jos 'a') -eq 1 -and -not (Test-Shared (Find-By 'a' 'Jo Park'))) 'answered once: not asked again, not doubled, still private'

# two new emails against my one: nothing chosen keeps all of them
$two = @{ emailAddresses = @('new1@x.com', 'new2@x.com', 'jo@x.com') }
$g = Start-With $two @{ categories = @() }
Check (@(Asked $g)[0].candidates[0].differs) 'the question knows that the emails differ'
[void](Same $g); [void](Sync $g 'a'); GRound $g 2
Check (@((Find-By 'a' 'Jo Park')['emailAddresses']).Count -eq 3) 'kept: all three' (Mine)
# ... and theirs replace mine when that is chosen, also when mine is not among theirs
$g = Start-With @{ emailAddresses = @('new1@x.com', 'new2@x.com') } @{ categories = @(); emailAddresses = @('old@x.com'); mobilePhone = '403-555-0164' }
$d = @(Asked $g)[0]; Set-PeerDecision $g.s['a'] "dup:$($d.sid)" "same:$($d.candidates[0].id)"; Set-PeerDecision $g.s['a'] "use:$($d.sid)" 'theirs'
[void](Sync $g 'a' @{ Live = $false }); $said = (@((GView $g 'a').changes) | ForEach-Object { @($_.details) -join ' ' }) -join ' '
Check ($said -match 'old@x\.com' -and $said -match 'new1@x\.com') 'the list shows the replacement before it is made' $said
[void](Sync $g 'a'); GRound $g 3
Check ((Mine) -eq 'new1@x.com new2@x.com' -and @((Find-By 'b' 'Jo Park')['emailAddresses']) -join ' ' -eq 'new1@x.com new2@x.com') 'replaced: the old one is gone for everybody' (Mine)

# one writes dashes, the other bare digits
$g = Start-With @{ mobilePhone = '403-555-0164' } @{ mobilePhone = '4035550164' }
GRound $g 3
Check ((Mine 'mobilePhone') -eq '403-555-0164' -and (Find-By 'b' 'Jo Park')['mobilePhone'] -eq '403-555-0164') 'bare digits take the dashes' (Mine 'mobilePhone')
$n = Writes $g; GRound $g 3; Check ((Writes $g) -eq $n -and -not (GConf $g 'a').Count) 'and it settles: no more writes, no question'
$g = Start-With @{ mobilePhone = '+1 (403) 555-0164' } @{ mobilePhone = '(403) 555-0164' }
GRound $g 3
Check ((Mine 'mobilePhone') -eq '(403) 555-0164' -and (Find-By 'b' 'Jo Park')['mobilePhone'] -eq '+1 (403) 555-0164' -and -not (GConf $g 'a').Count) 'two formatted ways, with and without +1: each keeps their own, no question'
# many of them at once are tidied by an automatic run, not held back as a mass change
$g = New-GroupWorld 2
foreach ($i in 1..30) { [void](H-Add 'b' @{ displayName = "P$i"; emailAddresses = @("p$i@x.com"); mobilePhone = "403-555-01$($i + 10)"; categories = @('Shared') }); [void](H-Add 'a' @{ displayName = "P$i"; emailAddresses = @("p$i@x.com"); mobilePhone = "40355501$($i + 10)"; categories = @('Shared') }) }
[void](Sync $g 'b'); $r = Sync $g 'a' @{ Auto = $true; MaxWrites = 20 }
Check ($r.Status -eq 'ok' -and (Find-By 'a' 'P30')['mobilePhone'] -eq '403-555-0140') 'thirty reformatted numbers do not stop an automatic run' "$($r.Status) $((Find-By 'a' 'P30')['mobilePhone'])"
# an old address removed again straight after linking, before the others have synced: it is a change, and it is listed
$g = Start-With @{ emailAddresses = @('new@x.com', 'work@x.com') } @{ categories = @(); emailAddresses = @('old@x.com', 'new@x.com') }
[void](Same $g); [void](Sync $g 'a')
H-Edit 'a' (Find-By 'a' 'Jo Park')['_id'] @{ emailAddresses = @('new@x.com', 'work@x.com') }
[void](Sync $g 'a' @{ Live = $false }); $out = @((GView $g 'a').changes | Where-Object { $_.dir -eq 'out' })
Check ($out.Count -eq 1 -and (@($out[0].details) -join ' ') -match 'old@x\.com') 'removing the old address again is listed as a change to send' (@($out | ForEach-Object { @($_.details) }) -join ' ')
[void](Sync $g 'a'); GRound $g 3
Check ((Mine) -notmatch 'old@' -and (@((Find-By 'b' 'Jo Park')['emailAddresses']) -join ' ') -notmatch 'old@') 'and it is gone for everybody' (Mine)

# two shared entries for the one person I have: answering both is enough, nothing is asked again or added twice
$g = New-GroupWorld 3; [void](H-Add 'b' (Jo @{ displayName = 'Jo Park' })); $second = H-Add 'b' (Jo @{ displayName = 'Zed'; emailAddresses = @('zed@x.com'); mobilePhone = '111 222 3333' }); [void](Sync $g 'b')
H-Edit 'b' $second @{ displayName = 'Jo Park'; emailAddresses = @('jo@x.com'); mobilePhone = '(403) 555-0164' }; [void](Sync $g 'b')
[void](H-Add 'a' (Jo @{ categories = @() })); [void](Sync $g 'a' @{ Live = $false })
foreach ($i in 1..2) { foreach ($d in (Asked $g)) { Set-PeerDecision $g.s['a'] "dup:$($d.sid)" "same:$($d.candidates[0].id)" }; [void](Sync $g 'a' @{ Live = $false }) }
Check (-not @(Asked $g).Count) 'both answers are taken'
foreach ($i in 1..3) { [void](Sync $g 'a') }
Check (-not @(Asked $g).Count -and (Jos 'a') -eq 1) 'after syncing: not asked again, not doubled' "$(Jos 'a')"
# something else changes in Outlook while the replacement is being written: the old address must not come back
$g = Start-With @{ emailAddresses = @('new@x.com') } @{ categories = @(); emailAddresses = @('old@x.com') }
$d = Same $g; Set-PeerDecision $g.s['a'] "use:$($d.sid)" 'theirs'
$id = (Find-By 'a' 'Jo Park')['_id']; $global:M['a'].beforePatch = { $global:M['a'].beforePatch = $null; H-Edit 'a' $id @{ jobTitle = 'Judge' } }.GetNewClosure()
[void](Sync $g 'a'); GRound $g 3
Check ((Mine) -eq 'new@x.com' -and (@((Find-By 'b' 'Jo Park')['emailAddresses']) -join ' ') -eq 'new@x.com') 'replaced all the same, for everybody' (Mine)

# bare digits with a country code keep it
$g = Start-With @{ mobilePhone = '07911 123456' } @{ mobilePhone = '+447911123456' }
GRound $g 3
Check ((Mine 'mobilePhone') -eq '+447911123456') 'the country code is not lost' (Mine 'mobilePhone')
# Outlook keeps three addresses: one that does not fit waits, is said so, and is never taken for a removal
$g = Start-With @{ emailAddresses = @('n1@x.com', 'n2@x.com', 'n3@x.com') } @{ categories = @(); emailAddresses = @('jo@x.com', 'n1@x.com') }
[void](Same $g); [void](Sync $g 'a'); GRound $g 3
$full = @((GView $g 'a').attention.full | Where-Object { $_ })
Check (@((Find-By 'a' 'Jo Park')['emailAddresses']).Count -eq 3 -and $full.Count -eq 1) 'never more than three, and the one left out is named' (Mine)
Check (((@((Find-By 'b' 'Jo Park')['emailAddresses']) | Sort-Object) -join ' ') -eq 'n1@x.com n2@x.com n3@x.com') 'the others keep theirs' (@((Find-By 'b' 'Jo Park')['emailAddresses']) -join ' ')
$waits = @($full[0].emails)[0]
H-Edit 'a' (Find-By 'a' 'Jo Park')['_id'] @{ emailAddresses = @((Find-By 'a' 'Jo Park')['emailAddresses'] | Where-Object { $_ -ne 'jo@x.com' }) }; GRound $g 3
Check (@((Find-By 'a' 'Jo Park')['emailAddresses']) -contains $waits -and (Mine) -notmatch 'jo@') 'with room again it arrives' (Mine)
"$pass passed, $fail failed"; if ($fail) { exit 1 }
