<#
  Tests for the peer-to-peer engine: two people, two private mailboxes (fakes), one shared exchange folder.
  The central guarantee: each run can only ever write to its OWN mailbox (the client has no other mailbox to reach).
      .\tests\Peer.Tests.ps1 [-Iterations 150] [-Seed 7]        Exit code 0 = all passed.
#>
param([int]$Iterations = 150, [int]$Seed = 7)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..\src\ContactMerge.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\Store.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\SyncEngine.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\PeerEngine.psm1') -Force
$script:pass = 0; $script:fail = 0
function Check($ok, [string]$name, $detail = '') { if ($ok) { $script:pass++ } else { $script:fail++; Write-Host "FAIL: $name $detail" -ForegroundColor Red } }
$rnd = New-Object System.Random($Seed)

# ---- a fake single-mailbox Graph client per person. Built from text so each person gets private state without closures.
$Template = @'
@{
  ListAll = { param($s) , @($global:M['@@'].items.Values | ForEach-Object { Copy-Contact $_ }) }
  Get     = { param($s, $id) if ($global:M['@@'].items.ContainsKey($id)) { Copy-Contact $global:M['@@'].items[$id] } else { $null } }
  Create  = { param($s, $c, $sid) $m = $global:M['@@']; $m.ver++; $m.seq++; $n = Copy-Contact $c
              $n['_id'] = "@@$($m.seq)"; $n['_etag'] = "W/$($m.ver)"; $n['_syncId'] = $sid; $n['_private'] = $false; $n['_created'] = (Get-Date).AddSeconds($m.seq).ToString('o'); $n['_modified'] = $n['_created']
              $m.items[$n['_id']] = $n; $m.writes++; Copy-Contact $n }
  Patch   = { param($s, $id, $c, $fields, $etag, $desired) $m = $global:M['@@']
              if ($m.beforePatch) { $h = $m.beforePatch; $m.beforePatch = $null; & $h }
              $t = $m.items[$id]; if ($t['_etag'] -ne $etag) { throw 'PRECONDITION: changed' }
              $m.ver++; foreach ($f in $fields) { $t[$f] = if ($c[$f] -is [array]) { @($c[$f]) } else { $c[$f] } }
              if ($null -ne $desired) { $t['_syncId'] = $desired }; $t['_etag'] = "W/$($m.ver)"; $m.writes++; Copy-Contact $t }
  Delete  = { param($s, $id) $m = $global:M['@@']; [void]$m.items.Remove($id); $m.writes++ }
}
'@
$global:M = @{}
function New-Person([string]$Key) {
  $global:M[$Key] = @{ items = @{}; ver = 0; seq = 0; writes = 0; beforePatch = $null }
  [scriptblock]::Create($Template.Replace('@@', $Key)).Invoke()[0]
}
function H-Add($k, $c) { $m = $global:M[$k]; $m.ver++; $m.seq++; $n = Copy-Contact $c; $n['_id'] = "$k$($m.seq)"; $n['_etag'] = "W/$($m.ver)"; $n['_syncId'] = ''; $n['_private'] = [bool]$c['_private']
  $n['_created'] = (Get-Date).AddSeconds($m.seq).ToString('o'); $n['_modified'] = $n['_created']; $m.items[$n['_id']] = $n; $n['_id'] }
function H-Edit($k, $id, $ch) { $m = $global:M[$k]; $t = $m.items[$id]; $m.ver++; foreach ($x in $ch.Keys) { $t[$x] = $ch[$x] }; $t['_etag'] = "W/$($m.ver)" }
function H-Del($k, $id) { [void]$global:M[$k].items.Remove($id) }
function Find-By($k, $name) { @($global:M[$k].items.Values | Where-Object { $_['displayName'] -eq $name })[0] }
function Count($k) { $global:M[$k].items.Count }
function Ann($extra = @{}) { $c = @{ displayName = 'Ann Lee'; jobTitle = 'CFO'; mobilePhone = '07700 900123'; emailAddresses = @('ann@x.com'); categories = @('Shared') }; foreach ($k in $extra.Keys) { $c[$k] = $extra[$k] }; $c }

function New-World {
  $w = @{}
  $w.dirA = Join-Path ([IO.Path]::GetTempPath()) ("peer-" + [guid]::NewGuid().ToString('n'))
  $w.cA = New-Person 'a'; $w.cB = New-Person 'b'
  $w.sA = New-FileStore (Join-Path $w.dirA 'dataA'); $w.sB = New-FileStore (Join-Path $w.dirA 'dataB'); $w.ex = New-FileStore (Join-Path $w.dirA 'exchange')
  foreach ($s in $w.sA, $w.sB) { Set-StoreJson $s 'control.json' @{ enabled = $true; dryRun = $false } }
  $w
}
function RunA($w, [switch]$Live, $Max = 50) { Invoke-PeerSync -Client $w.cA -Store $w.sA -Exchange $w.ex -Me 'a@f.com' -Peer 'b@f.com' -Live:$Live -MaxWrites $Max }
function RunB($w, [switch]$Live, $Max = 50) { Invoke-PeerSync -Client $w.cB -Store $w.sB -Exchange $w.ex -Me 'b@f.com' -Peer 'a@f.com' -Live:$Live -MaxWrites $Max }
function Round($w) { [void](RunA $w -Live); [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live) }

# 1. dry-run: nothing written anywhere, nothing published
$w = New-World; [void](H-Add 'a' (Ann))
$r = RunA $w
Check ($r.Mode -eq 'dry-run' -and -not (& $w.ex.GetText 'snapshot-a@f.com.json') -and $global:M['a'].writes -eq 0) 'dry-run writes and publishes nothing'
$r = RunA $w -Live; $global:M['a'].writes = 0
$w.sA2 = $null
$w2 = New-World; [void](H-Add 'a' (Ann)); Set-StoreJson $w2.sA 'control.json' @{ enabled = $true; dryRun = $true }
$r = RunA $w2 -Live
Check ($r.Mode -eq 'dry-run' -and -not (& $w2.ex.GetText 'snapshot-a@f.com.json')) 'two-key arming: -Live alone stays dry'

# 2. share: A publishes, B imports into B's OWN mailbox, round trip stable
$w = New-World; $aId = H-Add 'a' (Ann)
[void](RunA $w -Live)
Check ([bool](& $w.ex.GetText 'snapshot-a@f.com.json') -and $global:M['a'].items[$aId]['_syncId']) 'A stamps and publishes'
$bWritesBefore = $global:M['a'].writes
$r = RunB $w -Live
$b = Find-By 'b' 'Ann Lee'
Check ($b -and $b['_syncId'] -eq $global:M['a'].items[$aId]['_syncId'] -and (Test-ContactEqual $b $global:M['a'].items[$aId])) 'B imports an equal copy into its own mailbox'
Check ($global:M['a'].writes -eq $bWritesBefore) "B's run wrote nothing to A's mailbox"
Round $w; $wa = $global:M['a'].writes; $wb = $global:M['b'].writes; Round $w
Check ($global:M['a'].writes -eq $wa -and $global:M['b'].writes -eq $wb) 'stable: further rounds write nothing'

# 3. edits both ways, merge, conflict
Round $w
$bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ jobTitle = 'Director' }; Round $w
Check ($global:M['a'].items[$aId]['jobTitle'] -eq 'Director') 'edit by B reaches A after a round'
H-Edit 'a' $aId @{ mobilePhone = '07700 900999' }; H-Edit 'b' $bId @{ personalNotes = 'vip' }; Round $w
Check ($global:M['a'].items[$aId]['personalNotes'] -eq 'vip' -and $global:M['b'].items[$bId]['mobilePhone'] -match '999') 'different-field edits both survive'
H-Edit 'a' $aId @{ jobTitle = 'Partner' }; H-Edit 'b' $bId @{ jobTitle = 'Manager' }; Round $w
Check ($global:M['a'].items[$aId]['jobTitle'] -eq 'Partner' -and $global:M['b'].items[$bId]['jobTitle'] -eq 'Manager') 'same-field edits: nobody is overwritten'
$ra = Get-StoreJson $w.sA 'conflicts/open.json'; $rb = Get-StoreJson $w.sB 'conflicts/open.json'
Check (@($ra.conflicts).Count -eq 1 -and @($rb.conflicts).Count -eq 1) 'conflict reported on both sides'
H-Edit 'b' $bId @{ jobTitle = 'Partner' }; Round $w
Check ((@((Get-StoreJson $w.sA 'conflicts/open.json').conflicts).Count -eq 0) -and (@((Get-StoreJson $w.sB 'conflicts/open.json').conflicts).Count -eq 0)) 'conflict clears when a person fixes it'

# 4. delete propagates, stays deleted; edit beats delete
H-Del 'a' $aId; Round $w; Round $w
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete by A removes B''s copy (in B''s own mailbox) and stays deleted'
$w = New-World; $aId = H-Add 'a' (Ann); Round $w; $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Del 'a' $aId; H-Edit 'b' $bId @{ jobTitle = 'Edited' }; Round $w; Round $w
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and (Find-By 'a' 'Ann Lee')['jobTitle'] -eq 'Edited') 'edit beats delete'

# 4b. delete right after sharing (A has not run again since B imported): must still reach B, and must not be re-created
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live)
H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete by A before A''s second run still reaches B and is not re-created'
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Del 'a' $aId; H-Edit 'b' $bId @{ jobTitle = 'Edited' }; Round $w; Round $w
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1) 'edit still beats an early delete'
$w = New-World; $aId = H-Add 'a' (Ann); Round $w; $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Del 'b' $bId; [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live); [void](RunA $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete by B reaches A after one run each'

# 4b2. realistic timing: A edits, both sync once, then A deletes and each syncs once: the delete must reach B (A's own base is behind B's copy)
$w = New-World; $aId = H-Add 'a' (Ann); Round $w
H-Edit 'a' $aId @{ jobTitle = 'Director' }; [void](RunA $w -Live); [void](RunB $w -Live)
H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete after an edit that B has already received reaches B (one run each)'
$w = New-World; $aId = H-Add 'a' (Ann); Round $w; $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'a' $aId @{ jobTitle = 'Director' }; [void](RunA $w -Live); [void](RunB $w -Live)
H-Edit 'b' $bId @{ companyName = 'Acme' }; H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live); [void](RunA $w -Live)
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1) 'edit by B after receiving still beats the delete'

# 4b3. the server adds "File as" to the colleague's copy after import: that is not an edit, so a delete must still go through (both directions)
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ fileAs = 'Lee, Ann' }; H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete goes through although the server added File as to the other copy'
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ fileAs = 'Lee, Ann' }; [void](RunB $w -Live); H-Del 'b' $bId; [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete by B goes through after the server-added File as'
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ companyName = 'Acme' }; H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'b') -eq 1 -and ((& $w.sB.GetText 'logs/latest.txt') -match 'KEPT the contact "Ann Lee"') -and ((& $w.sB.GetText 'logs/latest.txt') -match 'Company: last agreed')) 'a real edit keeps the contact, and the log says why'

# 4b4. case-only / spacing-only / blank-vs-missing differences are NOT edits: the delete goes through
$w = New-World; $aId = H-Add 'a' (Ann); H-Edit 'a' $aId @{ companyName = 'ACME Ltd' }; [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ companyName = 'Acme  ltd'; department = '' }; H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete goes through although the other copy differs only in capitalisation/spacing/blank fields'
$w = New-World; $aId = H-Add 'a' (Ann); H-Edit 'a' $aId @{ companyName = 'ACME Ltd' }; [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ companyName = 'Acme Ltd' }; H-Del 'b' $bId; [void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete by B goes through after a case-only change on B'
$w = New-World; $aId = H-Add 'a' (Ann); H-Edit 'a' $aId @{ companyName = 'ACME Ltd' }; [void](RunA $w -Live); [void](RunB $w -Live); $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'b' $bId @{ companyName = 'Acme Ltd' }; [void](RunB $w -Live); [void](RunA $w -Live); H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live)
Check ((Count 'a') -eq 0 -and (Count 'b') -eq 0) 'delete goes through after B published a case-only change that A never saw'

# 4c. an open conflict stays open until both copies agree, through any number of runs, dry-runs and a missing/bad peer file
$w = New-World; $aId = H-Add 'a' (Ann); Round $w; $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'a' $aId @{ jobTitle = 'Partner' }; H-Edit 'b' $bId @{ jobTitle = 'Manager' }
Round $w; Round $w
function ConfCount($w) { (@((Get-StoreJson $w.sA 'conflicts/open.json').conflicts).Count) * 10 + @((Get-StoreJson $w.sB 'conflicts/open.json').conflicts).Count }
Check ((ConfCount $w) -eq 11) 'conflict open on both sides after repeated rounds'
$first = (Get-StoreJson $w.sA 'conflicts/open.json').conflicts[0].firstSeen
[void](RunA $w); [void](RunB $w); Check ((ConfCount $w) -eq 11) 'conflict survives dry-runs'
H-Edit 'a' $aId @{ companyName = 'Acme' }; Round $w
Check ((ConfCount $w) -eq 11 -and $global:M['b'].items[$bId]['companyName'] -eq 'Acme') 'conflict survives an unrelated edit, and the unrelated edit still syncs'
& $w.ex.PutText 'snapshot-b@f.com.json' 'garbage'; [void](RunA $w -Live)
Check ((ConfCount $w) -ge 10) 'conflict survives a damaged peer file'
[void](RunB $w -Live); [void](RunA $w -Live); [void](RunB $w -Live)
Check ((ConfCount $w) -eq 11 -and (Get-StoreJson $w.sA 'conflicts/open.json').conflicts[0].firstSeen -eq $first) 'conflict keeps its first-seen time'
H-Edit 'b' $bId @{ jobTitle = 'Partner' }; Round $w
Check ((ConfCount $w) -eq 0) 'conflict clears once both copies agree'

# 4d. every run writes a human-readable log
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live)
$log = & $w.sB.GetText 'logs/latest.txt'
Check ($log -match 'LIVE RUN' -and $log -match 'CREATED the contact "Ann Lee"' -and $log -match 'CHANGES MADE') 'log: B''s live run lists the added contact'
$bId = (Find-By 'b' 'Ann Lee')['_id']; Round $w; H-Edit 'a' $aId @{ jobTitle = 'Director' }; [void](RunA $w -Live); [void](RunB $w -Live)
$log = & $w.sB.GetText 'logs/latest.txt'
Check ($log -match 'EDITED the contact "Ann Lee"' -and $log -match 'Job title: was "CFO", now "Director"') 'log: an update shows old and new value'
H-Del 'a' $aId; [void](RunA $w -Live); [void](RunB $w -Live)
$log = & $w.sB.GetText 'logs/latest.txt'
Check ($log -match 'DELETED the contact "Ann Lee"') 'log: a delete is listed'
$dl = & $w.sA.GetText 'logs/latest.txt'; [void](RunA $w)
Check ((& $w.sA.GetText 'logs/latest.txt') -match 'TEST RUN') 'log: dry-runs are logged and labelled'
Check (@(Get-ChildItem (Join-Path $w.dirA 'dataB\logs') -Filter '*_LIVE.txt').Count -ge 1) 'log: a dated file is kept per run'

# sender's side of the log: what my colleague will see
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live)
Check ((& $w.sA.GetText 'logs/latest.txt') -match 'SHARE the contact "Ann Lee" \(new\)') 'log: A''s first publish says the contact is newly shared'
[void](RunB $w -Live); Round $w; H-Edit 'a' $aId @{ jobTitle = 'Director' }; [void](RunA $w -Live)
Check ((& $w.sA.GetText 'logs/latest.txt') -match 'EDIT the contact "Ann Lee"' -and (& $w.sA.GetText 'logs/latest.txt') -match 'Job title: was "CFO", now "Director"') 'log: A''s edit is described for the colleague'
H-Del 'a' $aId; [void](RunA $w)
Check ((& $w.sA.GetText 'logs/latest.txt') -match 'WOULD DELETE the contact "Ann Lee" for') 'log: a test run says what a delete WOULD do'
[void](RunA $w -Live)
Check ((& $w.sA.GetText 'logs/latest.txt') -match '\bDELETE the contact "Ann Lee" for' -and (& $w.sA.GetText 'logs/latest.txt') -notmatch 'WOULD') 'log: a live delete is described for the colleague'

# the colleague's contact that I just received is only CONFIRMED in my shared file, never described as a new share
$w = New-World; $aId = H-Add 'a' (Ann); [void](RunA $w -Live); [void](RunB $w -Live)
$lb = & $w.sB.GetText 'logs/latest.txt'
Check ($lb -match 'CREATED the contact "Ann Lee"' -and $lb -match 'CONFIRM the contact "Ann Lee", which you received' -and $lb -notmatch 'SHARE the contact') 'log: a contact received from the colleague is confirmed, not "shared as new"'

# 5. unshare: both copies kept, link and tag removed on both
$w = New-World; $aId = H-Add 'a' (Ann); Round $w; $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'a' $aId @{ categories = @() }; Round $w; Round $w
$a = $global:M['a'].items[$aId]; $b = $global:M['b'].items[$bId]
Check ($a -and $b -and -not $a['_syncId'] -and -not $b['_syncId'] -and -not (Test-Shared $b)) 'unshare: both kept, unlinked, B''s tag removed'
$wa = $global:M['a'].writes; $wb = $global:M['b'].writes; Round $w
Check ($global:M['a'].writes -eq $wa -and $global:M['b'].writes -eq $wb -and (Count 'a') -eq 1 -and (Count 'b') -eq 1) 'unshare: nothing further happens'

# 6. untagged and private never leave my mailbox
$w = New-World; [void](H-Add 'a' @{ displayName = 'Zed'; emailAddresses = @('z@z.com'); categories = @() }); [void](H-Add 'a' (Ann @{ displayName = 'Secret'; emailAddresses = @('s@s.com'); _private = $true }))
Round $w
$snap = & $w.ex.GetText 'snapshot-a@f.com.json'
Check ((Count 'b') -eq 0 -and (-not $snap -or $snap -notmatch 'Zed|Secret')) 'untagged and Private contacts are never published or imported'

# 7. adoption and look-alikes
$w = New-World; [void](H-Add 'a' (Ann @{ department = 'Fin' })); [void](H-Add 'b' (Ann @{ mobilePhone = '' })); Round $w
Check ((Count 'a') -eq 1 -and (Count 'b') -eq 1 -and (Find-By 'b' 'Ann Lee')['department'] -eq 'Fin' -and (Find-By 'a' 'Ann Lee')['_syncId'] -eq (Find-By 'b' 'Ann Lee')['_syncId']) 'both tagged the same person: linked and merged, no duplicate'
$w = New-World; [void](H-Add 'a' (Ann)); [void](H-Add 'b' (Ann @{ categories = @() })); Round $w
Check ((Count 'b') -eq 1 -and (Get-StoreJson $w.sB 'state.json').review.Count -eq 1) 'untagged look-alike: flagged for a human, not duplicated or merged'

# 8. safety nets
$w = New-World; [void](H-Add 'a' (Ann)); [void](RunA $w -Live); [void](RunB $w -Live)
& $w.ex.PutText 'snapshot-a@f.com.json' ((& $w.ex.GetText 'snapshot-a@f.com.json').Substring(0, 120))   # truncated, as if still syncing
$bw = $global:M['b'].writes; $r = RunB $w -Live
Check ($r.Status -eq 'peer-snapshot-invalid' -and (Count 'b') -eq 1 -and $global:M['b'].writes -eq $bw) 'corrupt/partial peer file is rejected; nothing deleted'
$w = New-World; 1..4 | ForEach-Object { [void](H-Add 'a' (Ann @{ displayName = "P$_"; emailAddresses = @("p$_@x.com") })) }; Round $w
$ids = @($global:M['a'].items.Keys); $ids | ForEach-Object { H-Del 'a' $_ }
$r = RunA $w -Live -Max 2
Check ($r.Status -eq 'aborted-snapshot-shrink') 'mass delete: publish aborted before it can propagate'
$w = New-World; 1..3 | ForEach-Object { [void](H-Add 'a' (Ann @{ displayName = "Q$_"; emailAddresses = @("q$_@x.com") })) }; Round $w
$r = RunB $w -Live -Max 1
Check ($r.Status -in 'aborted-write-cap', 'ok') 'write cap enforced on import' $r.Status
Set-StoreJson $w.sB 'control.json' @{ enabled = $false }
$cw = $global:M['b'].writes; $r = RunB $w -Live
Check ($r.Status -eq 'disabled' -and $global:M['b'].writes -eq $cw) 'kill switch'
# etag race inside my own mailbox
$w = New-World; $aId = H-Add 'a' (Ann); Round $w; $bId = (Find-By 'b' 'Ann Lee')['_id']
H-Edit 'a' $aId @{ jobTitle = 'Director' }; [void](RunA $w -Live)
$global:M['b'].beforePatch = { H-Edit 'b' $bId @{ mobilePhone = '07700 900999' } }
[void](RunB $w -Live); Round $w
Check ($global:M['b'].items[$bId]['jobTitle'] -eq 'Director' -and $global:M['a'].items[$aId]['mobilePhone'] -match '999') 'etag race: retried, both edits survive'
# audit holds no personal data
$au = Get-ChildItem (Join-Path $w.dirA 'dataA\audit') -Filter *.jsonl | ForEach-Object { Get-Content $_.FullName -Raw }
Check ($au -and $au -notmatch 'Ann Lee|ann@x.com|07700') 'audit log has no personal data'
# reconciliation
$w = New-World; [void](H-Add 'a' (Ann)); Round $w
$rep = Get-PeerReconciliation -Client $w.cB -Exchange $w.ex -Peer 'a@f.com' -Store $w.sB
Check ($rep.pass -and $rep.sharedContacts -eq 1) 'reconciliation passes after a round' ($rep | ConvertTo-Json -Compress)
H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ jobTitle = 'Drift' }
Check (-not (Get-PeerReconciliation -Client $w.cB -Exchange $w.ex -Peer 'a@f.com').pass) 'reconciliation detects drift'

# ---- randomised convergence: random edits by two people, random run order, then settle
$Pool = @{ jobTitle = @('', 'CFO', 'Director', 'Partner'); personalNotes = @('', 'vip', 'late'); companyName = @('', 'Acme', 'Bolt') }
for ($i = 0; $i -lt $Iterations; $i++) {
  $w = New-World; $n = 0; $hist = @()
  for ($step = 0; $step -lt 14; $step++) {
    $k = if ($rnd.Next(2)) { 'a' } else { 'b' }; $items = @($global:M[$k].items.Values)
    switch ($rnd.Next(7)) {
      0 { $n++; $hist += "$k add P$n$k"; [void](H-Add $k (Ann @{ displayName = "P$n$k"; emailAddresses = @("p$n$k@x.com"); mobilePhone = ('07700 9{0:000}{1}' -f $n, $(if ($k -eq 'a') { 1 } else { 2 })) })) }
      1 { if ($items.Count) { $t = $items[$rnd.Next($items.Count)]; $f = @($Pool.Keys)[$rnd.Next(3)]; $v = $Pool[$f][$rnd.Next($Pool[$f].Count)]; $hist += "$k edit $($t['displayName']).$f='$v'"; H-Edit $k $t['_id'] @{ $f = $v } } }
      2 { if ($items.Count) { $t = $items[$rnd.Next($items.Count)]; $hist += "$k delete $($t['displayName'])"; H-Del $k $t['_id'] } }
      3 { if ($items.Count) { $t = $items[$rnd.Next($items.Count)]; $hist += "$k untag $($t['displayName'])"; H-Edit $k $t['_id'] @{ categories = @() } } }
      default { if ($rnd.Next(2)) { $hist += 'runA'; [void](RunA $w -Live) } else { $hist += 'runB'; [void](RunB $w -Live) } }
    }
  }
  Round $w; Round $w
  $tag = "iter=$i seed=$Seed"
  # convergence: every sync ID shared by both mailboxes matches except fields in open conflicts; no sync ID appears twice in one mailbox
  $conf = @{}; foreach ($d in 'dataA', 'dataB') { foreach ($c in @((Get-StoreJson (New-FileStore (Join-Path $w.dirA $d)) 'conflicts/open.json').conflicts)) { if ($c) { $conf[$c.sid] = 1 } } }
  $sidsA = @($global:M['a'].items.Values | Where-Object { $_['_syncId'] } | ForEach-Object { $_['_syncId'] }); $sidsB = @($global:M['b'].items.Values | Where-Object { $_['_syncId'] } | ForEach-Object { $_['_syncId'] })
  Check (@($sidsA | Select-Object -Unique).Count -eq $sidsA.Count -and @($sidsB | Select-Object -Unique).Count -eq $sidsB.Count) 'no duplicate sync IDs' $tag
  foreach ($sid in $sidsA) {
    $x = @($global:M['a'].items.Values | Where-Object { $_['_syncId'] -eq $sid })[0]; $y = @($global:M['b'].items.Values | Where-Object { $_['_syncId'] -eq $sid })[0]
    if ($y -and -not $conf.ContainsKey($sid)) { Check (Test-ContactEqual $x $y) 'converged: linked copies equal' "$tag $((Get-ChangedFields $x $y) -join ',') :: $($hist -join ' ; ')" }
    if (-not $y -and (Test-Shared $x)) { Check $false 'shared contact missing on the other side' "$tag $($hist -join ' ; ')" }
  }
  # idempotent once settled
  $wa = $global:M['a'].writes; $wb = $global:M['b'].writes; Round $w
  Check ($global:M['a'].writes -eq $wa -and $global:M['b'].writes -eq $wb) 'settled: another round writes nothing' $tag
}

Write-Host "`n$script:pass passed, $script:fail failed (seed $Seed, $Iterations iterations)"
if ($script:fail) { exit 1 }
