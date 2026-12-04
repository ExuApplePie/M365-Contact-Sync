<#
  Engine tests against an in-memory fake of two mailboxes (ETags, delta, 412 races) and a temp file store.
  No network, no installs.  .\tests\Engine.Tests.ps1     Exit code 0 = all passed.
#>
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..\src\ContactMerge.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\Store.psm1') -Force
Import-Module (Join-Path $PSScriptRoot '..\src\SyncEngine.psm1') -Force
$script:pass = 0; $script:fail = 0
function Check($ok, [string]$name, $detail = '') { if ($ok) { $script:pass++ } else { $script:fail++; Write-Host "FAIL: $name $detail" -ForegroundColor Red } }

# ---------------------------------------------------------------- fake Graph (global: scriptblocks run inside the engine module)
function New-Fake {
  $global:Fake = @{ A = @{}; B = @{}; ver = 0; removed = @{ A = @(); B = @() }; seq = 0; mail = @(); calls = 0; beforePatch = $null }
  $global:Client = @{
    ListAll = { param($s) $global:Fake.calls++; , @($global:Fake[$s].Values | ForEach-Object { Copy-Contact $_ }) }
    Delta   = { param($s, $link) $global:Fake.calls++
                $since = if ($link) { [int]($link -replace 'v', '') } else { -1 }
                @{ Changed = @($global:Fake[$s].Values | Where-Object { $_['_ver'] -gt $since } | ForEach-Object { $_['_id'] })
                   Removed = @($global:Fake.removed[$s] | Where-Object { $_.ver -gt $since } | ForEach-Object { $_.id }); Link = "v$($global:Fake.ver)" } }
    Get     = { param($s, $id) if ($global:Fake[$s].ContainsKey($id)) { Copy-Contact $global:Fake[$s][$id] } else { $null } }
    Create  = { param($s, $c, $sid) $global:Fake.ver++; $global:Fake.seq++; $n = Copy-Contact $c
                $n['_id'] = "$s$($global:Fake.seq)"; $n['_etag'] = "W/$($global:Fake.ver)"; $n['_ver'] = $global:Fake.ver; $n['_syncId'] = $sid; $n['_private'] = $false
                $n['_created'] = (Get-Date).AddSeconds($global:Fake.seq).ToString('o'); $n['_modified'] = $n['_created']; $global:Fake[$s][$n['_id']] = $n; Copy-Contact $n }
    Patch   = { param($s, $id, $c, $fields, $etag, $desired)
                if ($global:Fake.beforePatch) { $hook = $global:Fake.beforePatch; $global:Fake.beforePatch = $null; & $hook }
                $t = $global:Fake[$s][$id]; if ($t['_etag'] -ne $etag) { throw 'PRECONDITION: changed' }
                $global:Fake.ver++; foreach ($f in $fields) { $t[$f] = if ($c[$f] -is [array]) { @($c[$f]) } else { $c[$f] } }
                if ($null -ne $desired) { $t['_syncId'] = $desired }; $t['_etag'] = "W/$($global:Fake.ver)"; $t['_ver'] = $global:Fake.ver; Copy-Contact $t }
    Delete  = { param($s, $id) $global:Fake.ver++; $global:Fake[$s].Remove($id); $global:Fake.removed[$s] += @{ id = $id; ver = $global:Fake.ver } }
    SendMail = { param($s, $subj, $text) $global:Fake.mail += @{ side = $s; subject = $subj } }
  }
}
function Human-Add($s, $c) { $global:Fake.ver++; $global:Fake.seq++; $n = Copy-Contact $c; $n['_id'] = "$s$($global:Fake.seq)"; $n['_etag'] = "W/$($global:Fake.ver)"; $n['_ver'] = $global:Fake.ver
  $n['_syncId'] = ''; $n['_private'] = [bool]$c['_private']; $n['_created'] = (Get-Date).AddSeconds($global:Fake.seq).ToString('o'); $n['_modified'] = $n['_created']; $global:Fake[$s][$n['_id']] = $n; $n['_id'] }
function Human-Edit($s, $id, $changes) { $t = $global:Fake[$s][$id]; $global:Fake.ver++; foreach ($k in $changes.Keys) { $t[$k] = $changes[$k] }; $t['_etag'] = "W/$($global:Fake.ver)"; $t['_ver'] = $global:Fake.ver }
function Human-Delete($s, $id) { $global:Fake.ver++; $global:Fake[$s].Remove($id); $global:Fake.removed[$s] += @{ id = $id; ver = $global:Fake.ver } }
function Find-By($s, $name) { @($global:Fake[$s].Values | Where-Object { $_['displayName'] -eq $name })[0] }
function Count($s) { $global:Fake[$s].Count }
function New-TestStore([bool]$armed = $true) {
  $root = Join-Path ([IO.Path]::GetTempPath()) ("cs-test-" + [guid]::NewGuid().ToString('n'))
  $st = New-FileStore $root
  Set-StoreJson $st 'control.json' @{ enabled = $true; dryRun = (-not $armed) }
  $st
}
function Sync($st, [switch]$Live, $Max = 50, [switch]$Email) { Invoke-ContactSync -Client $global:Client -Store $st -Live:$Live -MaxWrites $Max -EmailConflicts:$Email }
function Ann($extra = @{}) { $c = @{ displayName = 'Ann Lee'; jobTitle = 'CFO'; mobilePhone = '07700 900123'; emailAddresses = @('ann@x.com'); categories = @('Shared') }; foreach ($k in $extra.Keys) { $c[$k] = $extra[$k] }; $c }

# 1. dry-run is the default and writes nothing, not even state
New-Fake; $st = New-TestStore $true; [void](Human-Add 'A' (Ann))
$r = Sync $st
Check ($r.Mode -eq 'dry-run' -and (Count 'B') -eq 0 -and -not (& $st.GetText 'state.json')) 'dry-run by default writes nothing' ($r | ConvertTo-Json -Compress)
Check ($r.Planned -ge 2) 'dry-run still plans the create + stamp' "planned=$($r.Planned)"
# 2. -Live alone is not enough: control.json must also be armed
New-Fake; $st = New-TestStore $false; [void](Human-Add 'A' (Ann))
$r = Sync $st -Live
Check ($r.Mode -eq 'dry-run' -and (Count 'B') -eq 0) 'two-key arming: -Live without control.json arming stays dry'

# 3. live: create counterpart, stamp, then converge with zero further writes (echo suppression)
New-Fake; $st = New-TestStore; $aId = Human-Add 'A' (Ann)
$r = Sync $st -Live
$a = $global:Fake.A[$aId]; $b = Find-By 'B' 'Ann Lee'
Check ((Count 'B') -eq 1 -and $b -and $a['_syncId'] -and $a['_syncId'] -eq $b['_syncId']) 'live: counterpart created, both stamped with same SyncId'
Check (Test-ContactEqual $a $b) 'live: copies equal'
$r2 = Sync $st -Live; $r3 = Sync $st -Live
Check ($r2.Writes -eq 0 -and $r3.Writes -eq 0) 'echo suppression: no writes on later runs' "w=$($r2.Writes),$($r3.Writes)"
# edit on B flows to A
Human-Edit 'B' $b['_id'] @{ jobTitle = 'Director' }
$r = Sync $st -Live
Check ($global:Fake.A[$aId]['jobTitle'] -eq 'Director' -and $r.Writes -eq 1) 'edit propagates B->A with one write'
Check ((Sync $st -Live).Writes -eq 0) 'no echo after propagation'

# 4. conflicts: different edits to the same field => file report, nothing overwritten, optional email only once per change
Human-Edit 'A' $aId @{ jobTitle = 'Partner' }; Human-Edit 'B' $b['_id'] @{ jobTitle = 'Manager' }
$r = Sync $st -Live -Email
Check ($r.Conflicts -eq 1 -and $global:Fake.A[$aId]['jobTitle'] -eq 'Partner' -and $global:Fake.B[$b['_id']]['jobTitle'] -eq 'Manager') 'conflict: both values left alone'
$rep = Get-StoreJson $st 'conflicts/open.json'
Check (@($rep.conflicts).Count -eq 1 -and $rep.conflicts[0].field -eq 'jobTitle') 'conflict: structured JSON report written'
Check ((& $st.GetText 'conflicts/open.md') -match 'jobTitle') 'conflict: markdown report written'
Check ($global:Fake.mail.Count -eq 2) 'conflict: opt-in email sent once to each mailbox' "mail=$($global:Fake.mail.Count)"
[void](Sync $st -Live -Email)
Check ($global:Fake.mail.Count -eq 2) 'conflict: not re-mailed when unchanged'
Human-Edit 'B' $b['_id'] @{ jobTitle = 'Partner' }   # a person resolves by making them match
$r = Sync $st -Live
Check ($r.Conflicts -eq 0) 'conflict: cleared after a person resolves it'
New-Fake | Out-Null

# 5. no email without the flag
New-Fake; $st = New-TestStore; $x = Human-Add 'A' (Ann); [void](Sync $st -Live); $y = (Find-By 'B' 'Ann Lee')['_id']
Human-Edit 'A' $x @{ jobTitle = 'P' }; Human-Edit 'B' $y @{ jobTitle = 'M' }; [void](Sync $st -Live)
Check ($global:Fake.mail.Count -eq 0) 'no conflict email unless -EmailConflicts'

# 6. deletes: propagate, stay deleted, never resurrect
New-Fake; $st = New-TestStore; $x = Human-Add 'A' (Ann); [void](Sync $st -Live)
Human-Delete 'A' $x
$r = Sync $st -Live
Check ((Count 'A') -eq 0 -and (Count 'B') -eq 0) 'delete propagates'
$r = Sync $st -Live; $r = Sync $st -Live
Check ((Count 'A') -eq 0 -and (Count 'B') -eq 0 -and $r.Writes -eq 0) 'deleted contact stays deleted'
# 7. edit beats delete
New-Fake; $st = New-TestStore; $x = Human-Add 'A' (Ann); [void](Sync $st -Live); $y = (Find-By 'B' 'Ann Lee')['_id']
Human-Delete 'A' $x; Human-Edit 'B' $y @{ jobTitle = 'Edited' }
[void](Sync $st -Live)
Check ((Count 'A') -eq 1 -and (Find-By 'A' 'Ann Lee')['jobTitle'] -eq 'Edited') 'delete does not destroy a concurrent edit'

# 8. unshare keeps both copies, drops link + tag
New-Fake; $st = New-TestStore; $x = Human-Add 'A' (Ann); [void](Sync $st -Live); $y = (Find-By 'B' 'Ann Lee')['_id']
Human-Edit 'A' $x @{ categories = @() }
$r = Sync $st -Live
Check ((Count 'A') -eq 1 -and (Count 'B') -eq 1 -and -not (Test-Shared $global:Fake.B[$y]) -and -not $global:Fake.A[$x]['_syncId'] -and -not $global:Fake.B[$y]['_syncId']) 'unshare: both copies kept, link and tag removed'
Check ((Sync $st -Live).Writes -eq 0 -and (Sync $st -Live).Writes -eq 0) 'unshare: nothing further happens'

# 9. untagged contacts are never touched, even when look-alikes are tagged and edits happen around them
New-Fake; $st = New-TestStore
$u1 = Human-Add 'A' @{ displayName = 'Zed'; emailAddresses = @('zed@z.com'); categories = @() }; $u2 = Human-Add 'B' @{ displayName = 'Zed'; emailAddresses = @('zed@z.com'); jobTitle = 'x'; categories = @() }
$e1 = $global:Fake.A[$u1]['_etag']; $e2 = $global:Fake.B[$u2]['_etag']
$x = Human-Add 'A' (Ann); [void](Sync $st -Live); Human-Edit 'A' $x @{ jobTitle = 'Z' }; [void](Sync $st -Live)
Check ($global:Fake.A[$u1]['_etag'] -eq $e1 -and $global:Fake.B[$u2]['_etag'] -eq $e2 -and (Count 'B') -eq 2) 'untagged contacts untouched'
# the engine's own guard refuses writes to untagged, unlinked contacts
$threw = $false; try { & ((Get-Module SyncEngine).NewBoundScriptBlock({ Invoke-Op $global:Client @{ Kind = 'delete'; Side = 'A'; Id = 'x'; Sid = 's'; Linked = $false; Shared = $false } })) } catch { $threw = $_.Exception.Message -like 'REFUSED*' }
Check $threw 'guard refuses writes to untagged unlinked contacts'

# 10. Private flag blocks sharing
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann @{ _private = $true })); [void](Sync $st -Live)
Check ((Count 'B') -eq 0) 'private tagged contact is never shared'

# 11. write cap aborts before any write
New-Fake; $st = New-TestStore; 1..3 | ForEach-Object { [void](Human-Add 'A' (Ann @{ displayName = "P$_"; emailAddresses = @("p$_@x.com") })) }
$r = Sync $st -Live -Max 2
Check ($r.Status -eq 'aborted-write-cap' -and (Count 'B') -eq 0) 'write cap aborts before writing anything'

# 12. kill switch
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann)); Set-StoreJson $st 'control.json' @{ enabled = $false; dryRun = $false }
$r = Sync $st -Live
Check ($r.Status -eq 'disabled' -and $global:Fake.calls -eq 0 -and (Count 'B') -eq 0) 'kill switch: no Graph calls at all'

# 13. ETag race: human edits the target between read and write => 412 => re-merge, no lost edit
New-Fake; $st = New-TestStore; $x = Human-Add 'A' (Ann); [void](Sync $st -Live); $y = (Find-By 'B' 'Ann Lee')['_id']
Human-Edit 'A' $x @{ jobTitle = 'Director' }
$global:Fake.beforePatch = { Human-Edit 'B' $y @{ mobilePhone = '07700 900999' } }
$r = Sync $st -Live
$fa = $global:Fake.A[$x]; $fb = $global:Fake.B[$y]
Check ($fb['jobTitle'] -eq 'Director' -and $fb['mobilePhone'] -eq '07700 900999' -and $fa['mobilePhone'] -eq '07700 900999' -and $r.Status -eq 'ok') 'etag race: retried, both edits survive'

# 14. adoption of existing pair, no duplicate created; look-alike untagged is NOT adopted, only reported
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann @{ department = 'Fin' })); [void](Human-Add 'B' (Ann @{ jobTitle = 'CFO'; mobilePhone = '' }))
[void](Sync $st -Live)
Check ((Count 'B') -eq 1 -and (Find-By 'A' 'Ann Lee')['_syncId'] -eq (Find-By 'B' 'Ann Lee')['_syncId'] -and (Find-By 'B' 'Ann Lee')['department'] -eq 'Fin') 'adoption: existing tagged pair linked and merged, no duplicate'
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann)); [void](Human-Add 'B' (Ann @{ categories = @() }))
$r = Sync $st -Live
Check ((Count 'B') -eq 1 -and $r.Review -eq 1 -and $r.Writes -eq 0) 'possible duplicate on other side: reported, nothing written'

# 15. concurrent run is refused
New-Fake; $st = New-TestStore; [void](& $st.Lock 'run.lock' 30); [void](Human-Add 'A' (Ann))
Check ((Sync $st -Live).Status -eq 'locked') 'run lock prevents overlapping runs'

# 16. backups + audit exist and the audit log carries no names or numbers
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann)); [void](Sync $st -Live)
$root = $st.Root
Check ((Get-ChildItem (Join-Path $root 'backups') -Recurse -Filter *.json).Count -ge 2) 'backup written for both mailboxes before changes'
$audit = Get-ChildItem (Join-Path $root 'audit') -Filter *.jsonl | ForEach-Object { Get-Content $_.FullName -Raw }
Check ($audit -and $audit -notmatch 'Ann Lee|ann@x.com|07700') 'audit log contains no personal data'

# 16b. dry-runs: one backup per 12h (not one per run), a readable dry-run report, and no audit noise when nothing changed
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann)); [void](Sync $st); [void](Sync $st); [void](Sync $st)
Check ((Get-ChildItem (Join-Path $st.Root 'backups') -Directory).Count -eq 1) 'dry-run: backups throttled'
$dr = Get-StoreJson $st 'reports/dry-run-latest.json'
Check ($dr -and $dr.wouldWrite.create -eq 1) 'dry-run: report says what would be written' ($dr | ConvertTo-Json -Compress)
New-Fake; $st = New-TestStore; [void](Sync $st)
Check (-not (Test-Path (Join-Path $st.Root 'audit')) -or (@(Get-ChildItem (Join-Path $st.Root 'audit')).Count -eq 0)) 'no audit file when nothing changed'

# 16c. prefix scope: with -OnlyNamePrefix the engine cannot see, let alone change, any other Shared contact
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann @{ displayName = 'ZZ-Test One' })); $real = Human-Add 'A' (Ann @{ displayName = 'Real Client'; emailAddresses = @('real@c.com') })
$null = Invoke-ContactSync -Client $global:Client -Store $st -Live -OnlyNamePrefix 'ZZ-Test'
Check ((Count 'B') -eq 1 -and (Find-By 'B' 'ZZ-Test One') -and -not (Find-By 'B' 'Real Client') -and -not $global:Fake.A[$real]['_syncId']) 'prefix scope: real shared contacts untouched'

# 17. reconciliation report
New-Fake; $st = New-TestStore; [void](Human-Add 'A' (Ann)); [void](Sync $st -Live)
$rep = Get-ReconciliationReport -Client $global:Client -Store $st
Check ($rep.pass -and $rep.pairsMatching -eq 1) 'reconciliation: shared contact matches on both sides' ($rep | ConvertTo-Json -Compress -Depth 4)
Human-Edit 'B' (Find-By 'B' 'Ann Lee')['_id'] @{ jobTitle = 'Drifted' }
Check (-not (Get-ReconciliationReport -Client $global:Client -Store $st).pass) 'reconciliation: detects drift'

Write-Host "`n$script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
