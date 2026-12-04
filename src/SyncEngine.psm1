# Orchestrates one sync run against an abstract $Client (real Graph or a test fake) and a $Store.
# Pure decisions come from ContactMerge.psm1; this module does: gating, backup, change detection, planning, safe execution, state, logs.
# PowerShell variables are case-insensitive: sides are 'A'/'B' strings and per-side variables get distinct names ($curA / $curB are NOT used; use $cur['A']).
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'Store.psm1') -Force

function Get-Other([string]$Side) { if ($Side -eq 'A') { 'B' } else { 'A' } }
function Get-Hash([string]$Text) { $sha = [Security.Cryptography.SHA256]::Create(); ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))) -replace '-', '').Substring(0, 12).ToLower() }
function Remove-Meta($Contact) { if (-not $Contact) { return $null }; $c = @{}; foreach ($k in $Contact.Keys) { if ($k -notlike '_*') { $c[$k] = $Contact[$k] } }; $c }
function Add-Audit($Entry) { $Entry['ts'] = (Get-Date).ToUniversalTime().ToString('o'); $Entry['run'] = $script:RunId; [void]$script:Audit.Add($Entry) }

function New-Op([hashtable]$Props) {
  $op = @{ Kind = ''; Side = ''; Id = ''; Etag = ''; Contact = $null; Fields = @(); Desired = $null; Sid = ''; Stamp = $false; Linked = $false; Shared = $false }
  foreach ($k in $Props.Keys) { $op[$k] = $Props[$k] }; $op
}

function New-Plan($Sid, $Base, $Cur, [bool]$Tomb) {
  $r = Invoke-SyncPair $Base $Cur['A'] $Cur['B'] $Tomb
  $ops = @()
  $desired = if ($r.Unlinked) { '' } else { $Sid }
  foreach ($side in 'A', 'B') {
    $c = $Cur[$side]; $n = $r[$side]
    if (-not $c -and -not $n) { continue }
    if ($c -and -not $n) { $ops += New-Op @{ Kind = 'delete'; Side = $side; Id = $c['_id']; Sid = $Sid; Linked = ($c['_syncId'] -eq $Sid); Shared = (Test-Shared $c) }; continue }
    if (-not $c -and $n) { $ops += New-Op @{ Kind = 'create'; Side = $side; Contact = $n; Sid = $desired }; continue }
    $fields = @(Get-ChangedFields $c $n)
    $stamp = ($c['_syncId'] -ne $desired)
    if ($fields.Count -or $stamp) {
      $ops += New-Op @{ Kind = 'patch'; Side = $side; Id = $c['_id']; Etag = $c['_etag']; Contact = $n; Fields = $fields; Desired = $desired; Sid = $Sid
                 Stamp = $stamp; Linked = ($c['_syncId'] -eq $Sid); Shared = (Test-Shared $c) }
    }
  }
  @{ Sid = $Sid; Base = $Base; Cur = $Cur; Tomb = $Tomb; Result = $r; Ops = $ops }
}

function Invoke-Op($Client, $Op) {
  # Hard guard: never write to a contact that is neither linked nor Shared-tagged (untagged contacts stay untouched).
  if ($Op.Kind -in 'patch', 'delete' -and -not ($Op.Linked -or $Op.Shared)) { throw "REFUSED: $($Op.Kind) on an untagged, unlinked contact ($($Op.Sid))" }
  switch ($Op.Kind) {
    'create' { & $Client.Create $Op.Side $Op.Contact $Op.Sid }
    'patch'  { & $Client.Patch $Op.Side $Op.Id $Op.Contact $Op.Fields $Op.Etag $Op.Desired }
    'delete' { & $Client.Delete $Op.Side $Op.Id; $null }
  }
}

function Get-FreshCur($Client, $Pair, $Sid) {
  $cur = @{}
  foreach ($side in 'A', 'B') { $id = $null; if ($Pair -and $Pair.ContainsKey($side) -and $Pair[$side]) { $id = $Pair[$side]['id'] }; $cur[$side] = if ($id) { & $Client.Get $side $id } else { $null } }
  $cur
}

function Invoke-ContactSync {
  param(
    [Parameter(Mandatory)]$Client, [Parameter(Mandatory)]$Store,
    [switch]$Live, [int]$MaxWrites = 50, [switch]$EmailConflicts, [string]$OnlyNamePrefix = '', [string]$RunId = ([guid]::NewGuid().ToString('n').Substring(0, 8))
  )
  $script:RunId = $RunId; $script:Audit = New-Object System.Collections.ArrayList
  $summary = @{ RunId = $RunId; Mode = 'dry-run'; Status = 'ok'; Writes = 0; Planned = 0; Conflicts = 0; Review = 0 }

  # --- gates: kill switch + two-key arming + run lock
  $control = Get-StoreJson $Store 'control.json'
  if ($control -and $control.ContainsKey('enabled') -and -not $control['enabled']) { $summary.Status = 'disabled'; return $summary }
  $liveOk = $Live -and $control -and $control.ContainsKey('dryRun') -and ($control['dryRun'] -eq $false)
  if ($Live -and -not $liveOk) { Add-Audit @{ action = 'live-requested-but-control.json-not-armed:running-dry' } }
  $dry = -not $liveOk; $summary.Mode = if ($dry) { 'dry-run' } else { 'live' }
  if (-not (& $Store.Lock 'run.lock' 30)) { $summary.Status = 'locked'; return $summary }
  try {
    $state = Get-StoreJson $Store 'state.json'
    if (-not $state) { $state = @{ pairs = @{}; delta = @{ A = $null; B = $null }; review = @{}; lastConflictHash = '' } }
    foreach ($k in 'pairs', 'review') { if (-not $state.ContainsKey($k) -or $null -eq $state[$k]) { $state[$k] = @{} } }
    if (-not $state.ContainsKey('delta') -or $null -eq $state['delta']) { $state['delta'] = @{ A = $null; B = $null } }

    # --- change detection (ids only)
    $delta = @{}; $anyChange = $false
    foreach ($side in 'A', 'B') {
      $delta[$side] = & $Client.Delta $side $state.delta[$side]
      if (@($delta[$side].Changed).Count -or @($delta[$side].Removed).Count) { $anyChange = $true }
    }
    if ($state.review.Count) { $anyChange = $true }
    if (-not $anyChange) { Add-Audit @{ action = 'no-changes' } }

    $touched = [ordered]@{}; $items = @{ A = @(); B = @() }; $bySync = @{ A = @{}; B = @{} }; $byId = @{ A = @{}; B = @{} }
    if ($anyChange) {
      # --- full list: needed for the backup, for lookups and for duplicate/adoption checks
      $ts = (Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss')
      # live runs always back up first; dry-runs (which never advance the delta link) back up at most every 12 hours
      $lastBackup = Get-StoreJson $Store 'backups/last.json'
      $takeBackup = (-not $dry) -or (-not $lastBackup) -or (((Get-Date).ToUniversalTime() - [datetime]::Parse($lastBackup['ts']).ToUniversalTime()).TotalHours -ge 12)
      foreach ($side in 'A', 'B') {
        $listed = & $Client.ListAll $side; $items[$side] = @($listed)
        $raw = @($items[$side] | ForEach-Object { if ($_.ContainsKey('_raw') -and $_['_raw']) { $_['_raw'] } else { Remove-Meta $_ } })
        # scope limiter (used by the end-to-end test): everything not matching the prefix is invisible to the engine, but still backed up
        if ($OnlyNamePrefix) { $items[$side] = @($items[$side] | Where-Object { "$($_['displayName'])" -like "$OnlyNamePrefix*" }) }
        if ($takeBackup) { Set-StoreJson $Store "backups/$ts-$RunId/$side.json" $raw }
        foreach ($it in $items[$side]) {
          $byId[$side][$it['_id']] = $it
          if ($it['_syncId']) { if (-not $bySync[$side].ContainsKey($it['_syncId'])) { $bySync[$side][$it['_syncId']] = @() }; $bySync[$side][$it['_syncId']] += , $it }
        }
      }
      if ($takeBackup) { Set-StoreJson $Store 'backups/last.json' @{ ts = (Get-Date).ToUniversalTime().ToString('o'); run = $RunId } }
      # duplicate SyncIds in one mailbox: keep the oldest, never delete the others, report
      foreach ($side in 'A', 'B') {
        foreach ($sid in @($bySync[$side].Keys)) {
          $list = @($bySync[$side][$sid])
          if ($list.Count -gt 1) {
            $keep = @($list | Sort-Object { $_['_created'] })[0]
            Add-Audit @{ action = 'duplicate-syncid:kept-oldest'; side = $side; sid = $sid; count = $list.Count }
            $bySync[$side][$sid] = @($keep)
          }
        }
      }

      # --- which pairs / contacts need attention
      $unlinked = New-Object System.Collections.ArrayList
      $candidateIds = @{ A = New-Object System.Collections.ArrayList; B = New-Object System.Collections.ArrayList }
      foreach ($side in 'A', 'B') {
        foreach ($id in @($delta[$side].Changed)) { [void]$candidateIds[$side].Add($id) }
        foreach ($rk in @($state.review.Keys)) { $parts = $rk -split ':', 2; if ($parts[0] -eq $side) { [void]$candidateIds[$side].Add($parts[1]) } }
        foreach ($id in $candidateIds[$side] | Select-Object -Unique) {
          $it = $byId[$side][$id]
          if (-not $it) { continue }
          if ($it['_syncId']) {
            $pr = if ($state.pairs.ContainsKey($it['_syncId'])) { $state.pairs[$it['_syncId']] } else { $null }
            if ($pr -and $pr[$side] -and (Test-IsEcho $it['_etag'] $pr[$side]['lastWritten'])) { continue }   # our own write coming back
            $touched[$it['_syncId']] = $true
          } elseif (Test-Shared $it) { [void]$unlinked.Add(@{ Side = $side; Item = $it }) }
        }
        foreach ($id in @($delta[$side].Removed)) {
          foreach ($sid in @($state.pairs.Keys)) { $pr = $state.pairs[$sid]; if ($pr[$side] -and $pr[$side]['id'] -eq $id) { $touched[$sid] = $true } }
        }
      }
      # a tombstoned/known pair whose counterpart vanished without a delta entry is still caught by the removed list above
      $newReview = @{}
      $consumed = @{}
      foreach ($u in $unlinked) {
        $side = $u.Side; $it = $u.Item; $other = Get-Other $side
        if ($consumed.ContainsKey("${side}:$($it['_id'])")) { continue }
        $myKeys = @(Get-MatchKeys $it)
        $cands = @($items[$other] | Where-Object { -not $_['_syncId'] -and $_['_id'] -and @(@(Get-MatchKeys $_) | Where-Object { $myKeys -contains $_ }).Count -gt 0 })
        $sid = [guid]::NewGuid().ToString()
        if ($cands.Count -eq 0) {
          $it['_syncId'] = ''; $bySync[$side][$sid] = @($it); $touched[$sid] = $true
        } elseif ($cands.Count -eq 1 -and (Test-Shared $cands[0])) {
          $m = $cands[0]; $consumed["${other}:$($m['_id'])"] = $true
          $bySync[$side][$sid] = @($it); $bySync[$other][$sid] = @($m); $touched[$sid] = $true
          Add-Audit @{ action = 'adopt-existing-pair'; sid = $sid }
        } else {
          $newReview["${side}:$($it['_id'])"] = 'possible-duplicate'
          Add-Audit @{ action = 'possible-duplicate:needs-human'; side = $side; matches = $cands.Count }
        }
      }
      $state.review = $newReview; $summary.Review = $newReview.Count
    }

    # --- plan every pair BEFORE any write
    $plans = @()
    foreach ($sid in @($touched.Keys)) {
      $pair = if ($state.pairs.ContainsKey($sid)) { $state.pairs[$sid] } else { $null }
      $base = if ($pair -and $pair['base']) { $pair['base'] } else { $null }
      $tomb = [bool]($pair -and $pair['tomb'])
      $cur = @{}
      foreach ($side in 'A', 'B') { $cur[$side] = if ($bySync[$side].ContainsKey($sid)) { @($bySync[$side][$sid])[0] } else { $null } }
      $plans += New-Plan $sid $base $cur $tomb
    }
    $summary.Planned = [int](($plans | ForEach-Object { @($_.Ops).Count } | Measure-Object -Sum).Sum)
    if ($summary.Planned -gt $MaxWrites) {
      Add-Audit @{ action = 'ABORT:write-cap-exceeded'; planned = $summary.Planned; cap = $MaxWrites }
      $summary.Status = 'aborted-write-cap'; return $summary
    }

    # --- execute (or just log, in dry-run)
    foreach ($plan in $plans) {
      $sid = $plan.Sid
      for ($attempt = 0; $attempt -lt 3; $attempt++) {
        try {
          $written = @{ A = $null; B = $null }
          foreach ($op in $plan.Ops) {
            Add-Audit @{ action = $(if ($dry) { "dry-run:$($op.Kind)" } else { $op.Kind }); sid = $sid; side = $op.Side; fields = @($op.Fields); linked = [bool]$op.Linked; shared = [bool]$op.Shared }
            if (-not $dry) { $written[$op.Side] = Invoke-Op $Client $op; $summary.Writes++ }
          }
          break
        } catch {
          if ($_.Exception.Message -like 'PRECONDITION*' -and $attempt -lt 2) {
            Add-Audit @{ action = 'retry:etag-mismatch'; sid = $sid }
            $pair = if ($state.pairs.ContainsKey($sid)) { $state.pairs[$sid] } else { $null }
            $cur = Get-FreshCur $Client $pair $sid
            foreach ($side in 'A', 'B') { if (-not $cur[$side]) { $cur[$side] = $plan.Cur[$side] } }
            $plan = New-Plan $sid $plan.Base $cur $plan.Tomb; continue
          }
          Add-Audit @{ action = "ERROR:$($_.Exception.Message)"; sid = $sid }; $summary.Status = 'errors'; $written = $null; break
        }
      }
      if ($dry -or $null -eq $written) { continue }

      # --- record the new truth for this pair
      $r = $plan.Result
      foreach ($act in $r.Actions) { Add-Audit @{ action = "decision:$act"; sid = $sid } }
      if ($r.Unlinked) { $state.pairs.Remove($sid); continue }
      $entry = @{ base = (Remove-Meta $r.Base); tomb = [bool]$r.Tomb; conflicts = @(); A = $null; B = $null }
      foreach ($side in 'A', 'B') {
        $w = $written[$side]; $c = $plan.Cur[$side]; $old = if ($state.pairs.ContainsKey($sid) -and $state.pairs[$sid][$side]) { $state.pairs[$sid][$side] } else { $null }
        if ($w) { $entry[$side] = @{ id = $w['_id']; lastWritten = $w['_etag'] }
        } elseif ($r[$side] -and $c) { $entry[$side] = @{ id = $c['_id']; lastWritten = $(if ($old) { $old['lastWritten'] } else { '' }) } }
      }
      foreach ($f in $r.Conflicts) {
        $va = if ($plan.Cur['A']) { $plan.Cur['A'][$f] } else { $null }; $vb = if ($plan.Cur['B']) { $plan.Cur['B'][$f] } else { $null }
        $entry.conflicts += , @{ field = $f; A = $va; B = $vb
          modifiedA = $(if ($plan.Cur['A']) { $plan.Cur['A']['_modified'] }); modifiedB = $(if ($plan.Cur['B']) { $plan.Cur['B']['_modified'] })
          name = $(if ($plan.Cur['A']) { $plan.Cur['A']['displayName'] } else { $plan.Cur['B']['displayName'] }) }
      }
      $state.pairs[$sid] = $entry
    }
    if ($dry) {
      # dry-run: show the conflicts the plans WOULD record, but persist nothing about state
      foreach ($plan in $plans) { foreach ($f in $plan.Result.Conflicts) { Add-Audit @{ action = "dry-run:conflict:$f"; sid = $plan.Sid } } }
      $kinds = @{}; foreach ($plan in $plans) { foreach ($op in $plan.Ops) { $kinds[$op.Kind] = 1 + [int]$kinds[$op.Kind] } }
      $wouldConflict = @(); foreach ($plan in $plans) { foreach ($f in $plan.Result.Conflicts) { $nm = if ($plan.Cur['A']) { $plan.Cur['A']['displayName'] } else { $plan.Cur['B']['displayName'] }; $wouldConflict += , @{ name = $nm; field = $f } } }
      Set-StoreJson $Store 'reports/dry-run-latest.json' @{ generated = (Get-Date).ToUniversalTime().ToString('o'); run = $RunId; wouldWrite = $kinds; wouldConflict = $wouldConflict; needsReview = $summary.Review; changesDetected = $anyChange }
    }

    # --- conflict report (file log is the system of record)
    $open = @(); foreach ($sid in @($state.pairs.Keys)) { foreach ($cf in @($state.pairs[$sid]['conflicts'])) { if ($cf) { $open += , (@{ sid = $sid } + $cf) } } }
    $summary.Conflicts = $open.Count
    if (-not $dry) {
      Set-StoreJson $Store 'conflicts/open.json' @{ generated = (Get-Date).ToUniversalTime().ToString('o'); conflicts = $open }
      $md = "# Open contact conflicts ($($open.Count))`n`nEdit either copy so both match; the entry disappears on the next run.`n"
      foreach ($c in $open) { $md += "`n- **$($c.name)** field ``$($c.field)``: A = $($c.A | ConvertTo-Json -Compress) vs B = $($c.B | ConvertTo-Json -Compress) (A edited $($c.modifiedA), B edited $($c.modifiedB))" }
      & $Store.PutText 'conflicts/open.md' $md
      $h = Get-Hash (($open | ForEach-Object { "$($_.sid)|$($_.field)|$($_.A | ConvertTo-Json -Compress)|$($_.B | ConvertTo-Json -Compress)" } | Sort-Object) -join ';')
      if ($EmailConflicts -and $open.Count -and $h -ne $state.lastConflictHash) {
        foreach ($side in 'A', 'B') { & $Client.SendMail $side "Contact sync: $($open.Count) open conflict(s)" $md }
        Add-Audit @{ action = 'emailed-conflict-report'; count = $open.Count }
      }
      $state.lastConflictHash = $h

      # --- commit state + delta links only after a fully successful live run
      if ($summary.Status -eq 'ok') { foreach ($side in 'A', 'B') { if ($delta[$side].Link) { $state.delta[$side] = $delta[$side].Link } } }
      Set-StoreJson $Store 'state.json' $state
    }
    return $summary
  }
  finally {
    $lines = @($script:Audit | ForEach-Object { $_ | ConvertTo-Json -Compress -Depth 5 }) -join "`n"
    if (@($script:Audit | Where-Object { $_.action -ne 'no-changes' }).Count) { & $Store.PutText "audit/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.jsonl" ($lines + "`n") }
    & $Store.Unlock 'run.lock'
  }
}

# Read-only. Proves: every linked, non-tombstoned pair matches (except open conflicts); no Shared contact is orphaned/unlinked.
function Get-ReconciliationReport {
  param([Parameter(Mandatory)]$Client, [Parameter(Mandatory)]$Store)
  $state = Get-StoreJson $Store 'state.json'
  $listA = & $Client.ListAll 'A'; $listB = & $Client.ListAll 'B'; $all = @{ A = @($listA); B = @($listB) }
  $bySid = @{ A = @{}; B = @{} }
  foreach ($side in 'A', 'B') { foreach ($it in $all[$side]) { if ($it['_syncId']) { $bySid[$side][$it['_syncId']] = $it } } }
  $rows = @(); $ok = 0; $tomb = 0
  $pairs = if ($state -and $state.ContainsKey('pairs')) { $state['pairs'] } else { @{} }
  foreach ($sid in @($pairs.Keys)) {
    $p = $pairs[$sid]
    if ($p['tomb']) { $tomb++; if ($bySid.A.ContainsKey($sid) -or $bySid.B.ContainsKey($sid)) { $rows += @{ sid = $sid; problem = 'tombstoned but still present' } }; continue }
    $x = $bySid.A[$sid]; $y = $bySid.B[$sid]
    if (-not $x -or -not $y) { $rows += @{ sid = $sid; problem = 'missing counterpart' }; continue }
    $skip = @($p['conflicts'] | Where-Object { $_ } | ForEach-Object { $_['field'] })
    $diff = @(Get-ChangedFields $x $y | Where-Object { $_ -notin $skip })
    if ($diff.Count) { $rows += @{ sid = $sid; problem = 'fields differ'; fields = $diff } } else { $ok++ }
  }
  $orphans = @(); foreach ($side in 'A', 'B') { foreach ($it in $all[$side]) { if ((Test-Shared $it) -and -not $it['_syncId']) { $orphans += @{ side = $side; id = $it['_id'] } } } }
  $report = @{ generated = (Get-Date).ToUniversalTime().ToString('o'); pairsMatching = $ok; tombstoned = $tomb; mismatches = $rows; sharedButUnlinked = $orphans
               openConflicts = @($pairs.Values | ForEach-Object { @($_['conflicts']) } | Where-Object { $_ }).Count
               pass = (($rows.Count -eq 0) -and ($orphans.Count -eq 0)) }
  Set-StoreJson $Store 'reports/reconciliation.json' $report
  $report
}

Export-ModuleMember -Function Invoke-ContactSync, Get-ReconciliationReport, New-Plan, Invoke-Op, Remove-Meta, New-Op
