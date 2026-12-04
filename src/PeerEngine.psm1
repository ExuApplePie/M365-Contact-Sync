# Peer-to-peer sync: each person runs this for THEIR OWN mailbox only.
#   publish : write my Shared contacts to  <exchange>\snapshot-<me>.json   (I am the only writer of that file)
#   import  : read the other person's     <exchange>\snapshot-<peer>.json  and apply it to MY mailbox
# The client passed in is single-mailbox, so this code CANNOT write to anyone else's mailbox. The other person's snapshot is the
# "virtual other side" of the same three-way merge used elsewhere (ContactMerge.psm1), against MY stored base for each pair.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1')
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')
Import-Module (Join-Path $PSScriptRoot 'SyncEngine.psm1')

function Get-Sha256([string]$Text) { $sha = [Security.Cryptography.SHA256]::Create(); ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))) -replace '-', '').ToLower() }
function Add-PAudit($Entry) { $Entry['ts'] = (Get-Date).ToUniversalTime().ToString('o'); $Entry['run'] = $script:PRun; [void]$script:PAudit.Add($Entry) }

# ---- snapshot file: {meta..., payload: "<json string>"} ; sha256 is over the payload string itself (robust to partial sync of the file)
# Order-independent digest so identical content never causes a spurious new generation
function Get-ContactDigest($C) { (@($C.Keys | Where-Object { $_ -notlike '_*' } | Sort-Object | ForEach-Object { $v = $C[$_]; "$_=" + $(if ($v -is [array]) { (@($v | ForEach-Object { "$_" } | Sort-Object) -join '|') } else { "$v" }) }) -join ';') }
function Get-SnapshotDigest($Contacts, $Unshared, $Deleted) { Get-Sha256 ((@($Contacts.Keys | Sort-Object | ForEach-Object { "$_>" + (Get-ContactDigest $Contacts[$_]) }) -join "`n") + "`nU:" + (@($Unshared | Sort-Object) -join ',') + "`nD:" + (@($Deleted.Keys | Sort-Object | ForEach-Object { "$_=$($Deleted[$_])" }) -join ',')) }

function New-SnapshotText([string]$Owner, [int]$Generation, $Contacts, $Unshared, $Deleted) {
  $payload = @{ contacts = $Contacts; unshared = @($Unshared); deleted = $Deleted } | ConvertTo-Json -Depth 20 -Compress
  @{ version = 1; owner = $Owner; generation = $Generation; generated = (Get-Date).ToUniversalTime().ToString('o')
     count = @($Contacts.Keys).Count; sha256 = (Get-Sha256 $payload); payload = $payload } | ConvertTo-Json -Depth 5
}
function Read-Snapshot([string]$Text, [string]$ExpectedOwner) {
  $o = $Text | ConvertFrom-Json
  if ($o.version -ne 1) { throw "unsupported snapshot version $($o.version)" }
  if ($o.owner -ne $ExpectedOwner) { throw "snapshot belongs to $($o.owner), expected $ExpectedOwner" }
  if ((Get-Sha256 ([string]$o.payload)) -ne $o.sha256) { throw 'snapshot checksum mismatch (file incomplete or altered; maybe still syncing)' }
  $p = ConvertTo-Hashtable ($o.payload | ConvertFrom-Json)
  if (-not $p.ContainsKey('contacts') -or $null -eq $p['contacts']) { $p['contacts'] = @{} }
  if (@($p['contacts'].Keys).Count -ne [int]$o.count) { throw 'snapshot count mismatch' }
  $del = if ($p.ContainsKey('deleted') -and $p['deleted']) { $p['deleted'] } else { @{} }
  @{ Generation = [int]$o.generation; Contacts = $p['contacts']; Unshared = @($p['unshared'] | Where-Object { $_ }); Deleted = $del; Hash = $o.sha256 }
}

# The base may only advance for fields BOTH sides now agree on. Where I am ahead of the other person's last published copy, the old base stays,
# so their later edit to the same field is still seen as a conflict and my change is never silently dropped.
function Get-AdjustedBase($Merged, $OldBase, $Peer) {
  $b = Remove-Meta $Merged
  foreach ($f in @(Get-ChangedFields $Merged $Peer)) { if ($OldBase -and $OldBase.ContainsKey($f)) { $b[$f] = $OldBase[$f] } else { [void]$b.Remove($f) } }
  $b
}

function Invoke-PeerSync {
  param(
    [Parameter(Mandatory)]$Client,      # single-mailbox client: side 'A' = MY mailbox. Nothing else is reachable.
    [Parameter(Mandatory)]$Store,       # my private data folder (state, backups, audit, control.json)
    [Parameter(Mandatory)]$Exchange,    # shared folder (store-shaped): I write snapshot-<Me>.json, read snapshot-<Peer>.json
    [Parameter(Mandatory)][string]$Me, [Parameter(Mandatory)][string]$Peer,
    [switch]$Live, [int]$MaxWrites = 50, [string]$RunId = ([guid]::NewGuid().ToString('n').Substring(0, 8))
  )
  $script:PRun = $RunId; $script:PAudit = New-Object System.Collections.ArrayList
  $summary = @{ RunId = $RunId; Mode = 'dry-run'; Status = 'ok'; Writes = 0; Planned = 0; Conflicts = 0; Review = 0; Published = $false; PeerGeneration = $null }

  $control = Get-StoreJson $Store 'control.json'
  if ($control -and $control.ContainsKey('enabled') -and -not $control['enabled']) { $summary.Status = 'disabled'; return $summary }
  $liveOk = $Live -and $control -and $control.ContainsKey('dryRun') -and ($control['dryRun'] -eq $false)
  if ($Live -and -not $liveOk) { Add-PAudit @{ action = 'live-requested-but-control.json-not-armed:running-dry' } }
  $dry = -not $liveOk; $summary.Mode = if ($dry) { 'dry-run' } else { 'live' }
  if (-not (& $Store.Lock 'run.lock' 30)) { $summary.Status = 'locked'; return $summary }
  try {
    $state = Get-StoreJson $Store 'state.json'
    if (-not $state) { $state = @{} }
    foreach ($k in 'pairs', 'review') { if (-not $state.ContainsKey($k) -or $null -eq $state[$k]) { $state[$k] = @{} } }
    if (-not $state.ContainsKey('published') -or $null -eq $state['published']) { $state['published'] = @{ sids = @(); hash = ''; generation = 0; unshared = @{}; deleted = @{} } }
    $pub = $state['published']; if ($null -eq $pub['unshared']) { $pub['unshared'] = @{} }; if (-not $pub.ContainsKey('deleted') -or $null -eq $pub['deleted']) { $pub['deleted'] = @{} }

    Write-Host '>> Reading your contacts from Outlook...' -ForegroundColor Cyan
    $listed = & $Client.ListAll 'A'; $own = @($listed)
    Write-Host "   Found $($own.Count) contact(s) in your Contacts folder."
    $mine = @{}                                      # sid -> my item
    foreach ($it in $own) {
      $sid = $it['_syncId']; if (-not $sid) { continue }
      if ($mine.ContainsKey($sid)) { Add-PAudit @{ action = 'duplicate-syncid:kept-oldest'; sid = $sid }; if ($it['_created'] -lt $mine[$sid]['_created']) { $mine[$sid] = $it }; continue }
      $mine[$sid] = $it
    }

    # ---- peer snapshot (never trusted blindly)
    $peerSnap = $null
    Write-Host ">> Reading $Peer's shared file from the exchange location..." -ForegroundColor Cyan
    $text = & $Exchange.GetText "snapshot-$Peer.json"
    if (-not $text) { Add-PAudit @{ action = 'peer-snapshot-missing' }; Write-Host '   No file from your colleague yet (they have not published).' }
    else {
      try { $peerSnap = Read-Snapshot $text $Peer; $summary.PeerGeneration = $peerSnap.Generation }
      catch { Add-PAudit @{ action = "peer-snapshot-REJECTED:$($_.Exception.Message)" }; $summary.Status = 'peer-snapshot-invalid' }
    }

    # ---- decide which sids to look at; handle new/unlinked contacts
    $review = @{}
    $unlinkedOwn = @($own | Where-Object { -not $_['_syncId'] -and (Test-Shared $_) })
    if ($peerSnap) {
      foreach ($sid in @($peerSnap.Contacts.Keys)) {
        if ($mine.ContainsKey($sid) -or $state.pairs.ContainsKey($sid)) { continue }
        $pk = @(Get-MatchKeys $peerSnap.Contacts[$sid])
        $hit = @($own | Where-Object { -not $_['_syncId'] -and @(@(Get-MatchKeys $_) | Where-Object { $pk -contains $_ }).Count -gt 0 })
        $hitShared = @($hit | Where-Object { Test-Shared $_ })
        if ($hit.Count -eq 0) { continue }                                           # genuinely new to me: will be created
        if ($hit.Count -eq 1 -and $hitShared.Count -eq 1) { $mine[$sid] = $hit[0]; $unlinkedOwn = @($unlinkedOwn | Where-Object { $_['_id'] -ne $hit[0]['_id'] }); Add-PAudit @{ action = 'adopt-existing-pair'; sid = $sid }; continue }
        $review[$sid] = 'possible-duplicate'; Add-PAudit @{ action = 'possible-duplicate:needs-human'; sid = $sid; matches = $hit.Count }
      }
    }
    foreach ($it in $unlinkedOwn) { $mine[[guid]::NewGuid().ToString()] = $it }       # my brand-new shares: get a sync ID, published below
    $summary.Review = $review.Count

    $sids = [ordered]@{}
    foreach ($k in $mine.Keys) { $sids[$k] = $true }
    foreach ($k in $state.pairs.Keys) { $sids[$k] = $true }
    if ($peerSnap) { foreach ($k in $peerSnap.Contacts.Keys) { if (-not $review.ContainsKey($k)) { $sids[$k] = $true } } }

    Write-Host '>> Working out what needs to change in YOUR mailbox...' -ForegroundColor Cyan
    # ---- plan (my mailbox only)
    $plans = @()
    foreach ($sid in @($sids.Keys)) {
      $pair = if ($state.pairs.ContainsKey($sid)) { $state.pairs[$sid] } else { $null }
      $base = if ($pair -and $pair['base']) { $pair['base'] } else { $null }
      $tomb = [bool]($pair -and $pair['tomb'])
      $me_ = if ($mine.ContainsKey($sid)) { $mine[$sid] } else { $null }
      $other = $null
      if ($peerSnap) {
        if ($peerSnap.Contacts.ContainsKey($sid)) { $other = $peerSnap.Contacts[$sid] }
        elseif ($peerSnap.Unshared -contains $sid -and $me_) { $other = Copy-Contact $me_; $other['categories'] = @(@($other['categories']) | Where-Object { "$_" -ne 'Shared' }) }   # peer unshared it
      }
      if (-not $peerSnap -and $base) { continue }                                     # no valid peer data: never infer a delete
      if ($me_ -and -not $base -and -not (Test-Shared $me_) -and $me_['_syncId']) {
        if (@($pub['sids']) -contains $sid) { $base = Remove-Meta $me_ }                  # I had published it, then untagged/privatised it: that is an unshare
        else { Add-PAudit @{ action = 'skip:untagged-with-syncid-and-no-link'; sid = $sid }; continue }
      }
      if ($peerSnap -and -not $base -and $me_ -and -not $peerSnap.Contacts.ContainsKey($sid) -and $peerSnap.Deleted.ContainsKey($sid)) {
        if ((Get-ContactDigest $me_) -eq [string]$peerSnap.Deleted[$sid]) { $base = Remove-Meta $me_ }    # they deleted it and I never changed it: follow the delete
        else { Add-PAudit @{ action = 'peer-deleted-but-i-edited:keeping'; sid = $sid } }                  # edit beats delete: stays pending and is re-published
      }
      $plan = New-Plan $sid $base @{ A = $me_; B = $other } $tomb
      $plan.Ops = @($plan.Ops | Where-Object { $_.Side -eq 'A' })                     # the peer's side is virtual: nothing there is ever written
      $plan.PendingNewShare = (-not $base -and -not $other)
      $plans += $plan
    }
    $summary.Planned = [int](($plans | ForEach-Object { @($_.Ops).Count } | Measure-Object -Sum).Sum)
    $realWrites = [int](($plans | ForEach-Object { @($_.Ops | Where-Object { $_.Kind -in 'create', 'delete' -or $_.Fields.Count }).Count } | Measure-Object -Sum).Sum)
    if ($summary.Planned -gt $MaxWrites) {
      Add-PAudit @{ action = 'ABORT:write-cap-exceeded'; planned = $summary.Planned; cap = $MaxWrites }; $summary.Status = 'aborted-write-cap'; return $summary
    }

    Write-Host "   $($summary.Planned) change(s) planned for your mailbox."
    # ---- backup: always before live writes; in dry-run at most every 12h
    $lastB = Get-StoreJson $Store 'backups/last.json'
    $needBackup = if ($dry) { (-not $lastB) -or (((Get-Date).ToUniversalTime() - [datetime]::Parse($lastB['ts']).ToUniversalTime()).TotalHours -ge 12) } else { $summary.Planned -gt 0 }
    if ($needBackup) {
      $raw = @($own | ForEach-Object { if ($_.ContainsKey('_raw') -and $_['_raw']) { $_['_raw'] } else { Remove-Meta $_ } })
      Set-StoreJson $Store "backups/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.json" $raw
      Set-StoreJson $Store 'backups/last.json' @{ ts = (Get-Date).ToUniversalTime().ToString('o'); run = $RunId }
    }

    # ---- execute
    $pi = 0; $ptotal = @($plans).Count
    foreach ($plan in $plans) {
      $pi++; if ($ptotal -gt 0) { Write-Progress -Activity $(if ($dry) { 'Checking what would change (nothing is being changed)' } else { 'Updating your contacts' }) -Status "$pi of $ptotal" -PercentComplete ([int](100 * $pi / $ptotal)) }
      $sid = $plan.Sid; $written = $null; $failed = $false
      for ($attempt = 0; $attempt -lt 3; $attempt++) {
        try {
          $written = @{ A = $null }
          foreach ($op in $plan.Ops) {
            Add-PAudit @{ action = $(if ($dry) { "dry-run:$($op.Kind)" } else { $op.Kind }); sid = $sid; fields = @($op.Fields); linked = [bool]$op.Linked; shared = [bool]$op.Shared }
            if (-not $dry) { $written['A'] = Invoke-Op $Client $op; $summary.Writes++ }
          }
          break
        } catch {
          if ($_.Exception.Message -like 'PRECONDITION*' -and $attempt -lt 2) {
            Add-PAudit @{ action = 'retry:etag-mismatch'; sid = $sid }
            $fresh = if ($plan.Cur['A']) { & $Client.Get 'A' $plan.Cur['A']['_id'] } else { $null }
            $p2 = New-Plan $sid $plan.Base @{ A = $fresh; B = $plan.Cur['B'] } $plan.Tomb
            $p2.Ops = @($p2.Ops | Where-Object { $_.Side -eq 'A' }); $p2.PendingNewShare = $plan.PendingNewShare; $plan = $p2; continue
          }
          Add-PAudit @{ action = "ERROR:$($_.Exception.Message)"; sid = $sid }; $summary.Status = 'errors'; $failed = $true; break
        }
      }
      if ($dry -or $failed) { continue }
      $r = $plan.Result
      foreach ($act in $r.Actions) { Add-PAudit @{ action = "decision:$act"; sid = $sid } }
      if ($r.Unlinked) { [void]$state.pairs.Remove($sid); $pub.unshared[$sid] = (Get-Date).ToUniversalTime().ToString('o'); continue }
      if (-not $r.A -and $plan.Base) { $pub.deleted[$sid] = @{ at = (Get-Date).ToUniversalTime().ToString('o'); digest = (Get-ContactDigest $plan.Base) } }
      elseif ($r.A) { [void]$pub.deleted.Remove($sid) }
      if ($plan.PendingNewShare) { continue }                                          # peer has not received it yet: no base, no inference
      $w = $written['A']; $c = $plan.Cur['A']
      $old = if ($state.pairs.ContainsKey($sid)) { $state.pairs[$sid] } else { $null }
      $peerPresent = [bool]$plan.Cur['B']
      if ($r.Tomb -and $peerPresent)      { $eBase = $plan.Base; $eTomb = $false }      # I deleted; the other person has not confirmed yet: stay linked
      elseif (-not $peerPresent)          { $eBase = if ($r.Tomb) { $null } else { $plan.Base }; $eTomb = [bool]$r.Tomb }   # they are gone / have not got it: do not advance
      else                                { $eBase = Get-AdjustedBase $r.Base $plan.Base $plan.Cur['B']; $eTomb = $false }
      $entry = @{ base = (Remove-Meta $eBase); tomb = $eTomb; conflicts = @(); id = ''; lastWritten = '' }
      if ($w) { $entry.id = $w['_id']; $entry.lastWritten = $w['_etag'] } elseif ($r.A -and $c) { $entry.id = $c['_id']; $entry.lastWritten = $(if ($old) { $old['lastWritten'] } else { '' }) }
      foreach ($f in $r.Conflicts) {
        $entry.conflicts += , @{ field = $f; mine = $(if ($c) { $c[$f] }); theirs = $(if ($plan.Cur['B']) { $plan.Cur['B'][$f] })
                                 modifiedMine = $(if ($c) { $c['_modified'] }); name = $(if ($c) { $c['displayName'] } else { $plan.Cur['B']['displayName'] }) }
      }
      $state.pairs[$sid] = $entry
    }
    Write-Progress -Activity 'Updating your contacts' -Completed
    if ($dry) {
      $kinds = @{}; foreach ($plan in $plans) { foreach ($op in $plan.Ops) { $kinds[$op.Kind] = 1 + [int]$kinds[$op.Kind] } }
      $wc = @(); foreach ($plan in $plans) { foreach ($f in $plan.Result.Conflicts) { $wc += , @{ name = $(if ($plan.Cur['A']) { $plan.Cur['A']['displayName'] } else { $plan.Cur['B']['displayName'] }); field = $f } } }
      Set-StoreJson $Store 'reports/dry-run-latest.json' @{ generated = (Get-Date).ToUniversalTime().ToString('o'); run = $RunId; wouldWriteToMyMailbox = $kinds; wouldConflict = $wc; needsReview = $review.Count; peerGeneration = $summary.PeerGeneration; wouldPublish = 'not in dry-run' }
    }

    # ---- conflicts report (file log)
    $open = @(); foreach ($sid in @($state.pairs.Keys)) { foreach ($cf in @($state.pairs[$sid]['conflicts'])) { if ($cf) { $open += , (@{ sid = $sid } + $cf) } } }
    $summary.Conflicts = $open.Count

    if (-not $dry) {
      Set-StoreJson $Store 'conflicts/open.json' @{ generated = (Get-Date).ToUniversalTime().ToString('o'); conflicts = $open }
      $md = "# Open contact conflicts ($($open.Count))`n`nEdit your copy (or ask your colleague to edit theirs) so both match; the entry disappears on the next run.`n"
      foreach ($c in $open) { $md += "`n- **$($c.name)** field ``$($c.field)``: mine = $($c.mine | ConvertTo-Json -Compress) vs theirs = $($c.theirs | ConvertTo-Json -Compress)" }
      & $Store.PutText 'conflicts/open.md' $md

      Write-Host '>> Publishing your shared contacts for your colleague...' -ForegroundColor Cyan
    # ---- publish my snapshot (only if the run was healthy)
      if ($summary.Status -in 'ok', 'peer-snapshot-invalid') {
        $finalList = & $Client.ListAll 'A'
        $contacts = @{}
        foreach ($it in @($finalList)) { if ($it['_syncId'] -and (Test-Shared $it)) { $contacts[$it['_syncId']] = Remove-Meta $it } }
        foreach ($k in @($pub.unshared.Keys)) { if (((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.unshared[$k]).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.unshared.Remove($k) } }
        foreach ($k in @($pub.deleted.Keys)) { if (((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.deleted[$k]['at']).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.deleted.Remove($k) } }
        $delMap = @{}; foreach ($k in $pub.deleted.Keys) { $delMap[$k] = [string]$pub.deleted[$k]['digest'] }
        $vanished = @(@($pub.sids) | Where-Object { $_ -and -not $contacts.ContainsKey($_) -and -not $pub.unshared.ContainsKey($_) })
        if ($vanished.Count -gt $MaxWrites) {
          Add-PAudit @{ action = 'ABORT-PUBLISH:too-many-contacts-vanished'; count = $vanished.Count; cap = $MaxWrites }; $summary.Status = 'aborted-snapshot-shrink'
        } else {
          $h = Get-SnapshotDigest $contacts @($pub.unshared.Keys) $delMap
          if ($h -ne $pub['hash']) {
            $pub['generation'] = [int]$pub['generation'] + 1
            & $Exchange.PutText "snapshot-$Me.json" (New-SnapshotText $Me $pub['generation'] $contacts @($pub.unshared.Keys | Sort-Object) $delMap)
            $pub['hash'] = $h; $summary.Published = $true; Add-PAudit @{ action = 'published-snapshot'; generation = $pub['generation']; count = @($contacts.Keys).Count }
          }
          $pub['sids'] = @($contacts.Keys)
        }
      }
      $state['review'] = $review; $state['published'] = $pub
      Set-StoreJson $Store 'state.json' $state
    }
    return $summary
  }
  finally {
    if (@($script:PAudit | Where-Object { $_.action -ne 'no-changes' }).Count) {
      & $Store.PutText "audit/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.jsonl" ((@($script:PAudit | ForEach-Object { $_ | ConvertTo-Json -Compress -Depth 5 }) -join "`n") + "`n")
    }
    & $Store.Unlock 'run.lock'
  }
}

# Read-only: do my shared contacts match what the other person last published (and vice versa)?
function Get-PeerReconciliation {
  param([Parameter(Mandatory)]$Client, [Parameter(Mandatory)]$Exchange, [Parameter(Mandatory)][string]$Peer, $Store = $null)
  $listed = & $Client.ListAll 'A'; $own = @($listed)
  $text = & $Exchange.GetText "snapshot-$Peer.json"
  if (-not $text) { return @{ pass = $false; problem = "no snapshot from $Peer yet" } }
  $snap = Read-Snapshot $text $Peer
  $mine = @{}; foreach ($it in $own) { if ($it['_syncId'] -and (Test-Shared $it)) { $mine[$it['_syncId']] = $it } }
  $rows = @()
  foreach ($sid in $snap.Contacts.Keys) {
    if (-not $mine.ContainsKey($sid)) { $rows += @{ sid = $sid; problem = 'in their snapshot, missing from my mailbox' }; continue }
    $d = @(Get-ChangedFields $mine[$sid] $snap.Contacts[$sid]); if ($d.Count) { $rows += @{ sid = $sid; problem = 'fields differ'; fields = $d } }
  }
  foreach ($sid in $mine.Keys) { if (-not $snap.Contacts.ContainsKey($sid) -and -not ($snap.Unshared -contains $sid)) { $rows += @{ sid = $sid; problem = 'in my mailbox, not (yet) in their snapshot' } } }
  $rep = @{ generated = (Get-Date).ToUniversalTime().ToString('o'); peerGeneration = $snap.Generation; sharedContacts = $mine.Count; mismatches = $rows; pass = ($rows.Count -eq 0)
            note = 'As of the other person''s last published snapshot. A mismatch can simply mean they have not run the sync since your last change.' }
  if ($Store) { Set-StoreJson $Store 'reports/reconciliation.json' $rep }
  $rep
}

Export-ModuleMember -Function Invoke-PeerSync, Get-PeerReconciliation
