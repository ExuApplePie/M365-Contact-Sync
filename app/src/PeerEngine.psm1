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

$script:AutoFields = @('fileAs')   # filled in by Exchange itself

# ---- human-readable log helpers
$script:FieldLabels = @{ displayName = 'Name'; givenName = 'First name'; middleName = 'Middle name'; surname = 'Last name'; nickName = 'Nickname'; title = 'Title'
  generation = 'Suffix'; fileAs = 'File as'; companyName = 'Company'; jobTitle = 'Job title'; department = 'Department'; officeLocation = 'Office'
  profession = 'Profession'; manager = 'Manager'; assistantName = 'Assistant'; spouseName = 'Spouse'; mobilePhone = 'Mobile phone'
  businessHomePage = 'Web page'; personalNotes = 'Notes'; emailAddresses = 'Email addresses'; imAddresses = 'IM addresses'
  businessPhones = 'Business phones'; homePhones = 'Home phones'; categories = 'Categories'; businessAddress = 'Business address'
  homeAddress = 'Home address'; otherAddress = 'Other address'; birthday = 'Birthday' }
function Format-FieldLabel([string]$F) { if ($script:FieldLabels.ContainsKey($F)) { $script:FieldLabels[$F] } else { $F } }
function Format-FieldValue([string]$F, $V) {
  if ($null -eq $V -or "$V" -eq '' -or ($V -is [array] -and @($V).Count -eq 0)) { return '(empty)' }
  if ($V -is [array]) { return ((@($V) | ForEach-Object { "$_" }) -join '; ') }
  if ($F -like '*Address' -and $F -notin 'emailAddresses', 'imAddresses') {
    try { $o = "$V" | ConvertFrom-Json; $parts = @('street', 'city', 'state', 'postalCode', 'countryOrRegion' | ForEach-Object { if ($o.PSObject.Properties[$_]) { [string]$o.$_ } } | Where-Object { $_ }); if ($parts.Count) { return ($parts -join ', ') } } catch {}
  }
  "$V"
}
function Get-ContactName($C) { if ($C -and $C.ContainsKey('displayName') -and $C['displayName']) { [string]$C['displayName'] } elseif ($C -and $C.ContainsKey('emailAddresses') -and @($C['emailAddresses']).Count) { [string]@($C['emailAddresses'])[0] } else { '(no name)' } }
function Add-ChangeLines($Lines, $Plan, [bool]$Dry, [string]$Peer) {
  $cur = $Plan.Cur['A']
  $v = @{ create = $(if ($Dry) { 'WOULD CREATE' } else { 'CREATED' }); edit = $(if ($Dry) { 'WOULD EDIT' } else { 'EDITED' }); delete = $(if ($Dry) { 'WOULD DELETE' } else { 'DELETED' }) }
  foreach ($op in $Plan.Ops) {
    $name = if ($op.Kind -eq 'create') { Get-ContactName $op.Contact } else { Get-ContactName $cur }
    switch ($op.Kind) {
      'create' {
        [void]$Lines.Add("  $($v.create) the contact `"$name`" in your Contacts. It is new: $Peer shared it with you.")
        foreach ($f in 'companyName', 'jobTitle', 'emailAddresses', 'mobilePhone', 'businessPhones') { if ($op.Contact.ContainsKey($f) -and @($op.Contact[$f]).Count -and "$(@($op.Contact[$f])[0])" -ne '') { [void]$Lines.Add("      $(Format-FieldLabel $f): $(Format-FieldValue $f $op.Contact[$f])") } }
      }
      'patch' {
        if (@($op.Fields).Count) {
          [void]$Lines.Add("  $($v.edit) the contact `"$name`" in your Contacts. $Peer changed it, so your copy was brought up to date:")
          foreach ($f in $op.Fields) { [void]$Lines.Add("      $(Format-FieldLabel $f): was `"$(Format-FieldValue $f $(if ($cur -and $cur.ContainsKey($f)) { $cur[$f] } else { $null }))`", now `"$(Format-FieldValue $f $(if ($op.Contact.ContainsKey($f)) { $op.Contact[$f] } else { $null }))`"") }
        } elseif (-not $Plan.Result.Unlinked) { [void]$Lines.Add("  LINKED the contact `"$name`" with $Peer's copy of it (no field was changed).") }
      }
      'delete' { [void]$Lines.Add("  $($v.delete) the contact `"$name`" from your Contacts. $Peer deleted it, so it was removed here too (it is in your Deleted Items).") }
    }
  }
  if ($Plan.Result.Unlinked) { [void]$Lines.Add("  STOPPED SHARING the contact `"$(Get-ContactName $(if ($cur) { $cur } else { $Plan.Cur['B'] }))`". Both copies are kept, but they are no longer linked.") }
}

# What my colleague will see change in MY shared contacts, compared with what I published last time.
function Get-SentLines($OldPublished, $NewContacts, $Unshared, [string]$Peer, [bool]$Dry, $PeerContacts = $null) {
  $L = New-Object System.Collections.ArrayList
  $old = if ($OldPublished) { $OldPublished } else { @{} }
  $w = if ($Dry) { 'WOULD ' } else { '' }
  foreach ($sid in @($NewContacts.Keys | Sort-Object { Get-ContactName $NewContacts[$_] })) {
    $n = $NewContacts[$sid]; $name = Get-ContactName $n
    if (-not $old.ContainsKey($sid)) {
      if ($PeerContacts -and $PeerContacts.ContainsKey($sid)) {
        # The contact came FROM the colleague: listing it in my shared file only confirms it arrived. It is not new to them.
        $d = @(Get-ChangedFields $PeerContacts[$sid] $n)
        if (-not $d.Count) { [void]$L.Add("  ${w}CONFIRM the contact `"$name`", which you received from $Peer. It is only listed in your shared file so they can see it arrived; nothing new is sent to them."); continue }
      }
      [void]$L.Add("  ${w}SHARE the contact `"$name`" (new). $Peer will get it the next time they sync."); continue
    }
    $f = @(Get-ChangedFields $old[$sid] $n)
    if ($f.Count) {
      [void]$L.Add("  ${w}EDIT the contact `"$name`" that you share. $Peer will see:")
      foreach ($x in $f) { [void]$L.Add("      $(Format-FieldLabel $x): was `"$(Format-FieldValue $x $(if ($old[$sid].ContainsKey($x)) { $old[$sid][$x] } else { $null }))`", now `"$(Format-FieldValue $x $(if ($n.ContainsKey($x)) { $n[$x] } else { $null }))`"") }
    }
  }
  foreach ($sid in @($old.Keys)) {
    if ($NewContacts.ContainsKey($sid)) { continue }
    $name = Get-ContactName $old[$sid]
    if (@($Unshared) -contains $sid) { [void]$L.Add("  ${w}STOP SHARING the contact `"$name`". $Peer keeps their copy, but it is no longer linked to yours.") }
    else { [void]$L.Add("  ${w}DELETE the contact `"$name`" for $Peer. You deleted it, so their copy will be deleted the next time they sync (unless they edited it since you last published).") }
  }
  $L
}

# ---- snapshot file: {meta..., payload: "<json string>"} ; sha256 is over the payload string itself (robust to partial sync of the file)
# Order-independent digest so identical content never causes a spurious new generation
function Get-ContactDigest($C) { (@($C.Keys | Where-Object { $_ -notlike '_*' } | Sort-Object | ForEach-Object { $v = $C[$_]; "$_=" + $(if ($v -is [array]) { (@($v | ForEach-Object { "$_" } | Sort-Object) -join '|') } else { "$v" }) }) -join ';') }
function Get-SnapshotDigest($Contacts, $Unshared, $Deleted, $Confirmed = $null) { Get-Sha256 ((@($(if ($Confirmed) { $Confirmed.Keys | Sort-Object | ForEach-Object { "C:$_=$($Confirmed[$_])" } })) -join "`n") + (@($Contacts.Keys | Sort-Object | ForEach-Object { "$_>" + (Get-ContactDigest $Contacts[$_]) }) -join "`n") + "`nU:" + (@($Unshared | Sort-Object) -join ',') + "`nD:" + (@($Deleted.Keys | Sort-Object | ForEach-Object { "$_=$($Deleted[$_])" }) -join ',')) }

function New-SnapshotText([string]$Owner, [int]$Generation, $Contacts, $Unshared, $Deleted, $Confirmed = $null) {
  if (-not $Confirmed) { $Confirmed = @{} }
  $payload = @{ contacts = $Contacts; unshared = @($Unshared); deleted = $Deleted; confirmed = $Confirmed } | ConvertTo-Json -Depth 20 -Compress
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
  @{ Generation = [int]$o.generation; Contacts = $p['contacts']; Unshared = @($p['unshared'] | Where-Object { $_ }); Deleted = $del; Confirmed = $(if ($p.ContainsKey('confirmed') -and $p['confirmed']) { $p['confirmed'] } else { @{} }); Hash = $o.sha256 }
}

# The base may only advance for fields BOTH sides now agree on. Where I am ahead of the other person's last published copy, the old base stays,
# so their later edit to the same field is still seen as a conflict and my change is never silently dropped.
function Get-AdjustedBase($Merged, $OldBase, $Peer) {
  $b = Remove-Meta $Merged
  foreach ($f in @(Get-ChangedFields $Merged $Peer)) { if ($OldBase -and $OldBase.ContainsKey($f)) { $b[$f] = $OldBase[$f] } else { [void]$b.Remove($f) } }
  $b
}


# Per-person edit/deletion history: one append-only text file per person (history-<address>.txt), written ONLY by that person's own runs.
# Appending is read + write of the person's own file, which is safe because nobody else ever writes it. Live runs only; dry-runs never touch it.
function Add-History($Target, [string]$Name, [string]$Me, [string]$Peer, [string]$RunId, $Chg, $Sent) {
  $mine = @($Chg | Where-Object { $_ }); $sentL = @($Sent | Where-Object { $_ })
  if (-not $mine.Count -and -not $sentL.Count) { return }
  $b = New-Object System.Collections.ArrayList
  [void]$b.Add("=== $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) | $Me | run $RunId ===")
  if ($mine.Count) { [void]$b.Add("Changes made to $Me's own contacts (coming from $Peer):"); foreach ($l in $mine) { [void]$b.Add($l) } }
  if ($sentL.Count) { [void]$b.Add("Changes $Me made and shared with $Peer (created / edited / deleted / stopped sharing):"); foreach ($l in $sentL) { [void]$b.Add($l) } }
  [void]$b.Add('')
  $old = & $Target.GetText $Name
  & $Target.PutText $Name ($(if ($old) { $old.TrimEnd() + "`n`n" } else { "EDIT AND DELETION HISTORY FOR $Me`nOne block per live sync, oldest first. Only $Me's own sync writes this file.`n`n" }) + ($b -join "`n") + "`n")
}

function Write-RunLog($Store, [string]$Me, [string]$Peer, $Summary, [bool]$Dry, $Chg, $Open, $WouldConflict, $Review, $PeerSnap, [int]$OwnCount, [int]$PubCount, $Sent) {
  $now = Get-Date
  $status = switch ($Summary.Status) {
    'ok' { 'Finished normally.' }
    'errors' { 'Finished, but some contacts could not be processed (see FAILED lines below).' }
    'aborted-write-cap' { "STOPPED SAFELY: more changes were planned than the limit allows ($($Summary.Planned)). Nothing was changed." }
    'aborted-snapshot-shrink' { 'Changes to your own contacts were applied, but publishing was STOPPED SAFELY: a large number of your shared contacts disappeared since the last run.' }
    'peer-snapshot-invalid' { "Your colleague's file looked incomplete or damaged, so nothing was imported or deleted. Try again in a few minutes." }
    default { [string]$Summary.Status }
  }
  $L = New-Object System.Collections.ArrayList
  [void]$L.Add('CONTACT-SYNC LOG'); [void]$L.Add('================')
  [void]$L.Add("Date:       $($now.ToString('yyyy-MM-dd HH:mm:ss')) (this PC's time)")
  [void]$L.Add("Mode:       $(if ($Dry) { 'TEST RUN: nothing was changed or published' } else { 'LIVE RUN: changes were made to YOUR contacts only' })")
  [void]$L.Add("You:        $Me"); [void]$L.Add("Colleague:  $Peer"); [void]$L.Add("Result:     $status")
  [void]$L.Add("Your Contacts folder:  $OwnCount contact(s)")
  [void]$L.Add("Colleague's file:      $(if ($PeerSnap) { "version $($PeerSnap.Generation), $(@($PeerSnap.Contacts.Keys).Count) shared contact(s)" } else { 'not found / not usable' })")
  [void]$L.Add('')
  [void]$L.Add($(if ($Dry) { "CHANGES THAT WOULD BE MADE TO YOUR CONTACTS (coming from $Peer) ($(@($Chg).Count) line(s))" } else { "CHANGES MADE TO YOUR CONTACTS (coming from $Peer)  ($(@($Chg).Count) line(s))" }))
  if (@($Chg).Count) { foreach ($x in $Chg) { [void]$L.Add([string]$x) } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add($(if ($Dry) { "CHANGES THAT WOULD BE SENT TO YOUR COLLEAGUE ($(@($Sent).Count) line(s))" } else { "CHANGES SENT TO YOUR COLLEAGUE ($(@($Sent).Count) line(s))" }))
  [void]$L.Add($(if ($Dry) { '  (test run: nothing is published)' } elseif ($Summary.Published) { "  Published: your shared list now has $PubCount contact(s)." } else { '  Nothing was published.' }))
  if (@($Sent).Count) { foreach ($x in $Sent) { [void]$L.Add([string]$x) } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add("CONFLICTS STILL OPEN ($(@($Open).Count))  (they stay until both copies agree)")
  if (@($Open).Count) { foreach ($c in $Open) { [void]$L.Add("  $($c.name), $(Format-FieldLabel $c.field): yours = $(Format-FieldValue $c.field $c.mine), your colleague's = $(Format-FieldValue $c.field $c.theirs)" + $(if ($c.ContainsKey('firstSeen')) { "  (open since $(([datetime]$c.firstSeen).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))" } else { '' })) } } else { [void]$L.Add('  (none)') }
  if ($Dry -and @($WouldConflict).Count) { [void]$L.Add("  Conflicts this test run found (would be recorded on a live run):"); foreach ($c in $WouldConflict) { [void]$L.Add("    $($c.name), $(Format-FieldLabel $c.field)") } }
  [void]$L.Add('')
  [void]$L.Add("POSSIBLE DUPLICATES NEEDING A PERSON ($(@($Review.Keys).Count))  (left untouched)")
  if (@($Review.Keys).Count) { foreach ($k in $Review.Keys) { [void]$L.Add("  $(if ($PeerSnap -and $PeerSnap.Contacts.ContainsKey($k)) { Get-ContactName $PeerSnap.Contacts[$k] } else { $k }): looks like a contact you already have that is not marked Shared. Either merge the two by hand in Outlook, or mark your existing copy as Shared (add the Shared category) and the next sync will link it with your colleague's copy.") } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add('This file lists contact names, so keep it private. Technical details: audit\ folder and last-run.json.')
  $text = ($L -join "`r`n") + "`r`n"
  $tag = if ($Dry) { 'TEST' } else { 'LIVE' }
  & $Store.PutText "logs/$($now.ToString('yyyy-MM-dd_HH-mm-ss'))_$tag.txt" $text
  & $Store.PutText 'logs/latest.txt' $text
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
  $chg = New-Object System.Collections.ArrayList; $open = @(); $wc = @(); $review = @{}; $peerSnap = $null; $pubCount = 0; $sent = @(); $script:PLogOwn = 0
  try {
    $state = Get-StoreJson $Store 'state.json'
    if (-not $state) { $state = @{} }
    foreach ($k in 'pairs', 'review') { if (-not $state.ContainsKey($k) -or $null -eq $state[$k]) { $state[$k] = @{} } }
    if (-not $state.ContainsKey('published') -or $null -eq $state['published']) { $state['published'] = @{ sids = @(); hash = ''; generation = 0; unshared = @{}; deleted = @{} } }
    $pub = $state['published']; if ($null -eq $pub['unshared']) { $pub['unshared'] = @{} }; if (-not $pub.ContainsKey('deleted') -or $null -eq $pub['deleted']) { $pub['deleted'] = @{} }

    Write-Host "[1/5] Reading your contacts from Outlook ($Me)..." -ForegroundColor Cyan
    $listed = & $Client.ListAll 'A'; $own = @($listed); $script:PLogOwn = $own.Count
    $nShared = @($own | Where-Object { Test-Shared $_ }).Count; $nPriv = @($own | Where-Object { $_['_private'] }).Count; $nLinked = @($own | Where-Object { $_['_syncId'] }).Count
    Write-Host "   Found $($own.Count) contact(s) in your Contacts folder."
    Write-Host "     $nShared tagged 'Shared' (these are sent to your colleague), $nPriv marked Private (never sent), $($own.Count - $nShared) not shared."
    if ($nLinked) { Write-Host "     $nLinked already linked to your colleague's copies." }
    $mine = @{}                                      # sid -> my item
    foreach ($it in $own) {
      $sid = $it['_syncId']; if (-not $sid) { continue }
      if ($mine.ContainsKey($sid)) { Add-PAudit @{ action = 'duplicate-syncid:kept-oldest'; sid = $sid }; if ($it['_created'] -lt $mine[$sid]['_created']) { $mine[$sid] = $it }; continue }
      $mine[$sid] = $it
    }

    # ---- peer snapshot (never trusted blindly)
    Write-Host "[2/5] Reading $Peer's shared file from SharePoint/the exchange location..." -ForegroundColor Cyan
    $text = & $Exchange.GetText "snapshot-$Peer.json"
    if (-not $text) { Add-PAudit @{ action = 'peer-snapshot-missing' }; Write-Host '   No file from your colleague yet (they have not published).' }
    else {
      try { $peerSnap = Read-Snapshot $text $Peer; $summary.PeerGeneration = $peerSnap.Generation; Write-Host "   Found it: version $($peerSnap.Generation), $(@($peerSnap.Contacts.Keys).Count) shared contact(s), checksum OK." }
      catch { Add-PAudit @{ action = "peer-snapshot-REJECTED:$($_.Exception.Message)" }; $summary.Status = 'peer-snapshot-invalid' }
    }

    $ownSnap = $null                                 # what I last published (used to tell "I deleted it" from "never had it")
    try { $ot = & $Exchange.GetText "snapshot-$Me.json"; if ($ot) { $ownSnap = Read-Snapshot $ot $Me } } catch {}

    # ---- decide which sids to look at; handle new/unlinked contacts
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

    Write-Host '[3/5] Comparing your contacts with your colleague''s, one by one...' -ForegroundColor Cyan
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
      if (-not $me_ -and $peerSnap -and $ownSnap -and $other -and @($pub['sids']) -contains $sid -and $ownSnap.Contacts.ContainsKey($sid)) {
        # I deleted a contact I had published. My own base can be behind (I may not have run since the other person confirmed my last edit),
        # so compare their copy with the version I last PUBLISHED: if they have not changed it since, my delete wins; if they have, their edit wins.
        $pubCopy = Remove-Meta $ownSnap.Contacts[$sid]
        if (-not $base -or (Test-ContactEqual $other $pubCopy)) { $base = $pubCopy; Add-PAudit @{ action = 'deleted-by-me:compared-with-my-last-published-copy'; sid = $sid } }
      }
      if (-not $base -and $me_ -and $other -and $peerSnap -and $ownSnap -and $ownSnap.Contacts.ContainsKey($sid) -and $peerSnap.Confirmed.ContainsKey($sid)) {
        # I published this contact and have not heard back yet. If the colleague's own agreed copy is exactly what I published, then what I published IS the common
        # starting point, so a change they made since (or one I made) is a normal one-sided edit, not a conflict.
        $pc = Remove-Meta $ownSnap.Contacts[$sid]
        if ([string]$peerSnap.Confirmed[$sid] -eq (Get-CanonDigest $pc)) { $base = $pc; Add-PAudit @{ action = 'base-from-my-published-copy:peer-confirmed'; sid = $sid } }
      }
      if (-not $peerSnap -and $base) { continue }                                     # no valid peer data: never infer a delete
      if ($me_ -and -not $base -and -not (Test-Shared $me_) -and $me_['_syncId']) {
        if (@($pub['sids']) -contains $sid) { $base = Remove-Meta $me_ }                  # I had published it, then untagged/privatised it: that is an unshare
        else { Add-PAudit @{ action = 'skip:untagged-with-syncid-and-no-link'; sid = $sid }; continue }
      }
      if ($peerSnap -and $me_ -and -not $peerSnap.Contacts.ContainsKey($sid) -and $peerSnap.Deleted.ContainsKey($sid)) {
        # The delete marker carries the version they deleted. If my copy IS that version, they deleted exactly what I have: follow the delete, even when my
        # own "last agreed" copy is older (they may have received my edit, then deleted it, before I heard back). A different version means I edited since: edit beats delete.
        if (((Get-CanonDigest $me_) -eq [string]$peerSnap.Deleted[$sid]) -or ((Get-ContactDigest $me_) -eq [string]$peerSnap.Deleted[$sid])) { $base = Remove-Meta $me_; Add-PAudit @{ action = 'peer-deleted-this-exact-version:following'; sid = $sid } }
        elseif (-not $base) { Add-PAudit @{ action = 'peer-deleted-but-i-edited:keeping'; sid = $sid } }
      }
      if ($base -and $peerSnap -and (($me_ -and -not $other) -or (-not $me_ -and $other))) {
        # Delete versus edit: fields the SERVER fills in by itself (e.g. "File as") must not count as someone's edit, or a delete would never go through.
        $src = if ($me_) { $me_ } else { $other }; $base = Copy-Contact $base
        foreach ($af in $script:AutoFields) { if ($src.ContainsKey($af)) { $base[$af] = $src[$af] } else { [void]$base.Remove($af) } }
      }
      $plan = New-Plan $sid $base @{ A = $me_; B = $other } $tomb
      if ($peerSnap -and $me_ -and $base -and -not $other -and $plan.Result.A) {
        # The other person no longer shares this contact, but I still have it: say WHY it was kept (edited here since the last sync), field by field.
        $kn = Get-ContactName $me_; $fd = @(Get-ChangedFields $me_ $base)
        [void]$chg.Add("  KEPT the contact `"$kn`". $Peer deleted it, but your copy differs from the version you last agreed on, so your copy wins and it will be shared again. Fields that differ:")
        if ($fd.Count) { foreach ($f in $fd) { [void]$chg.Add("      $(Format-FieldLabel $f): last agreed `"$(Format-FieldValue $f $(if ($base.ContainsKey($f)) { $base[$f] } else { $null }))`", now `"$(Format-FieldValue $f $(if ($me_.ContainsKey($f)) { $me_[$f] } else { $null }))`"") } }
        else { [void]$chg.Add('      (no field differs; this is unexpected, please send this log)') }
        Add-PAudit @{ action = 'peer-deleted-but-kept'; sid = $sid; fields = $fd }
      }
      $plan.Ops = @($plan.Ops | Where-Object { $_.Side -eq 'A' })                     # the peer's side is virtual: nothing there is ever written
      $plan.PendingNewShare = (-not $base -and -not $other)
      $plans += $plan
    }
    $summary.Planned = [int](($plans | ForEach-Object { @($_.Ops).Count } | Measure-Object -Sum).Sum)
    $realWrites = [int](($plans | ForEach-Object { @($_.Ops | Where-Object { $_.Kind -in 'create', 'delete' -or $_.Fields.Count }).Count } | Measure-Object -Sum).Sum)
    if ($summary.Planned -gt $MaxWrites) {
      Add-PAudit @{ action = 'ABORT:write-cap-exceeded'; planned = $summary.Planned; cap = $MaxWrites }; $summary.Status = 'aborted-write-cap'; return $summary
    }

    $kc = @{ create = 0; edit = 0; delete = 0; link = 0 }
    foreach ($pl in $plans) { foreach ($o in $pl.Ops) { if ($o.Kind -eq 'create') { $kc.create++ } elseif ($o.Kind -eq 'delete') { $kc.delete++ } elseif ($o.Fields.Count) { $kc.edit++ } else { $kc.link++ } } }
    $nConf = 0; foreach ($pl in $plans) { $nConf += @($pl.Result.Conflicts).Count }
    Write-Host "   Compared $(@($plans).Count) contact(s). $($summary.Planned) change(s) $(if ($dry) { 'WOULD be' } else { 'are' }) needed in YOUR mailbox:"
    Write-Host "     $($kc.create) to add from your colleague, $($kc.edit) to update, $($kc.delete) to delete$(if ($kc.link) { ", $($kc.link) to link with your colleague's copy (no visible change)" }). Everything else already matches."
    if ($nConf) { Write-Host "     $nConf field(s) were edited on both sides and need a person to choose (see the conflicts list)." -ForegroundColor Yellow }
    if ($review.Count) { Write-Host "     $($review.Count) possible duplicate(s) were left alone: merge each by hand in Outlook, or mark your existing copy as Shared so it gets linked (see the log for names)." -ForegroundColor Yellow }
    # ---- backup: always before live writes; in dry-run at most every 12h
    $lastB = Get-StoreJson $Store 'backups/last.json'
    $needBackup = if ($dry) { (-not $lastB) -or (((Get-Date).ToUniversalTime() - [datetime]::Parse($lastB['ts']).ToUniversalTime()).TotalHours -ge 12) } else { $summary.Planned -gt 0 }
    if ($needBackup) {
      $raw = @($own | ForEach-Object { if ($_.ContainsKey('_raw') -and $_['_raw']) { $_['_raw'] } else { Remove-Meta $_ } })
      Set-StoreJson $Store "backups/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.json" $raw
      Set-StoreJson $Store 'backups/last.json' @{ ts = (Get-Date).ToUniversalTime().ToString('o'); run = $RunId }
    }

    # ---- execute
    Write-Host "[4/5] $(if ($dry) { 'TEST RUN: pretending to apply the changes (nothing is written)...' } else { 'Applying the changes to your Outlook contacts...' })" -ForegroundColor Cyan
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
          Add-PAudit @{ action = "ERROR:$($_.Exception.Message)"; sid = $sid }; $summary.Status = 'errors'; $failed = $true; [void]$chg.Add("  FAILED    $(Get-ContactName $(if ($plan.Cur['A']) { $plan.Cur['A'] } else { $plan.Cur['B'] }))  ($($_.Exception.Message))"); break
        }
      }
      if (-not $failed) { Add-ChangeLines $chg $plan $dry $Peer }
      if ($dry -or $failed) { continue }
      $r = $plan.Result
      foreach ($act in $r.Actions) { Add-PAudit @{ action = "decision:$act"; sid = $sid } }
      if ($r.Unlinked) { [void]$state.pairs.Remove($sid); $pub.unshared[$sid] = (Get-Date).ToUniversalTime().ToString('o'); continue }
      if (-not $r.A -and $plan.Base) { $pub.deleted[$sid] = @{ at = (Get-Date).ToUniversalTime().ToString('o'); digest = (Get-CanonDigest $plan.Base) } }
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
      $oldC = @(); if ($old -and $old.ContainsKey('conflicts')) { $oldC = @($old['conflicts'] | Where-Object { $_ }) }
      $nowIso = (Get-Date).ToUniversalTime().ToString('o')
      foreach ($f in $r.Conflicts) {
        $was = @($oldC | Where-Object { $_['field'] -eq $f })
        $entry.conflicts += , @{ field = $f; mine = $(if ($c) { $c[$f] }); theirs = $(if ($plan.Cur['B']) { $plan.Cur['B'][$f] })
                                 modifiedMine = $(if ($c) { $c['_modified'] }); name = $(if ($c) { $c['displayName'] } else { $plan.Cur['B']['displayName'] })
                                 firstSeen = $(if ($was.Count -and $was[0].ContainsKey('firstSeen')) { $was[0]['firstSeen'] } else { $nowIso }) }
      }
      # A conflict stays open until the two copies really agree on that field (or one copy is gone): never drop it just because a run did not re-flag it.
      $mineNow = if ($w) { $w } else { $c }; $theirsNow = $plan.Cur['B']
      foreach ($oc in $oldC) {
        $fld = [string]$oc['field']
        if (@($entry.conflicts | Where-Object { $_['field'] -eq $fld }).Count) { continue }
        if ($mineNow -and $theirsNow -and (@(Get-ChangedFields $mineNow $theirsNow) -contains $fld)) {
          $entry.conflicts += , @{ field = $fld; mine = $mineNow[$fld]; theirs = $theirsNow[$fld]; modifiedMine = $mineNow['_modified']; name = (Get-ContactName $mineNow)
                                   firstSeen = $(if ($oc.ContainsKey('firstSeen')) { $oc['firstSeen'] } else { $nowIso }) }
        }
      }
      $state.pairs[$sid] = $entry
    }
    Write-Progress -Activity 'Updating your contacts' -Completed
    if ($dry) {
      $kinds = @{}; foreach ($plan in $plans) { foreach ($op in $plan.Ops) { $kinds[$op.Kind] = 1 + [int]$kinds[$op.Kind] } }
      $shNow = @{}; foreach ($k in $mine.Keys) { if (Test-Shared $mine[$k]) { $shNow[$k] = Remove-Meta $mine[$k] } }
      $unshNow = @(@($pub.unshared.Keys) + @($plans | Where-Object { $_.Result.Unlinked } | ForEach-Object { $_.Sid }))
      $sent = @(Get-SentLines $(if ($ownSnap) { $ownSnap.Contacts } else { $null }) $shNow $unshNow $Peer $true $(if ($peerSnap) { $peerSnap.Contacts } else { $null }))
      $wc = @(); foreach ($plan in $plans) { foreach ($f in $plan.Result.Conflicts) { $wc += , @{ name = $(if ($plan.Cur['A']) { $plan.Cur['A']['displayName'] } else { $plan.Cur['B']['displayName'] }); field = $f } } }
      Set-StoreJson $Store 'reports/dry-run-latest.json' @{ generated = (Get-Date).ToUniversalTime().ToString('o'); run = $RunId; wouldWriteToMyMailbox = $kinds; wouldConflict = $wc; needsReview = $review.Count; peerGeneration = $summary.PeerGeneration; wouldPublish = 'not in dry-run' }
    }

    # ---- conflicts report (file log)
    $open = @(); foreach ($sid in @($state.pairs.Keys)) { foreach ($cf in @($state.pairs[$sid]['conflicts'])) { if ($cf) { $open += , (@{ sid = $sid } + $cf) } } }
    $summary.Conflicts = $open.Count

    if (-not $dry) {
      Set-StoreJson $Store 'conflicts/open.json' @{ generated = (Get-Date).ToUniversalTime().ToString('o'); conflicts = $open }
      $md = "# Open contact conflicts ($($open.Count))`n`nEach entry stays here until both copies match. Edit your copy (or ask your colleague to edit theirs) so they agree; it disappears on the next sync after that.`n"
      foreach ($c in $open) { $md += "`n- **$($c.name)**, $(Format-FieldLabel $c.field): yours = $(Format-FieldValue $c.field $c.mine), your colleague's = $(Format-FieldValue $c.field $c.theirs)" + $(if ($c.ContainsKey('firstSeen')) { " (open since $(([datetime]$c.firstSeen).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))" } else { '' }) }
      & $Store.PutText 'conflicts/open.md' $md

      Write-Host '[5/5] Publishing your shared contacts so your colleague can read them...' -ForegroundColor Cyan
    # ---- publish my snapshot (only if the run was healthy)
      if ($summary.Status -in 'ok', 'peer-snapshot-invalid') {
        $finalList = & $Client.ListAll 'A'
        $contacts = @{}
        foreach ($it in @($finalList)) { if ($it['_syncId'] -and (Test-Shared $it)) { $contacts[$it['_syncId']] = Remove-Meta $it } }
        foreach ($k in @($pub.unshared.Keys)) { if (((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.unshared[$k]).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.unshared.Remove($k) } }
        foreach ($k in @($pub.deleted.Keys)) { if (((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.deleted[$k]['at']).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.deleted.Remove($k) } }
        $confMap = @{}; foreach ($k in @($contacts.Keys)) { if ($state.pairs.ContainsKey($k) -and $state.pairs[$k]['base']) { $confMap[$k] = Get-CanonDigest $state.pairs[$k]['base'] } }
        $delMap = @{}; foreach ($k in $pub.deleted.Keys) { $delMap[$k] = [string]$pub.deleted[$k]['digest'] }
        $vanished = @(@($pub.sids) | Where-Object { $_ -and -not $contacts.ContainsKey($_) -and -not $pub.unshared.ContainsKey($_) })
        $sent = @(Get-SentLines $(if ($ownSnap) { $ownSnap.Contacts } else { $null }) $contacts @($pub.unshared.Keys) $Peer $false $(if ($peerSnap) { $peerSnap.Contacts } else { $null }))
        if ($vanished.Count -gt $MaxWrites) {
          Add-PAudit @{ action = 'ABORT-PUBLISH:too-many-contacts-vanished'; count = $vanished.Count; cap = $MaxWrites }; $summary.Status = 'aborted-snapshot-shrink'
        } else {
          $h = Get-SnapshotDigest $contacts @($pub.unshared.Keys) $delMap $confMap
          if ($h -ne $pub['hash']) {
            $pub['generation'] = [int]$pub['generation'] + 1
            & $Exchange.PutText "snapshot-$Me.json" (New-SnapshotText $Me $pub['generation'] $contacts @($pub.unshared.Keys | Sort-Object) $delMap $confMap)
            $pub['hash'] = $h; $summary.Published = $true; $pubCount = @($contacts.Keys).Count; Add-PAudit @{ action = 'published-snapshot'; generation = $pub['generation']; count = @($contacts.Keys).Count }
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
    if ($summary.Status -ne 'locked') {
      $shown = @(@($chg) + @($sent) | Where-Object { $_ })
      if ($shown.Count) { Write-Host ''; Write-Host 'WHAT HAPPENED, contact by contact:' -ForegroundColor White; foreach ($l in $shown) { $c = if ("$l" -match '^\s*(CREATED|EDITED|DELETED|LINKED|SHARE|EDIT|DELETE)') { 'Green' } elseif ("$l" -match 'KEPT|CONFLICT|FAILED|WOULD') { 'Yellow' } else { 'Gray' }; Write-Host "$l" -ForegroundColor $c } }
      else { Write-Host ''; Write-Host 'Nothing needed to change: your contacts and your colleague''s already match.' -ForegroundColor Green }
    }
    if ($summary.Status -ne 'locked' -and -not $dry) {
      try { Add-History $Store 'logs/history.txt' $Me $Peer $RunId $chg $sent } catch { Write-Warning "Could not update the local history file: $($_.Exception.Message)" }
      try { Add-History $Exchange "history-$Me.txt" $Me $Peer $RunId $chg $sent } catch { Write-Warning "Could not update your history file on SharePoint (the sync itself is fine): $($_.Exception.Message)" }
    }
    if ($summary.Status -ne 'locked') { try { Write-RunLog $Store $Me $Peer $summary $dry $chg $open $wc $review $peerSnap $script:PLogOwn $pubCount $sent } catch { Write-Warning "Could not write the readable log: $($_.Exception.Message)" } }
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
