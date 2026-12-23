# Peer-to-peer sync: each person runs this for THEIR OWN mailbox only.
#   publish : write my Shared contacts to  <exchange>\snapshot-<me>.json   (I am the only writer of that file)
#   import  : read the other person's     <exchange>\snapshot-<peer>.json  and apply it to MY mailbox
# The client passed in is single-mailbox, so this code CANNOT write to anyone else's mailbox. The other person's snapshot is the
# "virtual other side" of the same three-way merge used elsewhere (ContactMerge.psm1), against MY stored base for each pair.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1')
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')
Import-Module (Join-Path $PSScriptRoot 'SyncEngine.psm1')
Import-Module (Join-Path $PSScriptRoot 'Health.psm1')

function Get-Sha256([string]$Text) { $sha = [Security.Cryptography.SHA256]::Create(); ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))) -replace '-', '').ToLower() }
function Add-PAudit($Entry) { $Entry['ts'] = (Get-Date).ToUniversalTime().ToString('o'); $Entry['run'] = $script:PRun; [void]$script:PAudit.Add($Entry) }

$script:AutoFields = @('fileAs')   # filled in by Exchange itself

# ---- human-readable log helpers
# One change = one log line plus its details; the same thing is kept as data (PItems) for the preview window.
function Add-Line($Lines, [string]$Dir, [string]$Kind, [string]$Name, [string]$Text, $Details = @()) {
  [void]$Lines.Add($Text); foreach ($d in @($Details | Where-Object { $_ })) { [void]$Lines.Add([string]$d) }
  if ($null -ne $script:PItems) { [void]$script:PItems.Add(@{ dir = $Dir; kind = $Kind; name = $Name; details = @(@($Details | Where-Object { $_ }) | ForEach-Object { ([string]$_).Trim() }); sid = $script:PSid }) }
}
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
  $script:PSid = if ($Plan.Incoming) { $Plan.Sid } else { '' }                      # lets the window offer "keep my copy" for a delete made by the colleague
  foreach ($op in $Plan.Ops) {
    $name = if ($op.Kind -eq 'create') { Get-ContactName $op.Contact } else { Get-ContactName $cur }
    switch ($op.Kind) {
      'create' {
        $d = @(foreach ($f in 'companyName', 'jobTitle', 'emailAddresses', 'mobilePhone', 'businessPhones') { if ($op.Contact.ContainsKey($f) -and @($op.Contact[$f]).Count -and "$(@($op.Contact[$f])[0])" -ne '') { "      $(Format-FieldLabel $f): $(Format-FieldValue $f $op.Contact[$f])" } })
        Add-Line $Lines 'in' 'create' $name "  $($v.create) the contact `"$name`" in your Contacts. $Peer shares it with you." $d
      }
      'patch' {
        if ($Plan.Result.Unlinked) { continue }
        $d = @(foreach ($f in $op.Fields) { if ($f -eq 'categories') { continue }; "      $(Format-FieldLabel $f): was `"$(Format-FieldValue $f $(if ($cur -and $cur.ContainsKey($f)) { $cur[$f] } else { $null }))`", now `"$(Format-FieldValue $f $(if ($op.Contact.ContainsKey($f)) { $op.Contact[$f] } else { $null }))`"" })
        if ($d.Count) { Add-Line $Lines 'in' 'edit' $name "  $($v.edit) the contact `"$name`" in your Contacts. $Peer changed it, so your copy was brought up to date:" $d }
        elseif ($Plan.Cur['B']) { Add-Line $Lines 'in' 'link' $name "  $(if ($Dry) { 'WOULD LINK' } else { 'LINKED' }) the contact `"$name`" with $Peer's copy of it (no field was changed)." }
      }
      'delete' {
        if ($Plan.Incoming) { Add-Line $Lines 'in' 'delete' $name "  $($v.delete) the contact `"$name`" from your Contacts. $Peer deleted it, and you agreed." }
        else { Add-Line $Lines 'in' 'delete' $name "  $($v.delete) the contact `"$name`" from your Contacts, because you tagged it Shared + Deleted." }
      }
    }
  }
  if ($Plan.Result.Unlinked) { $n = Get-ContactName $(if ($cur) { $cur } else { $Plan.Cur['B'] }); Add-Line $Lines 'in' 'unshare' $n "  $(if ($Dry) { 'WOULD STOP SHARING' } else { 'STOPPED SHARING' }) the contact `"$n`". Both copies are kept, but they are no longer linked." }
}

# What my colleague will see change in MY shared contacts, compared with what I published last time.
function Get-SentLines($OldPublished, $NewContacts, $Unshared, $Deleted, [string]$Peer, [bool]$Dry, $PeerContacts = $null) {
  $script:PSid = ''
  $L = New-Object System.Collections.ArrayList
  $old = if ($OldPublished) { $OldPublished } else { @{} }
  $w = if ($Dry) { 'WOULD ' } else { '' }
  foreach ($sid in @($NewContacts.Keys | Sort-Object { Get-ContactName $NewContacts[$_] })) {
    $n = $NewContacts[$sid]; $name = Get-ContactName $n
    if (-not $old.ContainsKey($sid)) {
      if ($PeerContacts -and $PeerContacts.ContainsKey($sid)) {
        # The contact came FROM the colleague: listing it in my shared file only confirms it arrived. It is not new to them.
        if (-not @(Get-ChangedFields $PeerContacts[$sid] $n).Count) { [void]$L.Add("  ${w}CONFIRM the contact `"$name`", which you received from $Peer. It is only listed in your shared file so they can see it arrived; nothing new is sent to them."); continue }
      }
      Add-Line $L 'out' 'share' $name "  ${w}SHARE the contact `"$name`" (new). $Peer will get it the next time they sync."; continue
    }
    $was = Limit-Categories $old[$sid]; $f = @(Get-ChangedFields $was $n)
    if ($f.Count) {
      # an edit I just received from the colleague is not news to them
      if ($PeerContacts -and $PeerContacts.ContainsKey($sid) -and -not @(Get-ChangedFields $PeerContacts[$sid] $n).Count) { continue }
      Add-Line $L 'out' 'edit' $name "  ${w}EDIT the contact `"$name`" that you share. $Peer will see:" @(foreach ($x in $f) { "      $(Format-FieldLabel $x): was `"$(Format-FieldValue $x $(if ($was.ContainsKey($x)) { $was[$x] } else { $null }))`", now `"$(Format-FieldValue $x $(if ($n.ContainsKey($x)) { $n[$x] } else { $null }))`"" })
    }
  }
  foreach ($sid in @($old.Keys)) {
    if ($NewContacts.ContainsKey($sid)) { continue }
    $name = Get-ContactName $old[$sid]
    if (@($Unshared) -contains $sid) { if (-not $PeerContacts -or $PeerContacts.ContainsKey($sid)) { Add-Line $L 'out' 'unshare' $name "  ${w}STOP SHARING the contact `"$name`". $Peer keeps their copy, but it is no longer linked to yours." } }
    elseif (@($Deleted) -contains $sid) { Add-Line $L 'out' 'delete' $name "  ${w}DELETE the contact `"$name`" for $Peer. You tagged it Shared + Deleted, so $Peer is asked to delete their copy too, or to keep it for themselves (unless they edited it in the meantime)." }
  }
  $L
}

# Version 2 (deletes need a marker, fingerprints are hashes) is refused by older copies of this tool, which would misread a missing contact as a delete.
# ---- snapshot file: {meta..., payload: "<json string>"} ; sha256 is over the payload string itself (robust to partial sync of the file)
# Order-independent digest so identical content never causes a spurious new generation
function Get-ContactDigest($C) { (@($C.Keys | Where-Object { $_ -notlike '_*' } | Sort-Object | ForEach-Object { $v = $C[$_]; "$_=" + $(if ($v -is [array]) { (@($v | ForEach-Object { "$_" } | Sort-Object) -join '|') } else { "$v" }) }) -join ';') }
function Get-SnapshotDigest($Contacts, $Unshared, $Deleted, $Confirmed = $null, $Resolved = $null) { Get-Sha256 ((@($(if ($Resolved) { foreach ($k in @($Resolved.Keys | Sort-Object)) { foreach ($f in @($Resolved[$k].Keys | Sort-Object)) { "R:$k.$f=$($Resolved[$k][$f])" } } })) -join "`n") + (@($(if ($Confirmed) { $Confirmed.Keys | Sort-Object | ForEach-Object { "C:$_=$($Confirmed[$_])" } })) -join "`n") + (@($Contacts.Keys | Sort-Object | ForEach-Object { "$_>" + (Get-ContactDigest $Contacts[$_]) }) -join "`n") + "`nU:" + (@($Unshared | Sort-Object) -join ',') + "`nD:" + (@($Deleted.Keys | Sort-Object | ForEach-Object { "$_=$($Deleted[$_])" }) -join ',')) }

function New-SnapshotText([string]$Owner, [int]$Generation, $Contacts, $Unshared, $Deleted, $Confirmed = $null, $Resolved = $null) {
  if (-not $Confirmed) { $Confirmed = @{} }; if (-not $Resolved) { $Resolved = @{} }
  $payload = @{ contacts = $Contacts; unshared = @($Unshared); deleted = $Deleted; confirmed = $Confirmed; resolved = $Resolved } | ConvertTo-Json -Depth 20 -Compress
  @{ version = 2; owner = $Owner; generation = $Generation; generated = (Get-Date).ToUniversalTime().ToString('o')
     count = @($Contacts.Keys).Count; sha256 = (Get-Sha256 $payload); payload = $payload } | ConvertTo-Json -Depth 5
}
function Read-Snapshot([string]$Text, [string]$ExpectedOwner) {
  $o = $Text | ConvertFrom-Json
  if ($o.version -notin 1, 2) { throw "unsupported snapshot version $($o.version)" }
  if ($o.owner -ne $ExpectedOwner) { throw "snapshot belongs to $($o.owner), expected $ExpectedOwner" }
  if ((Get-Sha256 ([string]$o.payload)) -ne $o.sha256) { throw 'snapshot checksum mismatch (file incomplete or altered; maybe still syncing)' }
  $p = ConvertTo-Hashtable ($o.payload | ConvertFrom-Json)
  if (-not $p.ContainsKey('contacts') -or $null -eq $p['contacts']) { $p['contacts'] = @{} }
  if (@($p['contacts'].Keys).Count -ne [int]$o.count) { throw 'snapshot count mismatch' }
  $del = if ($p.ContainsKey('deleted') -and $p['deleted']) { $p['deleted'] } else { @{} }
  foreach ($k in @($p['contacts'].Keys)) { $p['contacts'][$k] = Limit-Categories $p['contacts'][$k] }      # the colleague's own categories are none of my business
  @{ Generated = [string]$o.generated; Resolved = $(if ($p.ContainsKey('resolved') -and $p['resolved']) { $p['resolved'] } else { @{} }); Generation = [int]$o.generation; Contacts = $p['contacts']; Unshared = @($p['unshared'] | Where-Object { $_ }); Deleted = $del; Confirmed = $(if ($p.ContainsKey('confirmed') -and $p['confirmed']) { $p['confirmed'] } else { @{} }); Hash = $o.sha256 }
}

# The base may only advance for fields BOTH sides now agree on. Where I am ahead of the other person's last published copy, the old base stays,
# so their later edit to the same field is still seen as a conflict and my change is never silently dropped.
function Get-AdjustedBase($Merged, $OldBase, $Peer) {
  $b = Remove-Meta $Merged
  foreach ($f in @(Get-ChangedFields $Merged $Peer)) { if ($OldBase -and $OldBase.ContainsKey($f)) { $b[$f] = $OldBase[$f] } else { [void]$b.Remove($f) } }
  $b
}


# Per-person edit/deletion history: one text file per person (history-<address>.txt), written ONLY by that person's own runs.
# Appending is read + write of the person's own file, which is safe because nobody else ever writes it. Live runs only; dry-runs never touch it.
function Add-History($Target, [string]$Name, [string]$Me, [string]$Peer, [string]$RunId, $Chg, $Sent, [int]$KeepDays = 90) {
  $mine = @($Chg | Where-Object { $_ }); $sentL = @($Sent | Where-Object { $_ })
  if (-not $mine.Count -and -not $sentL.Count) { return }
  $b = New-Object System.Collections.ArrayList
  [void]$b.Add("=== $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss')) | $Me | run $RunId ===")
  if ($mine.Count) { [void]$b.Add("Changes made to $Me's own contacts (coming from $Peer):"); foreach ($l in $mine) { [void]$b.Add($l) } }
  if ($sentL.Count) { [void]$b.Add("Changes $Me made and shared with $Peer (created / edited / deleted / stopped sharing):"); foreach ($l in $sentL) { [void]$b.Add($l) } }
  [void]$b.Add('')
  $old = & $Target.GetText $Name
  if ($old) {
    # Blocks older than the retention period are dropped: this is client data and must not pile up for ever.
    $parts = [regex]::Split($old, '(?m)^(?==== \d{4}-)'); $limit = (Get-Date).AddDays(-$KeepDays).ToString('yyyy-MM-dd')
    $old = $parts[0] + (@($parts | Select-Object -Skip 1 | Where-Object { $_.Substring(4, 10) -ge $limit }) -join '')
  }
  & $Target.PutText $Name ($(if ($old) { $old.TrimEnd() + "`n`n" } else { "EDIT AND DELETION HISTORY FOR $Me`nOne block per live sync, oldest first. Only $Me's own sync writes this file.`n`n" }) + ($b -join "`n") + "`n")
}

function Write-RunLog($Store, [string]$Me, [string]$Peer, $Summary, [bool]$Dry, $Chg, $Open, $WouldConflict, $Attention, $PeerSnap, [int]$OwnCount, [int]$PubCount, $Sent, [string]$StartedBy = '', [double]$Seconds = 0, $SentDeletes = @()) {
  $now = Get-Date
  $status = Get-RunMessage $Summary; $did = $Summary.Mode -eq 'live' -and $Summary.Status -notin 'aborted-write-cap', 'needs-approval', 'plan-changed', 'cancelled'
  $Dry = -not $did
  $L = New-Object System.Collections.ArrayList
  [void]$L.Add('CONTACT-SYNC LOG'); [void]$L.Add('================')
  [void]$L.Add("Date:       $($now.ToString('yyyy-MM-dd HH:mm:ss')) (this PC's time)")
  [void]$L.Add("Mode:       $(if ($Summary.Mode -eq 'dry-run') { 'TEST RUN: nothing was changed or published' } elseif ($Dry) { 'STOPPED: nothing was changed or published' } else { 'LIVE RUN: changes were made to YOUR contacts only' })")
  [void]$L.Add("Run:        $($Summary.RunId)$(if ($StartedBy) { ", started by $StartedBy" }), took $([Math]::Round($Seconds, 1)) s"); if ($Summary.Repaired) { [void]$L.Add("Repaired:   $($Summary.Repaired) was damaged. It was put aside and rebuilt.") }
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
  [void]$L.Add("POSSIBLE DUPLICATES NEEDING A PERSON ($(@($Attention.duplicates).Count))  (left untouched)")
  if (@($Attention.duplicates).Count) { foreach ($d in $Attention.duplicates) { [void]$L.Add("  $($d.theirs.name): shares an email address or phone number with $((@($d.candidates | ForEach-Object { '"' + $_.name + '"' }) -join ', ')) in your Contacts. Say in the Contact Sync window whether this is the same person.") } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add("MISSING FROM YOUR CONTACTS ($(@($Attention.missing).Count))  ($Peer still has them; nothing was deleted there)")
  if (@($Attention.missing).Count) { foreach ($m in $Attention.missing) { [void]$L.Add("  $($m.name): deleted or moved out of your Contacts folder. Say in the Contact Sync window whether to put it back, delete it for both, or stop sharing it.") } } else { [void]$L.Add('  (none)') }
  if (@($Attention.deletes).Count) { [void]$L.Add(''); [void]$L.Add("DELETED BY $Peer, WAITING FOR YOUR DECISION ($(@($Attention.deletes).Count))  (your copies are still there; decide on the Deletes page)"); foreach ($m in $Attention.deletes) { [void]$L.Add("  $($m.name)  (since $(([datetime]$m.since).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))") } }
  if (@($SentDeletes).Count) { [void]$L.Add(''); [void]$L.Add("DELETED BY YOU, $Peer HAS NOT DECIDED YET ($(@($SentDeletes).Count))"); foreach ($m in $SentDeletes) { [void]$L.Add("  $($m.name)") } }
  [void]$L.Add('')
  [void]$L.Add('This file lists contact names, so keep it private. Technical details: audit\ folder and last-run.json.')
  $text = ($L -join "`r`n") + "`r`n"
  $tag = if ($Summary.Mode -eq 'dry-run') { 'TEST' } else { 'LIVE' }
  & $Store.PutText "logs/$($now.ToString('yyyy-MM-dd_HH-mm-ss'))_$tag.txt" $text
  & $Store.PutText 'logs/latest.txt' $text
}

# ---- how my contacts are seen by the engine
$script:PSid = ''
$script:DeleteTag = 'deleted'       # "Shared" + "Deleted" categories together = delete this contact for both of us

# Only the "Shared" category takes part in the sync. Every other category is personal: kept aside, never published, never lost.
function Limit-Categories($C) {
  if (-not $C) { return $null }
  $n = Copy-Contact $C; if ($n.ContainsKey('categories')) { $n['categories'] = @(@($n['categories']) | Where-Object { (Get-Canon 'categories' $_) -eq 'shared' } | Select-Object -First 1 | ForEach-Object { 'Shared' }) }
  $n
}
function ConvertTo-OwnView($Item) {
  if (-not $Item) { return $null }
  $canon = @(@($Item['categories']) | ForEach-Object { Get-Canon 'categories' $_ })
  $v = Limit-Categories $Item
  $v['_deleteTag'] = ($canon -contains 'shared') -and ($canon -contains $script:DeleteTag)
  $v['_otherCats'] = @(@($Item['categories']) | Where-Object { $k = Get-Canon 'categories' $_; $k -and $k -ne 'shared' -and -not ($v['_deleteTag'] -and $k -eq $script:DeleteTag) })
  $v['_allCats'] = @($Item['categories'])
  $v
}
# Fingerprint of a contact's content for the shared file. A hash, so the content of a deleted contact is not left lying around.
# "File as" is left out: Exchange fills it in by itself.
function Get-VersionHash($C) { $n = Copy-Contact $C; foreach ($f in $script:AutoFields) { [void]$n.Remove($f) }; Get-Sha256 (Get-CanonDigest (Limit-Categories $n)) }
function Get-FieldHash([string]$F, $V) { Get-Sha256 "$F=$(Get-Canon $F $V)" }
# Does a fingerprint from the shared file name this version? (Files written by older versions of the tool carry the plain text instead of a hash.)
function Test-Version($C, $Mark) { $m = [string]$Mark; $m -and ((Get-VersionHash $C) -eq $m -or (Get-CanonDigest $C) -eq $m -or (Get-ContactDigest $C) -eq $m) }
function Test-SameContent($X, $Y) {
  if (-not $X -or -not $Y) { return $false }
  (Get-VersionHash $X) -eq (Get-VersionHash $Y)
}

# One item per sync ID. Copying a contact in Outlook copies the hidden sync ID too, so the same ID can appear twice:
# the item we linked earlier is the real one; an edited copy is a new contact of its own; an unedited copy is left alone.
function Select-OwnItems($Views, $Pairs) {
  $by = @{}; foreach ($v in $Views) { $sid = $v['_syncId']; if ($sid) { if (-not $by.ContainsKey($sid)) { $by[$sid] = @() }; $by[$sid] += , $v } }
  $mine = @{}; $copies = @()
  foreach ($sid in $by.Keys) {
    $l = @($by[$sid]); $win = $null
    if ($l.Count -gt 1) {
      $known = if ($Pairs.ContainsKey($sid)) { [string]$Pairs[$sid]['id'] } else { '' }
      $win = @($l | Where-Object { $known -and $_['_id'] -eq $known })[0]
      if (-not $win) { $win = @($l | Sort-Object { [string]$_['_created'] }, { [string]$_['_id'] })[0] }
      foreach ($c in $l) { if ($c['_id'] -ne $win['_id'] -and (Test-Shared $c) -and ($c['_deleteTag'] -or -not (Test-SameContent $c $win))) { $copies += , $c } }
    } else { $win = $l[0] }
    $mine[$sid] = $win
  }
  @{ Mine = $mine; Copies = $copies }
}

function Get-PersonCard($C) { @{ name = (Get-ContactName $C); company = [string]$C['companyName']; emails = @(@($C['emailAddresses']) | Where-Object { $_ }); phones = @(@($C['mobilePhone']) + @($C['businessPhones']) + @($C['homePhones']) | Where-Object { $_ }) } }

# What the person chose in the window (or the console) for things only a person can decide. Kept in decisions.json until carried out.
#   conflict:<sid>:<field> = mine | theirs        dup:<sid> = same:<my contact id> | different
#   missing:<sid> = restore | delete | unshare     delete:<sid> = approve | keep  peer-older = accept
function Set-PeerDecision($Store, [string]$Key, [string]$Value) {
  $d = Get-StoreJson $Store 'decisions.json'; if (-not $d) { $d = @{} }
  if ($Value) { $d[$Key] = $Value } else { [void]$d.Remove($Key) }
  Set-StoreJson $Store 'decisions.json' $d
}

# Rebuild my memory from the file I last published: used when the data folder was lost, or when I synced from another PC in the meantime.
function Restore-StateFromSnapshot($State, $OwnSnap, $PeerSnap) {
  $now = (Get-Date).ToUniversalTime().ToString('o'); $old = $State.pairs; $pairs = @{}
  foreach ($sid in $OwnSnap.Contacts.Keys) {
    $o = $OwnSnap.Contacts[$sid]; $p = if ($PeerSnap -and $PeerSnap.Contacts.ContainsKey($sid)) { $PeerSnap.Contacts[$sid] } else { $null }
    $ob = if ($old.ContainsKey($sid) -and $old[$sid]['base']) { $old[$sid]['base'] } else { $null }
    $base = $ob
    if ($p) {
      if ($PeerSnap.Confirmed.ContainsKey($sid) -and (Test-Version $o $PeerSnap.Confirmed[$sid])) { $base = Remove-Meta $o }
      elseif ($OwnSnap.Confirmed.ContainsKey($sid) -and (Test-Version $p $OwnSnap.Confirmed[$sid])) { $base = Remove-Meta $p }
      else { $base = Get-AdjustedBase $o $ob $p }
    }
    if ($base) { $pairs[$sid] = @{ base = $base; tomb = $false; conflicts = @($(if ($old.ContainsKey($sid)) { @($old[$sid]['conflicts'] | Where-Object { $_ }) })); id = $(if ($old.ContainsKey($sid)) { $old[$sid]['id'] } else { '' }); lastWritten = '' } }
  }
  $State.pairs = $pairs
  $un = @{}; foreach ($u in $OwnSnap.Unshared) { $un[$u] = $now }
  $del = @{}; foreach ($k in $OwnSnap.Deleted.Keys) { $del[$k] = @{ at = $now; digest = [string]$OwnSnap.Deleted[$k] } }
  $State.published = @{ sids = @($OwnSnap.Contacts.Keys); hash = ''; generation = $OwnSnap.Generation; unshared = $un; deleted = $del; resolved = $OwnSnap.Resolved }
}

# A run that was cut off (window closed, network gone) may have changed Outlook without remembering it. The journal says what it was about to do.
function Complete-Journal($State, $Mine) {
  if (-not $State.ContainsKey('journal') -or -not $State['journal']) { return }
  foreach ($sid in @($State.journal.Keys)) {
    $j = $State.journal[$sid]; $here = $Mine.ContainsKey($sid)
    switch ($j['kind']) {
      'unshare' { if (-not $here) { [void]$State.pairs.Remove($sid); $State.published.unshared[$sid] = $j['at']; Add-PAudit @{ action = 'journal:finished-unshare'; sid = $sid } } }
      'delete'  { if (-not $here) { $State.published.deleted[$sid] = @{ at = $j['at']; digest = $j['digest'] }; Add-PAudit @{ action = 'journal:finished-delete'; sid = $sid } } }
      'create'  { if ($here) { [void]$State.published.deleted.Remove($sid) } }
    }
  }
  $State['journal'] = @{}
}

function New-DeletePlan([string]$Sid, $Base, $Me, $Other, [string]$Digest, [bool]$Incoming) {
  $linked = ($Me['_syncId'] -eq $Sid)
  @{ Sid = $Sid; Base = $Base; Cur = @{ A = $Me; B = $Other }; Tomb = $false; MarkDeleted = $Digest; Incoming = $Incoming; PendingNewShare = $false
     Result = @{ A = $null; B = $null; Base = $null; Tomb = $true; Conflicts = @(); Unlinked = $false; Actions = @($(if ($Incoming) { 'delete-A:colleague-deleted' } else { 'delete-A:tagged-Shared+Deleted' })) }
     Ops = @(New-Op @{ Kind = 'delete'; Side = 'A'; Id = $Me['_id']; Sid = $Sid; Linked = $linked; Shared = (Test-Shared $Me) }) }
}
function New-OwnPlan([string]$Sid, $Base, $Me, $Other) {
  $p = New-Plan $Sid $Base @{ A = $Me; B = $Other } $false
  $p.Ops = @($p.Ops | Where-Object { $_.Side -eq 'A' })                             # the colleague's side is virtual: nothing there is ever written
  $p.PendingNewShare = (-not $Base -and -not $Other); $p.MarkDeleted = ''; $p.Incoming = $false; $p
}
# Make sure the categories are written even if nothing else changed (to add "Shared", or to take the "Deleted" tag off again)
function Set-CategoryWrite($Plan, $Me) {
  $op = @($Plan.Ops | Where-Object { $_.Kind -eq 'patch' })[0]
  if (-not $op) { $op = New-Op @{ Kind = 'patch'; Side = 'A'; Id = $Me['_id']; Etag = $Me['_etag']; Contact = $Plan.Result.A; Desired = $Plan.Sid; Sid = $Plan.Sid; Linked = ($Me['_syncId'] -eq $Plan.Sid); Shared = $true; OtherCategories = @($Me['_otherCats']) }; $Plan.Ops = @($op) }
  if ($op.Fields -notcontains 'categories') { $op.Fields = @($op.Fields) + 'categories' }
  $Plan['ForceCategories'] = $true; $Plan
}

# THE RULES, for one sync ID. Returns a plan (what to do in MY mailbox) or $null (leave it alone).
# The most important one: a contact that is merely MISSING, on either side, is never a reason to delete the other copy. Only a deliberate delete
# travels: the "Shared" + "Deleted" categories, or the person choosing "delete for both". It is announced by a marker in the shared file.
function Resolve-Contact($X, [string]$Sid) {
  $state = $X.State; $pub = $state.published; $peer = $X.PeerSnap; $dec = $X.Decisions; $Peer_ = $X.Peer
  $pair = if ($state.pairs.ContainsKey($Sid)) { $state.pairs[$Sid] } else { $null }
  $base = if ($pair -and $pair['base']) { Limit-Categories $pair['base'] } else { $null }
  $me_ = if ($X.Mine.ContainsKey($Sid)) { $X.Mine[$Sid] } else { $null }
  $other = if ($peer -and $peer.Contacts.ContainsKey($Sid)) { $peer.Contacts[$Sid] } else { $null }
  $own = if ($X.OwnSnap -and $X.OwnSnap.Contacts.ContainsKey($Sid)) { $X.OwnSnap.Contacts[$Sid] } else { $null }
  $sent = @($pub['sids']) -contains $Sid

  # ---- I do not have it
  if (-not $me_) {
    if (-not $peer) { return $null }                                                # no usable file from the colleague: change nothing
    if ($pub.unshared.ContainsKey($Sid)) { return $null }                           # I stopped sharing it; they have not synced since
    if (-not $other) { [void]$state.pairs.Remove($Sid); return $null }              # gone on both sides
    if ($pair -and $pair['tomb'] -and -not $pub.deleted.ContainsKey($Sid)) { return $null }     # deleted earlier (state from an older version)
    if ($pub.deleted.ContainsKey($Sid)) {
      if ((Test-Version $other $pub.deleted[$Sid]['digest']) -or ($base -and (Test-SameContent $other $base)) -or ($own -and (Test-SameContent $other $own))) { return $null }   # they still have to carry out my delete
      Add-PAudit @{ action = 'colleague-edited-after-my-delete:comes-back'; sid = $Sid }
      return (New-OwnPlan $Sid $null $null $other)                                   # edit beats delete
    }
    if (-not $base -and -not $sent) { return (New-OwnPlan $Sid $null $null $other) } # new to me
    switch ([string]$dec["missing:$Sid"]) {
      'restore' { [void]$X.Used.Add("missing:$Sid"); return (New-OwnPlan $Sid $null $null $other) }
      'delete'  { [void]$X.Used.Add("missing:$Sid"); $pub.deleted[$Sid] = @{ at = $X.Now; digest = (Get-VersionHash $other) }; $X.OwnDeletes++
                  Add-Line $X.Extra 'out' 'delete' (Get-ContactName $other) "  DELETE the contact `"$(Get-ContactName $other)`" for $Peer_, as you chose. They are asked to delete their copy too, or to keep it for themselves."; return $null }
      'unshare' { [void]$X.Used.Add("missing:$Sid"); $pub.unshared[$Sid] = $X.Now; [void]$state.pairs.Remove($Sid)
                  Add-Line $X.Extra 'out' 'unshare' (Get-ContactName $other) "  STOP SHARING the contact `"$(Get-ContactName $other)`", as you chose. $Peer_ keeps their copy."; return $null }
      default   { $X.Missing += , @{ sid = $Sid; name = (Get-ContactName $other); card = (Get-PersonCard $other) }; Add-PAudit @{ action = 'missing-here:needs-human'; sid = $Sid }; return $null }
    }
  }

  # ---- I tagged it Shared + Deleted
  if ($me_['_deleteTag'] -and (Test-Shared $me_)) {
    if (-not $peer -and ($base -or $X.PeerBad)) { return $null }                     # wait until the colleague's file can be read
    if ($other) {
      $seen = if ($pair -and $pair.ContainsKey('seen')) { [string]$pair['seen'] } else { '' }
      $known = ($seen -and (Test-Version $other $seen)) -or ($own -and (Test-SameContent $other $own)) -or ($base -and (Test-SameContent $other $base)) -or (Test-SameContent $other $me_)
      if (-not $known) {
        $X.OwnKept++
        Add-Line $X.Kept 'in' 'kept' (Get-ContactName $me_) "  KEPT the contact `"$(Get-ContactName $me_)`" although you tagged it Deleted: $Peer_ changed it and you had not seen that yet. Their change was added and the Deleted tag removed. If you still want it gone, tag it Deleted again."
        return (Set-CategoryWrite (New-OwnPlan $Sid $base $me_ $other) $me_)
      }
    }
    $X.OwnDeletes++
    return (New-DeletePlan $Sid $base $me_ $other (Get-VersionHash $(if ($other) { $other } elseif ($own) { $own } else { $me_ })) $false)
  }

  if (-not $peer) { if ($base) { return $null } }
  # ---- unsharing: by me (tag removed or marked Private) or by the colleague
  if (-not $base -and -not (Test-Shared $me_) -and $me_['_syncId']) {
    if ($sent) { $base = Remove-Meta $me_ } else { Add-PAudit @{ action = 'skip:untagged-with-syncid-and-no-link'; sid = $Sid }; return $null }
  }
  $theirUnshare = $peer -and -not $other -and ($peer.Unshared -contains $Sid)
  if ($theirUnshare -or ($dec["delete:$Sid"] -eq 'keep' -and $peer -and -not $other -and $peer.Deleted.ContainsKey($Sid))) {
    if (-not $theirUnshare) { [void]$X.Used.Add("delete:$Sid") }
    $other = Copy-Contact $me_; $other['categories'] = @(); if (-not $base) { $base = Remove-Meta $me_ }
    return (New-OwnPlan $Sid $base $me_ $other)
  }
  if (-not (Test-Shared $me_)) { return (New-OwnPlan $Sid $base $me_ $other) }       # with a base this unshares; without one it does nothing

  # ---- the colleague no longer lists it
  if ($peer -and -not $other) {
    if ($peer.Deleted.ContainsKey($Sid)) {
      $mark = [string]$peer.Deleted[$Sid]
      if ((Test-Version $me_ $mark) -or ($base -and (Test-SameContent $me_ $base))) { return (New-DeletePlan $Sid $base $me_ $null (Get-VersionHash $me_) $true) }
      $nm = Get-ContactName $me_; $det = @()
      if ($base) { foreach ($f in @(Get-ChangedFields $me_ $base)) { if ($f -notin $script:AutoFields) { $det += "      $(Format-FieldLabel $f): last agreed `"$(Format-FieldValue $f $base[$f])`", now `"$(Format-FieldValue $f $me_[$f])`"" } } }
      Add-Line $X.Kept 'in' 'kept' $nm "  KEPT the contact `"$nm`". $Peer_ deleted it, but you changed your copy since the version you last agreed on, so your copy wins and it will be shared again. Fields that differ:" $det
      Add-PAudit @{ action = 'peer-deleted-but-kept'; sid = $Sid }; return $null
    }
    if ($base) { Add-PAudit @{ action = 'not-in-colleagues-file:kept'; sid = $Sid }; return $null }     # missing there without a marker: never a delete
  }
  if (-not $other) { return (New-OwnPlan $Sid $null $me_ $null) }                    # my new share: stamp it, publish it

  # ---- both of us have it: three-way merge
  # They confirmed exactly what I last published, so THAT is our common starting point, even if I still remember an older one. Without this, a colleague who
  # takes my edit and then changes it back would look as if they had never seen it, and the two copies would silently stay different.
  if ($own -and $peer.Confirmed.ContainsKey($Sid) -and (Test-Version $own $peer.Confirmed[$Sid])) { $base = Remove-Meta $own }
  $conf = @((Merge-ContactFields $base $me_ $other).Conflicts)
  if ($peer.Resolved.ContainsKey($Sid)) { $diff = @(Get-ChangedFields $me_ $other); $conf = @(@($conf) + @($peer.Resolved[$Sid].Keys | Where-Object { $diff -contains $_ }) | Select-Object -Unique) }   # also when I made a choice myself: we may both have chosen "mine"
  if ($conf.Count) {
    $base = if ($base) { Copy-Contact $base } else { @{} }
    foreach ($f in $conf) {
      $mv = if ($me_.ContainsKey($f)) { $me_[$f] } else { '' }; $tv = if ($other.ContainsKey($f)) { $other[$f] } else { '' }
      $take = ''
      if ($f -in $script:AutoFields) { $take = if ([string]::CompareOrdinal((Get-Canon $f $mv), (Get-Canon $f $tv)) -lt 0) { 'mine' } else { 'theirs' } }    # nobody chose "File as": settle it the same way on both PCs
      $key = "conflict:${Sid}:$f"
      if (-not $take -and $dec.ContainsKey($key)) { $take = [string]$dec[$key]; [void]$X.Used.Add($key) 
        if ($take -eq 'mine') { if (-not $pub.resolved.ContainsKey($Sid)) { $pub.resolved[$Sid] = @{} }; $pub.resolved[$Sid][$f] = Get-FieldHash $f $tv } }
      if (-not $take -and $peer.Resolved.ContainsKey($Sid) -and $peer.Resolved[$Sid].ContainsKey($f) -and [string]$peer.Resolved[$Sid][$f] -eq (Get-FieldHash $f $mv)) {
        # The colleague saw exactly this value of mine and chose theirs. If I chose mine at the same moment, one of us has to win: the first address in the alphabet.
        $alsoMe = $pub.resolved.ContainsKey($Sid) -and $pub.resolved[$Sid].ContainsKey($f)
        if (-not $alsoMe -or [string]::CompareOrdinal($X.Me.ToLowerInvariant(), $Peer_.ToLowerInvariant()) -gt 0) { $take = 'theirs' } else { $take = 'mine' }
      }
      if ($take -eq 'mine') { $base[$f] = $tv } elseif ($take -eq 'theirs') { $base[$f] = $mv; if ($pub.resolved.ContainsKey($Sid)) { [void]$pub.resolved[$Sid].Remove($f) } }
    }
  }
  $p = New-OwnPlan $Sid $base $me_ $other
  if ($X.ForceShared.ContainsKey($Sid)) { $p = Set-CategoryWrite $p $me_ }
  $p
}

function Get-RunMessage($Summary) {
  switch ($Summary.Status) {
    'ok' { 'Finished normally.' }
    'errors' { 'Finished, but some contacts could not be updated (see the FAILED lines). Everything else was synced.' }
    'aborted-write-cap' { 'STOPPED SAFELY: more changes were planned than the limit allows. Nothing was changed. The planned changes are listed.' }
    'needs-approval' { 'WAITING FOR YOU: there are more changes than the automatic sync is allowed to make by itself. Nothing was changed.' }
    'plan-changed' { 'Something changed since you looked at the list, so nothing was done. Please look at the new list.' }
    'cancelled' { 'Cancelled. Nothing was changed.' }
    'peer-snapshot-invalid' { "Your colleague's file looked incomplete or damaged, so nothing was imported or deleted. Try again in a few minutes." }
    'peer-snapshot-newer' { "Your colleague has a newer version of this tool. Nothing was imported. Please update this PC." }
    'peer-snapshot-old' { "Your colleague's file is OLDER than the one you last received (someone may have restored an old version). Nothing was imported." }
    default { [string]$Summary.Status }
  }
}

function Invoke-PeerSync {
  param(
    [Parameter(Mandatory)]$Client,      # single-mailbox client: side 'A' = MY mailbox. Nothing else is reachable.
    [Parameter(Mandatory)]$Store,       # my private data folder (state, backups, audit, control.json)
    [Parameter(Mandatory)]$Exchange,    # shared folder (store-shaped): I write snapshot-<Me>.json, read snapshot-<Peer>.json
    [Parameter(Mandatory)][string]$Me, [Parameter(Mandatory)][string]$Peer,
    [switch]$Live, [int]$MaxWrites = 50, [int]$MaxDeletes = 10, [string]$RunId = ([guid]::NewGuid().ToString('n').Substring(0, 8)),
    [scriptblock]$Approve = $null,      # interactive: gets the preview, returns $true to go ahead. Replaces the limits: a person looked.
    [string]$ApprovedHash = '',         # the preview a person approved in the window; if the plan is different by now, nothing is done
    [switch]$Auto,                      # nobody is watching: the limits apply, and deletes made by the colleague wait for a person
    [switch]$TakeDeletes,               # carry out deletes made by the colleague without asking. Only for tests: normally each one waits until a person approves it.
    [switch]$DeletesOnly,               # carry out the decisions about deletes and nothing else (apart from sending what I share, as with -SendOnly)
    [string]$StartedBy = '',            # for the log
    [switch]$SendOnly,                  # right after a save in the window: publish my shared contacts, but bring nothing in, delete nothing and carry out no answers. All that waits for a normal sync.
    [int]$RetentionDays = 90
  )
  if ($DeletesOnly) { $SendOnly = $true }; $watch = [Diagnostics.Stopwatch]::StartNew()
  $script:PRun = $RunId; $script:PAudit = New-Object System.Collections.ArrayList; $script:PItems = $null
  $summary = @{ RunId = $RunId; Mode = 'dry-run'; Status = 'ok'; Writes = 0; Planned = 0; Deletes = 0; Conflicts = 0; Review = 0; Missing = 0; Held = 0; Waiting = 0; In = 0; Out = 0; Failed = 0; Repaired = ''; PeerLast = ''; Published = $false; PeerGeneration = $null; PreviewHash = '' }

  $control = Get-StoreJson $Store 'control.json'
  if ($control -and $control.ContainsKey('enabled') -and -not $control['enabled']) { $summary.Status = 'disabled'; return $summary }
  $liveOk = $Live -and $control -and $control.ContainsKey('dryRun') -and ($control['dryRun'] -eq $false)
  if ($Live -and -not $liveOk) { Add-PAudit @{ action = 'live-requested-but-control.json-not-armed:running-dry' } }
  $dry = -not $liveOk; $summary.Mode = if ($dry) { 'dry-run' } else { 'live' }
  if (-not (& $Store.Lock 'run.lock' 30)) { $summary.Status = 'locked'; return $summary }
  $chg = New-Object System.Collections.ArrayList; $open = @(); $wc = @(); $review = @{}; $peerSnap = $null; $pubCount = 0; $sent = @(); $script:PLogOwn = 0; $finished = $false
  $attention = @{ conflicts = @(); duplicates = @(); missing = @(); deletes = @() }; $preview = @(); $sentDeletes = @()
  try {
    $fixed = @(foreach ($f in 'state.json', 'decisions.json', 'backups/last.json') { if (Repair-JsonFile $Store $f) { $f; Add-PAudit @{ action = "damaged-file-put-aside:$f" } } }); $summary.Repaired = $fixed -join ', '
    $state = Get-StoreJson $Store 'state.json'
    if (-not $state) { $state = @{} }
    foreach ($k in 'pairs', 'review', 'held') { if (-not $state.ContainsKey($k) -or $null -eq $state[$k]) { $state[$k] = @{} } }
    if (-not $state.ContainsKey('published') -or $null -eq $state['published']) { $state['published'] = @{ sids = @(); hash = ''; generation = 0 } }
    foreach ($k in 'unshared', 'deleted', 'resolved') { if (-not $state.published.ContainsKey($k) -or $null -eq $state.published[$k]) { $state.published[$k] = @{} } }
    $decisions = Get-StoreJson $Store 'decisions.json'; if (-not $decisions -or ($SendOnly -and -not $DeletesOnly)) { $decisions = @{} }
    if ($DeletesOnly) { foreach ($k in @($decisions.Keys)) { if ($k -notlike 'delete:*' -and $k -notlike 'missing:*') { [void]$decisions.Remove($k) } } }
    $nowIso = (Get-Date).ToUniversalTime().ToString('o')

    Write-Host "[1/5] Reading your contacts from Outlook ($Me)..." -ForegroundColor Cyan
    $listed = & $Client.ListAll 'A'; $own = @(@($listed) | ForEach-Object { ConvertTo-OwnView $_ }); $script:PLogOwn = $own.Count
    $nShared = @($own | Where-Object { Test-Shared $_ }).Count; $nPriv = @($own | Where-Object { $_['_private'] }).Count; $nLinked = @($own | Where-Object { $_['_syncId'] }).Count
    Write-Host "   Found $($own.Count) contact(s) in your Contacts folder."
    Write-Host "     $nShared tagged 'Shared' (these are sent to your colleague), $nPriv marked Private (never sent), $($own.Count - $nShared) not shared."
    if ($nLinked) { Write-Host "     $nLinked already linked to your colleague's copies." }

    # ---- peer snapshot (never trusted blindly)
    Write-Host "[2/5] Reading $Peer's shared file from SharePoint/the exchange location..." -ForegroundColor Cyan
    $text = & $Exchange.GetText "snapshot-$Peer.json"
    if (-not $text) { Add-PAudit @{ action = 'peer-snapshot-missing' }; Write-Host '   No file from your colleague yet (they have not published).' }
    else {
      try {
        $peerSnap = Read-Snapshot $text $Peer; $summary.PeerGeneration = $peerSnap.Generation; $summary.PeerLast = $peerSnap.Generated
        $lastGen = if ($state.ContainsKey('peerGeneration') -and $state['peerGeneration']) { [int]$state['peerGeneration'] } else { 0 }
        if ($peerSnap.Generation -lt $lastGen -and $decisions['peer-older'] -ne 'accept') { Add-PAudit @{ action = 'peer-snapshot-OLDER'; got = $peerSnap.Generation; had = $lastGen }; $peerSnap = $null; $summary.Status = 'peer-snapshot-old' }
        else { Write-Host "   Found it: version $($peerSnap.Generation), $(@($peerSnap.Contacts.Keys).Count) shared contact(s), file complete." }
      } catch { Add-PAudit @{ action = "peer-snapshot-REJECTED:$($_.Exception.Message)" }; $peerSnap = $null; $summary.Status = if ($_.Exception.Message -like 'unsupported snapshot version*') { 'peer-snapshot-newer' } else { 'peer-snapshot-invalid' } }
    }
    $healthy = $summary.Status; $acceptOlder = $decisions['peer-older'] -eq 'accept'
    $ownSnap = $null                                 # what I last published
    try { $ot = & $Exchange.GetText "snapshot-$Me.json"; if ($ot) { $ownSnap = Read-Snapshot $ot $Me } } catch { Add-PAudit @{ action = 'own-snapshot-unreadable:will-republish' } }
    if ($ownSnap -and $ownSnap.Generation -gt [int]$state.published['generation']) {
      Write-Host '   This PC does not remember your last sync (a new PC, or you synced from another one). Picking up from your shared file.' -ForegroundColor Yellow
      Add-PAudit @{ action = 'state-behind-own-snapshot:rebuilt'; had = [int]$state.published['generation']; snapshot = $ownSnap.Generation }
      Restore-StateFromSnapshot $state $ownSnap $peerSnap
    } elseif ([int]$state.published['generation'] -gt 0 -and (-not $ownSnap -or $ownSnap.Generation -lt [int]$state.published['generation'])) { $state.published['hash'] = '' }   # my file was damaged, removed or rolled back: publish again
    $pub = $state['published']

    # ---- which of my contacts belongs to which sync ID
    $sel = Select-OwnItems $own $state.pairs; $mine = $sel.Mine
    Complete-Journal $state $mine
    $newOwn = @($own | Where-Object { -not $_['_syncId'] -and (Test-Shared $_) }) + @($sel.Copies)
    foreach ($sid in @($mine.Keys)) {
      if ($pub.deleted.ContainsKey($sid) -and (Test-Shared $mine[$sid])) {          # I deleted this one, yet it is back: someone took it out of Deleted Items. Treat it as a new contact.
        $it = $mine[$sid]; $it['_deleteTag'] = $false; $it['_recovered'] = $true; $newOwn += , $it; [void]$mine.Remove($sid); Add-PAudit @{ action = 'recovered-after-delete:shared-as-new'; sid = $sid }
      }
    }
    $forceShared = @{}
    if ($peerSnap) {
      # Someone my colleague shares and I do not have yet: is it a person already in my contacts?
      $index = @{}; foreach ($it in $own) { if (-not $it['_syncId']) { foreach ($k in @(Get-MatchKeys $it)) { if (-not $index.ContainsKey($k)) { $index[$k] = @() }; $index[$k] += , $it } } }
      $cand = @{}; $claims = @{}
      foreach ($sid in @($peerSnap.Contacts.Keys)) {
        if ($mine.ContainsKey($sid) -or $state.pairs.ContainsKey($sid) -or $pub.unshared.ContainsKey($sid) -or $pub.deleted.ContainsKey($sid) -or @($pub['sids']) -contains $sid) { continue }
        $pc = $peerSnap.Contacts[$sid]; $hits = @{}; foreach ($k in @(Get-MatchKeys $pc)) { if ($index.ContainsKey($k)) { foreach ($it in $index[$k]) { $hits[$it['_id']] = $it } } }
        $same = @(); $maybe = @(); foreach ($it in $hits.Values) { switch (Compare-Person $pc $it) { 'same' { $same += , $it } 'maybe' { $maybe += , $it } } }
        if ($same.Count + $maybe.Count) { $cand[$sid] = @{ Same = $same; All = @($same + $maybe) }; foreach ($it in $same) { $claims[$it['_id']] = 1 + [int]$claims[$it['_id']] } }
      }
      $taken = @{}
      foreach ($sid in @($cand.Keys)) {                                              # what a person decided comes first
        $d = [string]$decisions["dup:$sid"]
        if ($d -eq 'different') { [void]$cand.Remove($sid) }
        elseif ($d -like 'same:*') { $pick = @($cand[$sid].All | Where-Object { $_['_id'] -eq $d.Substring(5) })[0]
          if ($pick -and -not $pick['_private'] -and -not $taken.ContainsKey($pick['_id'])) { $taken[$pick['_id']] = $sid; if (-not (Test-Shared $pick)) { $pick['categories'] = @('Shared'); $forceShared[$sid] = $true }; $mine[$sid] = $pick; [void]$cand.Remove($sid) } }
      }
      foreach ($sid in @($cand.Keys)) {
        $s = @($cand[$sid].Same)
        if ($s.Count -eq 1 -and (Test-Shared $s[0]) -and $claims[$s[0]['_id']] -eq 1 -and -not $taken.ContainsKey($s[0]['_id'])) { $taken[$s[0]['_id']] = $sid; $mine[$sid] = $s[0]; Add-PAudit @{ action = 'adopt-existing-pair'; sid = $sid } }
        else { $review[$sid] = 'possible-duplicate'; foreach ($it in $cand[$sid].All) { if (-not $taken.ContainsKey($it['_id'])) { $taken[$it['_id']] = '?' } }      # '?' = hold my copy back too until a person has decided
               $attention.duplicates += , @{ sid = $sid; theirs = (Get-PersonCard $peerSnap.Contacts[$sid]); candidates = @($cand[$sid].All | ForEach-Object { $pcard = Get-PersonCard $_; $pcard['id'] = $_['_id']; $pcard }) }
               Add-PAudit @{ action = 'possible-duplicate:needs-human'; sid = $sid; matches = @($cand[$sid].All).Count } }
      }
      $newOwn = @($newOwn | Where-Object { -not $taken.ContainsKey($_['_id']) })
    }
    foreach ($it in $newOwn) { $mine[[guid]::NewGuid().ToString()] = $it }           # my brand-new shares: get a sync ID, published below
    $summary.Review = $review.Count

    $sids = [ordered]@{}
    foreach ($k in $mine.Keys) { $sids[$k] = $true }
    foreach ($k in @($state.pairs.Keys) + @($pub.deleted.Keys)) { $sids[$k] = $true }
    if ($peerSnap) { foreach ($k in $peerSnap.Contacts.Keys) { if (-not $review.ContainsKey($k)) { $sids[$k] = $true } } }

    Write-Host '[3/5] Comparing your contacts with your colleague''s, one by one...' -ForegroundColor Cyan
    # ---- plan (my mailbox only)
    $X = @{ State = $state; PeerSnap = $peerSnap; PeerBad = ($healthy -ne 'ok'); OwnSnap = $ownSnap; Mine = $mine; Decisions = $decisions; Used = (New-Object System.Collections.ArrayList); ForceShared = $forceShared
            Me = $Me; Peer = $Peer; Now = $nowIso; Missing = @(); Kept = (New-Object System.Collections.ArrayList); Extra = (New-Object System.Collections.ArrayList); OwnDeletes = 0; OwnKept = 0 }
    $script:PItems = New-Object System.Collections.ArrayList
    $plans = New-Object System.Collections.ArrayList
    foreach ($sid in @($sids.Keys)) {
      $pl = Resolve-Contact $X $sid; if (-not $pl) { continue }
      if ($pl.Cur['A'] -and $pl.Cur['A'].ContainsKey('_recovered')) { $pl = Set-CategoryWrite $pl $pl.Cur['A'] }
      if ($pl.Incoming -and -not $TakeDeletes -and $decisions["delete:$sid"] -ne 'approve') {      # the colleague deleted it: my copy only goes when I say so
        if (-not $state.held.ContainsKey($sid)) { $state.held[$sid] = $nowIso }; if ($SendOnly) { $summary.Waiting++ }
        $attention.deletes += , @{ sid = $sid; name = (Get-ContactName $pl.Cur['A']); card = (Get-PersonCard $pl.Cur['A']); since = [string]$state.held[$sid] }; Add-PAudit @{ action = 'delete-by-colleague:waits-for-a-person'; sid = $sid }; continue
      }
      if ($pl.Incoming) { [void]$X.Used.Add("delete:$sid") }
      $creates = @($pl.Ops | Where-Object { $_.Kind -eq 'create' }).Count
      $decided = $DeletesOnly -and ($decisions.ContainsKey("delete:$sid") -or $decisions.ContainsKey("missing:$sid")) -and ($pl.MarkDeleted -or $pl.Result.Unlinked -or $creates)
      if ($SendOnly -and -not $decided -and ($pl.MarkDeleted -or $creates -or @($pl.Ops | Where-Object { $_.Fields.Count }).Count)) { $summary.Waiting++; Add-PAudit @{ action = 'send-only:waits-for-a-normal-sync'; sid = $sid }; continue }
      [void]$plans.Add($pl)
    }
    foreach ($k in @($state.held.Keys)) { if ($peerSnap -and @($attention.deletes | ForEach-Object { $_.sid }) -notcontains $k) { [void]$state.held.Remove($k) } }
    if ($peerSnap) { $sentDeletes = @(foreach ($k in @($pub.deleted.Keys)) { if ($peerSnap.Contacts.ContainsKey($k) -and -not $mine.ContainsKey($k)) { @{ sid = $k; name = (Get-ContactName $peerSnap.Contacts[$k]); at = [string]$pub.deleted[$k]['at'] } } }) }      # my deletes that the colleague has not decided about
    $attention.missing = @($X.Missing); $summary.Missing = @($X.Missing).Count; $summary.Held = @($attention.deletes).Count

    $kc = @{ create = 0; edit = 0; delete = 0; link = 0 }
    foreach ($pl in $plans) { foreach ($o in $pl.Ops) { if ($o.Kind -eq 'create') { $kc.create++ } elseif ($o.Kind -eq 'delete') { $kc.delete++ } elseif ($o.Fields.Count) { $kc.edit++ } else { $kc.link++ } } }
    $summary.Planned = $kc.create + $kc.edit + $kc.delete + $kc.link
    $realWrites = $kc.create + $kc.edit + $kc.delete; $summary.Deletes = $kc.delete + ($X.OwnDeletes - @($plans | Where-Object { $_.MarkDeleted -and -not $_.Incoming }).Count)
    $nConf = 0; foreach ($pl in $plans) { $nConf += @($pl.Result.Conflicts).Count }
    Write-Host "   Compared $(@($sids.Keys).Count) contact(s). In YOUR mailbox: $($kc.create) to add from your colleague, $($kc.edit) to update, $($kc.delete) to delete$(if ($kc.link) { ", $($kc.link) to mark as shared (no visible change)" })."
    if ($nConf) { Write-Host "     $nConf field(s) were edited on both sides and need a person to choose (see the conflicts list)." -ForegroundColor Yellow }
    if ($review.Count) { Write-Host "     $($review.Count) contact(s) may already be in your Outlook under another entry: you need to say whether they are the same person." -ForegroundColor Yellow }
    if ($summary.Missing) { Write-Host "     $($summary.Missing) shared contact(s) are no longer in your Contacts folder. Your colleague's copies are safe; you need to say what you meant." -ForegroundColor Yellow }

    # ---- the preview: exactly what will happen, in words. A person approves THIS; its fingerprint proves nothing changed in between.
    $would = New-Object System.Collections.ArrayList
    foreach ($l in $X.Kept) { [void]$would.Add($l) }
    foreach ($pl in $plans) { Add-ChangeLines $would $pl $true $Peer }
    $after = @{}; foreach ($k in $mine.Keys) { if (Test-Shared $mine[$k]) { $after[$k] = Remove-Meta $mine[$k] } }
    foreach ($pl in $plans) { if ($pl.Result.A -and (Test-Shared $pl.Result.A)) { $after[$pl.Sid] = Remove-Meta $pl.Result.A } else { [void]$after.Remove($pl.Sid) } }
    $oldPub = if ($ownSnap) { $ownSnap.Contacts } else { $null }; $peerC = if ($peerSnap) { $peerSnap.Contacts } else { $null }
    $unshNow = @(@($pub.unshared.Keys) + @($plans | Where-Object { $_.Result.Unlinked } | ForEach-Object { $_.Sid })); $delNow = @($plans | Where-Object { $_.MarkDeleted -and -not $_.Incoming } | ForEach-Object { $_.Sid })
    $wouldSend = @(@($X.Extra) + @(Get-SentLines $oldPub $after $unshNow $delNow $Peer $true $peerC))
    $preview = @($script:PItems.ToArray()); $script:PItems = $null
    $summary.In = @($preview | Where-Object { $_.dir -eq 'in' -and $_.kind -notin 'kept', 'link' }).Count; $summary.Out = @($preview | Where-Object { $_.dir -eq 'out' }).Count
    $summary.PreviewHash = Get-Sha256 ((@($preview | ForEach-Object { "$($_.dir)|$($_.kind)|$($_.name)|" + (@($_.details) -join '|') }) | Sort-Object) -join "`n")

    foreach ($pl in $plans) { foreach ($f in @($pl.Result.Conflicts)) { $a = $pl.Cur['A']; $b = $pl.Cur['B']; $wc += , @{ sid = $pl.Sid; name = (Get-ContactName $a); field = $f; label = (Format-FieldLabel $f); mine = (Format-FieldValue $f $a[$f]); theirs = (Format-FieldValue $f $b[$f]) } } }
    $attention.conflicts = $wc

    if ($dry) { $chg = $would; $sent = $wouldSend }
    else {
      $stop = ''
      $count = @($preview | Where-Object { $_.kind -ne 'kept' }).Count
      if ($ApprovedHash) { if ($ApprovedHash -ne $summary.PreviewHash) { $stop = 'plan-changed' } }
      elseif ($Approve) { if ($count -and -not (& $Approve @{ Changes = $preview; Lines = @(@($would) + $wouldSend); Deletes = $summary.Deletes })) { $stop = 'cancelled' } }
      elseif ($DeletesOnly) { }                                                      # a person decided about every single one
      elseif ($realWrites -gt $MaxWrites -or $summary.Deletes -gt $MaxDeletes) { $stop = if ($Auto) { 'needs-approval' } else { 'aborted-write-cap' } }
      if ($stop) { Add-PAudit @{ action = "STOP:$stop"; writes = $realWrites; deletes = $summary.Deletes; maxWrites = $MaxWrites; maxDeletes = $MaxDeletes }; $summary.Status = $stop; $chg = $would; $sent = $wouldSend; $finished = $true; return $summary }
      foreach ($l in $X.Kept) { [void]$chg.Add($l) }
    }

    # ---- backup: always before live writes; in dry-run at most every 12h
    $lastB = Get-StoreJson $Store 'backups/last.json'
    $needBackup = if ($dry) { (-not $lastB) -or (((Get-Date).ToUniversalTime() - [datetime]::Parse($lastB['ts']).ToUniversalTime()).TotalHours -ge 12) } else { $summary.Planned -gt 0 -and (-not $SendOnly -or $DeletesOnly) }      # send-only changes no contact details
    if ($needBackup) {
      $raw = @($own | ForEach-Object { if ($_.ContainsKey('_raw') -and $_['_raw']) { $_['_raw'] } else { $rw = Remove-Meta $_; $rw['categories'] = @($_['_allCats']); $rw } })
      Set-StoreJson $Store "backups/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.json" $raw
      Set-StoreJson $Store 'backups/last.json' @{ ts = $nowIso; run = $RunId }
    }

    # ---- execute
    Write-Host "[4/5] $(if ($dry) { 'TEST RUN: nothing is written...' } else { 'Applying the changes to your Outlook contacts...' })" -ForegroundColor Cyan
    if (-not $dry) {
      # Write down what cannot be worked out afterwards BEFORE doing it, so a cut-off run is finished correctly next time.
      $state['journal'] = @{}
      foreach ($pl in $plans) {
        if ($pl.MarkDeleted) { $state.journal[$pl.Sid] = @{ kind = 'delete'; at = $nowIso; digest = $pl.MarkDeleted } }
        elseif ($pl.Result.Unlinked) { $state.journal[$pl.Sid] = @{ kind = 'unshare'; at = $nowIso } }
        elseif (@($pl.Ops | Where-Object { $_.Kind -eq 'create' }).Count) { $state.journal[$pl.Sid] = @{ kind = 'create'; at = $nowIso } }
      }
      if ($state.journal.Count) { Set-StoreJson $Store 'state.json' $state }
      $pi = 0; $ptotal = $plans.Count
      foreach ($plan in @($plans)) {
        $pi++; Write-Progress -Activity 'Updating your contacts' -Status "$pi of $ptotal" -PercentComplete ([int](100 * $pi / $ptotal))
        $sid = $plan.Sid; $w = $null; $failed = $false; $skip = $false
        for ($attempt = 0; $attempt -lt 3; $attempt++) {
          try {
            foreach ($op in $plan.Ops) {
              Add-PAudit @{ action = $op.Kind; sid = $sid; fields = @($op.Fields); linked = [bool]$op.Linked; shared = [bool]$op.Shared }
              $w = ConvertTo-OwnView (Invoke-Op $Client $op); $summary.Writes++
            }
            break
          } catch {
            if ($_.Exception.Message -like 'PRECONDITION*' -and $attempt -lt 2) {
              # Outlook changed this contact while we were working: read it again and merge again
              Add-PAudit @{ action = 'retry:etag-mismatch'; sid = $sid }
              $fresh = ConvertTo-OwnView (& $Client.Get 'A' $plan.Cur['A']['_id'])
              if (-not $fresh -or $fresh['_deleteTag']) { $skip = $true; break }         # it disappeared or was tagged for deletion this very moment: next run decides
              $p2 = New-OwnPlan $sid $plan.Base $fresh $plan.Cur['B']; if ($plan.ContainsKey('ForceCategories')) { $fresh['categories'] = @('Shared'); $p2 = Set-CategoryWrite (New-OwnPlan $sid $plan.Base $fresh $plan.Cur['B']) $fresh }
              $plan = $p2; continue
            }
            Add-PAudit @{ action = "ERROR:$($_.Exception.Message)"; sid = $sid }; $summary.Status = 'errors'; $failed = $true
            $nm = Get-ContactName $(if ($plan.Cur['A']) { $plan.Cur['A'] } else { $plan.Cur['B'] }); [void]$chg.Add("  FAILED    $nm  ($($_.Exception.Message))"); break
          }
        }
        if ($failed -or $skip) { continue }
        Add-ChangeLines $chg $plan $false $Peer
        $r = $plan.Result
        foreach ($act in $r.Actions) { Add-PAudit @{ action = "decision:$act"; sid = $sid } }
        if ($r.Unlinked) { [void]$state.pairs.Remove($sid); $pub.unshared[$sid] = $nowIso; continue }
        if ($plan.MarkDeleted) { $pub.deleted[$sid] = @{ at = $nowIso; digest = $plan.MarkDeleted }; if (-not $plan.Cur['B']) { [void]$state.pairs.Remove($sid) }; continue }
        if ($r.A) { [void]$pub.deleted.Remove($sid) }
        if ($plan.PendingNewShare -or -not $r.A) { continue }                          # the colleague has not received it yet: nothing agreed
        $c = $plan.Cur['A']; $theirs = $plan.Cur['B']
        $old = if ($state.pairs.ContainsKey($sid)) { $state.pairs[$sid] } else { $null }
        $entry = @{ base = (Remove-Meta (Get-AdjustedBase $r.Base $plan.Base $theirs)); tomb = $false; conflicts = @(); id = $(if ($w) { $w['_id'] } elseif ($c) { $c['_id'] } else { '' }); lastWritten = $(if ($w) { $w['_etag'] } elseif ($old) { $old['lastWritten'] } else { '' }); seen = (Get-VersionHash $theirs) }
        # A conflict stays open until the two copies really agree on that field: never drop it just because a run did not re-flag it.
        $oldC = @(); if ($old -and $old.ContainsKey('conflicts')) { $oldC = @($old['conflicts'] | Where-Object { $_ }) }
        $mineNow = if ($w) { $w } else { $c }; $fresh = @($r.Conflicts); $settled = @($X.Used | Where-Object { $_ -like "conflict:${sid}:*" } | ForEach-Object { ($_ -split ':', 3)[2] })
        foreach ($f in @($fresh + @($oldC | ForEach-Object { [string]$_['field'] }) | Select-Object -Unique)) {
          if ($fresh -notcontains $f -and ($settled -contains $f -or -not (@(Get-ChangedFields $mineNow $theirs) -contains $f) -or ($pub.resolved.ContainsKey($sid) -and $pub.resolved[$sid].ContainsKey($f)))) { continue }
          $was = @($oldC | Where-Object { $_['field'] -eq $f })[0]
          $entry.conflicts += , @{ field = $f; mine = $mineNow[$f]; theirs = $theirs[$f]; modifiedMine = $mineNow['_modified']; name = (Get-ContactName $mineNow); firstSeen = $(if ($was -and $was.ContainsKey('firstSeen')) { $was['firstSeen'] } else { $nowIso }) }
        }
        $state.pairs[$sid] = $entry
      }
      Write-Progress -Activity 'Updating your contacts' -Completed
      # decisions that were carried out are done; "different person" stays until the contact exists here
      # The file is read again: an answer given in the window while this run was busy must not get lost.
      $decisions = Get-StoreJson $Store 'decisions.json'; if (-not $decisions) { $decisions = @{} }; $had = $decisions.Count
      foreach ($k in @($X.Used)) { [void]$decisions.Remove($k) }
      if ($peerSnap) { foreach ($k in @($decisions.Keys)) { if ($k -like 'delete:*' -and (-not $peerSnap.Deleted.ContainsKey($k.Substring(7)) -or -not $mine.ContainsKey($k.Substring(7)))) { [void]$decisions.Remove($k) } } }      # an old OK must never apply to a later delete
      foreach ($k in @($decisions.Keys)) { if ($k -like 'dup:*' -and $state.pairs.ContainsKey($k.Substring(4))) { [void]$decisions.Remove($k) } }
      # my "keep mine" choices are done once the colleague's value is no longer the one I rejected
      foreach ($k in @($pub.resolved.Keys)) { foreach ($f in @($pub.resolved[$k].Keys)) { if ($peerSnap -and (-not $peerSnap.Contacts.ContainsKey($k) -or (Get-FieldHash $f $peerSnap.Contacts[$k][$f]) -ne [string]$pub.resolved[$k][$f])) { [void]$pub.resolved[$k].Remove($f) } }; if (-not $pub.resolved[$k].Count) { [void]$pub.resolved.Remove($k) } }
      if ($peerSnap) { $state['peerGeneration'] = $peerSnap.Generation; if ($acceptOlder) { [void]$decisions.Remove('peer-older') } }
      $state['journal'] = @{}; $state['review'] = $review
      Set-StoreJson $Store 'state.json' $state; if ($decisions.Count -ne $had) { Set-StoreJson $Store 'decisions.json' $decisions }       # Outlook is changed now: remember that BEFORE trying to publish
    }

    # ---- conflicts report (file log)
    foreach ($sid in @($state.pairs.Keys)) { foreach ($cf in @($state.pairs[$sid]['conflicts'])) { if ($cf) { $open += , (@{ sid = $sid } + $cf) } } }
    $summary.Conflicts = if ($dry) { $wc.Count } else { $open.Count }
    if ($dry) {
      $kinds = @{}; foreach ($k in 'create', 'delete') { if ($kc[$k]) { $kinds[$k] = $kc[$k] } }; if ($kc.edit + $kc.link) { $kinds['patch'] = $kc.edit + $kc.link }
      Set-StoreJson $Store 'reports/dry-run-latest.json' @{ generated = $nowIso; run = $RunId; wouldWriteToMyMailbox = $kinds; wouldConflict = $wc; needsReview = $review.Count; missingHere = $summary.Missing; peerGeneration = $summary.PeerGeneration; wouldPublish = 'not in dry-run' }
    } else {
      Set-StoreJson $Store 'conflicts/open.json' @{ generated = $nowIso; conflicts = $open }
      $md = "# Open contact conflicts ($($open.Count))`n`nEach entry stays here until both copies match. Choose a value in the Contact Sync window, or edit one copy in Outlook so they agree.`n"
      foreach ($c in $open) { $md += "`n- **$($c.name)**, $(Format-FieldLabel $c.field): yours = $(Format-FieldValue $c.field $c.mine), your colleague's = $(Format-FieldValue $c.field $c.theirs)" + $(if ($c.ContainsKey('firstSeen')) { " (open since $(([datetime]$c.firstSeen).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))" } else { '' }) }
      & $Store.PutText 'conflicts/open.md' $md

      # ---- publish my snapshot. One contact that failed does not hold back the others: only what is really in my mailbox is published.
      Write-Host '[5/5] Publishing your shared contacts so your colleague can read them...' -ForegroundColor Cyan
      $final = & $Client.ListAll 'A'; $contacts = @{}
      $fsel = Select-OwnItems @(@($final) | ForEach-Object { ConvertTo-OwnView $_ }) $state.pairs
      foreach ($k in $fsel.Mine.Keys) { if ((Test-Shared $fsel.Mine[$k]) -and -not $pub.unshared.ContainsKey($k) -and -not ($SendOnly -and $pub.deleted.ContainsKey($k))) { $contacts[$k] = Remove-Meta $fsel.Mine[$k] } }
      # A marker may only be forgotten when it is old AND the colleague has acted on it (they no longer list the contact)
      foreach ($k in @($pub.unshared.Keys)) { if ($peerSnap -and -not $peerSnap.Contacts.ContainsKey($k) -and ((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.unshared[$k]).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.unshared.Remove($k) } }
      foreach ($k in @($pub.deleted.Keys)) { if ($peerSnap -and -not $peerSnap.Contacts.ContainsKey($k) -and ((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.deleted[$k]['at']).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.deleted.Remove($k) } }
      $confMap = @{}; foreach ($k in @($contacts.Keys)) { if ($state.pairs.ContainsKey($k) -and $state.pairs[$k]['base']) { $confMap[$k] = Get-VersionHash $state.pairs[$k]['base'] } }
      $delMap = @{}; foreach ($k in $pub.deleted.Keys) { $dg = [string]$pub.deleted[$k]['digest']; $delMap[$k] = if ($dg -match '^[0-9a-f]{64}$') { $dg } else { Get-Sha256 $dg } }
      $sent = @(@($X.Extra) + @(Get-SentLines $oldPub $contacts @($pub.unshared.Keys) $delNow $Peer $false $peerC))
      $h = Get-SnapshotDigest $contacts @($pub.unshared.Keys) $delMap $confMap $pub.resolved
      $stale = -not $pub.ContainsKey('at') -or -not $pub['at'] -or ((Get-Date).ToUniversalTime() - [datetime]::Parse($pub['at']).ToUniversalTime()).TotalHours -gt 20    # refresh now and then, so the colleague can see I am still syncing
      if ($h -ne $pub['hash'] -or $stale) {
        $newGen = [int]$pub['generation'] + $(if ($h -ne $pub['hash']) { 1 } else { 0 })
        & $Exchange.PutText "snapshot-$Me.json" (New-SnapshotText $Me $newGen $contacts @($pub.unshared.Keys | Sort-Object) $delMap $confMap $pub.resolved)
        $summary.Published = ($h -ne $pub['hash']); $pub['generation'] = $newGen; $pub['hash'] = $h; $pub['at'] = $nowIso; $pubCount = @($contacts.Keys).Count; Add-PAudit @{ action = 'published-snapshot'; generation = $newGen; count = $pubCount }
      }
      $pub['sids'] = @($contacts.Keys); Set-StoreJson $Store 'state.json' $state
    }
    $finished = $true
    return $summary
  }
  finally {
    $script:PItems = $null
    if ($summary.Status -ne 'locked') {
      if (-not $finished) { $summary.Status = 'interrupted' }
      $act = @{ generated = (Get-Date).ToUniversalTime().ToString('o'); mode = $summary.Mode; status = $summary.Status; message = (Get-RunMessage $summary); hash = $summary.PreviewHash; me = $Me; peer = $Peer
                applied = ($summary.Mode -eq 'live' -and $summary.Status -in 'ok', 'errors', 'peer-snapshot-invalid', 'peer-snapshot-old', 'peer-snapshot-newer'); failed = @($chg | Where-Object { "$_" -like '  FAILED*' })
                changes = $preview; attention = $attention; sentDeletes = @($sentDeletes); run = $RunId; deletesOnly = [bool]$DeletesOnly; waiting = $summary.Waiting; sendOnly = [bool]$SendOnly; peerLastSync = $(if ($peerSnap) { $peerSnap.Generated } else { '' }); peerCount = $(if ($peerSnap) { @($peerSnap.Contacts.Keys).Count } else { 0 }); own = $script:PLogOwn }
      $summary.Failed = @($act.failed).Count
      try { Set-StoreJson $Store 'reports/preview.json' $act } catch { Write-Warning "Could not write the preview: $($_.Exception.Message)" }
      $shown = @(@($chg) + @($sent) | Where-Object { $_ })
      $todo = $summary.Conflicts + $summary.Review + $summary.Missing + $summary.Held
      Write-Host ''
      if ($shown.Count) { Write-Host $(if ($dry -or -not $act.applied) { 'WHAT WOULD HAPPEN, contact by contact (nothing was changed):' } else { 'WHAT HAPPENED, contact by contact:' }) -ForegroundColor White; foreach ($l in $shown) { $c = if ("$l" -match '^\s*(CREATED|EDITED|DELETED|LINKED|SHARE|EDIT|DELETE)') { 'Green' } elseif ("$l" -match 'KEPT|CONFLICT|FAILED|WOULD') { 'Yellow' } else { 'Gray' }; Write-Host "$l" -ForegroundColor $c } }
      elseif ($summary.Status -ne 'ok') { Write-Host (Get-RunMessage $summary) -ForegroundColor Yellow }
      elseif ($todo) { Write-Host "Nothing was changed, but $todo thing(s) need you to decide." -ForegroundColor Yellow }
      elseif (-not $peerSnap) { Write-Host 'Nothing to do yet: your colleague has not published any contacts.' -ForegroundColor Yellow }
      else { Write-Host 'Nothing needed to change: your contacts and your colleague''s already match.' -ForegroundColor Green }
      if ($act.applied) {
        try { Add-History $Store 'logs/history.txt' $Me $Peer $RunId $chg $sent $RetentionDays } catch { Write-Warning "Could not update the local history file: $($_.Exception.Message)" }
        try { Add-History $Exchange "history-$Me.txt" $Me $Peer $RunId $chg $sent $RetentionDays } catch { Write-Warning "Could not update your history file on SharePoint (the sync itself is fine): $($_.Exception.Message)" }
      }
      try { Write-RunLog $Store $Me $Peer $summary $dry $chg $open $wc $attention $peerSnap $script:PLogOwn $pubCount $sent $StartedBy $watch.Elapsed.TotalSeconds @($sentDeletes) } catch { Write-Warning "Could not write the readable log: $($_.Exception.Message)" }
      # client data is not kept for ever
      try { & $Store.Prune 'backups' $RetentionDays 5; & $Store.Prune 'logs' $RetentionDays 5; & $Store.Prune 'audit' $RetentionDays 5 } catch { Write-Warning "Could not clean up old files: $($_.Exception.Message)" }
    }
    if ($script:PAudit.Count) { & $Store.PutText "audit/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.jsonl" ((@($script:PAudit | ForEach-Object { $_ | ConvertTo-Json -Compress -Depth 5 }) -join "`n") + "`n") }
    & $Store.Unlock 'run.lock'
  }
}

# Read-only: do my shared contacts match what the other person last published (and vice versa)?
function Get-PeerReconciliation {
  param([Parameter(Mandatory)]$Client, [Parameter(Mandatory)]$Exchange, [Parameter(Mandatory)][string]$Peer, $Store = $null)
  $listed = & $Client.ListAll 'A'; $own = @(@($listed) | ForEach-Object { ConvertTo-OwnView $_ })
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

Export-ModuleMember -Function Invoke-PeerSync, Get-PeerReconciliation, Set-PeerDecision
