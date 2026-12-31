# Peer-to-peer sync for 2 to 5 people: each person runs this for THEIR OWN mailbox only.
#   publish : write my Shared contacts to       <exchange>\snapshot-<me>.json      (I am the only writer of that file)
#   import  : read everybody else's             <exchange>\snapshot-<them>.json    and apply what is new to MY mailbox
# The client passed in is single-mailbox, so this code CANNOT write to anyone else's mailbox. Which value is newer is decided by the versions that travel
# with every field (Versions.psm1), so it does not matter through whom, or in which order, a change arrives.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1')
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')
Import-Module (Join-Path $PSScriptRoot 'SyncEngine.psm1')
Import-Module (Join-Path $PSScriptRoot 'Health.psm1')
Import-Module (Join-Path $PSScriptRoot 'Versions.psm1')

function Get-Sha256([string]$Text) { $sha = [Security.Cryptography.SHA256]::Create(); ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))) -replace '-', '').ToLower() }
function Add-PAudit($Entry) { $Entry['ts'] = (Get-Date).ToUniversalTime().ToString('o'); $Entry['run'] = $script:PRun; [void]$script:PAudit.Add($Entry) }

$script:AutoFields = @('fileAs')   # filled in by Exchange itself
$script:Group = 'your group'       # what the others are called together when there are several; with one colleague it is their address
function Format-Said([string]$Text) { [regex]::Replace($Text, "([.!?:] )$script:Group", { param($m) $m.Groups[1].Value + 'Your group' }) }
function Join-Names($Names) { $n = @($Names | Where-Object { $_ } | Select-Object -Unique); if ($n.Count -lt 2) { return [string]$n[0] }; (@($n[0..($n.Count - 2)]) -join ', ') + ' and ' + $n[-1] }

# ---- human-readable log helpers
# One change = one log line plus its details; the same thing is kept as data (PItems) for the preview window.
function Add-Line($Lines, [string]$Dir, [string]$Kind, [string]$Name, [string]$Text, $Details = @()) {
  $Text = Format-Said $Text
  [void]$Lines.Add($Text); foreach ($d in @($Details | Where-Object { $_ })) { [void]$Lines.Add([string]$d) }
  if ($null -ne $script:PItems) { [void]$script:PItems.Add(@{ dir = $Dir; kind = $Kind; name = $Name; details = @(@($Details | Where-Object { $_ }) | ForEach-Object { ([string]$_).Trim() }); sid = $script:PSid; plan = $script:PPlan }) }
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
  $cur = $Plan.Cur['A']; if ($Plan['Who']) { $Peer = $Plan.Who }
  $v = @{ create = $(if ($Dry) { 'WOULD CREATE' } else { 'CREATED' }); edit = $(if ($Dry) { 'WOULD EDIT' } else { 'EDITED' }); delete = $(if ($Dry) { 'WOULD DELETE' } else { 'DELETED' }) }
  $script:PSid = if ($Plan.Incoming) { $Plan.Sid } else { '' }                      # lets the window offer "keep my copy" for a delete made by the colleague
  $script:PPlan = $Plan.Sid
  foreach ($op in $Plan.Ops) {
    $name = if ($op.Kind -eq 'create') { Get-ContactName $op.Contact } else { Get-ContactName $cur }
    switch ($op.Kind) {
      'create' {
        $d = @(foreach ($f in 'companyName', 'jobTitle', 'emailAddresses', 'mobilePhone', 'businessPhones') { if ($op.Contact.ContainsKey($f) -and @($op.Contact[$f]).Count -and "$(@($op.Contact[$f])[0])" -ne '') { "      $(Format-FieldLabel $f): $(Format-FieldValue $f $op.Contact[$f])" } })
        Add-Line $Lines 'in' 'create' $name "  $($v.create) the contact `"$name`" in your Contacts. Shared with you by $Peer." $d
      }
      'patch' {
        if ($Plan.Result.Unlinked) { continue }
        $d = @(foreach ($f in $op.Fields) { if ($f -eq 'categories') { continue }; "      $(Format-FieldLabel $f): was `"$(Format-FieldValue $f $(if ($cur -and $cur.ContainsKey($f)) { $cur[$f] } else { $null }))`", now `"$(Format-FieldValue $f $(if ($op.Contact.ContainsKey($f)) { $op.Contact[$f] } else { $null }))`"" })
        if ($d.Count) { Add-Line $Lines 'in' 'edit' $name "  $($v.edit) the contact `"$name`" in your Contacts. Changed by $Peer, so your copy was brought up to date:" $d }
        elseif ($Plan.Cur['B']) { Add-Line $Lines 'in' 'link' $name "  $(if ($Dry) { 'WOULD LINK' } else { 'LINKED' }) the contact `"$name`" with $Peer's copy of it (no field was changed)." }
      }
      'delete' {
        if ($Plan.Incoming) { Add-Line $Lines 'in' 'delete' $name "  $($v.delete) the contact `"$name`" from your Contacts. Deleted by $Peer, and you agreed." }
        else { Add-Line $Lines 'in' 'delete' $name "  $($v.delete) the contact `"$name`" from your Contacts, because you tagged it Shared + Deleted." }
      }
    }
  }
  if ($Plan.Result.Unlinked) { $n = Get-ContactName $(if ($cur) { $cur } else { $Plan.Cur['B'] }); Add-Line $Lines 'in' 'unshare' $n "  $(if ($Dry) { 'WOULD STOP SHARING' } else { 'STOPPED SHARING' }) the contact `"$n`". Every copy is kept, but yours is no longer linked to the others." }
}

# What my colleague will see change in MY shared contacts, compared with what I published last time.
function Get-SentLines($OldPublished, $NewContacts, $Unshared, $Deleted, [string]$Peer, [bool]$Dry, $PeerContacts = $null, $MineWas = $null) {
  $script:PSid = ''; $script:PPlan = ''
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
      # an edit I just received from the colleague is not news to them; one I made myself is, also when it leaves what they have (an old address removed again)
      $own_ = $MineWas -and $MineWas.ContainsKey($sid) -and @(Get-ChangedFields $was (Limit-Categories $MineWas[$sid])).Count -and -not @(Get-ChangedFields (Limit-Categories $MineWas[$sid]) $n).Count      # and this run writes nothing over it
      if (-not $own_ -and $PeerContacts -and $PeerContacts.ContainsKey($sid) -and -not @(Get-ChangedFields $PeerContacts[$sid] $n).Count) { continue }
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

# Version 3 carries a version for every field, which more than two people need. Older copies of this tool refuse it, and this one refuses theirs: a file without
# versions cannot say which value is newer. So everybody has to update; until then nothing is imported and nothing is lost.
# ---- snapshot file: {meta..., payload: "<json string>"} ; sha256 is over the payload string itself (robust to partial sync of the file)
# Order-independent digest so identical content never causes a spurious new generation
function Get-ContactDigest($C) { (@($C.Keys | Where-Object { $_ -notlike '_*' } | Sort-Object | ForEach-Object { $v = $C[$_]; "$_=" + $(if ($v -is [array]) { (@($v | ForEach-Object { "$_" } | Sort-Object) -join '|') } else { "$v" }) }) -join ';') }
function Get-MapText($H) { if ($H) { @($H.Keys | Sort-Object | ForEach-Object { "$_=$($H[$_])" }) -join ',' } else { '' } }
function Get-SnapshotDigest($Contacts, $Unshared, $Deleted, $Versions) {
  Get-Sha256 ((@($Contacts.Keys | Sort-Object | ForEach-Object { "$_>" + (Get-ContactDigest $Contacts[$_]) + '>' + (Get-MapText $Versions[$_]) }) -join "`n") + "`nU:" + (@($Unshared | Sort-Object) -join ',') + "`nD:" + (@($Deleted.Keys | Sort-Object | ForEach-Object { "$_=$($Deleted[$_].d);$(Get-MapText $Deleted[$_].v)" }) -join ','))
}
function New-SnapshotText([string]$Owner, [int]$Generation, $Contacts, $Unshared, $Deleted, $Versions, [string]$Pc, $Origins = @{}, $Lists = @()) {      # origins: who made each contact; lists: whom I list. Older versions skip both.
  $payload = @{ contacts = $Contacts; versions = $Versions; unshared = @($Unshared); deleted = $Deleted; pc = $Pc; origins = $Origins; lists = @($Lists) } | ConvertTo-Json -Depth 20 -Compress
  @{ version = 3; owner = $Owner; generation = $Generation; generated = (Get-Date).ToUniversalTime().ToString('o')
     count = @($Contacts.Keys).Count; sha256 = (Get-Sha256 $payload); payload = $payload } | ConvertTo-Json -Depth 5
}
function Read-Snapshot([string]$Text, [string]$ExpectedOwner, [switch]$Mine) {
  $o = $Text | ConvertFrom-Json
  if ($o.version -in 1, 2 -and -not $Mine) { throw "outdated snapshot version $($o.version)" }
  if ($o.version -notin 1, 2, 3) { throw "unsupported snapshot version $($o.version)" }
  if ($o.owner -ne $ExpectedOwner) { throw "snapshot belongs to $($o.owner), expected $ExpectedOwner" }
  if ((Get-Sha256 ([string]$o.payload)) -ne $o.sha256) { throw 'snapshot checksum mismatch (file incomplete or altered; maybe still syncing)' }
  $p = ConvertTo-Hashtable ($o.payload | ConvertFrom-Json)
  foreach ($k in 'contacts', 'versions', 'deleted') { if (-not $p.ContainsKey($k) -or $null -eq $p[$k]) { $p[$k] = @{} } }
  if (@($p['contacts'].Keys).Count -ne [int]$o.count) { throw 'snapshot count mismatch' }
  foreach ($k in @($p['contacts'].Keys)) { $p['contacts'][$k] = Limit-Categories $p['contacts'][$k] }      # other people's own categories are none of my business
  foreach ($k in @($p['deleted'].Keys)) { if ($p['deleted'][$k] -is [string]) { $p['deleted'][$k] = @{ d = $p['deleted'][$k]; v = $null } } }      # my own file from before version 3
  @{ Generated = [string]$o.generated; Generation = [int]$o.generation; Contacts = $p['contacts']; Versions = $p['versions']; Unshared = @($p['unshared'] | Where-Object { $_ }); Deleted = $p['deleted']; Pc = [string]$p['pc']; Origins = $(if ($p['origins'] -is [Collections.IDictionary]) { $p['origins'] } else { @{} }); Lists = @(@($p['lists']) | Where-Object { Test-Address $_ } | Select-Object -First 10); Old = ($o.version -ne 3); Hash = $o.sha256 }
}
$script:Address = '^[^\s,;]+@[^\s,;]+$'
function Test-Address($A) { $A -is [string] -and $A.Length -le 254 -and $A -match $script:Address }      # what another person's file says is not taken on trust
# Who made a contact that arrives. Somebody who says "I did" is believed first: the one who hands it over may only be passing it on.
function Get-Origin($Group, [string]$Sid, [string]$Me, $Senders) {
  $claims = @{}; foreach ($q in @($Group)) { $o = [string]$q.Snap.Origins[$Sid]; if (Test-Address $o) { $claims[$q.Who] = $o } }
  $own = @($claims.Keys | Where-Object { $claims[$_] -eq $_ } | Sort-Object)
  $said = @($claims.Values | Sort-Object -Unique)
  $who = if ($own.Count) { $own } elseif ($said.Count -eq 1) { $said } else { @($Senders) }
  if (@($who).Count -eq 1 -and @($who)[0] -eq $Me) { 'me' } else { Join-Names $who }
}
# Where the others' lists of colleagues differ from mine
function Get-ListGaps($Group, [string]$Me, $Names) {
  $all = @($Me) + @($Names)
  foreach ($q in @($Group)) {
    if (-not $q.Snap.Lists.Count) { continue }      # an older version does not say
    $missing = @($all | Where-Object { $_ -ne $q.Who -and $q.Snap.Lists -notcontains $_ }); $extra = @($q.Snap.Lists | Where-Object { $all -notcontains $_ })
    if ($missing.Count -or $extra.Count) { @{ who = $q.Who; missing = $missing; extra = $extra } }
  }
}
# One person's copy of one contact, taken apart for the merge
function Get-Side([string]$Who, $Snap, [string]$Sid) { $c = $Snap.Contacts[$Sid]; $e = Get-Entries $c; @{ Who = $Who; Contact = $c; E = $e; V = (Expand-Versions $Snap.Versions[$Sid] $e) } }
# Everybody's copies of one contact as one: the newest value of every field. Where the others disagree among themselves it holds one of the values.
function Join-Sides($Sides) {
  if ($Sides.Count -eq 1) { return $Sides[0] }
  $m = Merge-Versions $Sides[0] @($Sides | Select-Object -Skip 1) '' @{} $script:AutoFields
  @{ Contact = $(if ($m.Set.Count) { Set-Entries $Sides[0].Contact $m.Set } else { $Sides[0].Contact }); V = $m.V }
}

# What all copies agreed on last, for telling a person what changed since. Fields that differ right now keep the older value.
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

function Format-Theirs($C, [bool]$Many) { if (-not $Many -or -not $C['options']) { return "your colleague's = $(Format-FieldValue $C.field $C.theirs)" }; @(@($C.options) | ForEach-Object { "$(Join-Names $_.by) = $(Format-FieldValue $C.field $_.text)" }) -join ', ' }
function Write-RunLog($Store, [string]$Me, [string]$Peer, $Summary, [bool]$Dry, $Chg, $Open, $WouldConflict, $Attention, $People, [int]$OwnCount, [int]$PubCount, $Sent, [string]$StartedBy = '', [double]$Seconds = 0, $SentDeletes = @()) {
  $now = Get-Date
  $status = Get-RunMessage $Summary; $did = $Summary.Mode -eq 'live' -and $Summary.Status -notin 'aborted-write-cap', 'needs-approval', 'plan-changed', 'cancelled'
  $Dry = -not $did; $many = @($People).Count -gt 1; $mates = if ($many) { 'your group' } else { 'your colleague' }
  $L = New-Object System.Collections.ArrayList
  [void]$L.Add('CONTACT-SYNC LOG'); [void]$L.Add('================')
  [void]$L.Add("Date:       $($now.ToString('yyyy-MM-dd HH:mm:ss')) (this PC's time)")
  [void]$L.Add("Mode:       $(if ($Summary.Mode -eq 'dry-run') { 'TEST RUN: nothing was changed or published' } elseif ($Dry) { 'STOPPED: nothing was changed or published' } else { 'LIVE RUN: changes were made to YOUR contacts only' })")
  [void]$L.Add("Run:        $($Summary.RunId)$(if ($StartedBy) { ", started by $StartedBy" }), took $([Math]::Round($Seconds, 1)) s"); if ($Summary.Repaired) { [void]$L.Add("Repaired:   $($Summary.Repaired) was damaged. It was put aside and rebuilt.") }
  [void]$L.Add("You:        $Me"); [void]$L.Add($(if ($many) { "Group:      $(Join-Names @($People | ForEach-Object { $_.who }))" } else { "Colleague:  $Peer" })); [void]$L.Add("Result:     $status")
  [void]$L.Add("Your Contacts folder:  $OwnCount contact(s)")
  foreach ($q in $People) { [void]$L.Add("$(if ($many) { "File of $($q.who):" } else { "Colleague's file:     " }) $(if ($q.state -eq 'ok') { "version $($q.generation), $($q.count) shared contact(s)" } else { 'not found / not usable' })") }
  [void]$L.Add('')
  [void]$L.Add($(if ($Dry) { "CHANGES THAT WOULD BE MADE TO YOUR CONTACTS (coming from $Peer) ($(@($Chg).Count) line(s))" } else { "CHANGES MADE TO YOUR CONTACTS (coming from $Peer)  ($(@($Chg).Count) line(s))" }))
  if (@($Chg).Count) { foreach ($x in $Chg) { [void]$L.Add([string]$x) } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add($(if ($Dry) { "CHANGES THAT WOULD BE SENT TO $($mates.ToUpper()) ($(@($Sent).Count) line(s))" } else { "CHANGES SENT TO $($mates.ToUpper()) ($(@($Sent).Count) line(s))" }))
  [void]$L.Add($(if ($Dry) { '  (test run: nothing is published)' } elseif ($Summary.Published) { "  Published: your shared list now has $PubCount contact(s)." } else { '  Nothing was published.' }))
  if (@($Sent).Count) { foreach ($x in $Sent) { [void]$L.Add([string]$x) } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add("CONFLICTS STILL OPEN ($(@($Open).Count))  (they stay until both copies agree)")
  if (@($Open).Count) { foreach ($c in $Open) { [void]$L.Add("  $($c.name), $(Format-FieldLabel $c.field): yours = $(Format-FieldValue $c.field $c.mine), $(Format-Theirs $c $many)" + $(if ($c.ContainsKey('firstSeen')) { "  (open since $(([datetime]$c.firstSeen).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))" } else { '' })) } } else { [void]$L.Add('  (none)') }
  if ($Dry -and @($WouldConflict).Count) { [void]$L.Add("  Conflicts this test run found (would be recorded on a live run):"); foreach ($c in $WouldConflict) { [void]$L.Add("    $($c.name), $(Format-FieldLabel $c.field)") } }
  [void]$L.Add('')
  [void]$L.Add("POSSIBLE DUPLICATES NEEDING A PERSON ($(@($Attention.duplicates).Count))  (left untouched)")
  if (@($Attention.duplicates).Count) { foreach ($d in $Attention.duplicates) { [void]$L.Add("  $($d.theirs.name): shares an email address or phone number with $((@($d.candidates | ForEach-Object { '"' + $_.name + '"' }) -join ', ')) in your Contacts. Say in the Contact Sync window whether this is the same person.") } } else { [void]$L.Add('  (none)') }
  [void]$L.Add('')
  [void]$L.Add("MISSING FROM YOUR CONTACTS ($(@($Attention.missing).Count))  (the other copies are still there; nothing was deleted)")
  if (@($Attention.missing).Count) { foreach ($m in $Attention.missing) { [void]$L.Add("  $($m.name): deleted or moved out of your Contacts folder. Say in the Contact Sync window whether to put it back, delete it for everyone, or stop sharing it.") } } else { [void]$L.Add('  (none)') }
  if (@($Attention.deletes).Count) { [void]$L.Add(''); [void]$L.Add("DELETED BY $($(if ($many) { 'SOMEONE IN YOUR GROUP' } else { $Peer })), WAITING FOR YOUR DECISION ($(@($Attention.deletes).Count))  (your copies are still there; decide on the Deletes page)"); foreach ($m in $Attention.deletes) { [void]$L.Add("  $($m.name)  ($(if ($many) { "by $($m.by), " })since $(([datetime]$m.since).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))") } }
  if (@($SentDeletes).Count) { [void]$L.Add(''); [void]$L.Add("DELETED BY YOU, $($(if ($many) { 'NOT EVERYBODY' } else { $Peer })) HAS $(if ($many) { 'DECIDED YET' } else { 'NOT DECIDED YET' }) ($(@($SentDeletes).Count))"); foreach ($m in $SentDeletes) { [void]$L.Add("  $($m.name)") } }
  [void]$L.Add('')
  [void]$L.Add('This file lists contact names, so keep it private. Technical details: audit\ folder and last-run.json.')
  $text = ($L -join "`r`n") + "`r`n"
  $tag = if ($Summary.Mode -eq 'dry-run') { 'TEST' } else { 'LIVE' }
  & $Store.PutText "logs/$($now.ToString('yyyy-MM-dd_HH-mm-ss'))_$tag.txt" $text
  & $Store.PutText 'logs/latest.txt' $text
}

# ---- how my contacts are seen by the engine
$script:PSid = ''; $script:PPlan = ''
$script:DeleteTag = 'deleted'       # "Shared" + "Deleted" categories together = delete this contact for everybody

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

# The fields a person compares when asked whether two contacts are one, as readable text. Empty ones are left out.
function Get-CardFields($C) {
  $f = @{}; foreach ($k in $script:FieldLabels.Keys) { if ($k -eq 'categories') { continue }; if ($C.ContainsKey($k)) { $v = Format-FieldValue $k $C[$k]; if ($v -ne '(empty)') { $f[$k] = $v } } }
  $f
}
function Get-PersonCard($C) { @{ private = [bool]$C['_private']; fields = (Get-CardFields $C); name = (Get-ContactName $C); company = [string]$C['companyName']; emails = @(@($C['emailAddresses']) | Where-Object { $_ }); phones = @(@($C['mobilePhone']) + @($C['businessPhones']) + @($C['homePhones']) | Where-Object { $_ }) } }

# What the person chose in the window (or the console) for things only a person can decide. Kept in decisions.json until carried out.
#   conflict:<sid>:<field> = mine | theirs        dup:<sid> = same:<my contact id> | different      use:<sid> = theirs (their emails and phones replace mine when linking)
#   missing:<sid> = restore | delete | unshare     delete:<sid> = approve | keep  peer-older = accept
function Set-PeerDecision($Store, [string]$Key, [string]$Value) {
  $d = Get-StoreJson $Store 'decisions.json'; if (-not $d) { $d = @{} }
  if ($Value) { $d[$Key] = $Value } else { [void]$d.Remove($Key) }
  Set-StoreJson $Store 'decisions.json' $d
}

# Many answers in one write: one at a time, a thousand of them held the window for seconds
function Set-PeerDecisions($Store, $Answers) {
  $d = Get-StoreJson $Store 'decisions.json'; if (-not $d) { $d = @{} }
  foreach ($k in @($Answers.Keys)) { if ($Answers[$k]) { $d[$k] = $Answers[$k] } else { [void]$d.Remove($k) } }
  Set-StoreJson $Store 'decisions.json' $d
}

# Rebuild my memory from the file I last published: used when the data folder was lost, or when I synced from another PC in the meantime.
function Restore-StateFromSnapshot($State, $Vers, $OwnSnap, $All) {
  $now = (Get-Date).ToUniversalTime().ToString('o'); $old = $State.pairs; $pairs = @{}
  if (-not $OwnSnap.Old) { $Vers.Clear() }
  foreach ($sid in $OwnSnap.Contacts.Keys) {
    $o = $OwnSnap.Contacts[$sid]
    if (-not $OwnSnap.Old) { $side = Get-Side '' $OwnSnap $sid; $Vers[$sid] = @{ v = $side.V; c = (Get-Canons $o) } }
    $ob = if ($old.ContainsKey($sid) -and $old[$sid]['base']) { $old[$sid]['base'] } else { $null }
    $base = if ($All.ContainsKey($sid)) { Get-AdjustedBase $o $ob $All[$sid].Contact } else { $ob }
    if ($base) { $pairs[$sid] = @{ base = $base; tomb = $false; conflicts = @($(if ($old.ContainsKey($sid)) { @($old[$sid]['conflicts'] | Where-Object { $_ }) })); id = $(if ($old.ContainsKey($sid)) { $old[$sid]['id'] } else { '' }); lastWritten = '' } }
  }
  $State.pairs = $pairs
  $un = @{}; foreach ($u in $OwnSnap.Unshared) { $un[$u] = $now }
  $del = @{}; foreach ($k in $OwnSnap.Deleted.Keys) { $del[$k] = @{ at = $now; digest = [string]$OwnSnap.Deleted[$k].d; v = $OwnSnap.Deleted[$k].v } }
  $State.published = @{ sids = @($OwnSnap.Contacts.Keys); hash = ''; generation = $OwnSnap.Generation; unshared = $un; deleted = $del }
}
function Save-Memory($Store, $State, $Vers) {
  $i = @{}; foreach ($k in $Vers.Keys) { $i[$k] = @{ v = (Compress-Versions $Vers[$k].v $Vers[$k].c); c = $Vers[$k].c } }
  $State['items'] = $i; Set-StoreJson $Store 'state.json' $State
}

# A run that was cut off (window closed, network gone) may have changed Outlook without remembering it. The journal says what it was about to do.
function Complete-Journal($State, $Mine) {
  if (-not $State.ContainsKey('journal') -or -not $State['journal']) { return }
  foreach ($sid in @($State.journal.Keys)) {
    $j = $State.journal[$sid]; $here = $Mine.ContainsKey($sid)
    switch ($j['kind']) {
      'unshare' { if (-not $here) { [void]$State.pairs.Remove($sid); $State.published.unshared[$sid] = $j['at']; Add-PAudit @{ action = 'journal:finished-unshare'; sid = $sid } } }
      'delete'  { if (-not $here) { $State.published.deleted[$sid] = @{ at = $j['at']; digest = $j['digest']; v = $j['v'] }; Add-PAudit @{ action = 'journal:finished-delete'; sid = $sid } } }
      'create'  { if ($here) { [void]$State.published.deleted.Remove($sid) } }
    }
  }
  $State['journal'] = @{}
}

function New-DeletePlan([string]$Sid, $Base, $Me, $Other, [string]$Digest, $MarkV, [bool]$Incoming) {
  $linked = ($Me['_syncId'] -eq $Sid)
  @{ Sid = $Sid; Base = $Base; Cur = @{ A = $Me; B = $Other }; Tomb = $false; MarkDeleted = $Digest; MarkV = $MarkV; Incoming = $Incoming; PendingNewShare = $false
     Result = @{ A = $null; B = $null; Base = $null; Tomb = $true; Conflicts = @(); Unlinked = $false; Actions = @($(if ($Incoming) { 'delete-A:deleted-by-another-person' } else { 'delete-A:tagged-Shared+Deleted' })) }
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

# Fields to write although their value counts as unchanged, or was chosen by a person before the two copies were linked
function Set-FieldWrite($Plan, $Me, $Before, [string[]]$Fields) {
  $op = @($Plan.Ops | Where-Object { $_.Kind -eq 'patch' })[0]
  if (-not $op) { $op = New-Op @{ Kind = 'patch'; Side = 'A'; Id = $Me['_id']; Etag = $Me['_etag']; Contact = $Plan.Result.A; Desired = $Plan.Sid; Sid = $Plan.Sid; Linked = ($Me['_syncId'] -eq $Plan.Sid); Shared = $true; OtherCategories = @($Me['_otherCats']) }; $Plan.Ops = @($Plan.Ops) + $op }
  $op.Fields = @(@($op.Fields) + $Fields | Where-Object { $_ } | Select-Object -Unique)
  if ($Before) { $Plan.Cur['A'] = $Before }      # so the list shows what really changes
  $Plan
}
$script:ReplaceFields = 'emailAddresses', 'businessPhones', 'homePhones'
function Test-ListsDiffer($Mine, $Theirs) { foreach ($f in $script:ReplaceFields) { if (@($Theirs[$f] | Where-Object { $_ }).Count -and @($Mine[$f] | Where-Object { $_ }).Count -and -not (Test-ContactEqual @{ $f = $Mine[$f] } @{ $f = $Theirs[$f] })) { return $true } }; $false }
# A phone number typed as bare digits takes the way somebody else wrote the same number, with its dashes or brackets. Never the other way round, so it settles.
$script:Bare = '^\+?\d+$'
function Test-KeepsDigits([string]$Bare, [string]$Formatted) { $a = $Bare -replace '\D', ''; $b = $Formatted -replace '\D', ''; if ($Bare.StartsWith('+')) { $a -eq $b } else { $b.EndsWith($a) } }
function Get-TidyPhones($Mine, $Sides) {
  $set = @{}
  foreach ($f in 'mobilePhone', 'businessPhones', 'homePhones') {
    $old = @($Mine[$f] | Where-Object { $_ }); if (-not $old.Count) { continue }; $changed = $false
    $new = @(foreach ($v in $old) {
      $better = $null
      if ([string]$v -match $script:Bare) { foreach ($s in $Sides) { foreach ($o in @($s.Contact[$f] | Where-Object { $_ })) { if (-not $better -and [string]$o -notmatch $script:Bare -and (Get-Canon $f $o) -eq (Get-Canon $f $v) -and (Test-KeepsDigits ([string]$v) ([string]$o))) { $better = [string]$o } } } }
      if ($better) { $changed = $true; $better } else { $v } })
    if ($changed) { $set[$f] = $(if ($f -eq 'mobilePhone') { [string]$new[0] } else { [object[]]$new }) }
  }
  $set
}

# Outlook keeps three email addresses on a contact. One that does not fit waits: it is not taken, and my version of it stays as it was,
# so that it is never mistaken for one I removed. When there is room again it arrives.
$script:MaxEmails = 3
function Limit-Arriving($Merge, $Mine) {
  $have = @($Mine.E.Keys | Where-Object { $_ -like 'emailAddresses|*' })
  $gone = @($have | Where-Object { $Merge.Set.ContainsKey($_) -and -not $Merge.Set[$_] }).Count
  $new = [string[]]@($Merge.Set.Keys | Where-Object { $_ -like 'emailAddresses|*' -and $Merge.Set[$_] -and $have -notcontains $_ }); [Array]::Sort($new, [StringComparer]::Ordinal)
  $room = [Math]::Max(0, $script:MaxEmails - ($have.Count - $gone)); $waiting = @()
  for ($i = $room; $i -lt $new.Count; $i++) {
    $k = $new[$i]; $waiting += [string]$Merge.Set[$k][1]; [void]$Merge.Set.Remove($k)
    if ([string]$Mine.V[$k]) { $Merge.V[$k] = [string]$Mine.V[$k] } else { [void]$Merge.V.Remove($k) }
  }
  $waiting
}

# Merge what the others have into my copy of a contact. $List = their copies (Get-Side)
function New-MergePlan($X, [string]$Sid, $Base, $Me, $Other, $List) {
  $side = @{ Who = $X.Me; E = (Get-Entries $Me); V = $X.Vers[$Sid].v }
  $m = Merge-Versions $side $List $X.Pc $(if ($X.Answers.ContainsKey($Sid)) { $X.Answers[$Sid] } else { @{} }) $script:AutoFields $X.Owners
  $waiting = @(Limit-Arriving $m $side)
  foreach ($f in $m.Used) { [void]$X.Used.Add("conflict:${Sid}:$f") }
  $p = New-OwnPlan $Sid $Me $Me $(if ($m.Set.Count) { Set-Entries $Me $m.Set } else { Copy-Contact $Me })      # my copy is the starting point and only the others' news differs from it
  $p.Cur = @{ A = $Me; B = $Other }; $p.Base = $Base; $p.Result.Conflicts = @($m.Conflicts | ForEach-Object { $_.field })
  $p['Merge'] = $m; $p['Waiting'] = $waiting; $p['List'] = $List; $p['Who'] = Join-Names $(if ($m.From.Count) { $m.From } else { @($List | ForEach-Object { $_.Who }) }); $p
}
function New-ArrivalPlan([string]$Sid, $All, $List) {
  $c = Copy-Contact $All.Contact; $v = @{}; foreach ($k in $All.V.Keys) { $v[$k] = $All.V[$k] }; $waiting = @()
  $mail = @($c['emailAddresses'] | Where-Object { $_ })
  if ($mail.Count -gt $script:MaxEmails) {
    $waiting = @($mail[$script:MaxEmails..($mail.Count - 1)]); $c['emailAddresses'] = @($mail[0..($script:MaxEmails - 1)])
    foreach ($a_ in $waiting) { foreach ($k in (Get-Entries @{ emailAddresses = @($a_) }).Keys) { [void]$v.Remove($k) } }
  }
  $p = New-OwnPlan $Sid $null $null $c; $p['Merge'] = @{ V = $v; Conflicts = @() }; $p['Waiting'] = $waiting; $p['List'] = $List; $p['Who'] = Join-Names @($List | ForEach-Object { $_.Who }); $p }
# Was this version of the contact known to somebody who deleted it? Then it is an old copy, not an edit made after the delete.
function Test-Marked($Contact, $V, $Marks) {
  foreach ($m in $Marks) { if (($m['d'] -and (Test-Version $Contact $m['d'])) -or ($m['v'] -and (Test-AllCovered $m['v'] $V $script:AutoFields))) { return $true } }; $false
}

# Announce that I deleted a contact: a marker in my file puts it on the others' Deletes page. Their copies stay until they decide.
function Publish-Delete($X, [string]$Sid, $Other, $List, [string]$Why) {
  $mv = @{}; foreach ($l in $List) { $mv = Join-Versions $mv $l.V }
  $X.State.published.deleted[$Sid] = @{ at = $X.Now; digest = (Get-VersionHash $Other); v = $mv }; $X.OwnDeletes++
  $n = Get-ContactName $Other
  Add-Line $X.Extra 'out' 'delete' $n "  DELETE the contact `"$n`" for $($X.Label), $Why. They are asked to delete their copy too, or to keep it for themselves."
}

# THE RULES, for one sync ID. Returns a plan (what to do in MY mailbox) or $null (leave it alone).
# The most important one: nobody's copy is ever removed without that person saying so. A delete (the "Shared" + "Deleted" categories, or a shared
# contact that is no longer in the Contacts folder) is announced by a marker in that person's file, and each of the others decides.
# With several people: someone who stops sharing leaves, the rest go on sharing with each other; and everybody decides about a delete for their own copy.
function Resolve-Contact($X, [string]$Sid) {
  $state = $X.State; $pub = $state.published; $dec = $X.Decisions; $Them = $X.Label; $anyone = $X.Group.Count -gt 0
  $pair = if ($state.pairs.ContainsKey($Sid)) { $state.pairs[$Sid] } else { $null }
  $base = if ($pair -and $pair['base']) { Limit-Categories $pair['base'] } else { $null }
  $me_ = if ($X.Mine.ContainsKey($Sid)) { $X.Mine[$Sid] } else { $null }
  $all = $X.All[$Sid]; $other = if ($all) { $all.Contact } else { $null }; $list = @(if ($all) { $X.Sides[$Sid] })
  $deleters = @($X.Group | Where-Object { $_.Snap.Deleted.ContainsKey($Sid) }); $marks = @($deleters | ForEach-Object { $_.Snap.Deleted[$Sid] })
  $own = if ($X.OwnSnap -and $X.OwnSnap.Contacts.ContainsKey($Sid)) { $X.OwnSnap.Contacts[$Sid] } else { $null }
  $sent = @($pub['sids']) -contains $Sid

  # ---- I do not have it
  if (-not $me_) {
    if (-not $anyone) { return $null }                                              # no usable file from anybody: change nothing
    if ($pub.unshared.ContainsKey($Sid)) { return $null }                           # I stopped sharing it; the others may still have it
    if (-not $other) { if ($X.Complete) { [void]$state.pairs.Remove($Sid) }; return $null }     # gone everywhere
    if ($pair -and $pair['tomb'] -and -not $pub.deleted.ContainsKey($Sid)) { return $null }     # deleted earlier (state from an older version)
    if ($pub.deleted.ContainsKey($Sid)) {
      $d = $pub.deleted[$Sid]; $known = @(@{ d = $d['digest']; v = $d['v'] }) + $marks
      if (-not @($list | Where-Object { -not (Test-Marked $_.Contact $_.V $known) }).Count) { if (-not $d['open']) { return $null } }     # they still have to decide about the delete ('open': I can still take it back)
      elseif (-not $d['v'] -and (($base -and (Test-SameContent $other $base)) -or ($own -and (Test-SameContent $other $own)))) { return $null }      # deleted with an older version of this tool
      else {
        Add-PAudit @{ action = 'edited-after-my-delete:comes-back'; sid = $Sid }
        return (New-ArrivalPlan $Sid $all $list)                                     # edit beats delete
      }
    }
    if (-not $base -and -not $sent) { if (Test-Marked $other $all.V $marks) { return $null }; return (New-ArrivalPlan $Sid $all $list) }     # new to me, unless it is on its way out
    switch ([string]$dec["missing:$Sid"]) {
      'restore' { [void]$X.Used.Add("missing:$Sid"); return (New-ArrivalPlan $Sid $all $list) }
      'delete'  { [void]$X.Used.Add("missing:$Sid"); if ($pub.deleted.ContainsKey($Sid)) { $pub.deleted[$Sid]['open'] = $false } else { Publish-Delete $X $Sid $other $list 'as you chose' }; return $null }
      'unshare' { [void]$X.Used.Add("missing:$Sid"); [void]$pub.deleted.Remove($Sid); $pub.unshared[$Sid] = $X.Now; [void]$state.pairs.Remove($Sid)
                  Add-Line $X.Extra 'out' 'unshare' (Get-ContactName $other) "  STOP SHARING the contact `"$(Get-ContactName $other)`", as you chose. The other copies stay."; return $null }
      default   {      # deleted in Outlook, or moved out of the Contacts folder: the others get it on their Deletes page, and I can still undo that on mine.
                  # Not after a mere save in the window, and not when so many are gone at once that it looks like an accident: then only I am asked.
                  $X.Missing += , @{ sid = $Sid; name = (Get-ContactName $other); card = (Get-PersonCard $other) }; Add-PAudit @{ action = 'missing-here'; sid = $Sid }
                  if (-not $pub.deleted.ContainsKey($Sid) -and -not $X.SendOnly -and -not $X.Bulk) { Publish-Delete $X $Sid $other $list 'because it is no longer in your Contacts'; $pub.deleted[$Sid]['open'] = $true }
                  return $null }
    }
  }
  $myV = $X.Vers[$Sid].v

  # ---- I tagged it Shared + Deleted
  if ($me_['_deleteTag'] -and (Test-Shared $me_)) {
    if (-not $anyone -and ($base -or $X.PeerBad)) { return $null }                   # wait until somebody's file can be read
    $mv = $myV
    if ($other) {
      $seen = $myV; if ($pair -and $pair['seen'] -is [System.Collections.IDictionary]) { $seen = Join-Versions $myV $pair['seen'] }
      $news = @($list | Where-Object { -not (Test-AllCovered $seen $_.V $script:AutoFields) })
      if ($news.Count -and -not (Test-SameContent $other $me_)) {
        $X.OwnKept++; $p = Set-CategoryWrite (New-MergePlan $X $Sid $base $me_ $other $list) $me_
        Add-Line $X.Kept 'in' 'kept' (Get-ContactName $me_) "  KEPT the contact `"$(Get-ContactName $me_)`" although you tagged it Deleted: it was changed by $($p.Who) and you had not seen that yet. The change was added and the Deleted tag removed. If you still want it gone, tag it Deleted again."
        return $p
      }
      foreach ($l in $list) { $mv = Join-Versions $mv $l.V }
    }
    $X.OwnDeletes++
    return (New-DeletePlan $Sid $base $me_ $other (Get-VersionHash $(if ($other) { $other } elseif ($own) { $own } else { $me_ })) $mv $false)
  }

  if (-not $anyone) { if ($base) { return $null } }
  # ---- unsharing: by me (tag removed or marked Private), or because nobody else shares it any more
  if (-not $base -and -not (Test-Shared $me_) -and $me_['_syncId']) {
    if ($sent) { $base = Remove-Meta $me_ } else { Add-PAudit @{ action = 'skip:untagged-with-syncid-and-no-link'; sid = $Sid }; return $null }
  }
  $allLeft = $anyone -and -not $other -and $X.Group.Count -eq $X.People -and -not @($X.Group | Where-Object { $_.Snap.Unshared -notcontains $Sid }).Count
  if ($allLeft -or ($dec["delete:$Sid"] -eq 'keep' -and $marks.Count)) {
    if (-not $allLeft) { [void]$X.Used.Add("delete:$Sid") }
    $other = Copy-Contact $me_; $other['categories'] = @(); if (-not $base) { $base = Remove-Meta $me_ }
    return (New-OwnPlan $Sid $base $me_ $other)
  }
  if (-not (Test-Shared $me_)) { return (New-OwnPlan $Sid $base $me_ $other) }       # with a base this unshares; without one it does nothing

  $p = if ($other) { New-MergePlan $X $Sid $base $me_ $other $list } else { $null }
  # ---- somebody deleted it: ask me, unless one of us changed it since
  if ($marks.Count) {
    $v = if ($p) { $p.Merge.V } else { $myV }
    $same = (Test-Marked $(if ($p) { $p.Result.A } else { $me_ }) $v $marks) -or ($base -and (Test-SameContent $me_ $base) -and @($marks | Where-Object { -not $_['v'] }).Count)
    if ($same -and (-not $p -or -not $p.Merge.Conflicts.Count -or -not @($list | Where-Object { -not (Test-Marked $_.Contact $_.V $marks) }).Count)) {
      foreach ($m in $marks) { if ($m['v']) { $v = Join-Versions $v $m['v'] } }; foreach ($l in $list) { if (Test-Marked $l.Contact $l.V $marks) { $v = Join-Versions $v $l.V } }
      $q = New-DeletePlan $Sid $base $me_ $null (Get-VersionHash $me_) $v $true; $q['Who'] = Join-Names @($deleters | ForEach-Object { $_.Who }); return $q
    }
    if (-not $other -or -not (Test-AllCovered $all.V $myV $script:AutoFields)) {
      $nm = Get-ContactName $me_; $det = @()
      if ($base) { foreach ($f in @(Get-ChangedFields $me_ $base)) { if ($f -notin $script:AutoFields) { $det += "      $(Format-FieldLabel $f): last agreed `"$(Format-FieldValue $f $base[$f])`", now `"$(Format-FieldValue $f $me_[$f])`"" } } }
      Add-Line $X.Kept 'in' 'kept' $nm "  KEPT the contact `"$nm`". It was deleted by $(Join-Names @($deleters | ForEach-Object { $_.Who })), but you changed your copy since the version you last agreed on, so your copy wins and it will be shared again. Fields that differ:" $det
      Add-PAudit @{ action = 'deleted-elsewhere-but-kept'; sid = $Sid }
    }
    if (-not $other) { return $null }
  }
  if (-not $other) {
    if ($base -and $anyone) { Add-PAudit @{ action = 'in-nobodys-file:kept'; sid = $Sid }; return $null }     # missing there without a marker: never a delete
    return (New-OwnPlan $Sid $null $me_ $null)                                       # my new share: stamp it, publish it
  }
  if ($X.ForceShared.ContainsKey($Sid)) { $p = Set-CategoryWrite $p $me_ }
  $p
}

function Get-RunMessage($Summary) {
  if ($Summary['NotUploaded']) { return 'Your Outlook contacts were updated, but your shared contacts could not be sent. Sending is tried again.' }
  switch ($Summary.Status) {
    'ok' { 'Finished normally.' }
    'errors' { 'Finished, but some contacts could not be updated (see the FAILED lines). Everything else was synced.' }
    'aborted-write-cap' { 'STOPPED SAFELY: more changes were planned than the limit allows. Nothing was changed. The planned changes are listed.' }
    'needs-approval' { 'WAITING FOR YOU: there are more changes than the automatic sync is allowed to make by itself. Nothing was changed.' }
    'plan-changed' { 'Something changed since you looked at the list, so nothing was done. Please look at the new list.' }
    'cancelled' { 'Cancelled. Nothing was changed.' }
    { $_ -like 'peer-snapshot-*' -and $Summary['Partial'] } {
      $n = Join-Names $Summary.Bad; $(switch ($_) { 'peer-snapshot-newer' { "A newer version of this tool is used by $n. Please update this PC." } 'peer-snapshot-outdated' { "An older version of this tool is used by $n. That PC needs an update." }
        'peer-snapshot-old' { "The file of $n is OLDER than the one you last received (someone may have restored an old version). One sync by $n repairs it." } default { "The file of $n looked incomplete or damaged. Try again in a few minutes." } }) + ' Everybody else was synced.'; break }
    'peer-snapshot-invalid' { "Your colleague's file looked incomplete or damaged, so nothing was imported or deleted. Try again in a few minutes." }
    'peer-snapshot-newer' { "Your colleague has a newer version of this tool. Nothing was imported. Please update this PC." }
    'peer-snapshot-outdated' { "Your colleague still has an older version of this tool. Nothing was imported. Please update that PC too; nothing is lost in the meantime." }
    'peer-snapshot-old' { "Your colleague's file is OLDER than the one you last received (someone may have restored an old version). Nothing was imported." }
    default { [string]$Summary.Status }
  }
}

# How far a live run has got, for the window's progress bar
function Set-Stage($Store, [int]$Stage) { try { & $Store.PutText 'progress.txt' "$Stage" } catch {} }

function Invoke-PeerSync {
  param(
    [Parameter(Mandatory)]$Client,      # single-mailbox client: side 'A' = MY mailbox. Nothing else is reachable.
    [Parameter(Mandatory)]$Store,       # my private data folder (state, backups, audit, control.json)
    [Parameter(Mandatory)]$Exchange,    # shared folder (store-shaped): I write snapshot-<Me>.json, read snapshot-<Peer>.json of each peer
    [Parameter(Mandatory)][string]$Me, [Parameter(Mandatory)][string[]]$Peer,      # one to four other people
    [switch]$Live, [int]$MaxWrites = 50, [int]$MaxDeletes = 10, [string]$RunId = ([guid]::NewGuid().ToString('n').Substring(0, 8)),
    [scriptblock]$Approve = $null,      # interactive: gets the preview, returns $true to go ahead. Replaces the limits: a person looked.
    [string]$ApprovedHash = '',         # the preview a person approved in the window; if the plan is different by now, nothing is done
    [switch]$Auto,                      # nobody is watching: the limits apply, and deletes made by the colleague wait for a person
    [switch]$TakeDeletes,               # carry out deletes made by the colleague without asking. Only for tests: normally each one waits until a person approves it.
    [switch]$DeletesOnly,               # carry out the decisions about deletes and nothing else (apart from sending what I share, as with -SendOnly)
    [string]$StartedBy = '',            # for the log
    [switch]$SendOnly,                  # right after a save in the window: publish my shared contacts, but bring nothing in, delete nothing and carry out no answers. All that waits for a normal sync.
    [scriptblock]$OnList = $null,       # gets my contacts as they are after the changes (read anyway, to publish them)
    [int]$RetentionDays = 90
  )
  $names = [string[]]@($Peer | Where-Object { $_ -and $_ -ne $Me } | Select-Object -Unique); [Array]::Sort($names, [StringComparer]::OrdinalIgnoreCase); if (-not $names.Count) { throw 'No colleague to sync with.' }
  $many = $names.Count -gt 1; $Label = if ($many) { $script:Group } else { $names[0] }; $mates = if ($many) { 'your group' } else { 'your colleague' }
  if ($DeletesOnly) { $SendOnly = $true }; $watch = [Diagnostics.Stopwatch]::StartNew()
  $script:PRun = $RunId; $script:PAudit = New-Object System.Collections.ArrayList; $script:PItems = $null
  $summary = @{ RunId = $RunId; Mode = 'dry-run'; Status = 'ok'; Writes = 0; Planned = 0; Deletes = 0; Conflicts = 0; Review = 0; Missing = 0; Held = 0; Waiting = 0; In = 0; Out = 0; Failed = 0; Repaired = ''; PeerLast = ''; PeerLastWho = ''; Bad = @(); Partial = $false; Published = $false; Uploaded = $false; NotUploaded = $false; NotSent = 0; PeerGeneration = $null; PreviewHash = '' }

  $control = Get-StoreJson $Store 'control.json'
  if ($control -and $control.ContainsKey('enabled') -and -not $control['enabled']) { $summary.Status = 'disabled'; return $summary }
  $liveOk = $Live -and $control -and $control.ContainsKey('dryRun') -and ($control['dryRun'] -eq $false)
  if ($Live -and -not $liveOk) { Add-PAudit @{ action = 'live-requested-but-control.json-not-armed:running-dry' } }
  $dry = -not $liveOk; $summary.Mode = if ($dry) { 'dry-run' } else { 'live' }
  if (-not (& $Store.Lock 'run.lock' 30)) { $summary.Status = 'locked'; return $summary }
  $chg = New-Object System.Collections.ArrayList; $open = @(); $wc = @(); $review = @{}; $group = @(); $people = @(); $complete = $false; $pubCount = 0; $sent = @(); $script:PLogOwn = 0; $finished = $false
  $attention = @{ conflicts = @(); duplicates = @(); missing = @(); deletes = @(); full = @() }; $preview = @(); $sentDeletes = @(); $all = @{}; $leftOut = @{}; $rewrite = @{}; $before = @{}      # everything the closing part reads exists from the start: a run cut off early must still give the lock back
  $ownSnap = $null; $onShared = $null      # what of mine is in the shared place
  $notDone = @{}      # planned, but not carried out in this run: must not be reported as done
  try {
    $fixed = @(foreach ($f in 'state.json', 'decisions.json', 'backups/last.json') { if (Repair-JsonFile $Store $f) { $f; Add-PAudit @{ action = "damaged-file-put-aside:$f" } } }); $summary.Repaired = $fixed -join ', '
    $state = Get-StoreJson $Store 'state.json'
    if (-not $state) { $state = @{} }
    foreach ($k in 'pairs', 'review', 'held', 'items', 'peerGenerations') { if (-not $state.ContainsKey($k) -or $null -eq $state[$k]) { $state[$k] = @{} } }
    if (-not $state.ContainsKey('published') -or $null -eq $state['published']) { $state['published'] = @{ sids = @(); hash = ''; generation = 0 } }
    foreach ($k in 'unshared', 'deleted') { if (-not $state.published.ContainsKey($k) -or $null -eq $state.published[$k]) { $state.published[$k] = @{} } }
    if (-not $state['pc']) { $state['pc'] = [guid]::NewGuid().ToString('n').Substring(0, 10) }      # this PC (and this data folder) in the versions; never used again after a loss, so no two edits can get the same version
    if ($state['peerGeneration'] -and -not $many -and -not $state.peerGenerations.Count) { $state.peerGenerations[$names[0]] = $state['peerGeneration'] }; [void]$state.Remove('peerGeneration')      # from before there could be several
    $vers = @{}; foreach ($k in $state['items'].Keys) { $i = $state['items'][$k]; $vers[$k] = @{ v = (Expand-Versions $i['v'] $i['c']); c = $i['c'] } }
    $decisions = Get-StoreJson $Store 'decisions.json'; if (-not $decisions -or ($SendOnly -and -not $DeletesOnly)) { $decisions = @{} }
    if ($DeletesOnly) { foreach ($k in @($decisions.Keys)) { if ($k -notlike 'delete:*' -and $k -notlike 'missing:*') { [void]$decisions.Remove($k) } } }
    $nowIso = (Get-Date).ToUniversalTime().ToString('o')

    if ($Live) { Set-Stage $Store 1 }
    Write-Host "[1/5] Reading your contacts from Outlook ($Me)..." -ForegroundColor Cyan
    $listed = & $Client.ListAll 'A'; $own = @(@($listed) | ForEach-Object { ConvertTo-OwnView $_ }); $script:PLogOwn = $own.Count
    $nShared = @($own | Where-Object { Test-Shared $_ }).Count; $nPriv = @($own | Where-Object { $_['_private'] }).Count; $nLinked = @($own | Where-Object { $_['_syncId'] }).Count
    Write-Host "   Found $($own.Count) contact(s) in your Contacts folder."
    Write-Host "     $nShared tagged 'Shared' (these are sent to $mates), $nPriv marked Private (never sent), $($own.Count - $nShared) not shared."
    if ($nLinked) { Write-Host "     $nLinked already linked to the copies of $mates." }

    # ---- the others' snapshots (never trusted blindly). One bad file does not hold up the rest: its owner simply counts as "not heard from".
    $acceptOlder = $decisions['peer-older'] -eq 'accept'; $complete = $true; $nr = 0
    foreach ($who in $names) {
      $nr++; if ($Live) { Set-Stage $Store 2 }; Write-Host "[2/5] Reading $who's shared file from SharePoint/the exchange location..." -ForegroundColor Cyan
      $text = & $Exchange.GetText "snapshot-$who.json"; $lastGen = [int]$state.peerGenerations[$who]; $info = @{ who = $who; state = 'none'; last = ''; generation = 0; count = 0 }; $people += , $info
      if (-not $text) { Add-PAudit @{ action = 'peer-snapshot-missing'; nr = $nr }; if ($lastGen) { $complete = $false }; Write-Host "   No file from $(if ($many) { $who } else { 'your colleague' }) yet (they have not published)."; continue }
      try {
        $snap = Read-Snapshot $text $who; $info.last = $snap.Generated; $info.generation = $snap.Generation; $info.count = @($snap.Contacts.Keys).Count
        if ($snap.Generation -lt $lastGen -and -not $acceptOlder) { Add-PAudit @{ action = 'peer-snapshot-OLDER'; nr = $nr; got = $snap.Generation; had = $lastGen }; $info.state = 'peer-snapshot-old' }
        else { $info.state = 'ok'; $group += , @{ Who = $who; Snap = $snap }; Write-Host "   Found it: version $($snap.Generation), $($info.count) shared contact(s), file complete." }
      } catch { $e = $_.Exception.Message; Add-PAudit @{ action = "peer-snapshot-REJECTED:$(if ($e -like 'snapshot belongs to*') { 'wrong owner' } else { $e })"; nr = $nr }; $info.state = if ($e -like 'unsupported snapshot version*') { 'peer-snapshot-newer' } elseif ($e -like 'outdated snapshot version*') { 'peer-snapshot-outdated' } else { 'peer-snapshot-invalid' } }
      if ($info.state -ne 'ok') { $complete = $false; $summary.Bad += $who; if ($summary.Status -eq 'ok') { $summary.Status = $info.state } }
      if ($info.last -and (-not $summary.PeerLast -or [datetime]$info.last -lt [datetime]$summary.PeerLast)) { $summary.PeerLast = $info.last; $summary.PeerLastWho = $who }      # the one who has been silent the longest
    }
    try { Set-StoreJson $Store 'lists.json' @{ gaps = @(Get-ListGaps $group $Me $names) } } catch {}      # only for the warning: never a reason to stop
    $summary.PeerGeneration = if ($many) { $g = @{}; foreach ($q in $people) { $g[$q.who] = $q.generation }; $g } elseif ($people[0].generation) { $people[0].generation } else { $null }
    $healthy = $summary.Status; $summary.Partial = $healthy -ne 'ok' -and $group.Count -gt 0
    $sides = @{}; foreach ($q in $group) { foreach ($k in $q.Snap.Contacts.Keys) { if (-not $sides.ContainsKey($k)) { $sides[$k] = @() }; $sides[$k] += , (Get-Side $q.Who $q.Snap $k) } }
    $all = @{}; foreach ($k in $sides.Keys) { $all[$k] = Join-Sides $sides[$k] }                 # what the others have, taken together
    $marked = @{}; foreach ($q in $group) { foreach ($k in $q.Snap.Deleted.Keys) { $marked[$k] = @(@($marked[$k] | Where-Object { $_ }) + $q.Snap.Deleted[$k]) } }
    $ownSnap = $null                                 # what I last published
    try { $ot = & $Exchange.GetText "snapshot-$Me.json"; if ($ot) { $ownSnap = Read-Snapshot $ot $Me -Mine } } catch { Add-PAudit @{ action = 'own-snapshot-unreadable:will-republish' } }
    if ($ownSnap -and $ownSnap.Generation -gt [int]$state.published['generation']) {
      Write-Host '   This PC does not remember your last sync (a new PC, or you synced from another one). Picking up from your shared file.' -ForegroundColor Yellow
      Add-PAudit @{ action = 'state-behind-own-snapshot:rebuilt'; had = [int]$state.published['generation']; snapshot = $ownSnap.Generation }
      Restore-StateFromSnapshot $state $vers $ownSnap $all
    } elseif ([int]$state.published['generation'] -gt 0 -and (-not $ownSnap -or $ownSnap.Generation -lt [int]$state.published['generation'])) { $state.published['hash'] = '' }   # my file was damaged, removed or rolled back: publish again
    $pub = $state['published']
    $onShared = $ownSnap

    # ---- which of my contacts belongs to which sync ID
    $sel = Select-OwnItems $own $state.pairs; $mine = $sel.Mine
    Complete-Journal $state $mine
    $newOwn = @($own | Where-Object { -not $_['_syncId'] -and (Test-Shared $_) }) + @($sel.Copies)
    foreach ($sid in @($mine.Keys)) {
      if ($pub.deleted.ContainsKey($sid) -and $pub.deleted[$sid]['open']) { [void]$pub.deleted.Remove($sid); Add-PAudit @{ action = 'back-again:delete-taken-back'; sid = $sid } }      # it had only been moved away
      elseif ($pub.deleted.ContainsKey($sid) -and (Test-Shared $mine[$sid])) {          # I deleted this one, yet it is back: someone took it out of Deleted Items. Treat it as a new contact.
        $it = $mine[$sid]; $it['_deleteTag'] = $false; $it['_recovered'] = $true; $newOwn += , $it; [void]$mine.Remove($sid); Add-PAudit @{ action = 'recovered-after-delete:shared-as-new'; sid = $sid }
      }
    }
    $forceShared = @{}
    if ($group.Count) {
      # Someone the others share and I do not have yet: is it a person already in my contacts?
      $index = @{}; foreach ($it in $own) { if (-not $it['_syncId']) { foreach ($k in @(Get-MatchKeys $it)) { if (-not $index.ContainsKey($k)) { $index[$k] = @() }; $index[$k] += , $it } } }
      $cand = @{}; $claims = @{}
      foreach ($sid in @($all.Keys)) {
        $back = $many -and $pub.unshared.ContainsKey($sid)                           # I left this one, the rest go on sharing it: tagging my copy again joins them again
        if ($mine.ContainsKey($sid) -or $state.pairs.ContainsKey($sid) -or ($pub.unshared.ContainsKey($sid) -and -not $back) -or $pub.deleted.ContainsKey($sid) -or @($pub['sids']) -contains $sid) { continue }
        if ($marked.ContainsKey($sid) -and (Test-Marked $all[$sid].Contact $all[$sid].V $marked[$sid])) { continue }      # on its way out
        $said = [string]$decisions["dup:$sid"]
        if ($said -like 'same:*' -and @($own | Where-Object { $_['_id'] -eq $said.Substring(5) -and $_['_syncId'] -and $_['_syncId'] -ne $sid }).Count) { $leftOut[$sid] = $true; continue }
        $pc = $all[$sid].Contact; $hits = @{}; foreach ($k in @(Get-MatchKeys $pc)) { if ($index.ContainsKey($k)) { foreach ($it in $index[$k]) { $hits[$it['_id']] = $it } } }
        $same = @(); $maybe = @(); foreach ($it in $hits.Values) { switch (Compare-Person $pc $it) { 'same' { $same += , $it } 'maybe' { $maybe += , $it } } }
        if ($back) { $maybe = @(); $same = @($same | Where-Object { Test-Shared $_ }); if ($same.Count -ne 1) { continue } }
        if ($same.Count + $maybe.Count) { $cand[$sid] = @{ Same = $same; All = @($same + $maybe) }; foreach ($it in $same) { $claims[$it['_id']] = 1 + [int]$claims[$it['_id']] } }
      }
      $taken = @{}
      foreach ($sid in @($cand.Keys)) {                                              # what a person decided comes first
        $d = [string]$decisions["dup:$sid"]
        if ($d -eq 'different') { [void]$cand.Remove($sid) }
        elseif ($d -like 'same:*') { $pick = @($cand[$sid].All | Where-Object { $_['_id'] -eq $d.Substring(5) })[0]
          # "it is the same person" about a Private one: it stays private and theirs is not added beside it
          if ($pick -and $pick['_private']) { $leftOut[$sid] = $true; [void]$cand.Remove($sid) }
          elseif ($pick -and $taken.ContainsKey($pick['_id'])) { $leftOut[$sid] = $true; [void]$cand.Remove($sid) }      # two shared entries for one person: one link is all a contact can have
          elseif ($pick) {
            if ($decisions["use:$sid"] -eq 'theirs' -and (Test-ListsDiffer $pick $all[$sid].Contact)) {
              $before[$sid] = $pick; $pick = Copy-Contact $pick
              $rewrite[$sid] = @(foreach ($f in $script:ReplaceFields) { if (@($all[$sid].Contact[$f] | Where-Object { $_ }).Count) { $pick[$f] = @($all[$sid].Contact[$f] | Where-Object { $_ } | Select-Object -First $script:MaxEmails); $f } })
            }
            $taken[$pick['_id']] = $sid; if (-not (Test-Shared $pick)) { $pick['categories'] = @('Shared'); $forceShared[$sid] = $true }; $mine[$sid] = $pick; [void]$cand.Remove($sid) } }
      }
      foreach ($sid in @($cand.Keys)) {
        $s = @($cand[$sid].Same)
        if ($s.Count -eq 1 -and (Test-Shared $s[0]) -and $claims[$s[0]['_id']] -eq 1 -and -not $taken.ContainsKey($s[0]['_id'])) { $taken[$s[0]['_id']] = $sid; $mine[$sid] = $s[0]; [void]$pub.unshared.Remove($sid); Add-PAudit @{ action = 'adopt-existing-pair'; sid = $sid } }
        elseif ($pub.unshared.ContainsKey($sid)) { }
        else { $review[$sid] = 'possible-duplicate'; foreach ($it in $cand[$sid].All) { if (-not $taken.ContainsKey($it['_id'])) { $taken[$it['_id']] = '?' } }      # '?' = hold my copy back too until a person has decided
               $attention.duplicates += , @{ sid = $sid; by = (Join-Names @($sides[$sid] | ForEach-Object { $_.Who })); theirs = (Get-PersonCard $all[$sid].Contact); candidates = @($cand[$sid].All | ForEach-Object { $pcard = Get-PersonCard $_; $pcard['id'] = $_['_id']; $pcard['differs'] = [bool](Test-ListsDiffer $_ $all[$sid].Contact); $pcard }) }
               Add-PAudit @{ action = 'possible-duplicate:needs-human'; sid = $sid; matches = @($cand[$sid].All).Count } }
      }
      $newOwn = @($newOwn | Where-Object { -not $taken.ContainsKey($_['_id']) })
    }
    foreach ($it in $newOwn) { $mine[[guid]::NewGuid().ToString()] = $it }           # my brand-new shares: get a sync ID, published below
    $summary.Review = $review.Count
    foreach ($sid in @($mine.Keys)) {
      if (-not $sides.ContainsKey($sid) -or $mine[$sid]['_private'] -or -not (Test-Shared $mine[$sid])) { continue }
      $tidy = Get-TidyPhones $mine[$sid] $sides[$sid]; if (-not $tidy.Count) { continue }
      if (-not $before.ContainsKey($sid)) { $before[$sid] = $mine[$sid] }
      $mine[$sid] = Copy-Contact $mine[$sid]; foreach ($f in @($tidy.Keys)) { $mine[$sid][$f] = $tidy[$f] }
      $rewrite[$sid] = @(@($rewrite[$sid]) + @($tidy.Keys))
    }
    # ---- what did I change myself since the last time? Those fields get a new version now.
    foreach ($k in $mine.Keys) {
      $was = $vers[$k]; if (-not $was -and $state.pairs.ContainsKey($k) -and $state.pairs[$k]['base']) { $was = @{ v = @{}; c = (Get-Canons $state.pairs[$k]['base']) } }      # first run after the update: what we had agreed on is nobody's edit
      $vers[$k] = Update-OwnVersions $was $mine[$k] $state['pc']
    }

    $sids = [ordered]@{}
    foreach ($k in $mine.Keys) { $sids[$k] = $true }
    foreach ($k in @($state.pairs.Keys) + @($pub.deleted.Keys)) { $sids[$k] = $true }
    if ($group.Count) { foreach ($k in $all.Keys) { if (-not $review.ContainsKey($k) -and -not $leftOut.ContainsKey($k)) { $sids[$k] = $true } } }

    if ($Live) { Set-Stage $Store 3 }
    Write-Host '[3/5] Comparing your contacts with the others, one by one...' -ForegroundColor Cyan
    # ---- plan (my mailbox only)
    $answers = @{}; foreach ($k in $decisions.Keys) { if ($k -like 'conflict:*') { $c = $k -split ':', 3; if (-not $answers.ContainsKey($c[1])) { $answers[$c[1]] = @{} }; $answers[$c[1]][$c[2]] = [string]$decisions[$k] } }
    $owners = @{}; foreach ($q in $group) { if ($q.Snap.Pc) { $owners[$q.Snap.Pc] = $q.Who } }
    $bulk = @($state.pairs.Keys | Where-Object { -not $mine.ContainsKey($_) -and $all.ContainsKey($_) -and -not $pub.deleted.ContainsKey($_) -and -not $pub.unshared.ContainsKey($_) }).Count -gt $MaxDeletes
    $X = @{ State = $state; Group = $group; People = $names.Count; Complete = $complete; All = $all; Sides = $sides; Vers = $vers; Pc = $state['pc']; Owners = $owners; Answers = $answers
            PeerBad = ($healthy -ne 'ok'); OwnSnap = $ownSnap; Mine = $mine; Decisions = $decisions; Used = (New-Object System.Collections.ArrayList); ForceShared = $forceShared
            Me = $Me; Label = $Label; Now = $nowIso; SendOnly = [bool]$SendOnly; Bulk = $bulk; Missing = @(); Kept = (New-Object System.Collections.ArrayList); Extra = (New-Object System.Collections.ArrayList); OwnDeletes = 0; OwnKept = 0 }
    $script:PItems = New-Object System.Collections.ArrayList; $script:PPlan = ''
    $plans = New-Object System.Collections.ArrayList
    foreach ($sid in @($sids.Keys)) {
      $pl = Resolve-Contact $X $sid
      if ($rewrite.ContainsKey($sid) -and $mine.ContainsKey($sid)) {
        if (-not $pl) { $pl = New-OwnPlan $sid $mine[$sid] $mine[$sid] $mine[$sid]; $pl['Who'] = $Label }
        if (-not $pl.MarkDeleted -and -not $pl.Incoming -and -not $pl.Result.Unlinked) { $pl = Set-FieldWrite $pl $mine[$sid] $before[$sid] $rewrite[$sid] }
      }
      if (-not $pl) { continue }
      if (@($pl['Waiting'] | Where-Object { $_ }).Count) { $attention.full += , @{ sid = $sid; name = (Get-ContactName $(if ($pl.Cur['A']) { $pl.Cur['A'] } else { $pl.Result.A })); emails = @($pl['Waiting']) } }
      if ($pl.Cur['A'] -and $pl.Cur['A'].ContainsKey('_recovered')) { $pl = Set-CategoryWrite $pl $pl.Cur['A'] }
      if ($pl.Incoming -and -not $TakeDeletes -and $decisions["delete:$sid"] -ne 'approve') {      # the colleague deleted it: my copy only goes when I say so
        if (-not $state.held.ContainsKey($sid)) { $state.held[$sid] = $nowIso }; if ($SendOnly) { $summary.Waiting++ }
        $attention.deletes += , @{ sid = $sid; name = (Get-ContactName $pl.Cur['A']); card = (Get-PersonCard $pl.Cur['A']); since = [string]$state.held[$sid]; by = $pl.Who }; Add-PAudit @{ action = 'delete-by-colleague:waits-for-a-person'; sid = $sid }; continue
      }
      if ($pl.Incoming) { [void]$X.Used.Add("delete:$sid") }
      $creates = @($pl.Ops | Where-Object { $_.Kind -eq 'create' }).Count
      $decided = $DeletesOnly -and ($decisions.ContainsKey("delete:$sid") -or $decisions.ContainsKey("missing:$sid")) -and ($pl.MarkDeleted -or $pl.Result.Unlinked -or $creates)
      $ownDelete = $pl.MarkDeleted -and -not $pl.Incoming -and -not $DeletesOnly      # I asked for this one: it is sent at once
      if ($SendOnly -and -not $decided -and -not $ownDelete -and ($pl.MarkDeleted -or $creates -or @($pl.Ops | Where-Object { $_.Fields.Count }).Count)) { $summary.Waiting++; Add-PAudit @{ action = 'send-only:waits-for-a-normal-sync'; sid = $sid }; continue }
      [void]$plans.Add($pl)
    }
    foreach ($k in @($state.held.Keys)) { if ($complete -and $group.Count -and @($attention.deletes | ForEach-Object { $_.sid }) -notcontains $k) { [void]$state.held.Remove($k) } }
    if ($group.Count) { $sentDeletes = @(foreach ($k in @($pub.deleted.Keys)) { if ($all.ContainsKey($k) -and -not $mine.ContainsKey($k) -and @($X.Missing | ForEach-Object { $_.sid }) -notcontains $k) { @{ sid = $k; name = (Get-ContactName $all[$k].Contact); at = [string]$pub.deleted[$k]['at']; who = @($sides[$k] | ForEach-Object { $_.Who }) } } }) }      # my deletes that somebody has not decided about
    $attention.missing = @($X.Missing); $summary.Missing = @($X.Missing).Count; $summary.Held = @($attention.deletes).Count

    $kc = @{ create = 0; edit = 0; delete = 0; link = 0 }
    foreach ($pl in $plans) { foreach ($o in $pl.Ops) { if ($o.Kind -eq 'create') { $kc.create++ } elseif ($o.Kind -eq 'delete') { $kc.delete++ } elseif ($o.Fields.Count -and -not ($rewrite.ContainsKey($pl.Sid) -and @(Get-ChangedFields $pl.Cur['A'] $pl.Result.A).Count -eq 0)) { $kc.edit++ } else { $kc.link++ } } }
    $summary.Planned = $kc.create + $kc.edit + $kc.delete + $kc.link
    $realWrites = $kc.create + $kc.edit + $kc.delete; $summary.Deletes = $kc.delete + ($X.OwnDeletes - @($plans | Where-Object { $_.MarkDeleted -and -not $_.Incoming }).Count)
    $nConf = 0; foreach ($pl in $plans) { $nConf += @($pl.Result.Conflicts).Count }
    Write-Host "   Compared $(@($sids.Keys).Count) contact(s). In YOUR mailbox: $($kc.create) to add from $mates, $($kc.edit) to update, $($kc.delete) to delete$(if ($kc.link) { ", $($kc.link) to mark as shared (no visible change)" })."
    if ($nConf) { Write-Host "     $nConf field(s) were edited by more than one person and need a person to choose (see the conflicts list)." -ForegroundColor Yellow }
    if ($review.Count) { Write-Host "     $($review.Count) contact(s) may already be in your Outlook under another entry: you need to say whether they are the same person." -ForegroundColor Yellow }
    if ($summary.Missing) { Write-Host "     $($summary.Missing) shared contact(s) are no longer in your Contacts folder. The other copies are safe; you need to say what you meant." -ForegroundColor Yellow }

    # ---- the preview: exactly what will happen, in words. A person approves THIS; its fingerprint proves nothing changed in between.
    $would = New-Object System.Collections.ArrayList
    foreach ($l in $X.Kept) { [void]$would.Add($l) }
    foreach ($pl in $plans) { Add-ChangeLines $would $pl $true $Label }
    $after = @{}; foreach ($k in $mine.Keys) { if (Test-Shared $mine[$k]) { $after[$k] = Remove-Meta $mine[$k] } }
    foreach ($pl in $plans) { if ($pl.Result.A -and (Test-Shared $pl.Result.A)) { $after[$pl.Sid] = Remove-Meta $pl.Result.A } else { [void]$after.Remove($pl.Sid) } }
    $oldPub = if ($ownSnap) { $ownSnap.Contacts } else { $null }; $peerC = if ($group.Count) { $h = @{}; foreach ($k in $all.Keys) { $h[$k] = $all[$k].Contact }; $h } else { $null }
    $unshNow = @(@($pub.unshared.Keys) + @($plans | Where-Object { $_.Result.Unlinked } | ForEach-Object { $_.Sid })); $delNow = @($plans | Where-Object { $_.MarkDeleted -and -not $_.Incoming } | ForEach-Object { $_.Sid })
    $mineWas = @{}; foreach ($k in $mine.Keys) { $mineWas[$k] = Remove-Meta $(if ($before.ContainsKey($k)) { $before[$k] } else { $mine[$k] }) }
    $wouldSend = @(@($X.Extra) + @(Get-SentLines $oldPub $after $unshNow $delNow $Label $true $peerC $mineWas))
    $preview = @($script:PItems.ToArray()); $script:PItems = $null
    $summary.In = @($preview | Where-Object { $_.dir -eq 'in' -and $_.kind -notin 'kept', 'link' }).Count; $summary.Out = @($preview | Where-Object { $_.dir -eq 'out' }).Count
    $summary.PreviewHash = Get-Sha256 ((@($preview | ForEach-Object { "$($_.dir)|$($_.kind)|$($_.name)|" + (@($_.details) -join '|') }) | Sort-Object) -join "`n")

    foreach ($pl in $plans) { if (-not $pl['Merge']) { continue }; foreach ($cf in @($pl.Merge.Conflicts)) { $f = $cf.field; $a = $pl.Cur['A']; $o = @($cf.options | ForEach-Object { @{ by = (Join-Names $_.by); value = (Format-FieldValue $f $_.text); pick = $(if (@($cf.options).Count -eq 1) { 'theirs' } else { $_.pick }) } })
      $wc += , @{ sid = $pl.Sid; name = (Get-ContactName $a); field = $f; label = (Format-FieldLabel $f); mine = (Format-FieldValue $f $a[$f]); theirs = $o[0].value; options = $o } } }
    $attention.conflicts = $wc

    if ($dry) {      # a check can only find that what was left behind has been solved, never add to it
      $left = 0; [void][int]::TryParse([string](& $Store.GetText 'notsent.txt'), [ref]$left)
      if ($left) { $now_ = @($own | Where-Object { (Test-Shared $_) -and -not ($_['_syncId'] -and (($ownSnap -and $ownSnap.Contacts.ContainsKey($_['_syncId'])) -or $pub.unshared.ContainsKey($_['_syncId']) -or $pub.deleted.ContainsKey($_['_syncId']))) }).Count; if ($now_ -lt $left) { & $Store.PutText 'notsent.txt' "$now_" } }
      $chg = $would; $sent = $wouldSend }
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
    $needBackup = if ($dry) { (-not $lastB) -or (((Get-Date).ToUniversalTime() - [datetime]::Parse($lastB['ts']).ToUniversalTime()).TotalHours -ge 12) } else { $summary.Planned -gt 0 -and (-not $SendOnly -or $DeletesOnly -or $kc.delete) }      # send-only changes no contact details unless it deletes
    if ($needBackup) {
      $raw = @($own | ForEach-Object { if ($_.ContainsKey('_raw') -and $_['_raw']) { $_['_raw'] } else { $rw = Remove-Meta $_; $rw['categories'] = @($_['_allCats']); $rw } })
      Set-StoreJson $Store "backups/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.json" $raw
      Set-StoreJson $Store 'backups/last.json' @{ ts = $nowIso; run = $RunId }
    }

    # ---- execute
    if ($Live) { Set-Stage $Store 4 }
    Write-Host "[4/5] $(if ($dry) { 'TEST RUN: nothing is written...' } else { 'Applying the changes to your Outlook contacts...' })" -ForegroundColor Cyan
    if (-not $dry) {
      # Write down what cannot be worked out afterwards BEFORE doing it, so a cut-off run is finished correctly next time.
      $state['journal'] = @{}
      foreach ($pl in $plans) {
        if ($pl.MarkDeleted) { $state.journal[$pl.Sid] = @{ kind = 'delete'; at = $nowIso; digest = $pl.MarkDeleted; v = $pl.MarkV } }
        elseif ($pl.Result.Unlinked) { $state.journal[$pl.Sid] = @{ kind = 'unshare'; at = $nowIso } }
        elseif (@($pl.Ops | Where-Object { $_.Kind -eq 'create' }).Count) { $state.journal[$pl.Sid] = @{ kind = 'create'; at = $nowIso } }
      }
      if ($state.journal.Count) { Save-Memory $Store $state $vers }
      $pi = 0; $ptotal = $plans.Count
      foreach ($plan in @($plans)) {
        if ($ptotal -gt 10) { try { & $Store.PutText 'progress.txt' "4 $pi $ptotal" } catch {} }
        $pi++; Write-Progress -Activity 'Updating your contacts' -Status "$pi of $ptotal" -PercentComplete ([int](100 * $pi / $ptotal))
        $sid = $plan.Sid; $w = $null; $failed = $false; $skip = $false
        for ($attempt = 0; $attempt -lt 3; $attempt++) {
          try {
            foreach ($op in $plan.Ops) {
              # Who it came from goes on the contact itself, so that it survives a new PC: the others' names for one I receive, 'me' for one of mine that gets shared.
              if ($op.Kind -eq 'create') { $from = Get-Origin $group $sid $Me @(@($plan['List']) | Where-Object { $_ } | ForEach-Object { $_.Who }); $op.Contact['_from'] = $(if ($from) { $from } else { $Peer }) }
              elseif ($op.Kind -eq 'patch' -and $op.Desired -and -not $op.Linked -and $plan.Cur['A'] -and -not $plan.Cur['A']['_from'] -and -not $plan.Cur['A']['_wasLinked'] -and -not $plan.Cur['A']['_recovered']) { $op.Contact['_from'] = 'me' }      # one that was shared before could have been received
              # Taking the link off: say on the contact that its origin is unknown, in case Outlook drops an emptied link altogether.
              if ($op.Kind -eq 'patch' -and $null -ne $op.Desired -and -not $op.Desired -and $plan.Cur['A'] -and -not $plan.Cur['A']['_from']) { $op.Contact['_from'] = 'unknown' }
              Add-PAudit @{ action = $op.Kind; sid = $sid; fields = @($op.Fields); linked = [bool]$op.Linked; shared = [bool]$op.Shared }
              $w = ConvertTo-OwnView (Invoke-Op $Client $op); $summary.Writes++
            }
            break
          } catch {
            if ($_.Exception.Message -like 'PRECONDITION*' -and $attempt -lt 2) {
              # Outlook changed this contact while we were working: read it again and merge again
              Add-PAudit @{ action = 'retry:etag-mismatch'; sid = $sid }
              if ($rewrite.ContainsKey($sid)) { $skip = $true; break }      # a replacement or a reformatted number: the next run works it out afresh
              $fresh = ConvertTo-OwnView (& $Client.Get 'A' $plan.Cur['A']['_id'])
              if (-not $fresh -or $fresh['_deleteTag']) { $skip = $true; break }         # it disappeared or was tagged for deletion this very moment: next run decides
              if ($plan.ContainsKey('ForceCategories')) { $fresh['categories'] = @('Shared') }
              $vers[$sid] = Update-OwnVersions $vers[$sid] $fresh $state['pc']
              $p2 = if ($plan['List'] -and (Test-Shared $fresh)) { New-MergePlan $X $sid $plan.Base $fresh $plan.Cur['B'] $plan.List } else { New-OwnPlan $sid $plan.Base $fresh $plan.Cur['B'] }
              if ($plan.ContainsKey('ForceCategories')) { $p2 = Set-CategoryWrite $p2 $fresh }
              $plan = $p2; continue
            }
            Add-PAudit @{ action = "ERROR:$($_.Exception.Message)"; sid = $sid }; $summary.Status = 'errors'; $failed = $true
            $nm = Get-ContactName $(if ($plan.Cur['A']) { $plan.Cur['A'] } else { $plan.Cur['B'] }); [void]$chg.Add("  FAILED    $nm  ($($_.Exception.Message))"); break
          }
        }
        if ($failed -or $skip) { $notDone[$sid] = $true; continue }
        Add-ChangeLines $chg $plan $false $Label
        $r = $plan.Result
        foreach ($act in $r.Actions) { Add-PAudit @{ action = "decision:$act"; sid = $sid } }
        if ($r.Unlinked) { [void]$state.pairs.Remove($sid); [void]$vers.Remove($sid); $pub.unshared[$sid] = $nowIso; continue }
        if ($plan.MarkDeleted) { $pub.deleted[$sid] = @{ at = $nowIso; digest = $plan.MarkDeleted; v = $plan.MarkV }; [void]$vers.Remove($sid); if (-not $plan.Cur['B']) { [void]$state.pairs.Remove($sid) }; continue }
        if ($r.A) { [void]$pub.deleted.Remove($sid) }
        if ($plan.PendingNewShare -or -not $r.A) { continue }                          # the colleague has not received it yet: nothing agreed
        $c = $plan.Cur['A']; $theirs = $plan.Cur['B']
        $old = if ($state.pairs.ContainsKey($sid)) { $state.pairs[$sid] } else { $null }
        if ($plan['Merge']) { $vers[$sid] = @{ v = $plan.Merge.V; c = (Get-Canons $r.A) } }      # what was meant to be written: if Outlook made something else of it, that is noticed as a change next time
        $unseen = @{}; foreach ($l in @($plan['List'])) { if ($l) { foreach ($k in $l.V.Keys) { if (-not (Test-Covers ([string]$vers[$sid].v[$k]) $l.V[$k])) { $unseen[$k] = Join-Version ([string]$unseen[$k]) $l.V[$k] } } } }
        $entry = @{ base = (Remove-Meta (Get-AdjustedBase $r.Base $plan.Base $theirs)); tomb = $false; conflicts = @(); id = $(if ($w) { $w['_id'] } elseif ($c) { $c['_id'] } else { '' }); lastWritten = $(if ($w) { $w['_etag'] } elseif ($old) { $old['lastWritten'] } else { '' }); seen = $unseen }
        $oldC = @(); if ($old -and $old.ContainsKey('conflicts')) { $oldC = @($old['conflicts'] | Where-Object { $_ }) }
        $mineNow = if ($w) { $w } else { $c }
        foreach ($cf in @($plan['Merge'].Conflicts)) {
          $f = $cf.field; $was = @($oldC | Where-Object { $_['field'] -eq $f })[0]
          $entry.conflicts += , @{ field = $f; mine = $mineNow[$f]; theirs = @($cf.options)[0].text; options = @($cf.options | ForEach-Object { @{ by = @($_.by); text = $_.text } }); modifiedMine = $mineNow['_modified']; name = (Get-ContactName $mineNow); firstSeen = $(if ($was -and $was.ContainsKey('firstSeen')) { $was['firstSeen'] } else { $nowIso }) }
        }
        # Somebody's file could not be read: a conflict with them is still there although it cannot be seen right now.
        if (-not $complete) { foreach ($was in $oldC) { if (@($entry.conflicts | ForEach-Object { $_.field }) -notcontains $was['field'] -and $X.Used -notcontains "conflict:${sid}:$($was['field'])") { $entry.conflicts += , $was } } }
        $state.pairs[$sid] = $entry
      }
      Write-Progress -Activity 'Updating your contacts' -Completed
      # decisions that were carried out are done; "different person" stays until the contact exists here
      # The file is read again: an answer given in the window while this run was busy must not get lost.
      $decisions = Get-StoreJson $Store 'decisions.json'; if (-not $decisions) { $decisions = @{} }; $had = $decisions.Count
      foreach ($k in @($X.Used)) { [void]$decisions.Remove($k) }
      if ($DeletesOnly) { foreach ($k in @($decisions.Keys)) { if (-not $complete -and ($k -like 'delete:*' -or $k -like 'missing:*')) { [void]$decisions.Remove($k) } } }      # could not be carried out now, and must not happen later unseen
      if ($complete -and $group.Count) { foreach ($k in @($decisions.Keys)) { if ($k -like 'delete:*' -and (-not $marked.ContainsKey($k.Substring(7)) -or -not $mine.ContainsKey($k.Substring(7)))) { [void]$decisions.Remove($k) } } }      # an old OK must never apply to a later delete
      foreach ($k in @($decisions.Keys)) { if (($k -like 'dup:*' -or $k -like 'use:*') -and $state.pairs.ContainsKey($k.Substring(4))) { [void]$decisions.Remove($k) } }
      foreach ($q in $group) { $state.peerGenerations[$q.Who] = $q.Snap.Generation }; if ($group.Count -and $acceptOlder) { [void]$decisions.Remove('peer-older') }
      $state['journal'] = @{}; $state['review'] = $review
      Save-Memory $Store $state $vers; if ($decisions.Count -ne $had) { Set-StoreJson $Store 'decisions.json' $decisions }       # Outlook is changed now: remember that BEFORE trying to publish
    }

    # ---- conflicts report (file log)
    foreach ($sid in @($state.pairs.Keys)) { foreach ($cf in @($state.pairs[$sid]['conflicts'])) { if ($cf) { $open += , (@{ sid = $sid } + $cf) } } }
    $summary.Conflicts = if ($dry) { $wc.Count } else { $open.Count }
    if ($dry) {
      $kinds = @{}; foreach ($k in 'create', 'delete') { if ($kc[$k]) { $kinds[$k] = $kc[$k] } }; if ($kc.edit + $kc.link) { $kinds['patch'] = $kc.edit + $kc.link }
      Set-StoreJson $Store 'reports/dry-run-latest.json' @{ generated = $nowIso; run = $RunId; wouldWriteToMyMailbox = $kinds; wouldConflict = $wc; needsReview = $review.Count; missingHere = $summary.Missing; peerGeneration = $summary.PeerGeneration; wouldPublish = 'not in dry-run' }
    } else {
      Set-StoreJson $Store 'conflicts/open.json' @{ generated = $nowIso; conflicts = $open }
      $md = "# Open contact conflicts ($($open.Count))`n`nEach entry stays here until the copies match. Choose a value in the Contact Sync window, or edit one copy in Outlook so they agree.`n"
      foreach ($c in $open) { $md += "`n- **$($c.name)**, $(Format-FieldLabel $c.field): yours = $(Format-FieldValue $c.field $c.mine), $(Format-Theirs $c $many)" + $(if ($c.ContainsKey('firstSeen')) { " (open since $(([datetime]$c.firstSeen).ToLocalTime().ToString('yyyy-MM-dd HH:mm')))" } else { '' }) }
      & $Store.PutText 'conflicts/open.md' $md

      # ---- publish my snapshot. One contact that failed does not hold back the others: only what is really in my mailbox is published.
      Set-Stage $Store 5
      Write-Host '[5/5] Publishing your shared contacts so the others can read them...' -ForegroundColor Cyan
      try {
      $final = & $Client.ListAll 'A'; if ($OnList) { try { & $OnList $final } catch { Write-Warning "The list for the window could not be updated: $($_.Exception.Message)" } }
      $contacts = @{}; $views = @(@($final) | ForEach-Object { ConvertTo-OwnView $_ })
      $fsel = Select-OwnItems $views $state.pairs
      foreach ($k in $fsel.Mine.Keys) { if ((Test-Shared $fsel.Mine[$k]) -and -not $pub.unshared.ContainsKey($k) -and -not ($SendOnly -and $pub.deleted.ContainsKey($k))) { $contacts[$k] = Remove-Meta $fsel.Mine[$k] } }
      # A marker may only be forgotten when it is old AND everybody has acted on it (nobody lists the contact)
      foreach ($k in @($pub.unshared.Keys)) { if ($complete -and $group.Count -eq $names.Count -and -not $all.ContainsKey($k) -and ((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.unshared[$k]).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.unshared.Remove($k) } }
      foreach ($k in @($pub.deleted.Keys)) { if ($complete -and $group.Count -eq $names.Count -and -not $all.ContainsKey($k) -and ((Get-Date).ToUniversalTime() - [datetime]::Parse($pub.deleted[$k]['at']).ToUniversalTime()).TotalDays -gt 60) { [void]$pub.deleted.Remove($k) } }
      # tagged Shared and yet not in what goes out: held for a question, or Outlook would not take the link
      $summary.NotSent = @($views | Where-Object { (Test-Shared $_) -and -not ($_['_syncId'] -and ($contacts.ContainsKey($_['_syncId']) -or $pub.unshared.ContainsKey($_['_syncId']) -or $pub.deleted.ContainsKey($_['_syncId']))) }).Count
      $packed = @{}
      foreach ($k in @($contacts.Keys)) { $vers[$k] = Update-OwnVersions $vers[$k] $contacts[$k] $state['pc']; $packed[$k] = Compress-Versions $vers[$k].v $vers[$k].c }      # the versions have to fit exactly what is published
      foreach ($k in @($vers.Keys)) { if (-not $contacts.ContainsKey($k) -and -not $state.pairs.ContainsKey($k)) { [void]$vers.Remove($k) } }
      $delMap = @{}; foreach ($k in $pub.deleted.Keys) { $dg = [string]$pub.deleted[$k]['digest']; $delMap[$k] = @{ d = $(if ($dg -match '^[0-9a-f]{64}$') { $dg } else { Get-Sha256 $dg }); v = $pub.deleted[$k]['v'] } }
      $sent = @(@($X.Extra) + @(Get-SentLines $oldPub $contacts @($pub.unshared.Keys) $delNow $Label $false $peerC $mineWas))
      $h = Get-SnapshotDigest $contacts @($pub.unshared.Keys) $delMap $packed
      $stale = -not $pub.ContainsKey('at') -or -not $pub['at'] -or ((Get-Date).ToUniversalTime() - [datetime]::Parse($pub['at']).ToUniversalTime()).TotalHours -gt 20    # refresh now and then, so the colleague can see I am still syncing
      $origins = @{}; foreach ($k in $contacts.Keys) { $f = [string]$fsel.Mine[$k]['_from']; if ($f -eq 'me') { $origins[$k] = $Me } elseif ($f -match $script:Address) { $origins[$k] = $f } }
      $extras = (Get-MapText $origins) + '|' + ($names -join ',')
      if ($h -ne $pub['hash'] -or $stale -or $extras -ne $pub['extras']) {
        $newGen = [int]$pub['generation'] + $(if ($h -ne $pub['hash']) { 1 } else { 0 })
        & $Exchange.PutText "snapshot-$Me.json" (New-SnapshotText $Me $newGen $contacts @($pub.unshared.Keys | Sort-Object) $delMap $packed $state['pc'] $origins $names)
        $summary.Published = ($h -ne $pub['hash']); $pub['generation'] = $newGen; $pub['hash'] = $h; $pub['extras'] = $extras; $pub['at'] = $nowIso; $pubCount = @($contacts.Keys).Count; Add-PAudit @{ action = 'published-snapshot'; generation = $newGen; count = $pubCount }
      }
      $summary.Uploaded = $true      # the shared place has what I share now: the write above was accepted, or nothing was different
      $onShared = @{ Contacts = $contacts; Versions = $packed; Unshared = @($pub.unshared.Keys); Deleted = $delMap }
      try { & $Store.PutText 'notsent.txt' "$($summary.NotSent)" } catch {}
      $pub['sids'] = @($contacts.Keys); Save-Memory $Store $state $vers
      } catch {      # Outlook is already changed: say so, and leave a note that sending is still owed
        if (-not $summary.Uploaded) { $summary.NotUploaded = $true; $sent = @(); try { & $Store.PutText 'unsent.txt' 'Changes still have to be sent.' } catch {} }
        throw
      }
    }
    $finished = $true
    return $summary
  }
  finally {
    $script:PItems = $null
    if ($summary.Status -ne 'locked') {
      if (-not $finished) { $summary.Status = 'interrupted' }
      $lost = @($chg | Where-Object { "$_" -like '  FAILED*' })
      if ($summary.NotUploaded) { $preview = @($preview | Where-Object { $_.dir -ne 'out' }) }
      # Does each colleague's copy include everything in mine? Judged by the versions in their file; what they stopped sharing or deleted does not count.
      # A contact I deleted and they still share waits for them ('delete'). Stopping to share can only be seen with two: in a group the others rightly go on.
      foreach ($q in $group) { $info = @($people | Where-Object { $_.who -eq $q.Who })[0]; if (-not $onShared -or -not ($onShared.Contacts.Count -or @($onShared.Deleted.Keys).Count -or @($onShared.Unshared).Count)) { $info['got'] = ''; continue }
        $behind = @($onShared.Contacts.Keys | Where-Object { if ($q.Snap.Contacts.ContainsKey($_)) { -not (Test-AllCovered (Get-Side $q.Who $q.Snap $_).V (Get-Side $Me $onShared $_).V $script:AutoFields) } else { $q.Snap.Unshared -notcontains $_ -and -not $q.Snap.Deleted.ContainsKey($_) } })
        $theirs = { param($k) $q.Snap.Contacts.ContainsKey($k) -and $q.Snap.Unshared -notcontains $k -and -not $q.Snap.Deleted.ContainsKey($k) }
        if (-not $many) { $behind += @($onShared.Unshared | Where-Object { & $theirs $_ }) }
        $undecided = @($onShared.Deleted.Keys | Where-Object { & $theirs $_ })
        $info['got'] = if ($behind.Count) { 'no' } elseif ($undecided.Count) { 'delete' } else { 'yes' } }
      if ($summary.Mode -eq 'live') {      # what did not happen is not listed, counted or announced as done
        $preview = @($preview | Where-Object { -not ($_.plan -and $notDone.ContainsKey($_.plan)) -and -not ($_.dir -eq 'out' -and ($lost -join "`n").Contains("`"$($_.name)`"")) })
        if ($notDone.Count) { $summary.In = @($preview | Where-Object { $_.dir -eq 'in' -and $_.kind -notin 'kept', 'link' }).Count; $summary.Out = @($preview | Where-Object { $_.dir -eq 'out' }).Count }
      }
      $act = @{ generated = (Get-Date).ToUniversalTime().ToString('o'); mode = $summary.Mode; status = $summary.Status; message = (Get-RunMessage $summary); hash = $summary.PreviewHash; me = $Me; peer = $Label; people = @($people); partial = $summary.Partial; bad = @($summary.Bad)
                notUploaded = $summary.NotUploaded; notSent = $summary.NotSent
                applied = ($summary.Mode -eq 'live' -and ($summary.NotUploaded -or $summary.Status -in 'ok', 'errors', 'peer-snapshot-invalid', 'peer-snapshot-old', 'peer-snapshot-newer', 'peer-snapshot-outdated')); failed = $lost
                changes = $preview; attention = $attention; sentDeletes = @($sentDeletes); run = $RunId; deletesOnly = [bool]$DeletesOnly; waiting = $summary.Waiting; sendOnly = [bool]$SendOnly; peerLastSync = $(if ($group.Count) { $summary.PeerLast } else { '' }); peerLastWho = $summary.PeerLastWho; peerCount = $(if ($group.Count) { $all.Count } else { 0 }); own = $script:PLogOwn }
      $summary.Failed = @($act.failed).Count
      try { Set-StoreJson $Store 'reports/preview.json' $act } catch { Write-Warning "Could not write the preview: $($_.Exception.Message)" }
      if ($act.applied) { Add-ChangeLog $Store $preview $RunId }      # for the Activity page
      $shown = @(@($chg) + @($sent) | Where-Object { $_ })
      $todo = $summary.Conflicts + $summary.Review + $summary.Missing + $summary.Held
      Write-Host ''
      if ($shown.Count) { Write-Host $(if ($dry -or -not $act.applied) { 'WHAT WOULD HAPPEN, contact by contact (nothing was changed):' } else { 'WHAT HAPPENED, contact by contact:' }) -ForegroundColor White; foreach ($l in $shown) { $c = if ("$l" -match '^\s*(CREATED|EDITED|DELETED|LINKED|SHARE|EDIT|DELETE)') { 'Green' } elseif ("$l" -match 'KEPT|CONFLICT|FAILED|WOULD') { 'Yellow' } else { 'Gray' }; Write-Host "$l" -ForegroundColor $c } }
      elseif ($summary.Status -ne 'ok') { Write-Host (Get-RunMessage $summary) -ForegroundColor Yellow }
      elseif ($todo) { Write-Host "Nothing was changed, but $todo thing(s) need you to decide." -ForegroundColor Yellow }
      elseif (-not $group.Count) { Write-Host "Nothing to do yet: $(if ($many) { 'nobody in your group' } else { 'your colleague' }) has published any contacts." -ForegroundColor Yellow }
      else { Write-Host 'Nothing needed to change: your contacts and those of the others already match.' -ForegroundColor Green }
      if ($act.applied) {
        try { Add-History $Store 'logs/history.txt' $Me $Label $RunId $chg $sent $RetentionDays } catch { Write-Warning "Could not update the local history file: $($_.Exception.Message)" }
        try { Add-History $Exchange "history-$Me.txt" $Me $Label $RunId $chg $sent $RetentionDays } catch { Write-Warning "Could not update your history file on SharePoint (the sync itself is fine): $($_.Exception.Message)" }
      }
      try { Write-RunLog $Store $Me $Label $summary $dry $chg $open $wc $attention $people $script:PLogOwn $pubCount $sent $StartedBy $watch.Elapsed.TotalSeconds @($sentDeletes) } catch { Write-Warning "Could not write the readable log: $($_.Exception.Message)" }
      # client data is not kept for ever
      try { & $Store.Prune 'backups' $RetentionDays 5; & $Store.Prune 'logs' $RetentionDays 5; & $Store.Prune 'audit' $RetentionDays 5 } catch { Write-Warning "Could not clean up old files: $($_.Exception.Message)" }
    }
    if ($script:PAudit.Count) { & $Store.PutText "audit/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-$RunId.jsonl" ((@($script:PAudit | ForEach-Object { $_ | ConvertTo-Json -Compress -Depth 5 }) -join "`n") + "`n") }
    & $Store.Unlock 'run.lock'
  }
}

# Read-only: do my shared contacts match what the others last published (and vice versa)?
function Get-PeerReconciliation {
  param([Parameter(Mandatory)]$Client, [Parameter(Mandatory)]$Exchange, [Parameter(Mandatory)][string[]]$Peer, $Store = $null)
  $listed = & $Client.ListAll 'A'; $own = @(@($listed) | ForEach-Object { ConvertTo-OwnView $_ })
  $mine = @{}; foreach ($it in $own) { if ($it['_syncId'] -and (Test-Shared $it)) { $mine[$it['_syncId']] = $it } }
  $rows = @(); $gens = @{}
  foreach ($who in $Peer) {
    $text = & $Exchange.GetText "snapshot-$who.json"
    if (-not $text) { if ($Peer.Count -eq 1) { return @{ pass = $false; problem = "no snapshot from $who yet" } }; $rows += @{ who = $who; problem = 'no snapshot yet' }; continue }
    $snap = Read-Snapshot $text $who; $gens[$who] = $snap.Generation
    foreach ($sid in $snap.Contacts.Keys) {
      if (-not $mine.ContainsKey($sid)) { $rows += @{ who = $who; sid = $sid; problem = 'in their snapshot, missing from my mailbox' }; continue }
      $d = @(Get-ChangedFields $mine[$sid] $snap.Contacts[$sid]); if ($d.Count) { $rows += @{ who = $who; sid = $sid; problem = 'fields differ'; fields = $d } }
    }
    foreach ($sid in $mine.Keys) { if (-not $snap.Contacts.ContainsKey($sid) -and -not ($snap.Unshared -contains $sid)) { $rows += @{ who = $who; sid = $sid; problem = 'in my mailbox, not (yet) in their snapshot' } } }
  }
  $rep = @{ generated = (Get-Date).ToUniversalTime().ToString('o'); peerGeneration = $(if ($Peer.Count -eq 1) { $gens[$Peer[0]] } else { $gens }); sharedContacts = $mine.Count; mismatches = $rows; pass = ($rows.Count -eq 0)
            note = 'As of the last published snapshots. A mismatch can simply mean that person has not run the sync since your last change.' }
  if ($Store) { Set-StoreJson $Store 'reports/reconciliation.json' $rep }
  $rep
}

Export-ModuleMember -Function Invoke-PeerSync, Get-PeerReconciliation, Set-PeerDecision, Set-PeerDecisions
