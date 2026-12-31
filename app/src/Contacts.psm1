# Manage my own contacts from the window: list, add, edit, share, delete. MY mailbox only; the colleague gets shared changes through the next sync.
Set-StrictMode -Version 2.0
foreach ($m in 'ContactMerge', 'Store', 'PeerEngine', 'Cache') { Import-Module (Join-Path $PSScriptRoot "$m.psm1") }
$script:Text  = @('displayName', 'givenName', 'middleName', 'surname', 'nickName', 'title', 'generation', 'fileAs', 'companyName', 'jobTitle', 'department', 'officeLocation', 'profession', 'manager', 'assistantName', 'spouseName', 'mobilePhone', 'businessHomePage', 'personalNotes', 'birthday')
$script:Lists = @('emailAddresses', 'businessPhones', 'homePhones', 'imAddresses')
$script:Addresses = @('businessAddress', 'homeAddress', 'otherAddress')
$script:Parts = @('street', 'city', 'state', 'postalCode', 'countryOrRegion')
function Get-PersonName($C) { foreach ($v in @($C['displayName'], $C['companyName']) + @($C['emailAddresses'])) { if ($v) { return [string]$v } }; '(no name)' }
function Get-Tags($C) { @(@($C['categories']) | Where-Object { $_ }) }
function Test-Tag($C, [string]$Tag) { @(Get-Tags $C | Where-Object { ([string]$_).Trim() -eq $Tag }).Count -gt 0 }
function ConvertTo-AddressParts([string]$Json) { $h = [ordered]@{}; $o = if ($Json) { $Json | ConvertFrom-Json } else { $null }; foreach ($p in $script:Parts) { $h[$p] = if ($o -and $o.PSObject.Properties[$p]) { [string]$o.$p } else { '' } }; $h }
function ConvertTo-AddressText($Parts) { $h = [ordered]@{}; foreach ($p in $script:Parts) { $h[$p] = ([string]$Parts[$p]).Replace("`r`n", "`n").Trim() }; if (@($h.Values | Where-Object { $_ }).Count) { $h | ConvertTo-Json -Compress } else { '' } }
# One value as plain text, to see whether it is still what the person had in front of them
function Get-Plain([string]$Field, $V) { if ($Field -in $script:Addresses) { $V = if ($V -is [System.Collections.IDictionary]) { ConvertTo-AddressText $V } else { ConvertTo-AddressText (ConvertTo-AddressParts ([string]$V)) } }; ((@($V) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) -join "`n").Replace("`r`n", "`n").Trim() }

# Outlook's dates for this mailbox's copy, and who it came from: "Added by you 3 Mar 2024  |  changed 12 Dec 2024", "From pat@..., arrived 3 Mar 2024".
# A contact that was shared before the app noted this has no 'from' and could be either: then only the date is said.
function ConvertTo-Instant($V) { $d = [datetimeoffset]::MinValue; if ([datetimeoffset]::TryParse([string]$V, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { $d.ToUniversalTime().ToString('s') } else { '' } }
function Format-Day($S) { if ($S) { [datetime]::SpecifyKind([datetime]$S, 'Utc').ToLocalTime().ToString('d MMM yyyy', [Globalization.CultureInfo]::InvariantCulture) } else { '' } }
function Format-Dates($C) {
  $a = Format-Day (ConvertTo-Instant $C['_created']); $m = Format-Day (ConvertTo-Instant $C['_modified']); $from = [string]$C['_from']
  $first = if (-not $a) { if ($from -and $from -ne 'me' -and $from -ne 'unknown') { "From $from" } } elseif ($from -eq 'me' -or (-not $from -and -not $C['_syncId'] -and -not $C['_wasLinked'])) { "Added by you $a" } elseif ($from -and $from -ne 'unknown') { "From $from, arrived $a" } else { "Added $a" }
  (@($first, $(if ($m -and $m -ne $a) { "changed $m" })) -ne $null) -join '  |  '
}

function ConvertTo-PersonRow($C) {
  $name = Get-PersonName $C; $private = [bool]$C['_private']; $shared = (Test-Tag $C 'Shared') -and -not $private; $going = $shared -and (Test-Tag $C 'Deleted')
  $f = @{}; foreach ($k in $script:Text) { $f[$k] = [string]$C[$k] }; foreach ($k in $script:Lists) { $f[$k] = @(@($C[$k]) | Where-Object { $_ } | ForEach-Object { [string]$_ }) }; foreach ($k in $script:Addresses) { $f[$k] = ConvertTo-AddressParts ([string]$C[$k]) }
  $w = @($name -split '[\s,.@]+' | Where-Object { $_ }); $ini = if ($w.Count -gt 1) { $w[0].Substring(0, 1) + $w[-1].Substring(0, 1) } elseif ($w.Count) { $w[0].Substring(0, 1) } else { '?' }
  $phones = @(@($f.mobilePhone) + $f.businessPhones + $f.homePhones | Where-Object { $_ })
  @{ id = [string]$C['_id']; etag = [string]$C['_etag']; name = $name; initials = $ini.ToUpper(); shared = $shared; canShare = (-not $private -and -not $going); linked = [bool]$C['_syncId']; going = $going
     line = (@($f.jobTitle, $f.companyName, $(@($f.emailAddresses) + $phones | Select-Object -First 1)) | Where-Object { $_ -and $_ -ne $name }) -join '  |  '
     dates = (Format-Dates $C); created = (ConvertTo-Instant $C['_created']); modified = (ConvertTo-Instant $C['_modified'])
     badge = $(if ($going) { 'Deleted at the next sync' } elseif ($private) { 'Private in Outlook' } else { '' })
     search = ((@($name, $f.givenName, $f.surname, $f.companyName, $f.jobTitle, $f.department) + $f.emailAddresses) -join ' ').ToLowerInvariant(); digits = (@($phones | ForEach-Object { $_ -replace '\D', '' }) -join ' '); fields = $f }
}

function Set-Tag($C, [string]$Tag, [bool]$On) { $t = @(Get-Tags $C | Where-Object { ([string]$_).Trim() -ne $Tag }); if ($On) { $t += $Tag }; $C['categories'] = $t }
function Get-Now($Client, [string]$Id) { $c = & $Client.Get 'A' $Id; if (-not $c) { throw 'This contact is no longer in your Outlook contacts. Press Refresh to see the current list.' }; $c }
# Outlook's answer to a change can leave out the sync link and the Private flag; neither changes here, so they are carried over.
function Save-Now($Client, $C, [string[]]$Fields) {
  try { $r = & $Client.Patch 'A' $C['_id'] $C $Fields $C['_etag'] $null; foreach ($k in '_syncId', '_private', '_from', '_wasLinked') { $r[$k] = $C[$k] }; $r } catch { if ($_.Exception.Message -match 'PRECONDITION') { throw 'This contact was changed in Outlook at the same moment. Nothing was saved; please try again.' }; throw }
}
function Read-Fields($Fields) { $o = @{}; foreach ($k in $Fields.Keys) { if ($k -in $script:Lists) { $o[$k] = @(@($Fields[$k]) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) } elseif ($k -in $script:Addresses) { $o[$k] = ConvertTo-AddressText $Fields[$k] } elseif ($k -in $script:Text) { $o[$k] = ([string]$Fields[$k]).Trim() } }; $o }

function Invoke-ContactChange($Client, $Store, $Change) {
  $out = @{ rows = @(); removed = @(); failed = @() }; $id = [string]$Change['id']
  switch ([string]$Change['op']) {
    'create' {
      $c = Read-Fields $Change['fields']; if ($Change['share']) { $c['categories'] = @('Shared') }
      $out.rows += , (ConvertTo-PersonRow (& $Client.Create 'A' $c $null))
    }
    'save' {
      $c = Copy-Contact (Get-Now $Client $id); $new = Read-Fields $Change['fields']; $before = $Change['before']; $write = @()
      foreach ($f in $new.Keys) {      # only what was edited is written, and only if nobody changed that same field in the meantime
        if ((Get-Plain $f $c[$f]) -cne (Get-Plain $f $before[$f])) { throw "$(Get-PersonName $c) was changed in Outlook while you were editing. Nothing was saved. Press Cancel, then Refresh, to see the current version." }
        if ((Get-Plain $f $new[$f]) -cne (Get-Plain $f $c[$f])) { $write += $f }
      }
      $auto = { param($x) $s = [string]$x['surname']; $g = [string]$x['givenName']; if ($s -and $g) { "$s, $g" } else { "$s$g" } }      # Outlook sorts by "File as" and does not update it by itself
      $was = & $auto $c; foreach ($f in $write) { $c[$f] = $new[$f] }; $now = & $auto $c
      if ($now -and $was -cne $now -and [string]$c['fileAs'] -eq $was) { $c['fileAs'] = $now; if ($write -notcontains 'fileAs') { $write += 'fileAs' } }
      if ($null -ne $Change['share'] -and [bool]$Change['share'] -ne (Test-Tag $c 'Shared')) { if ($c['_private']) { throw 'This contact is marked Private in Outlook, so it cannot be shared.' }; Set-Tag $c 'Shared' ([bool]$Change['share']); $write += 'categories' }
      if ($write.Count) { $c = Save-Now $Client $c $write }
      $out.rows += , (ConvertTo-PersonRow $c)
    }
    'share' {
      $done = 0; $all = @($Change['items']).Count; $owed = $false; $inRow = 0
      foreach ($i in @($Change['items'])) {
        $nm = [string]$i['name']; if ($inRow -ge 5) { $out.failed += "${nm}: not tried, saving kept failing"; continue }
        if ($all -gt 1) { try { & $Store.PutText 'progress.txt' "0 $done $all" } catch {} }; $done++      # the window shows how far it is
        try { $c = Copy-Contact (Get-Now $Client ([string]$i['id'])); if ($c['_private'] -and $i['on']) { throw 'It is marked Private in Outlook.' }
              if ((Test-Tag $c 'Shared') -ne [bool]$i['on']) { Set-Tag $c 'Shared' ([bool]$i['on']); $c = Save-Now $Client $c @('categories')
                if (-not $owed) { $owed = $true; try { & $Store.PutText 'unsent.txt' 'A save still has to be sent.' } catch {} } }      # noted at once: the window may be closed before the batch is done
              $out.rows += , (ConvertTo-PersonRow $c); $inRow = 0 }
        catch { $inRow++; $out.failed += "${nm}: $($_.Exception.Message)" }
      }
    }
    'keep' { $c = Copy-Contact (Get-Now $Client $id); Set-Tag $c 'Deleted' $false; $out.rows += , (ConvertTo-PersonRow (Save-Now $Client $c @('categories'))) }
    'delete' {
      $c = Copy-Contact (Get-Now $Client $id)
      if ($Change['both']) {      # the same mark as tagging it in Outlook: the next syncs delete both copies, unless the colleague has just edited theirs
        if (-not (Test-Tag $c 'Shared') -or -not $c['_syncId']) { throw 'This contact is no longer shared, so only your own copy can be deleted. Press Refresh.' }
        Set-Tag $c 'Deleted' $true; $out.rows += , (ConvertTo-PersonRow (Save-Now $Client $c @('categories')))
      } elseif ($null -ne $Change['asked'] -and -not $Change['asked'] -and $c['_syncId'] -and (Test-Tag $c 'Shared') -and -not $c['_private']) {
        # The window's list was older than the last sync: it did not know the contact had been sent, so nobody was asked about the colleague's copy. Ask now.
        $out.rows += , (ConvertTo-PersonRow $c); $out['ask'] = $true
      } else {
        if ($c['_raw']) { Set-StoreJson $Store "backups/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-deleted.json" @(, $c['_raw']) }
        $key = "missing:$($c['_syncId'])"; if ($c['_syncId']) { Set-PeerDecision $Store $key 'unshare' }      # already answered: the sync need not ask why it is gone
        try { & $Client.Delete 'A' $id } catch { if ($c['_syncId']) { Set-PeerDecision $Store $key '' }; throw }
        $out.removed += $id
      }
    }
    default { throw 'Unknown request.' }
  }
  $out
}

# The list as the window shows it, kept (encrypted) so that the page opens at once. Left alone when nothing changed, so the window can see that from the file.
function Read-ContactView([string]$DataDir, [string]$Me) { $v = Read-Cache (Join-Path $DataDir 'contacts-view.cache') "3|$Me"; if ($v) { , @(@($v.items) | Where-Object { $_ }) } else { $null } }
function Save-ContactView([string]$DataDir, [string]$Me, $Rows) { if (-not (Write-Cache (Join-Path $DataDir 'contacts-view.cache') "3|$Me" @{ items = @($Rows) })) { throw 'The list of contacts could not be saved on this PC. Please try again.' } }
function Update-ContactView([string]$DataDir, [string]$Me, $Result) {      # after a change: the next start must not show what it was before
  $old = Read-ContactView $DataDir $Me; if ($null -eq $old) { return }
  $gone = @{}; foreach ($i in @($Result.removed)) { $gone[[string]$i] = 1 }; foreach ($r in @($Result.rows)) { $gone[[string]$r.id] = 1 }
  try { Save-ContactView $DataDir $Me (@($old | Where-Object { -not $gone.ContainsKey([string]$_.id) }) + @($Result.rows)) } catch { [IO.File]::Delete((Join-Path $DataDir 'contacts-view.cache')) }
}

# Save the list for the window from contacts just read. Only what is new or changed is worked out again; nothing is written when all is the same.
function Update-ContactList([string]$DataDir, [string]$Me, $Contacts) {
  $old = Read-ContactView $DataDir $Me; $known = @{}; foreach ($r in @($old)) { if ($r -and $r.etag) { $known[[string]$r.id] = $r } }
  $rows = @(foreach ($c in @($Contacts)) { if (-not $c) { continue }; $r = $known[[string]$c['_id']]; if ($r -and [string]$r.etag -ceq [string]$c['_etag']) { $r } else { ConvertTo-PersonRow $c } })
  if ($null -eq $old -or -not (Test-SameView $old $rows)) { Save-ContactView $DataDir $Me $rows }
}

function Test-SameView($A, $B) {
  if (@($A).Count -ne @($B).Count) { return $false }; $tags = @{}; foreach ($x in @($A)) { $tags[[string]$x.id] = [string]$x.etag }
  foreach ($x in @($B)) { if (-not $x.etag -or $tags[[string]$x.id] -cne [string]$x.etag) { return $false } }; $true
}

# -List brings the saved list up to date. A change file is carried out and reports/contacts-result.json tells what became of it; the window deletes both after reading.
function Invoke-ContactsRun($Client, $Store, [switch]$List, [string]$ChangeFile, [string]$Me) {
  if ($List) {
    $all = & $Client.ListAll 'A'; Update-ContactList $Store.Root $Me $all; return
  }
  $text = [IO.File]::ReadAllText($ChangeFile); [IO.File]::Delete($ChangeFile); $change = ConvertTo-Hashtable ($text | ConvertFrom-Json)
  if (-not (& $Store.Lock 'run.lock' 30)) { throw 'A sync is running right now, probably the automatic one. Try again in a minute.' }
  try { $r = Invoke-ContactChange $Client $Store $change; & $Store.PutText 'reports/contacts-result.json' ($r | ConvertTo-Json -Depth 7 -Compress); Update-ContactView $Store.Root $Me $r } finally { & $Store.Unlock 'run.lock' }
}
Export-ModuleMember -Function ConvertTo-PersonRow, Invoke-ContactChange, Invoke-ContactsRun, Read-ContactView, Update-ContactList
