# Pure decision logic for the contact sync. NO network, NO I/O: easy to test, compatible with PS 5.1 and 7.
# A contact is a hashtable: scalar fields -> string; set fields -> string[]; special keys: _private (bool).
Set-StrictMode -Version 2.0

$script:SetFields   = @('emailAddresses', 'imAddresses', 'businessPhones', 'homePhones', 'categories')
$script:PhoneFields = @('businessPhones', 'homePhones', 'mobilePhone')
$script:TagName     = 'Shared'

function Get-Canon([string]$Field, $Value) {
  if ($null -eq $Value) { return '' }
  $s = ([string]$Value).Trim()
  if ($Field -in $script:PhoneFields) { $d = [regex]::Replace($s, '\D', ''); if ($d.Length -gt 10) { $d = $d.Substring($d.Length - 10) }; return $d }   # trailing 10 digits: ignores +44/0 formatting
  return ([regex]::Replace($s, '\s+', ' ')).ToLowerInvariant()
}

function Get-SetItems($Contact, [string]$Field) {
  # canonical-key -> original text, empty items dropped
  $h = @{}
  if ($Contact -and $Contact.ContainsKey($Field) -and $null -ne $Contact[$Field]) {
    foreach ($v in @($Contact[$Field])) {
      if ($v -is [System.Collections.IDictionary] -or ([string]$v) -like 'System.Collections.*') { continue }   # junk (an object printed as text): never a real value
      $k = Get-Canon $Field $v; if ($k -ne '' -and -not $h.ContainsKey($k)) { $h[$k] = [string]$v } }
  }
  return $h
}

function Test-Shared($Contact) {
  if (-not $Contact) { return $false }
  if ($Contact.ContainsKey('_private') -and $Contact['_private']) { return $false }   # Private flag: never sync
  return (@(Get-SetItems $Contact 'categories').Count -gt 0) -and ((Get-SetItems $Contact 'categories').ContainsKey($script:TagName.ToLowerInvariant()))
}

function Test-ContactEqual($X, $Y) {
  $fields = @($X.Keys) + @($Y.Keys) | Where-Object { $_ -notlike '_*' } | Sort-Object -Unique
  foreach ($f in $fields) {
    if ($f -in $script:SetFields) {
      $sx = Get-SetItems $X $f; $sy = Get-SetItems $Y $f
      if ($sx.Count -ne $sy.Count) { return $false }
      foreach ($k in $sx.Keys) { if (-not $sy.ContainsKey($k)) { return $false } }
    } else {
      $xv = if ($X.ContainsKey($f)) { $X[$f] } else { '' }; $yv = if ($Y.ContainsKey($f)) { $Y[$f] } else { '' }
      if ((Get-Canon $f $xv) -ne (Get-Canon $f $yv)) { return $false }
    }
  }
  return $true
}

# Digest of a contact's CANONICAL content (same equality as Test-ContactEqual: case, spacing, phone formatting and empty fields do not count).
function Get-CanonDigest($C) {
  $parts = foreach ($f in @($C.Keys | Where-Object { $_ -notlike '_*' } | Sort-Object)) {
    if ($f -in $script:SetFields) { $items = @((Get-SetItems $C $f).Keys | Sort-Object); if ($items.Count) { "$f=" + ($items -join '|') } }
    else { $cv = Get-Canon $f $C[$f]; if ($cv -ne '') { "$f=$cv" } }
  }
  return (@($parts) -join ';')
}

# No field of a contact is ever an object. Earlier versions saved an empty list as {}, which read back as one and showed up as "System.Collections.Hashtable".
# (Assign inside each branch: "$x = if (...) { @() }" gives PowerShell's "nothing", which 5.1 writes to JSON as that same {}.)
function Copy-Contact($C) {
  $n = @{}
  foreach ($k in $C.Keys) {
    $v = $C[$k]
    if ($k -like '_*') { $n[$k] = $v }
    elseif ($v -is [array]) { $n[$k] = @($v | Where-Object { $_ -isnot [System.Collections.IDictionary] }) }
    elseif ($v -is [System.Collections.IDictionary]) { if ($k -in $script:SetFields) { $n[$k] = @() } else { $n[$k] = '' } }
    else { $n[$k] = $v }
  }
  return $n
}

# Three-way field merge. Returns Merged (agreed values), Conflicts (field names where both sides changed differently).
# For a conflicting field, Merged holds the BASE value; callers leave each side's own value in place.
function Merge-ContactFields($Base, $A, $B) {
  if (-not $Base) { $Base = @{} }
  $fields = @($Base.Keys) + @($A.Keys) + @($B.Keys) | Where-Object { $_ -notlike '_*' } | Sort-Object -Unique
  $merged = @{}; $conflicts = @()
  foreach ($f in $fields) {
    if ($f -in $script:SetFields) {
      $sb = Get-SetItems $Base $f; $sa = Get-SetItems $A $f; $sc = Get-SetItems $B $f   # NB: PowerShell variables are case-insensitive: never reuse $a/$b
      $result = [ordered]@{}
      foreach ($k in $sb.Keys) { if ($sa.ContainsKey($k) -and $sc.ContainsKey($k)) { $result[$k] = $sa[$k] } }   # kept by both
      foreach ($k in $sa.Keys) { if (-not $sb.ContainsKey($k)) { $result[$k] = $sa[$k] } }                        # added by A
      foreach ($k in $sc.Keys) { if (-not $sb.ContainsKey($k) -and -not $result.Contains($k)) { $result[$k] = $sc[$k] } }  # added by B
      $merged[$f] = @($result.Values)
    } else {
      $bv = if ($Base.ContainsKey($f)) { $Base[$f] } else { '' }; $av = if ($A.ContainsKey($f)) { $A[$f] } else { '' }; $cv = if ($B.ContainsKey($f)) { $B[$f] } else { '' }
      $cb = Get-Canon $f $bv; $ca = Get-Canon $f $av; $cc = Get-Canon $f $cv
      if ($ca -eq $cc) { $merged[$f] = $av }
      elseif ($ca -eq $cb) { $merged[$f] = $cv }
      elseif ($cc -eq $cb) { $merged[$f] = $av }
      else { $conflicts += $f; $merged[$f] = $bv }
    }
  }
  return @{ Merged = $merged; Conflicts = $conflicts }
}

# One step of sync for one SyncId. Pure: returns what the new world should look like plus an action log.
#   Base : last agreed contact, or $null if never synced      A / B : current contact in each mailbox, or $null if absent
#   Tomb : $true if this SyncId was previously deleted on both sides
# Result keys: A, B, Base (new values; $null = absent/none), Tomb, Conflicts, Unlinked, Actions (strings for the audit log)
function Invoke-SyncPair($Base, $A, $B, [bool]$Tomb = $false) {
  $r = @{ A = $A; B = $B; Base = $Base; Tomb = $Tomb; Conflicts = @(); Unlinked = $false; Actions = @() }
  $present = @(@($A, $B) | Where-Object { $_ })

  if ($Tomb) { if ($present.Count) { $r.Actions += 'tombstoned-but-present:needs-human' }; return $r }

  # Unshare: any present copy is untagged/Private while we have a link => keep every copy, drop the link, strip tag from the others
  if ($Base -and $present.Count -and (@($present | Where-Object { -not (Test-Shared $_) }).Count -gt 0)) {
    foreach ($side in 'A', 'B') {
      $c = $r[$side]
      if ($c -and (Test-Shared $c)) { $c = Copy-Contact $c; $c['categories'] = @(@($c['categories']) | Where-Object { (Get-Canon 'categories' $_) -ne $script:TagName.ToLowerInvariant() }); $r[$side] = $c }
    }
    $r.Base = $null; $r.Unlinked = $true; $r.Actions += 'unshare:keep-both-copies'
    return $r
  }
  # An item that is not Shared and has no link is not ours to touch
  if (-not $Base) {
    if ($A -and -not (Test-Shared $A)) { $A = $null }
    if ($B -and -not (Test-Shared $B)) { $B = $null }
  }

  if (-not $A -and -not $B) {
    if ($Base) { $r.Tomb = $true; $r.Base = $null; $r.Actions += 'deleted-both:tombstone' }
    return $r
  }
  if (-not $A -or -not $B) {
    $liveSide = if ($A) { 'A' } else { 'B' }; $deadSide = if ($A) { 'B' } else { 'A' }; $live = if ($A) { $A } else { $B }
    if (-not $Base) { $r[$deadSide] = Copy-Contact $live; $r.Base = Copy-Contact $live; $r.Actions += "create-$deadSide"; return $r }
    if (Test-ContactEqual $Base $live) { $r[$liveSide] = $null; $r.Base = $null; $r.Tomb = $true; $r.Actions += "delete-$liveSide:propagated-delete"; return $r }
    $r[$deadSide] = Copy-Contact $live; $r.Base = Copy-Contact $live; $r.Actions += "recreate-${deadSide}:edit-beats-delete"; return $r
  }

  $m = Merge-ContactFields $Base $A $B
  $newA = Copy-Contact $A; $newB = Copy-Contact $B; $newBase = Copy-Contact $m.Merged
  foreach ($f in $m.Merged.Keys) {
    if ($f -in $m.Conflicts) { continue }
    $newA[$f] = $m.Merged[$f]; $newB[$f] = $m.Merged[$f]
  }
  if (-not (Test-ContactEqual $A $newA)) { $r.Actions += 'update-A' }
  if (-not (Test-ContactEqual $B $newB)) { $r.Actions += 'update-B' }
  if (-not $Base) { $r.Actions += 'adopt-existing-pair' }
  $r.A = $newA; $r.B = $newB; $r.Base = $newBase; $r.Conflicts = @($m.Conflicts)
  if ($m.Conflicts.Count) { $r.Actions += ('conflict:' + ($m.Conflicts -join ',')) }
  return $r
}

# Names of fields whose canonical value differs between two contacts.
function Get-ChangedFields($Old, $New) {
  $out = @()
  $fields = @($Old.Keys) + @($New.Keys) | Where-Object { $_ -notlike '_*' } | Sort-Object -Unique
  foreach ($f in $fields) {
    $x = @{}; $y = @{}
    if ($Old.ContainsKey($f)) { $x[$f] = $Old[$f] }; if ($New.ContainsKey($f)) { $y[$f] = $New[$f] }
    if (-not (Test-ContactEqual $x $y)) { $out += $f }
  }
  return $out
}

# Keys used to look for the same person on the other side: canonical emails and phones.
function Get-MatchKeys($Contact) {
  $keys = @()
  foreach ($k in (Get-SetItems $Contact 'emailAddresses').Keys) { $keys += "e:$k" }
  foreach ($f in 'businessPhones', 'homePhones') { foreach ($k in (Get-SetItems $Contact $f).Keys) { if ($k.Length -ge 7) { $keys += "p:$k" } } }
  if ($Contact.ContainsKey('mobilePhone')) { $m = Get-Canon 'mobilePhone' $Contact['mobilePhone']; if ($m.Length -ge 7) { $keys += "p:$m" } }
  return @($keys | Sort-Object -Unique)
}

# Every way of writing this person's name, canonical ("Lee, Ann" = "Ann Lee")
function Get-NameKeys($Contact) {
  $n = @()
  if ($Contact.ContainsKey('displayName')) { $n += Get-Canon 'displayName' $Contact['displayName'] }
  $g = if ($Contact.ContainsKey('givenName')) { Get-Canon 'givenName' $Contact['givenName'] } else { '' }; $s = if ($Contact.ContainsKey('surname')) { Get-Canon 'surname' $Contact['surname'] } else { '' }
  if ($g -and $s) { $n += "$g $s" }
  return @($n | Where-Object { $_ } | ForEach-Object { if ($_ -match '^([^,]+),\s*([^,]+)$') { "$($Matches[2]) $($Matches[1])" } else { $_ } } | Sort-Object -Unique)
}

# Are two contacts the same person?  'same' (safe to link by itself) / 'maybe' (a person must decide) / 'different'.
# A shared phone number or a shared info@ address is NOT proof: colleagues at one company have those in common. The name must agree too.
function Compare-Person($X, $Y) {
  $kx = @(Get-MatchKeys $X); $common = @(Get-MatchKeys $Y | Where-Object { $kx -contains $_ })
  if (-not $common.Count) { return 'different' }
  $email = @($common | Where-Object { $_ -like 'e:*' }).Count -gt 0
  $nx = @(Get-NameKeys $X); $ny = @(Get-NameKeys $Y)
  if (-not $nx.Count -or -not $ny.Count) { if ($email) { return 'same' } else { return 'maybe' } }
  if (@($nx | Where-Object { $ny -contains $_ }).Count) { return 'same' }
  $mx = if ($X.ContainsKey('mobilePhone')) { Get-Canon 'mobilePhone' $X['mobilePhone'] } else { '' }; $my = if ($Y.ContainsKey('mobilePhone')) { Get-Canon 'mobilePhone' $Y['mobilePhone'] } else { '' }
  if ($email -or ($mx.Length -ge 7 -and $mx -eq $my)) { return 'maybe' }
  return 'different'
}

# Echo suppression: a change whose changeKey equals the one we recorded after OUR last write is our own write coming back via delta.
function Test-IsEcho([string]$ChangeKey, [string]$LastWrittenChangeKey) {
  return ($ChangeKey -and $LastWrittenChangeKey -and ($ChangeKey -eq $LastWrittenChangeKey))
}

Export-ModuleMember -Function Get-Canon, Get-SetItems, Compare-Person, Get-CanonDigest, Invoke-SyncPair, Merge-ContactFields, Test-ContactEqual, Test-Shared, Test-IsEcho, Copy-Contact, Get-ChangedFields, Get-MatchKeys
