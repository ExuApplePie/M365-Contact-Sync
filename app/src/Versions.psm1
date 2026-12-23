# Who knows about which change? With more than two people a value can reach me by several routes and in any order, so "different from what I last saw" no longer
# tells an edit from an old copy. Every field therefore carries a version: how many edits of it each PC has seen, e.g. "3fa1:2,77be:1" (a version vector).
#   version X covers version Y    X was made knowing Y: X is newer, Y is only an old copy
#   neither covers the other      two people edited without knowing about each other: a conflict, unless both chose the same value
# No clocks are compared, so a PC with a wrong clock does no harm. NO network, NO I/O here.
# A list field (email addresses, phone numbers) has one version per entry, under a hashed name so that a removed address cannot be read back from the shared file.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1')
$script:ListFields = @('emailAddresses', 'imAddresses', 'businessPhones', 'homePhones')
$script:Parsed = @{}; $script:Names = @{}

# ---- one version. Text form "pc:count,pc:count", optionally "|address" = settled by that person in a conflict
function Get-VersionPart([string]$V) { $i = $V.IndexOf('|'); if ($i -lt 0) { $V } else { $V.Substring(0, $i) } }
function Get-SettledBy([string]$V) { $i = $V.IndexOf('|'); if ($i -lt 0) { '' } else { $V.Substring($i + 1) } }
function Read-Version([string]$V) {
  $p = Get-VersionPart $V; $h = $script:Parsed[$p]
  if ($null -eq $h) { $h = @{}; foreach ($x in $p.Split(',')) { if ($x) { $i = $x.LastIndexOf(':'); $h[$x.Substring(0, $i)] = [int]$x.Substring($i + 1) } }; $script:Parsed[$p] = $h }
  $h
}
function Format-Version($H) { $k = [string[]]@($H.Keys); [Array]::Sort($k, [StringComparer]::Ordinal); @(foreach ($x in $k) { "${x}:$($H[$x])" }) -join ',' }
function Test-Covers([string]$X, [string]$Y) {      # does X know everything Y knows?
  if ($X -ceq $Y -or $Y -eq '') { return $true }
  $a_ = Read-Version $X; $b_ = Read-Version $Y; foreach ($k in $b_.Keys) { if ([int]$a_[$k] -lt $b_[$k]) { return $false } }; $true
}
function Join-Version([string]$X, [string]$Y) {
  $p = Get-VersionPart $X; $q = Get-VersionPart $Y; if ($p -ceq $q -or $q -eq '') { return $p }; if ($p -eq '') { return $q }
  $h = @{}; $a_ = Read-Version $p; $b_ = Read-Version $q; foreach ($k in $a_.Keys) { $h[$k] = $a_[$k] }; foreach ($k in $b_.Keys) { if ([int]$h[$k] -lt $b_[$k]) { $h[$k] = $b_[$k] } }
  Format-Version $h
}
function Step-Version([string]$V, [string]$Pc) { $h = @{}; $o = Read-Version $V; foreach ($k in $o.Keys) { $h[$k] = $o[$k] }; $h[$Pc] = 1 + [int]$h[$Pc]; Format-Version $h }

# ---- a contact as separate entries: name -> @(canonical value, text). Empty fields have no entry. "Shared" is not a field but a decision, handled by the engine.
function Get-EntryName([string]$Field, [string]$Canon) {
  $k = "$Field|$Canon"; $n = $script:Names[$k]
  if (-not $n) { $sha = [Security.Cryptography.SHA256]::Create(); try { $n = "$Field|" + ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes("contact-sync|$k")), 0, 8) -replace '-', '').ToLower() } finally { $sha.Dispose() }; $script:Names[$k] = $n }
  $n
}
function Get-Entries($C) {
  $o = @{}
  foreach ($f in $C.Keys) {
    if ($f -like '_*' -or $f -eq 'categories') { continue }
    if ($script:ListFields -contains $f) { $s = Get-SetItems $C $f; foreach ($k in $s.Keys) { $o[(Get-EntryName $f $k)] = @($k, $s[$k]) } }
    else { $k = Get-Canon $f $C[$f]; if ($k -ne '') { $o[$f] = @($k, [string]$C[$f]) } }
  }
  $o
}
function Set-Entries($C, $Changes) {      # $Changes: name -> @(canonical, text), or $null = gone
  $n = Copy-Contact $C
  foreach ($f in $script:ListFields) {
    $keys = @($Changes.Keys | Where-Object { $_ -like "$f|*" }); if (-not $keys.Count) { continue }
    $s = Get-SetItems $C $f; $l = @(foreach ($v in @($C[$f])) { $k = Get-Canon $f $v; if ($s.ContainsKey($k) -and $s[$k] -ceq [string]$v -and -not $Changes.ContainsKey((Get-EntryName $f $k))) { [string]$v } })
    $n[$f] = @($l + @(foreach ($k in $keys) { if ($Changes[$k]) { $Changes[$k][1] } }))
  }
  foreach ($k in $Changes.Keys) { if ($k -notlike '*|*') { $n[$k] = if ($Changes[$k]) { $Changes[$k][1] } else { '' } } }
  $n
}

# ---- what I remember of my own copy: @{ v = name -> version; c = name -> canonical value }. Whatever differs from it was edited here since, and gets a new version.
function Update-OwnVersions($Old, $Contact, [string]$Pc) {
  $e = Get-Entries $Contact; $v = @{}; $c = @{}; if (-not $Old) { $Old = @{ v = @{}; c = @{} } }
  foreach ($k in $e.Keys) { $c[$k] = $e[$k][0]; $v[$k] = if ($Old.c.ContainsKey($k) -and $Old.c[$k] -eq $e[$k][0]) { [string]$Old.v[$k] } else { Step-Version ([string]$Old.v[$k]) $Pc } }
  foreach ($k in @($Old.v.Keys) + @($Old.c.Keys)) { if (-not $v.ContainsKey($k)) { $v[$k] = if ($Old.c.ContainsKey($k)) { Step-Version ([string]$Old.v[$k]) $Pc } else { [string]$Old.v[$k] } } }
  @{ v = $v; c = $c }
}
function Get-Canons($Contact) { $e = Get-Entries $Contact; $c = @{}; foreach ($k in $e.Keys) { $c[$k] = $e[$k][0] }; $c }

# Most entries of a contact have the same version: write that one once, under "*". Live = the names that have a value.
function Compress-Versions($V, $Live) {
  $n = @{}; foreach ($k in $Live.Keys) { $n[[string]$V[$k]] = 1 + [int]$n[[string]$V[$k]] }
  $most = @($n.Keys | Sort-Object @{ Expression = { $n[$_] }; Descending = $true }, @{ Expression = { $_ } })[0]; $o = @{}
  if ($null -ne $most) { $o['*'] = $most }
  foreach ($k in $V.Keys) { if ($Live.ContainsKey($k)) { if ([string]$V[$k] -cne $most) { $o[$k] = [string]$V[$k] } } elseif ($V[$k]) { $o[$k] = [string]$V[$k] } }
  $o
}
function Expand-Versions($P, $Live) {
  $v = @{}; if (-not $P) { $P = @{} }; $most = [string]$P['*']
  foreach ($k in $P.Keys) { if ($k -ne '*') { $v[$k] = [string]$P[$k] } }; foreach ($k in $Live.Keys) { if (-not $v.ContainsKey($k)) { $v[$k] = $most } }
  $v
}
function Test-SameVersions($X, $Y) { if ($X.Count -ne $Y.Count) { return $false }; foreach ($k in $X.Keys) { if ([string]$X[$k] -cne [string]$Y[$k]) { return $false } }; $true }
function Join-Versions($X, $Y) { $o = @{}; foreach ($k in $X.Keys) { $o[$k] = [string]$X[$k] }; foreach ($k in $Y.Keys) { $o[$k] = Join-Version ([string]$o[$k]) ([string]$Y[$k]) }; $o }
# Is there anything in $V that $Known has not seen? "File as" does not count: Exchange fills it in by itself.
function Test-AllCovered($Known, $V, [string[]]$Skip = @()) { foreach ($k in $V.Keys) { if ($Skip -notcontains $k -and -not (Test-Covers ([string]$Known[$k]) ([string]$V[$k]))) { return $false } }; $true }

# ---- THE MERGE. $Mine and each of $Others: @{ Who; E = entries; V = versions }. $Answers: field -> mine | theirs | theirs:<code of one value>
# Set        name -> new value for my copy (only what changes)      V          the versions my copy has afterwards
# Conflicts  @{ field; options = @(@{ by; text; pick }) }           Used       the answers that were carried out
# From       whose edits came in
# Everybody applies the same rules to the same facts, so all copies end up the same whatever the order in which people sync.
function Merge-Versions($Mine, $Others, [string]$Pc, $Answers = @{}, [string[]]$Auto = @(), $Owners = @{}) {
  $r = @{ Set = @{}; V = @{}; Conflicts = @(); Used = @(); From = @() }; $names = @{}
  foreach ($k in $Mine.V.Keys) { $r.V[$k] = [string]$Mine.V[$k]; $names[$k] = 1 }; foreach ($o in $Others) { foreach ($k in $o.V.Keys) { $names[$k] = 1 } }
  foreach ($k in $names.Keys) {
    $mv = [string]$Mine.V[$k]; $me_ = $Mine.E[$k]; $mc = if ($me_) { $me_[0] } else { '' }; $same = $true
    foreach ($o in $Others) { $e = $o.E[$k]; if ([string]$o.V[$k] -cne $mv -or $(if ($e) { $e[0] } else { '' }) -ne $mc) { $same = $false; break } }
    if ($same) { continue }
    $all = @(@{ Mine = $true; Who = $Mine.Who; V = $mv; C = $mc; E = $me_ }) + @(foreach ($o in $Others) { $e = $o.E[$k]; @{ Mine = $false; Who = $o.Who; V = [string]$o.V[$k]; C = $(if ($e) { $e[0] } else { '' }); E = $e } })
    # old copies drop out: somebody has a version that was made knowing them
    $top = @(foreach ($x in $all) { $old = $false; foreach ($y in $all) { if ((Test-Covers $y.V $x.V) -and (-not (Test-Covers $x.V $y.V) -or ($x.C -eq '' -and $y.C -ne ''))) { $old = $true; break } }; if (-not $old) { $x } })
    $join = ''; foreach ($x in $top) { $join = Join-Version $join $x.V }
    $vals = [ordered]@{}; foreach ($x in $top) { if ($vals.Contains([string]$x.C)) { $vals[[string]$x.C] += , $x } else { $vals[[string]$x.C] = @(, $x) } }      # my own value comes first
    $win = $null; $settled = ''
    if ($vals.Count -eq 1) { $win = $top[0]; $by = @($top | ForEach-Object { Get-SettledBy $_.V } | Sort-Object); if ($by[0]) { $settled = $by[0] } }
    elseif ($k -like '*|*') { $win = @($top | Where-Object { $_.C -ne '' })[0] }                                            # one took the entry out, the other put it in: it stays
    elseif ($Auto -contains $k) { $win = Get-First @($top | Where-Object { $_.C -ne '' }) }                  # nobody chose it: settle it the same way on every PC
    elseif (-not @($top | Where-Object { -not (Get-SettledBy $_.V) }).Count) { $win = Get-First $top; $settled = Get-SettledBy $win.V }      # several people settled it at the same moment: the first address in the alphabet
    elseif (-not $top[0].Mine) { continue }                                                                                  # others disagree and mine is older than both: wait until they have settled it
    else {
      $opt = @(foreach ($c in @($vals.Keys)) { $x = $vals[$c][0]; if ($x.Mine) { continue }; @{ by = @(Get-Editors $x.V $mv $Owners @($vals[$c] | ForEach-Object { $_.Who })); text = $(if ($x.E) { $x.E[1] } else { '' }); pick = 'theirs:' + (Get-EntryName $k $c).Split('|')[1]; x = $x } })
      $a_ = [string]$Answers[$k]
      if ($a_ -eq 'mine') { $win = $top[0] } elseif ($a_ -eq 'theirs' -and $opt.Count -eq 1) { $win = $opt[0].x } elseif ($a_ -like 'theirs:*') { $win = @($opt | Where-Object { $_.pick -eq $a_ } | ForEach-Object { $_.x })[0] }
      if ($a_) { $r.Used += $k }
      if (-not $win) { $r.Conflicts += , @{ field = $k; options = @($opt | ForEach-Object { @{ by = $_.by; text = $_.text; pick = $_.pick } }) }; continue }
      $join = Step-Version $join $Pc; $settled = $Mine.Who.ToLowerInvariant()                                                # the choice is newer than everything it was made from, so it reaches everybody
    }
    $r.V[$k] = $join + $(if ($settled) { "|$settled" } else { '' })
    if ($win.C -ne $mc) { $r.Set[$k] = $win.E; if (-not $win.Mine) { $r.From += Get-Editors $win.V $mv $Owners @($win.Who) } }
  }
  $r.From = @($r.From | Select-Object -Unique); $r
}
# The first in plain character order: Sort-Object would depend on the language of the PC, and every PC has to pick the same one.
function Get-First($List) { $w = $null; foreach ($x in $List) { $x['Rank'] = "$(Get-SettledBy $x.V) $($x.C)"; if (-not $w -or [string]::CompareOrdinal($x.Rank, $w.Rank) -lt 0) { $w = $x } }; $w }
# Whose edits does version $V contain that $Known does not? Falls back on whoever I got it from.
function Get-Editors([string]$V, [string]$Known, $Owners, [string[]]$Holders) {
  $a_ = Read-Version $V; $b_ = Read-Version $Known
  $w = @(foreach ($p in $a_.Keys) { if ($a_[$p] -gt [int]$b_[$p] -and $Owners.ContainsKey($p)) { $Owners[$p] } }); if ($w.Count) { $w | Sort-Object -Unique } else { $Holders | Select-Object -First 1 }
}

Export-ModuleMember -Function Test-Covers, Join-Version, Step-Version, Get-Entries, Set-Entries, Get-Canons, Update-OwnVersions, Compress-Versions, Expand-Versions, Test-SameVersions, Join-Versions, Test-AllCovered, Merge-Versions
