<#
.SYNOPSIS
  Offline analysis of two exports made by Export-Contacts.ps1. Touches no network.
  Writes exports\summary.md and exports\summary.json.
.EXAMPLE
  .\Analyze-Contacts.ps1 -Labels alice,bob
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory)][ValidateCount(2, 2)][string[]]$Labels,
  [string]$Dir
)
$ErrorActionPreference = 'Stop'
if (-not $Dir) { $Dir = Join-Path $PSScriptRoot '..\exports' }

$Compare = 'displayName','givenName','middleName','surname','nickName','title','fileAs','companyName','jobTitle',
  'department','officeLocation','manager','assistantName','spouseName','birthday','emailAddresses','imAddresses',
  'businessPhones','homePhones','mobilePhone','businessAddress','homeAddress','otherAddress','businessHomePage','personalNotes'
$IgnorePop = 'id','changeKey','createdDateTime','lastModifiedDateTime','parentFolderId','_folder','_ext','_mailbox','_folderIsDefault','@odata.etag'

function NormPhone($p) { $d = [regex]::Replace([string]$p, '\D', ''); if ($d.Length -ge 7) { $d.Substring([math]::Max(0, $d.Length - 10)) } else { '' } }
function NormName($n) { [regex]::Replace(([string]$n).ToLower(), '[^a-z0-9]', '') }
function Get-Emails($c) { @($c.emailAddresses | Where-Object { $_.address } | ForEach-Object { $_.address.Trim().ToLower() } | Sort-Object -Unique) }
function Get-Phones($c) {
  @(@($c.businessPhones) + @($c.homePhones) + @($c.mobilePhone) | ForEach-Object { NormPhone $_ } | Where-Object { $_ } | Sort-Object -Unique)
}
function Get-Keys($c) {
  $k = @(Get-Emails $c | ForEach-Object { "e:$_" }) + @(Get-Phones $c | ForEach-Object { "p:$_" })
  if (-not $k -and (NormName $c.displayName)) { $k = @("n:" + (NormName $c.displayName)) }   # name only as last resort (weak)
  $k
}
function Get-Canon($f, $c) {
  $v = $c.$f
  switch -Regex ($f) {
    '^emailAddresses$'      { $v = (Get-Emails $c) -join '|' }
    '^(business|home)Phones$' { $v = (@($v | ForEach-Object { NormPhone $_ } | Where-Object { $_ } | Sort-Object) -join '|') }
    '^mobilePhone$'         { $v = NormPhone $v }
    '^imAddresses$'         { $v = (@($v | ForEach-Object { ([string]$_).Trim().ToLower() } | Sort-Object) -join '|') }
    'Address$'              { if ($v) { $v = ((@('street','city','state','postalCode','countryOrRegion') | ForEach-Object { ([string]$(if ($v.PSObject.Properties[$_]) { $v.$_ })).Trim().ToLower() }) -join ' ').Trim() } else { $v = '' } }
    '^birthday$'            { $v = ([string]$v); if ($v.Length -gt 10) { $v = $v.Substring(0, 10) } }
    default                 { $v = ([regex]::Replace([string]$v, '\s+', ' ')).Trim().ToLower() }
  }
  if ([string]::IsNullOrWhiteSpace([string]$v) -or $v -eq '0001-01-01') { $null } else { $v }
}
function Test-Populated($v) {
  if ($null -eq $v) { return $false }
  if ($v -is [array]) { return $v.Count -gt 0 }
  if ($v -is [pscustomobject]) { return [bool]($v.PSObject.Properties | Where-Object { $_.Value }) }
  return ([string]$v -ne '')
}

$all = New-Object System.Collections.ArrayList
foreach ($l in $Labels) {
  foreach ($line in [IO.File]::ReadLines((Join-Path $Dir "$l\contacts.jsonl"))) {
    if ($line.Trim()) { [void]$all.Add(($line | ConvertFrom-Json)) }
  }
}

$summary = [ordered]@{ generated = (Get-Date).ToUniversalTime().ToString('o'); mailboxes = [ordered]@{} }
foreach ($l in $Labels) {
  $cs = @($all | Where-Object { $_._mailbox -eq $l })
  $pop = @{}; $cats = @{}; $ext = @{}
  foreach ($c in $cs) {
    foreach ($p in $c.PSObject.Properties) { if ($p.Name -notin $IgnorePop -and (Test-Populated $p.Value)) { $pop[$p.Name] = 1 + [int]$pop[$p.Name] } }
    foreach ($x in @($c.categories)) { if ($x) { $cats[$x] = 1 + [int]$cats[$x] } }
    foreach ($p in $c._ext.PSObject.Properties) { if (Test-Populated $p.Value) { $ext[$p.Name] = 1 + [int]$ext[$p.Name] } }
  }
  $summary.mailboxes[$l] = [ordered]@{
    total = $cs.Count
    folders = @($cs | Group-Object { "$($_._folder)|$($_._folderIsDefault)" } | Sort-Object Count -Descending |
      ForEach-Object { $n, $d = $_.Name -split '\|'; [ordered]@{ name = $n; isDefault = ($d -eq 'True'); count = $_.Count } })
    no_email_no_phone = @($cs | Where-Object { -not (Get-Emails $_) -and -not (Get-Phones $_) }).Count
    private_flag = @($cs | Where-Object { "$($_._ext.PidLidPrivate)" -eq 'true' }).Count
    categories = $cats; fields_populated = $pop; extended_props_populated = $ext
  }
}

# union-find clustering on shared email / phone (name only when contact has neither)
$parent = @{}
function Find($x) { while ($parent[$x] -ne $x) { $parent[$x] = $parent[$parent[$x]]; $x = $parent[$x] }; $x }
$idx = @{}
for ($i = 0; $i -lt $all.Count; $i++) {
  $parent[$i] = $i
  foreach ($k in (Get-Keys $all[$i])) {
    if ($idx.ContainsKey($k)) { $parent[(Find $i)] = Find $idx[$k] } else { $idx[$k] = $i }
  }
}
$clusters = @{}
for ($i = 0; $i -lt $all.Count; $i++) { $r = Find $i; if (-not $clusters[$r]) { $clusters[$r] = New-Object System.Collections.ArrayList }; [void]$clusters[$r].Add($all[$i]) }

$dups = @(); $conf = @(); $fill = @(); $amb = @(); $cross = 0; $only = @{}; foreach ($l in $Labels) { $only[$l] = 0 }
function Brief($c) { [ordered]@{ mailbox = $c._mailbox; folder = $c._folder; name = $c.displayName; emails = @(Get-Emails $c) } }
foreach ($m in $clusters.Values) {
  $mbs = @($m | ForEach-Object { $_._mailbox } | Sort-Object -Unique)
  if ($mbs.Count -eq 1) { $only[$mbs[0]]++ }
  foreach ($l in $mbs) {
    $mine = @($m | Where-Object { $_._mailbox -eq $l })
    if ($mine.Count -gt 1) { $dups += , ([ordered]@{ scope = "within $l"; contacts = @($mine | ForEach-Object { Brief $_ }) }) }
  }
  if ($mbs.Count -ne 2) { continue }
  $cross++
  $a = @($m | Where-Object { $_._mailbox -eq $Labels[0] }); $b = @($m | Where-Object { $_._mailbox -eq $Labels[1] })
  if ($a.Count -gt 1 -or $b.Count -gt 1) { $amb += , @($m | ForEach-Object { Brief $_ }); continue }
  $a = $a[0]; $b = $b[0]
  foreach ($f in $Compare) {
    $ca = Get-Canon $f $a; $cb = Get-Canon $f $b
    $nm = if ($a.displayName) { $a.displayName } else { $b.displayName }
    if ($null -ne $ca -and $null -ne $cb -and $ca -ne $cb) {
      $conf += , ([ordered]@{ name = $nm; field = $f; ($Labels[0]) = $a.$f; ($Labels[1]) = $b.$f
        modified = [ordered]@{ ($Labels[0]) = $a.lastModifiedDateTime; ($Labels[1]) = $b.lastModifiedDateTime } })
    } elseif (($null -eq $ca) -ne ($null -eq $cb)) {
      $fill += , ([ordered]@{ name = $nm; field = $f; only_in = $(if ($null -eq $cb) { $Labels[0] } else { $Labels[1] }) })
    }
  }
}
$summary.cross = [ordered]@{ clusters_in_both_mailboxes = $cross; clusters_only_in = $only; ambiguous_clusters = $amb.Count
  same_field_conflicts = $conf.Count; one_sided_fields = $fill.Count
  conflicts_by_field = @($conf | Group-Object { $_.field } | Sort-Object Count -Descending | ForEach-Object { "$($_.Name)=$($_.Count)" }) }
$summary.duplicates_within_mailbox = $dups; $summary.ambiguous = $amb; $summary.conflicts = $conf; $summary.one_sided = $fill

$md = New-Object System.Collections.ArrayList
[void]$md.Add("# Contact export summary`n_$($summary.generated)_`n")
foreach ($l in $Labels) {
  $m = $summary.mailboxes[$l]
  [void]$md.Add("## ${l}: $($m.total) contacts")
  [void]$md.Add('Folders: ' + (($m.folders | ForEach-Object { "$($_.name)$(if ($_.isDefault) {' (default)'})=$($_.count)" }) -join ', '))
  [void]$md.Add("No email and no phone: $($m.no_email_no_phone) | Outlook Private flag set: $($m.private_flag)")
  [void]$md.Add('Categories: ' + $(if ($m.categories.Count) { ($m.categories.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', ' } else { 'none' }))
  [void]$md.Add('Fields in use: ' + (($m.fields_populated.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', '))
  [void]$md.Add('Extended props in use: ' + $(if ($m.extended_props_populated.Count) { ($m.extended_props_populated.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ', ' } else { 'none' }) + "`n")
}
$c = $summary.cross
[void]$md.Add("## Overlap`nIn both mailboxes: $($c.clusters_in_both_mailboxes) | only in: " + (($Labels | ForEach-Object { "$_=$($only[$_])" }) -join ', '))
[void]$md.Add("Ambiguous (many-to-many) clusters: $($c.ambiguous_clusters)`nSame-field conflicts: $($c.same_field_conflicts) ($($c.conflicts_by_field -join ', '))`nOne-sided fields (would auto-fill): $($c.one_sided_fields)`n")
[void]$md.Add("## Duplicates within a mailbox ($($dups.Count))")
foreach ($d in $dups | Select-Object -First 50) { [void]$md.Add("- $($d.scope): " + (($d.contacts | ForEach-Object { "$($_.name) <$($_.emails -join ',')> [$($_.folder)]" }) -join ' | ')) }
[void]$md.Add("`n## Conflicts ($($conf.Count))")
foreach ($x in $conf | Select-Object -First 100) { [void]$md.Add("- **$($x.name)** ``$($x.field)``: " + (($Labels | ForEach-Object { "$_=$($x[$_] | ConvertTo-Json -Compress)" }) -join ' vs ')) }

$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText((Join-Path $Dir 'summary.json'), ($summary | ConvertTo-Json -Depth 10), $utf8)
[IO.File]::WriteAllText((Join-Path $Dir 'summary.md'), ($md -join "`n"), $utf8)
$md -join "`n"
