<#
  Exhaustive verification of the per-contact decision (Invoke-SyncPair / Merge-ContactFields): EVERY input in a finite domain is checked
  against each invariant. See docs/PROOFS.md for the statements and why the finite domain is enough (small-model argument).
      .\tests\Exhaustive.Tests.ps1        Exit code 0 = every invariant holds for every input.
#>
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..\src\ContactMerge.psm1') -Force
$script:pass = 0; $script:fail = 0; $script:shown = @{}; $script:seen = @{}
function Check($ok, [string]$name, $detail = '') {
  $script:seen[$name] = 1 + [int]$script:seen[$name]
  if ($ok) { $script:pass++ } else { $script:fail++; if (-not $script:shown[$name]) { $script:shown[$name] = 0 }; if ($script:shown[$name]++ -lt 3) { Write-Host "COUNTEREXAMPLE [$name] $detail" -ForegroundColor Red } }
}

# ---- the finite domain
# jobTitle: '' (empty), x, y, ' Y  ' (canonically equal to y: it stands for any case/spacing variant); tag: S = Shared, U = untagged, P = Private flag.
$Vals = @('', 'x', 'y z', ' Y   Z '); $Tags = @('S', 'U', 'P')
function Mk([string]$v, [string]$t) {
  $c = @{ jobTitle = $v; categories = $(if ($t -eq 'U') { @() } else { @('Shared') }) }
  if ($t -eq 'P') { $c['_private'] = $true }
  $c
}
$Contacts = @($null) + @(foreach ($t in $Tags) { foreach ($v in $Vals) { , (Mk $v $t) } })
function Nm($c) { if ($null -eq $c) { '-' } else { "$($c['jobTitle'])/$(if ($c.ContainsKey('_private')) { 'P' } elseif (@($c['categories']).Count) { 'S' } else { 'U' })" } }
function Eq($x, $y) { if ($null -eq $x -or $null -eq $y) { return ($null -eq $x -and $null -eq $y) }; Test-ContactEqual $x $y }
function Cn([string]$v) { ([regex]::Replace($v, '\s+', ' ')).Trim().ToLowerInvariant() }
function Jt($c) { if ($null -eq $c) { $null } elseif ($c.ContainsKey('jobTitle')) { Cn ([string]$c['jobTitle']) } else { '' } }
function Writes($r) { @($r.Actions | Where-Object { $_ -match '^(update|create|delete|recreate)' }) }
function Swap($r) { @{ A = $r.B; B = $r.A } }

$n = 0
foreach ($tomb in $false, $true) { foreach ($b in $Contacts) { foreach ($a in $Contacts) { foreach ($c in $Contacts) {
  $n++
  $in = "base=$(Nm $b) A=$(Nm $a) B=$(Nm $c) tomb=$tomb"
  try { $r = Invoke-SyncPair $b $a $c $tomb } catch { Check $false 'P1 total: never throws' "$in :: $($_.Exception.Message)"; continue }

  # P12 a tombstoned contact is never written
  if ($tomb) { Check ((Eq $r.A $a) -and (Eq $r.B $c) -and @(Writes $r).Count -eq 0) 'P12 tombstone: no writes' $in; continue }

  # P8 symmetry: swapping the two mailboxes mirrors the result
  $s = Invoke-SyncPair $b $c $a $false
  Check ((Eq $r.A $s.B) -and (Eq $r.B $s.A) -and (Eq $r.Base $s.Base) -and ($r.Unlinked -eq $s.Unlinked) -and ($r.Tomb -eq $s.Tomb) -and (@($r.Conflicts) -join ',') -eq (@($s.Conflicts) -join ',')) 'P8 symmetry (A and B are interchangeable)' $in

  # P10 an untagged/private contact with no link is never updated or deleted, and never copied to the other side
  foreach ($side in 'A', 'B') {
    $x = if ($side -eq 'A') { $a } else { $c }; $o = if ($side -eq 'A') { $c } else { $a }
    if ($x -and -not $b -and -not (Test-Shared $x)) {
      Check (@($r.Actions | Where-Object { $_ -match "(update|delete|recreate)-$side" }).Count -eq 0) 'P10 unshared+unlinked is never updated/deleted' $in
      if ($o) { $cr = if ($side -eq 'A') { 'create-B' } else { 'create-A' }; Check ($r.Actions -notcontains $cr -or -not (Test-Shared $o) ) 'P10b' $in }
      Check (-not ($r.A -and $r.B -and $o -and -not (Test-Shared $o) -and (Eq $r.A $r.B) -and -not (Eq $x $o))) 'P10c unshared contact is not merged into anything' $in
    }
  }
  # P3b privacy: a contact that is not Shared never gets its data copied to the other side while there is no link
  if (-not $b) {
    foreach ($side in 'A', 'B') {
      $x = if ($side -eq 'A') { $a } else { $c }; $oth = if ($side -eq 'A') { 'B' } else { 'A' }; $oc = if ($side -eq 'A') { $c } else { $a }
      if ($x -and -not (Test-Shared $x) -and -not $oc) { Check (-not $r[$oth]) 'P3b private/untagged data is never copied across' $in }
    }
  }

  # P11 unshare keeps every copy
  if ($b -and ($a -or $c) -and ((@($a, $c) | Where-Object { $_ -and -not (Test-Shared $_) }).Count)) {
    Check ($r.Unlinked -and ($null -ne $r.A) -eq ($null -ne $a) -and ($null -ne $r.B) -eq ($null -ne $c) -and -not $r.Base) 'P11 unshare keeps both copies, drops the link' $in
    continue
  }

  # ---- from here on, every present copy is Shared (or there is a link and nobody unshared)
  # P4 delete propagation / P6 edit beats delete (link exists, one side gone)
  if ($b -and (($a -and -not $c) -or ($c -and -not $a))) {
    $live = if ($a) { $a } else { $c }
    if (Eq $b $live) { Check (-not $r.A -and -not $r.B -and $r.Tomb) 'P7 delete propagates when the other copy is unchanged (non-edits ignored)' $in }
    else { Check ($r.A -and $r.B -and (Eq $r.A $live) -and (Eq $r.B $live)) 'P6 a real edit beats a delete, on both sides' $in }
  }
  # both sides gone with a link: tombstone, nothing written
  if ($b -and -not $a -and -not $c) { Check ($r.Tomb -and -not $r.A -and -not $r.B) 'P7b both deleted: tombstone' $in }

  if ($a -and $c -and ($b -or ((Test-Shared $a) -and (Test-Shared $c)))) {
    $cb = if ($b) { Jt $b } else { '' }; $ca = Jt $a; $cc = Jt $c; $conf = ($ca -ne $cc -and $ca -ne $cb -and $cc -ne $cb)
    # P5 conflicts leave both copies exactly as they were
    if ($conf) { Check (($r.Conflicts -contains 'jobTitle') -and (Jt $r.A) -eq $ca -and (Jt $r.B) -eq $cc) 'P5 conflicting field: neither side is overwritten, conflict is reported' $in }
    else {
      # P3 convergence + P4 no lost edit: the field ends equal on both sides, and equals the side that changed
      $want = if ($ca -eq $cc) { $ca } elseif ($ca -eq $cb) { $cc } else { $ca }
      Check ((Jt $r.A) -eq $want -and (Jt $r.B) -eq $want -and $r.Conflicts.Count -eq 0) 'P3/P4 converges to the changed value; no edit is lost' "$in want=[$want] got A=[$(Jt $r.A)] B=[$(Jt $r.B)]"
    }
    # P2 fixpoint: stepping the result again changes nothing
    $r2 = Invoke-SyncPair $r.Base $r.A $r.B $r.Tomb
    Check (@(Writes $r2).Count -eq 0 -and (Eq $r2.A $r.A) -and (Eq $r2.B $r.B)) 'P2 stable: running again on the result writes nothing' "$in :: $(@($r2.Actions) -join ',')"
    # P13 non-edit invariance: a canonically-equal variant of an input changes nothing
    if ((Jt $a) -eq 'y z') {
      $a2 = Copy-Contact $a; $a2['jobTitle'] = if ($a['jobTitle'] -ceq 'y z') { ' Y   Z ' } else { 'y z' }
      $v = Invoke-SyncPair $b $a2 $c $false
      Check ((@($v.Actions) -join ',') -eq (@($r.Actions) -join ',')) 'P13 case/spacing variants are not edits' $in
    }
  }
  # P9 no write is ever planned for a side that is already right
  if ($a -and $c -and (Eq $a $c) -and (Test-Shared $a) -and (Test-Shared $c)) { Check (@(Writes $r).Count -eq 0) 'P9 equal copies: no writes' $in }
} } } }
Write-Host "checked $n (base, A, B, tombstone) combinations on the single-field domain"

# ---- set fields (emails, categories-like): per-element 3-way merge over every subset of {e1, e2} (case variant E1 = e1)
$Subs = @(, @()) + @(, @('e1')) + @(, @('E1')) + @(, @('e2')) + @(, @('e1', 'e2'))
$m = 0
foreach ($b in $Subs) { foreach ($a in $Subs) { foreach ($c in $Subs) {
  $m++
  $B0 = @{ emailAddresses = @($b) }; $A0 = @{ emailAddresses = @($a) }; $C0 = @{ emailAddresses = @($c) }
  $r = Merge-ContactFields $B0 $A0 $C0; $got = @($r.Merged['emailAddresses'] | ForEach-Object { ([string]$_).ToLowerInvariant() } | Sort-Object -Unique)
  $sb = @($b | ForEach-Object { $_.ToLower() }); $sa = @($a | ForEach-Object { $_.ToLower() }); $sc = @($c | ForEach-Object { $_.ToLower() })
  $want = @('e1', 'e2' | Where-Object { $e = $_; $inB = $sb -contains $e; $inA = $sa -contains $e; $inC = $sc -contains $e
      if ($inB) { $inA -and $inC } else { $inA -or $inC } })      # kept only if both kept it; added if either added it; removed if either removed it
  $tag = "base=[$($b -join ',')] A=[$($a -join ',')] B=[$($c -join ',')]"
  Check ((($got -join ',') -eq ($want -join ',')) -and $r.Conflicts.Count -eq 0) 'S1 set merge = per-element 3-way rule, never a conflict' "$tag want=[$($want -join ',')] got=[$($got -join ',')]"
  $r2 = Merge-ContactFields $B0 $C0 $A0
  Check ((@($r2.Merged['emailAddresses'] | ForEach-Object { ([string]$_).ToLowerInvariant() } | Sort-Object -Unique) -join ',') -eq ($got -join ',')) 'S2 set merge is symmetric' $tag
  $again = Merge-ContactFields @{ emailAddresses = @($r.Merged['emailAddresses']) } @{ emailAddresses = @($r.Merged['emailAddresses']) } @{ emailAddresses = @($r.Merged['emailAddresses']) }
  Check ((@($again.Merged['emailAddresses'] | ForEach-Object { ([string]$_).ToLowerInvariant() } | Sort-Object -Unique) -join ',') -eq ($got -join ',')) 'S3 set merge is idempotent' $tag
} } }
Write-Host "checked $m set-field combinations"

# Non-vacuity: every rule must actually have been evaluated on a meaningful number of inputs (a broken tag test would otherwise make everything "pass" trivially).
$Min = @{ 'P5 conflicting field: neither side is overwritten, conflict is reported' = 20; 'P3/P4 converges to the changed value; no edit is lost' = 100; 'P6 a real edit beats a delete, on both sides' = 20
  'P7 delete propagates when the other copy is unchanged (non-edits ignored)' = 20; 'P11 unshare keeps both copies, drops the link' = 50; 'P13 case/spacing variants are not edits' = 20
  'P2 stable: running again on the result writes nothing' = 100; 'P8 symmetry (A and B are interchangeable)' = 1000; 'S1 set merge = per-element 3-way rule, never a conflict' = 100 }
foreach ($k in $Min.Keys) { Check ([int]$script:seen[$k] -ge $Min[$k]) "V non-vacuous: [$k] evaluated enough times" "only $([int]$script:seen[$k]) times" }
Write-Host "`n$script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
