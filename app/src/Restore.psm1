# Put contacts back from a backup. Pure planning (Get-RestorePlan) plus one write per chosen contact, in MY mailbox only.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1')
function Get-PlainCategories($C, [string[]]$Without) { @(@($C['categories']) | Where-Object { $_ -and $_ -notin $Without }) }

# Compare a backup with the contacts as they are now. Categories are not compared: they steer the sync and must not be flipped by a restore.
function Get-RestorePlan($Backup, $Current) {
  $byId = @{}; $bySid = @{}; foreach ($c in $Current) { $byId[$c['_id']] = $c; if ($c['_syncId']) { $bySid[$c['_syncId']] = $c } }
  $plan = @()
  foreach ($b in $Backup) {
    $c = if ($byId.ContainsKey([string]$b['_id'])) { $byId[$b['_id']] } elseif ($b['_syncId'] -and $bySid.ContainsKey($b['_syncId'])) { $bySid[$b['_syncId']] } else { $null }
    $name = if ($b['displayName']) { $b['displayName'] } elseif (@($b['emailAddresses']).Count) { @($b['emailAddresses'])[0] } else { '(no name)' }
    if (-not $c) { $plan += , @{ Key = [string]$b['_id']; Kind = 'missing'; Name = $name; Backup = $b; Current = $null; Fields = @() }; continue }
    $f = @(Get-ChangedFields $c $b | Where-Object { $_ -notin 'categories', 'fileAs' })
    if ($f.Count) { $plan += , @{ Key = [string]$b['_id']; Kind = 'changed'; Name = $name; Backup = $b; Current = $c; Fields = $f } }
  }
  , @($plan | Sort-Object { $_.Kind -ne 'missing' }, { $_.Name })
}
# $State is the sync's memory. A contact whose sharing is still open gets its old link back; one that was deleted for both or unshared comes back as an
# ordinary private contact, so a restore never overrides what was agreed with the colleague. Tag it Shared to share it again.
function Invoke-RestoreItem($Client, $Item, $State) {
  if ($Item.Kind -eq 'changed') { [void](& $Client.Patch 'A' $Item.Current['_id'] $Item.Backup $Item.Fields $Item.Current['_etag'] $null); return 'changed back' }
  $b = Copy-Contact $Item.Backup; $sid = [string]$b['_syncId']; $linked = $false
  if ($sid -and $State -and $State.ContainsKey('published') -and $State['published']) {
    $p = $State['published']; $has = { param($k) $p.ContainsKey($k) -and $p[$k] -and $p[$k].ContainsKey($sid) }
    $linked = (@($p['sids']) -contains $sid -or ($State.ContainsKey('pairs') -and $State['pairs'].ContainsKey($sid))) -and -not (& $has 'deleted') -and -not (& $has 'unshared')
  }
  if (($sid -or $b['_wasLinked']) -and -not $b['_from']) { $b['_from'] = 'unknown' }      # it may have come from a colleague: not to be shown as made by me
  $b['categories'] = Get-PlainCategories $b $(if ($linked) { @('Deleted') } else { @('Shared', 'Deleted') })
  [void](& $Client.Create 'A' $b $(if ($linked) { $sid } else { $null }))
  if ($linked) { 'put back, still shared' } else { 'put back as a private contact' }
}
Export-ModuleMember -Function Get-RestorePlan, Invoke-RestoreItem
