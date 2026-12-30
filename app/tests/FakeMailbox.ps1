# Stands in for the sign-in in a copy of tools\ (RestoreWindow.Tests): the pretend mailbox in <DataDir>\mailbox.json, handing out contacts as Microsoft does.
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
foreach ($mod in 'GraphClient', 'Restore') { Import-Module (Join-Path $PSScriptRoot "..\src\$mod.psm1") -Force }
function Add-Raw($c) { $b = ConvertTo-GraphBody $c; $b['id'] = $c['_id']; $b['@odata.etag'] = $c['_etag']; $x = @(); if ($c['_syncId']) { $x += @{ id = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'; value = $c['_syncId'] } }; if ($x.Count) { $b['singleValueExtendedProperties'] = $x }; $c['_raw'] = ($b | ConvertTo-Json -Depth 8) | ConvertFrom-Json; $c }
function Connect-OwnMailbox($Cfg, $Store) {
  $global:BoxFile = Join-Path $Store.Root 'mailbox.json'; $cl = New-Person 'b'
  $global:M['b'].items = ConvertTo-Hashtable ([IO.File]::ReadAllText($global:BoxFile) | ConvertFrom-Json); $global:M['b'].ver = Get-Random -Minimum 2000000 -Maximum 2900000; $global:M['b'].seq = $global:M['b'].ver
  $global:Fake = @{ ListAll = $cl.ListAll; Create = $cl.Create; Patch = $cl.Patch }
  $cl.ListAll = { param($s) $l = & $global:Fake.ListAll $s; , @(foreach ($c in @($l)) { Add-Raw $c }) }
  $cl.Create = { param($s, $c, $sid) $r = & $global:Fake.Create $s $c $sid; [IO.File]::WriteAllText($global:BoxFile, ($global:M['b'].items | ConvertTo-Json -Depth 8)); $r }
  $cl.Patch = { param($s, $id, $c, $f, $e, $d) $r = & $global:Fake.Patch $s $id $c $f $e $d; [IO.File]::WriteAllText($global:BoxFile, ($global:M['b'].items | ConvertTo-Json -Depth 8)); $r }
  $cl
}
