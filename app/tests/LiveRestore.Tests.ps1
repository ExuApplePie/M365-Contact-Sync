<#  tools\Test-LiveRestore.ps1, run against the pretend mailbox so that it keeps working.   .\tests\LiveRestore.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
foreach ($mod in 'GraphClient', 'Restore') { Import-Module (Join-Path $PSScriptRoot "..\src\$mod.psm1") -Force }
function Add-Raw($c) { $b = ConvertTo-GraphBody $c; $b['id'] = $c['_id']; $b['@odata.etag'] = $c['_etag']; if ($c['_syncId']) { $b['singleValueExtendedProperties'] = @(@{ id = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'; value = $c['_syncId'] }) }; $c['_raw'] = ($b | ConvertTo-Json -Depth 8) | ConvertFrom-Json; $c }
$w = New-World; $mine = H-Add 'a' (Ann); $before = $global:M['a'].items[$mine] | ConvertTo-Json -Depth 8
$global:Inner = $w.cA.ListAll; $w.cA.ListAll = { param($s) $l = & $global:Inner $s; , @(foreach ($c in @($l)) { Add-Raw $c }) }
$out = Join-Path $w.dirA 'result.txt'
& (Join-Path $PSScriptRoot '..\tools\Test-LiveRestore.ps1') -Client $w.cA -Result $out *> $null
$t = [IO.File]::ReadAllText($out)
Check (([regex]::Matches($t, '(?m)^PASS')).Count -eq 7 -and $t -notmatch 'FAIL|ERROR') 'the live restore test passes on the pretend mailbox' $t
Check ($t -match 'finished, 2 test contacts removed') 'it removes what it made' $t
Check ($global:M['a'].items.Count -eq 1 -and ($global:M['a'].items[$mine] | ConvertTo-Json -Depth 8) -eq $before) 'a contact that was there already is not touched'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
