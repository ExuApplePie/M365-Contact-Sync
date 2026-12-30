<#  Restore from a backup, against a fake mailbox that stores contacts the way Graph returns them.   .\tests\Restore.Tests.ps1  #>
. (Join-Path $PSScriptRoot 'PeerHarness.ps1')
Import-Module (Join-Path $PSScriptRoot '..\src\GraphClient.psm1') -Force; Import-Module (Join-Path $PSScriptRoot '..\src\Restore.psm1') -Force
. (Join-Path $PSScriptRoot '..\tools\Restore-Core.ps1')
# let the fake mailbox carry the raw Graph form, as the real client does
function Raw($c) { $b = ConvertTo-GraphBody $c; $b['id'] = $c['_id']; $b['@odata.etag'] = $c['_etag']; if ($c['_syncId']) { $b['singleValueExtendedProperties'] = @(@{ id = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'; value = $c['_syncId'] }) }; ($b | ConvertTo-Json -Depth 8) | ConvertFrom-Json }
function With-Raw($cl) { $cl['Inner'] = $cl.ListAll; $global:Inner = $cl.ListAll; $cl.ListAll = { param($s) $l = & $global:Inner $s; $o = @(foreach ($c in @($l)) { $c['_raw'] = Raw $c; $c }); , $o }; $cl }
$w = New-World; $w.cA = With-Raw $w.cA
$a = H-Add 'a' (Ann @{ companyName = "Caf$([char]0xE9)"; birthday = '1980-02-03' }); $b = H-Add 'a' (Ann @{ displayName = 'Bob Ray'; emailAddresses = @('bob@x.com'); mobilePhone = '07700 900555' }); $c = H-Add 'a' (Ann @{ displayName = 'Priv'; emailAddresses = @('p@x.com'); mobilePhone = '07700 900777'; categories = @('Golf') })
Round $w *> $null; H-Edit 'a' $a @{ jobTitle = 'x' }; Start-Sleep -Milliseconds 1100; H-Edit 'a' $a @{ jobTitle = 'CFO' }
H-Edit 'b' (Find-By 'b' 'Ann Lee')['_id'] @{ jobTitle = 'Wrong' }; H-Del 'b' (Find-By 'b' 'Bob Ray')['_id']; H-Vanish 'a' $c
[void](RunB $w -Live *> $null); [void](RunA $w -Live *> $null)                            # backs up, then: Ann overwritten, Bob deleted for both
Check ((Find-By 'a' 'Ann Lee')['jobTitle'] -eq 'Wrong' -and -not (Find-By 'a' 'Bob Ray')) '(test is valid)'
$files = @(Get-ChildItem (Join-Path $w.sA.Root 'backups') -Filter '2*.json' | Sort-Object Name -Descending)
Invoke-RestoreRun -Client $w.cA -Store $w.sA -File $files[0] -Files $files -List *> $null
$v = Get-StoreJson $w.sA 'reports/restore.json'
Check (@($v.items | Where-Object { $_.name -eq 'Bob Ray' -and $_.kind -eq 'missing' }).Count -eq 1 -and @($v.items | Where-Object { $_.name -eq 'Ann Lee' -and @($_.fields) -contains 'jobTitle' }).Count -eq 1) 'the list shows what is missing and what changed'
$k = Join-Path $w.dirA 'keys.txt'; [IO.File]::WriteAllLines($k, [string[]]@($v.items | ForEach-Object { $_.key }))
Invoke-RestoreRun -Client $w.cA -Store $w.sA -File $files[0] -Files $files -ApplyFile $k *> $null
$bob = Find-By 'a' 'Bob Ray'; Check ($bob -and -not $bob['_syncId'] -and -not (Test-Shared $bob) -and @($bob['emailAddresses'])[0] -eq 'bob@x.com') 'a contact deleted for both comes back as a private contact'
Check ((Find-By 'a' 'Ann Lee')['jobTitle'] -eq 'CFO' -and (Find-By 'a' 'Ann Lee')['companyName'] -eq "Caf$([char]0xE9)" -and (Test-Shared (Find-By 'a' 'Ann Lee'))) 'a changed contact gets its old values back'
Round $w *> $null; Check ((Find-By 'b' 'Ann Lee')['jobTitle'] -eq 'CFO' -and (Count 'b') -eq 1) 'the restored value reaches the colleague; the deleted one is not forced on them'
H-Vanish 'a' $a; $files = @(Get-ChildItem (Join-Path $w.sA.Root 'backups') -Filter '2*.json' | Sort-Object Name -Descending)
$f = @($files | Where-Object { (Get-Content $_.FullName -Raw) -match 'Ann Lee' })[0]; [IO.File]::WriteAllLines($k, [string[]]@($a))
Invoke-RestoreRun -Client $w.cA -Store $w.sA -File $f -Files $files -ApplyFile $k *> $null; Round $w *> $null
Check ((Count 'b') -eq 1 -and (Find-By 'a' 'Ann Lee')['_syncId'] -eq (Find-By 'b' 'Ann Lee')['_syncId'] -and @((Get-StoreJson $w.sA 'reports/preview.json').attention.missing).Count -eq 0) 'a contact that was only lost here is linked again, no duplicate'
# putting back twice: the first time it gets a new id, the second time there is nothing left to do
$s = H-Add 'a' (Ann @{ displayName = 'Twice Only'; emailAddresses = @('twice@x.com'); categories = @() }); Start-Sleep -Milliseconds 1100
$old = Join-Path $w.sA.Root 'backups\20990101-000000.json'; $all = & $w.cA.ListAll 'A'; [IO.File]::WriteAllText($old, (ConvertTo-Json -Depth 8 -InputObject @($all | ForEach-Object { $_['_raw'] })))
H-Del 'a' $s; [IO.File]::WriteAllLines($k, [string[]]@($s))
foreach ($i in 1, 2) { Invoke-RestoreRun -Client $w.cA -Store $w.sA -File (Get-Item $old) -Files @(Get-Item $old) -ApplyFile $k *> $null }
Check (@($global:M['a'].items.Values | Where-Object { $_['displayName'] -eq 'Twice Only' }).Count -eq 1) 'restoring the same contact again makes no second one'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
