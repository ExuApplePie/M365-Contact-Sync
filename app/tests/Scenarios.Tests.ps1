<#  Tests for tools\Test-Scenarios.ps1 (the ZZ-Test helper) against the fake mailbox. It must only ever touch ZZ-Test contacts.
      .\tests\Scenarios.Tests.ps1        Exit code 0 = all passed.  #>
. (Join-Path $PSScriptRoot 'PeerHarness.ps1')
. (Join-Path $PSScriptRoot '..\tools\Test-Scenarios.ps1')
$c = New-Person 'a'
$real = H-Add 'a' @{ displayName = 'Real Person'; emailAddresses = @('real@x.com'); categories = @('Shared'); jobTitle = 'Boss' }

Add-TestContact $c *> $null
$t = @(Get-TestContacts $c)
Check ($t.Count -eq 1 -and $t[0]['displayName'] -eq 'ZZ-Test One' -and @($t[0]['categories']) -contains 'Shared') 'creates a Shared ZZ-Test One'
Add-TestContact $c *> $null
Check (@(Get-TestContacts $c).Count -eq 1) 'does not create a second tagged one'
Add-TestContact $c -Untagged *> $null
$u = @(Get-TestContacts $c | Where-Object { -not (@($_['categories']) -contains 'Shared') })
Check ($u.Count -eq 1 -and @($u[0]['emailAddresses'])[0] -eq 'zz-test-one@example.com') 'creates an untagged look-alike with the same email'
function Read-Host { param($p) '2' }   # two contacts: the picker asks; answer by stubbing Read-Host
Set-TestShared $c *> $null
Check (@(Get-TestContacts $c | Where-Object { @($_['categories']) -contains 'Shared' }).Count -eq 2) 'marks the picked contact Shared'
Edit-TestContact $c 'jobTitle' 'Alpha' *> $null
Check (@(Get-TestContacts $c | Where-Object { $_['jobTitle'] -eq 'Alpha' }).Count -eq 1) 'changes a field of the picked contact'
Check ($global:M['a'].items[$real]['jobTitle'] -eq 'Boss') 'never touches a real contact'
Show-TestContacts $c *> $null
Remove-TestContact $c *> $null      # picks number 2 again
$dt = @(Get-TestContacts $c | Where-Object { @($_['categories']) -contains 'Deleted' }); Check ($dt.Count -eq 1 -and @(Get-TestContacts $c).Count -eq 2) 'deleting a shared test contact tags it Shared + Deleted'
Hide-TestContact $c *> $null; Check (@(Get-TestContacts $c).Count -eq 1 -and $global:M['a'].items.ContainsKey($real)) 'making one disappear removes just that one'
function Read-Host { param($p) 'YES' }
Remove-TestContact $c -All *> $null
Check (@(Get-TestContacts $c).Count -eq 0 -and $global:M['a'].items.ContainsKey($real)) 'clean-up deletes ZZ-Test contacts only'
$bad = $false; try { Remove-TestContact $c -All *> $null } catch { $bad = $true }; Check (-not $bad) 'clean-up with nothing to delete is harmless'
Check ($Guides.Count -eq 8 -and (@($Guides.Values | Where-Object { @($_.Steps | Where-Object { $_[0] -eq 'EXPECT' }).Count -ge 1 }).Count -eq 8)) 'every guide says what to expect'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
