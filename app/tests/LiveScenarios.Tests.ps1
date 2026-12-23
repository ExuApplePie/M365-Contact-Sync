<#  Runs tools\Test-Live.ps1 (the automatic test against real mailboxes) against two fake ones: the scenarios must pass, and real contacts must stay untouched.
      .\tests\LiveScenarios.Tests.ps1        Exit code 0 = all passed.  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
. (Join-Path $PSScriptRoot '..\tools\Test-Live.ps1')

$pa = New-Person 'a'; $pb = New-Person 'b'
$global:fake = @{ A = $pa; B = $pb }
$real = @{
  ListAll = { param($s) & $global:fake[$s].ListAll $s }
  Get     = { param($s, $id) & $global:fake[$s].Get $s $id }
  Create  = { param($s, $c, $sid) & $global:fake[$s].Create $s $c $sid }
  Patch   = { param($s, $id, $c, $f, $e, $d) & $global:fake[$s].Patch $s $id $c $f $e $d }
  Delete  = { param($s, $id) & $global:fake[$s].Delete $s $id }
}
$mineA = H-Add 'a' @{ displayName = 'Real Shared'; emailAddresses = @('real@x.com'); categories = @('Shared'); jobTitle = 'Boss' }
$mineB = H-Add 'b' @{ displayName = 'Real Private'; emailAddresses = @('priv@x.com'); categories = @(); jobTitle = 'Boss' }
$was = @($global:M['a'].items[$mineA], $global:M['b'].items[$mineB]) | ConvertTo-Json -Depth 5

$dir = Join-Path ([IO.Path]::GetTempPath()) ("livetest-" + [guid]::NewGuid().ToString('n'))
$ex = New-FileStore (Join-Path $dir 'exchange')
Initialize-LiveTest $real $ex 'a@f.com' 'b@f.com' $dir { param($w) }
Invoke-LiveScenarios
Check ($global:LiveTest.fail -eq 0 -and $global:LiveTest.pass -gt 30) 'every live scenario passes against the fake mailboxes' "$($global:LiveTest.pass) passed, $($global:LiveTest.fail) failed"
Remove-LiveContacts
Check ($global:M['a'].items.Count -eq 1 -and $global:M['b'].items.Count -eq 1) 'clean-up removes every test contact and only those'
Check ((@($global:M['a'].items[$mineA], $global:M['b'].items[$mineB]) | ConvertTo-Json -Depth 5) -ceq $was) 'real contacts are untouched, also a Shared one'
Check (-not ((& $ex.GetText 'snapshot-a@f.com.json') -match 'Real Shared')) 'a real contact is never published'
$no = $false; try { & $global:LiveTest.c['a'].Delete 'A' $mineA } catch { $no = $true }
Check ($no -and $global:M['a'].items.ContainsKey($mineA)) 'the test view refuses to delete a real contact'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
