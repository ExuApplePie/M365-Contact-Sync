<#  Runs tools\Test-Live.ps1 (the automatic test against real mailboxes) as two programs, like two PCs: each has its own fake mailbox, and they talk only through a
    shared folder. The scenarios must pass, and real contacts must stay untouched.      .\tests\LiveScenarios.Tests.ps1        Exit code 0 = all passed.  #>
param([string]$HelperOf)      # used by this file itself, to start the second "PC"
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
. (Join-Path $PSScriptRoot '..\tools\Test-Live.ps1')

$key = if ($HelperOf) { 'b' } else { 'a' }
$global:fake = New-Person $key
$real = @{
  ListAll = { param($s) & $global:fake.ListAll $s }
  Get     = { param($s, $id) & $global:fake.Get $s $id }
  Create  = { param($s, $c, $sid) & $global:fake.Create $s $c $sid }
  Patch   = { param($s, $id, $c, $f, $e, $d) & $global:fake.Patch $s $id $c $f $e $d }
  Delete  = { param($s, $id) & $global:fake.Delete $s $id }
}
$mine = H-Add $key @{ displayName = "Real $key"; emailAddresses = @("real-$key@x.com"); categories = @('Shared'); jobTitle = 'Boss' }
$was = $global:M[$key].items[$mine] | ConvertTo-Json -Depth 5
$dir = if ($HelperOf) { $HelperOf } else { Join-Path ([IO.Path]::GetTempPath()) ("livetest-" + [guid]::NewGuid().ToString('n')) }
$ex = New-FileStore (Join-Path $dir 'exchange')
# a program may read a file while the other one writes it: read again then
$shared = @{ GetText = { param($n) for ($i = 0; $i -lt 50; $i++) { try { return (& $ex.GetText $n) } catch { Start-Sleep -Milliseconds 20 } } }
             PutText = { param($n, $t) for ($i = 0; $i -lt 50; $i++) { try { & $ex.PutText $n $t; return } catch { Start-Sleep -Milliseconds 20 } }; throw "cannot write $n" } }
function Test-Untouched { $global:M[$key].items.Count -eq 1 -and ($global:M[$key].items[$mine] | ConvertTo-Json -Depth 5) -ceq $was }

if ($HelperOf) {
  Initialize-LiveSide $real $shared 'b@f.com' 'a@f.com' (Join-Path $dir 'pc-b')
  $finished = Start-Helper -IdleMinutes 3 -PollMs 30
  $no = $false; try { & $global:LiveSide.client.Delete 'A' $mine } catch { $no = $true }
  [IO.File]::WriteAllText((Join-Path $dir 'helper.txt'), "finished=$finished untouched=$(Test-Untouched) refused=$no")
  return
}

Initialize-LiveSide $real $shared 'a@f.com' 'b@f.com' (Join-Path $dir 'pc-a')
Initialize-LiveTest -PollMs 30
$p = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -HelperOf `"$dir`""
try { Invoke-Lead -HelperMinutes 2 } finally { [void]$p.WaitForExit(60000); if (-not $p.HasExited) { $p.Kill() } }
$h = if (Test-Path (Join-Path $dir 'helper.txt')) { [IO.File]::ReadAllText((Join-Path $dir 'helper.txt')) } else { 'no answer' }
Check ($global:LiveTest.fail -eq 0 -and $global:LiveTest.pass -gt 30) 'every live scenario passes between the two programs' "$($global:LiveTest.pass) passed, $($global:LiveTest.fail) failed"
Check ((Test-Untouched) -and $h -match 'untouched=True') 'test contacts are removed on both, and real contacts are untouched, also Shared ones'
Check ($h -match 'finished=True') 'the helper stops when the test is done'
Check ($h -match 'refused=True') 'the helper refuses to delete a real contact'
Check (-not (@(Get-ChildItem (Join-Path $dir 'exchange') -Recurse -File | Where-Object { [IO.File]::ReadAllText($_.FullName) -match 'Real [ab]' }).Count)) 'no real contact is ever put in the shared folder'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
