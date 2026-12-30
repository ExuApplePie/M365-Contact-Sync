<#  The Restore page with the real restore tool behind it (a copy of the program in which only the sign-in is replaced).   .\tests\RestoreWindow.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'FakeMailbox.ps1')
$w = New-World
$prog = Join-Path $w.dirA 'the program'; [void](New-Item -ItemType Directory $prog)
foreach ($d in 'src', 'tools', 'ui', 'tests') { Copy-Item (Join-Path $PSScriptRoot "..\$d") $prog -Recurse }
Copy-Item (Join-Path $PSScriptRoot '..\version.txt') $prog
Rename-Item (Join-Path $prog 'tools\Open-Mailbox.ps1') 'Open-Mailbox.real.ps1'
[IO.File]::WriteAllText((Join-Path $prog 'tools\Open-Mailbox.ps1'), ". (Join-Path `$PSScriptRoot 'Open-Mailbox.real.ps1')`r`n. (Join-Path `$PSScriptRoot '..\tests\FakeMailbox.ps1')`r`n")

function P($n, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @("$($n.Split(' ')[0].ToLower())@harbour.example"); companyName = "Caf$([char]0xE9) & Co"; categories = @('Golf') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
$bob = H-Add 'b' (P 'Bob Ray' @{ jobTitle = 'Judge'; mobilePhone = '07700 900555'; birthday = '1980-02-03'; personalNotes = "one`r`ntwo"; businessAddress = '{"street":"1 Quay Road","city":"Leeds","state":"","postalCode":"LS1","countryOrRegion":"UK"}' })
$cara = H-Add 'b' (P 'Cara Stone' @{ jobTitle = 'Partner'; mobilePhone = '07700 900123' }); $dan = H-Add 'b' (P 'Dan Holt' @{ jobTitle = 'Clerk' })
$data = $w.sB.Root; [void](New-Item -ItemType Directory -Force (Join-Path $data 'backups'))
function Backup($name) { [IO.File]::WriteAllText((Join-Path $data "backups\$name"), (ConvertTo-Json -Depth 8 -InputObject @($global:M['b'].items.Values | ForEach-Object { (Add-Raw (Copy-Contact $_))['_raw'] }))) }
Backup '20261101-090000-older.json'
H-Edit 'b' $dan @{ jobTitle = 'Associate' }; Backup '20261201-090000-newer.json'
# since then: Bob is gone, Cara and Dan were changed
H-Del 'b' $bob; H-Edit 'b' $cara @{ jobTitle = 'Wrong'; mobilePhone = '' }; H-Edit 'b' $dan @{ jobTitle = 'Also wrong' }
[IO.File]::WriteAllText((Join-Path $data 'mailbox.json'), ($global:M['b'].items | ConvertTo-Json -Depth 8))
[IO.File]::WriteAllText((Join-Path $prog 'config.json'), (@{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json))
$hook = Join-Path $w.dirA 'hook.ps1'; $out = Join-Path $w.dirA 'result.txt'
[IO.File]::WriteAllText($hook, @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.Top = 0; $win.ShowInTaskbar = $false; $win.ShowActivated = $false; $live.Stop()
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Ticks { @($ui.RestoreItems.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] }) }
function Listed { "$($S.Page) [$(@(Ticks | ForEach-Object { if ($_.Content -is [string]) { $_.Content } else { @($_.Content.Children | ForEach-Object { $_.Text }) -join ' ' } }) -join ' / ')]" }
$steps = @(
  { Press $ui.RestoreBtn },
  { Say "newest=$(Listed)"; $ui.BackupList.SelectedIndex = 1 },
  { Say "older=$(Listed)"; [IO.File]::WriteAllText((Join-Path $S.Store.Root 'run.lock'), [string]$PID); Press $ui.RestoreAllBtn; Say "on=$($ui.PrimaryBtn.Content)"; Press $ui.PrimaryBtn },
  { Say "locked=$($ui.Headline.Text) | $($ui.Sub.Text)"; [IO.File]::Delete((Join-Path $S.Store.Root 'run.lock')); Press $ui.RestoreBtn },
  { $ui.BackupList.SelectedIndex = 1 },
  { Press $ui.RestoreAllBtn; Press $ui.PrimaryBtn },
  { Say "done=$($ui.Headline.Text)"; Press $ui.RestoreBtn },
  { $ui.BackupList.SelectedIndex = @($ui.BackupList.Items).Count - 1 },
  { Say "after=$(Listed)"; $win.Close() })
$script:step = 0; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(300)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 150) { Say "TIMEOUT at step $script:step page $($S.Page)"; $drv.Stop(); $win.Close(); return }
  if ($S.Page -eq 'BusyPage' -or $S.Fresh -or $S.Peek -or $S.Frame) { return }
  $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message)"; $drv.Stop(); $win.Close() } })
$drv.Start()
$dlg = New-Object Windows.Threading.DispatcherTimer; $dlg.Interval = [TimeSpan]::FromMilliseconds(200)
$dlg.add_Tick({ if ($S.Frame) { Press $ui.DialogYes } }); $dlg.Start()
'@.Replace('@OUT@', $out))
$t_ = Join-Path $prog 'tests'
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File (Join-Path $prog 'ui\Contact-Sync.ps1') -AppDir $prog -Engine (Join-Path $t_ 'FakeSync.ps1') -PeopleEngine (Join-Path $t_ 'FakePeople.ps1') -WatchEngine (Join-Path $t_ 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }
$box = ConvertTo-Hashtable ([IO.File]::ReadAllText((Join-Path $data 'mailbox.json')) | ConvertFrom-Json); function Box($n) { , @($box.Values | Where-Object { $_['displayName'] -eq $n }) }
Check ($t -match 'newest=RestorePage \[' -and $t -match 'newest=.*Bob Ray' -and $t -match 'newest=.*Cara Stone' -and $t -match 'newest=.*Dan Holt') 'the page lists what differs from the newest backup' $t
Check ($t -match 'older=.*Bob Ray') 'another backup can be chosen' $t
Check ($t -match 'locked=.*A sync is running right now' ) 'while a sync runs nothing is put back, and it says so' $t
Check ($t -match 'done=Contacts put back') 'the window says it is done' $t
$b = Box 'Bob Ray'; Check ($b.Count -eq 1 -and $b[0]['jobTitle'] -eq 'Judge' -and $b[0]['mobilePhone'] -eq '07700 900555' -and $b[0]['birthday'] -eq '1980-02-03' -and $b[0]['personalNotes'] -eq "one`r`ntwo" -and $b[0]['businessAddress'] -match 'Quay Road' -and $b[0]['companyName'] -eq "Caf$([char]0xE9) & Co" -and (@($b[0]['categories']) -join ',') -eq 'Golf') 'the missing contact is back, complete'
$c = Box 'Cara Stone'; Check ($c[0]['jobTitle'] -eq 'Partner' -and $c[0]['mobilePhone'] -eq '07700 900123') 'a changed one has its old values'
Check ((Box 'Dan Holt')[0]['jobTitle'] -eq 'Clerk') 'from the backup that was chosen, not the newest'
Check ($t -match 'after=RestorePage \[\]') 'compared with that backup nothing differs any more' $t
Check (@(Get-ChildItem (Join-Path $data 'backups') -Filter '*-restore.json').Count -ge 1 -and -not (Test-Path (Join-Path $data 'run.lock'))) 'what was there is backed up first, and the lock is given back'
if ($fail) { $t; $log }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
