<#  Pages open at once and fill in behind: the start, the first look at Contacts, and Restore. Real window, pretend Outlook.   .\tests\Loading.Tests.ps1 [-Shots <folder>]  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
$w = New-World; [void](H-Add 'a' (Ann)); Round $w *> $null
$app = Join-Path $w.dirA 'app'; [void](New-Item -ItemType Directory $app); $data = $w.sB.Root
[IO.File]::WriteAllText((Join-Path $data 'mailbox.json'), ($global:M['b'].items | ConvertTo-Json -Depth 8)); [IO.File]::WriteAllText((Join-Path $data 'auth.cache'), '{}')      # signed in before
[IO.File]::WriteAllText((Join-Path $app 'config.json'), (@{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json))
if (-not $Shots) { $Shots = $w.dirA }; $hook = Join-Path $w.dirA 'hook.ps1'; $out = Join-Path $w.dirA 'result.txt'
[IO.File]::WriteAllText($hook, @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.ShowInTaskbar = $false; $win.ShowActivated = $false
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Shot([string]$n) { $win.UpdateLayout(); $r = $win.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$r.ActualWidth), ([int]$r.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32); $b.Render($r); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create("@SHOTS@\$n.png"); $e.Save($f); $f.Dispose() }
$steps = @(
  { Start-BackgroundCheck; Say "start=$($S.Page) $($ui.Headline.Text) | $($ui.LastSync.Text)" },
  { Say "checked=$($S.Page) $($ui.Headline.Text) checking=$($S.Checking)"; $S.People = $null; [IO.File]::Delete((Join-Path $S.Store.Root 'contacts-view.cache')); Press $ui.PeopleBtn; Say "people=$($S.Page) [$($ui.PeopleEmpty.Text)] $($ui.PrimaryBtn.IsEnabled)"; Shot 'load-people' },
  { $win.UpdateLayout(); Say "filled=$($ui.PeopleList.Items.Count) $($ui.PrimaryBtn.IsEnabled)"; Press $ui.RestoreBtn; Say "restore=$($S.Page) $($ui.PrimaryBtn.Content) $($ui.RestoreItems.IsEnabled)" },
  { Say "compared=$($S.Page) $($ui.PrimaryBtn.Content) $($ui.RestoreItems.IsEnabled) $($ui.RestoreItems.Children.Count)"; Press $ui.RestoreBtn; Say "again=$($S.Page) $($ui.RestoreItems.Children.Count)"; Shot 'load-restore'; Press $ui.HomeBtn; Say "left=$($S.Page) $([bool]$S.Peek)" },
  { Say "stays=$($S.Page) $([bool]$S.Peek)"; $win.Close() })
$script:step = 0; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(200)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 60) { Say "TIMEOUT at step $script:step page $($S.Page)"; $drv.Stop(); $win.Close(); return }
  if ($S.Page -eq 'BusyPage' -or $S.Checking -or $S.Fresh -or $S.Peek) { return }
  $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $win.Close() } })
$drv.Start()
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots))
$pp = { param($n) Join-Path $PSScriptRoot $n }
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File (& $pp '..\ui\Contact-Sync.ps1') -AppDir $app -Engine (& $pp 'FakeSync.ps1') -RestoreEngine (& $pp 'FakeRestore.ps1') -PeopleEngine (& $pp 'FakePeople.ps1') -WatchEngine (& $pp 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }
Check ($t -match 'start=MainPage \S.* \| Checking Outlook') 'at the start the page is there at once, and Outlook is checked behind it'
Check ($t -match 'checked=MainPage (?!Looking)\S.* checking=False') 'then the result appears'
Check ($t -match 'people=PeoplePage \[Reading your contacts from Outlook\.\.\.\] False' -and $t -match 'filled=[1-9]\d* True') 'first look at Contacts: the page opens, then fills'
Check ($t -match 'restore=RestorePage Comparing\.\.\. False' -and $t -match 'compared=RestorePage Switch on what you want back True [1-9]') 'restore: the page opens, then fills'
Check ($t -match 'again=RestorePage [2-9]' -and $t -match 'stays=MainPage False') 'the last comparison shows while a new one is made, and leaving stops it'
if ($fail) { Write-Host $t; Write-Host $log }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
