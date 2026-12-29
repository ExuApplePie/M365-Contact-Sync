<#  The window with several colleagues: real engine, pretend Outlook. Opens off-screen.   .\tests\GroupWindow.Tests.ps1 [-Shots <folder for screenshots>]  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'GroupHarness.ps1')
$g = New-GroupWorld 4; $Hold = @{ TakeDeletes = $false }; $id = @{}
foreach ($n in 'Ann Lee', 'Dan Holt', 'Finn Cole', 'Eve Marsh') { $id[$n] = H-Add 'a' (Ann @{ displayName = $n; emailAddresses = @("$($n.Split(' ')[0].ToLower())@harbour.example"); mobilePhone = '' }) }; GRound $g 2 $Hold
H-Edit 'a' $id['Dan Holt'] @{ jobTitle = 'Director' }; H-Edit 'c' (Find-By 'c' 'Dan Holt')['_id'] @{ jobTitle = 'Counsel' }; H-Edit 'b' (Find-By 'b' 'Dan Holt')['_id'] @{ jobTitle = 'Associate' }; H-Edit 'c' (Find-By 'c' 'Ann Lee')['_id'] @{ department = 'Tax' }; H-Del 'c' (Find-By 'c' 'Finn Cole')['_id']; H-Vanish 'b' (Find-By 'b' 'Eve Marsh')['_id']
foreach ($k in 'a', 'c') { [void](Sync $g $k $Hold) }; $app = Join-Path $g.dir 'app'; $data = $g.s['b'].Root; [void](New-Item -ItemType Directory $app); if (-not $Shots) { $Shots = Join-Path $g.dir 'shots' }; [void](New-Item -ItemType Directory -Force $Shots)
[IO.File]::WriteAllText((Join-Path $data 'mailbox.json'), ($global:M['b'].items | ConvertTo-Json -Depth 8)); [IO.File]::WriteAllLines((Join-Path $data 'peers.txt'), [string[]]@('a@f.com', 'c@f.com', 'd@f.com')); [IO.File]::Delete((Join-Path $data 'reports\preview.json'))
$cfg = Join-Path $app 'config.json'; [IO.File]::WriteAllText($cfg, (@{ me = 'b@f.com'; peers = @('a@f.com', 'c@f.com', 'd@f.com'); exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json)); $hook = Join-Path $g.dir 'hook.ps1'; $out = Join-Path $g.dir 'result.txt'
[IO.File]::WriteAllText($hook, @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.Top = 0; $win.ShowInTaskbar = $false; $win.ShowActivated = $false; $live.Stop()
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
function Shot([string]$n) { $win.UpdateLayout(); $r = $win.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$r.ActualWidth), ([int]$r.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32); $b.Render($r); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create("@SHOTS@\$n.png"); $e.Save($f); $f.Dispose() }
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Words($e) { if ($e -is [Windows.Controls.TextBlock]) { $e.Text } elseif ($e -is [Windows.Controls.Panel]) { foreach ($c in $e.Children) { Words $c } } elseif ($e -is [Windows.Controls.Border]) { Words $e.Child } elseif ($e -is [Windows.Controls.ContentControl]) { Words $e.Content } }
function All-Buttons($e) { if ($e -is [Windows.Controls.Primitives.ButtonBase]) { $e } elseif ($e -is [Windows.Controls.Panel]) { foreach ($c in $e.Children) { All-Buttons $c } } elseif ($e -is [Windows.Controls.Border]) { All-Buttons $e.Child } }
function Answer([string]$like, $In) { $b = @(All-Buttons $In | Where-Object { $_.Content.Text -like $like })[0]; if ($b) { Press $b; 'yes' } else { 'NO BUTTON' } }
$steps = @(
  { Press $ui.PrimaryBtn },
  { Say "who=$($ui.Who.Text) | $($ui.LastSync.Text)"; Say "main=$((Words $ui.Body) -join ' / ')"; Shot 'g1-questions'; Say "answer=$(Answer 'C*s: Counsel' $ui.Body)"; Press $ui.PrimaryBtn },
  { Say "review=$(Get-Questions) $($ui.PrimaryBtn.Tag)"; Press $ui.PrimaryBtn },
  { Say "done=$($S.View.status) $($S.View.applied) $($ui.Headline.Text) | $($ui.Sub.Text)"; Press $ui.DeletesBtn; Say "deletes=$((Words $ui.DeletesBody) -join ' / ')"; Shot 'g2-deletes'; Press $ui.ActivityBtn; Say "activity=$((Words $ui.ActivityBody) -join ' / ')"; Shot 'g3-activity'
    Show-Setup; Say "setup=$($ui.SPeer.Text -replace '\s+', ',')"; Shot 'g4-settings'; $ui.SSite.Text = 'https://x.sharepoint.com/sites/c'; $ui.SPeer.Text = "a@f.com, c@f.com; d@f.com`r`ne@f.com x@f.com"; Press $ui.SaveBtn; Say "five=$($ui.SetupError.Text)"
    $ui.SPeer.Text = "sam.poe@f.com`r`nB@f.com`r`nsam.ray@f.com`r`nkim@f.com"; Press $ui.SaveBtn; Say "saved=$($S.Peers -join ',') | $($ui.Who.Text)"; $win.Close() })
$script:step = 0; $script:t0 = Get-Date; $drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(300)
$drv.add_Tick({ try { if (((Get-Date) - $script:t0).TotalSeconds -gt 60) { Say "TIMEOUT at step $script:step"; $drv.Stop(); $win.Close(); return }; if ($S.Page -eq 'BusyPage' -or $S.Fresh) { return }; $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $win.Close() } }); $drv.Start()
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots))
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot '..\ui\Contact-Sync.ps1') -AppDir $app -Engine (Join-Path $PSScriptRoot 'FakeSync.ps1') -RestoreEngine (Join-Path $PSScriptRoot 'FakeRestore.ps1') -PeopleEngine (Join-Path $PSScriptRoot 'FakePeople.ps1') -WatchEngine (Join-Path $PSScriptRoot 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }; $box = ConvertTo-Hashtable ([IO.File]::ReadAllText((Join-Path $data 'mailbox.json')) | ConvertFrom-Json); $job = { param($n) @($box.Values | Where-Object { $_['displayName'] -eq $n })[0] }
Check ($t -match 'who=You, A, C and D \| ') 'the header names everybody'
Check ($t -match "main=.*Not everybody has the same here.*Mine: Associate.*A's: Director.*C's: Counsel") 'a conflict shows every value and who it is from'
Check ($t -match 'answer=yes' -and (& $job 'Dan Holt')['jobTitle'] -eq 'Counsel') 'the chosen value is taken'; Check ((& $job 'Ann Lee')['department'] -eq 'Tax') 'edits come in with it'
Check ($t -match 'deletes=.*Finn Cole.*Deleted by C\. Waiting since.*Eve Marsh.*Only the others keep it') 'the Deletes page says who deleted it'
Check ($t -match 'activity=.*A.s file updated.*C.s file updated.*D.s file updated') 'the Activity page lists everybody'
Check ($t -match 'setup=a@f\.com,c@f\.com,d@f\.com' -and $t -match 'five=You can sync with at most four') 'Settings: one address per line, four at most'
Check ($t -match 'saved=sam\.poe@f\.com,sam\.ray@f\.com,kim@f\.com \| You, Sam Poe, Sam Ray and Kim') 'Settings: my own address is left out of the list; two people called Sam are told apart'
Check ($t -and $t -notmatch 'ERROR|TIMEOUT|NO BUTTON' -and -not $log.Trim()) 'no errors' "$log"; if ($fail) { $t }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
