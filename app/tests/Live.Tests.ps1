<#  The open window sends saves by itself and notices what the colleague sends. Real window, real engine, pretend Outlook.   .\tests\Live.Tests.ps1  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
function P($n, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @("$($n.Replace(' ', '.'))@h.example"); companyName = 'Harbour Legal'; jobTitle = 'Partner'; mobilePhone = ''; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
$w = New-World; $ann = H-Add 'a' (P 'Ann Lee'); $bob = H-Add 'a' (P 'Bob Ray'); $cy = H-Add 'a' (P 'Cy Fox'); Round $w *> $null
# what the colleague does at each stage is worked out beforehand by the test process while the window runs: it waits for "go" files
$app = Join-Path $w.dirA 'app'; [void](New-Item -ItemType Directory $app); $data = $w.sB.Root; $box = Join-Path $data 'mailbox.json'
[IO.File]::WriteAllText($box, ($global:M['b'].items | ConvertTo-Json -Depth 8)); [IO.File]::WriteAllText((Join-Path $app 'config.json'), (@{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json))
if (-not $Shots) { $Shots = $w.dirA }; $hook = Join-Path $w.dirA 'hook.ps1'; $out = Join-Path $w.dirA 'result.txt'; $go = Join-Path $w.dirA 'go'
[IO.File]::WriteAllText($hook, @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.ShowInTaskbar = $false; $win.ShowActivated = $false; $live.Interval = [TimeSpan]::FromMilliseconds(200)
$global:auto = $false; function Get-AutoSync { $global:auto }; $WatchWait = 0.2; function Show-Alert($a, $b) { Say "alert=$b" }
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Toasts { (@($ui.Toasts.Children | ForEach-Object { $_.Children[1].Children[2].Text }) -join ' / ') }
function Shot([string]$n) { $win.UpdateLayout(); $r = $win.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$r.ActualWidth), ([int]$r.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32); $b.Render($r); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create("@SHOTS@\$n.png"); $e.Save($f); $f.Dispose() }
function Signal([int]$n) { [IO.File]::WriteAllText((Join-Path $S.Store.Root 'watch.json'), "{`"peer`":`"$n`",`"mine`":0}") }
function Colleague([string]$What) { [IO.File]::WriteAllText('@GO@', $What); $t_ = Get-Date; while ([IO.File]::Exists('@GO@') -and ((Get-Date) - $t_).TotalSeconds -lt 15) { Start-Sleep -Milliseconds 50 } }
function Edit-Job([string]$Name, [string]$Job) { Show-Edit (@($S.People.Values | Where-Object { $_.name -eq $Name })[0]); $ui.FJob.Text = $Job; Press $ui.PrimaryBtn }
$steps = @(
  { Press $ui.PrimaryBtn },
  { Say "first=$($ui.Headline.Text) hint=$($ui.AutoHint.Text)"; Signal 1; Press $ui.PeopleBtn },
  { Edit-Job 'Ann Lee' 'Judge' },
  { Say "saved=$(Toasts)"; Say "sending=$($ui.SendBar.Visibility) $($ui.SendTitle.Text) full=$($ui.SendProgress.Value -ge 100)"; $global:until = { (Toasts) -match 'Sent to' } },
  { Say "sent=$(Toasts) page=$($S.Page)"; Say "donebar=$($ui.SendTitle.Text) $($ui.SendProgress.Value)"; Shot '20-sent'; Colleague 'edit'; Signal 2; $global:until = { $S.New } },
  { Say "new=$($ui.HomeBtn.Content) $(Toasts) page=$($S.Page)"; Shot '21-new'; Press $ui.HomeBtn; Say "list=$($ui.Headline.Text) $($ui.PrimaryBtn.Tag) $($ui.HomeBtn.Content)"
    $global:auto = $true; Update-Header; Press $ui.PeopleBtn; Signal 3; $global:until = { (Toasts) -match 'updated from' } },
  { Say "auto=$(Toasts) old=$($S.PeopleOld)"; Colleague 'delete'; Signal 4; $global:until = { Get-PendingCount } },
  { Say "held=$($S.QuietMode) $(Toasts)"; Press $ui.HomeBtn; Say "heldlist=$($ui.Body.Children[0].Child.Children[1].Children[0].Text)"; Shot '22-held'; Press $ui.PeopleBtn; [IO.File]::WriteAllText((Join-Path $S.Store.Root 'watch-die.txt'), ''); $global:until = { [IO.File]::ReadAllText((Join-Path $S.Store.Root 'watch-starts.txt')).Length -ge 2 } },
  { Say "watcher=$(-not $S.Watch.HasExited)" },
  { Signal 5; $global:until = { $S.Quiet } },
  { Edit-Job 'Ann Lee' 'Chair'; Say "queued=$([bool]$S.Queue) $($S.Page)" },
  { Say "afterqueue=$($S.Page) $($ui.EditError.Text)$(Toasts)"; $global:until = { (Toasts) -match 'Sent to' } },
  { [IO.File]::WriteAllText((Join-Path $S.Store.Root 'fail.txt'), ''); Edit-Job 'Ann Lee' 'Duke' }, { $global:until = { (Toasts) -match 'not sent' } },
  { $ui.Toasts.Children.Clear(); [IO.File]::Delete((Join-Path $S.Store.Root 'fail.txt')); Say "waits=$($S.NotBefore -gt (Get-Date).AddSeconds(5))"; Set-StoreJson $S.Store 'watch-beat.json' @{ at = (Get-Date).ToUniversalTime().AddSeconds(1).ToString('o'); ok = $true }; $global:until = { (Toasts) -match 'Sent to' } },
  { Say "back=$(Toasts) unsent=$(Test-Path (Join-Path $S.Store.Root 'unsent.txt'))"; [IO.File]::WriteAllText((Join-Path $S.Store.Root 'fail.txt'), ''); Edit-Job 'Ann Lee' 'Lord' }, { $global:until = { (Toasts) -match 'not sent' } },
  { Say "offline=$(Toasts) again=$($S.Send)"; Say "bar=$($ui.SendBar.Visibility) $($ui.SendTitle.Text) $($ui.SendProgress.Value) $($ui.SendNowBtn.Content)"; Shot '23-unsent'; [IO.File]::Delete((Join-Path $S.Store.Root 'fail.txt')); $win.Close(); $global:until = { $S.Frame } },
  { Say "ask=$($ui.DialogTitle.Text)"; Press $ui.DialogYes })      # closing sends what is left
$script:step = 0; $global:until = $null; $script:t0 = $script:ts = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(150)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 70) { Say "TIMEOUT step $script:step page $($S.Page) quiet=$($S.QuietMode) want=$($S.Want) look=$($S.Look) $(Toasts) $($Error[0])"; $drv.Stop(); $win.Close(); return }
  if ($S.Page -eq 'BusyPage') { return }; if ($global:until -and -not (& $global:until)) { return }; $global:until = $null
  $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $win.Close() } })
$drv.Start()
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots).Replace('@GO@', $go))
$pp = { param($n) Join-Path $PSScriptRoot $n }
$p = Start-Process powershell.exe -PassThru -WindowStyle Hidden -RedirectStandardError (Join-Path $w.dirA 'err.txt') -ArgumentList "-STA -NoProfile -ExecutionPolicy Bypass -File `"$(& $pp '..\ui\Contact-Sync.ps1')`" -AppDir `"$app`" -Engine `"$(& $pp 'FakeSync.ps1')`" -RestoreEngine `"$(& $pp 'FakeRestore.ps1')`" -PeopleEngine `"$(& $pp 'FakePeople.ps1')`" -WatchEngine `"$(& $pp 'FakeWatch.ps1')`" -TestHook `"$hook`""
$t0 = Get-Date; $annAtA = ''
while (-not $p.HasExited -and ((Get-Date) - $t0).TotalSeconds -lt 90) {
  if ([IO.File]::Exists($go)) { Start-Sleep -Milliseconds 60; $what = [IO.File]::ReadAllText($go); [void](RunA $w -Live *> $null)
    if ($what -eq 'edit') { $annAtA = (Find-By 'a' 'Ann Lee')['jobTitle']; H-Edit 'a' $bob @{ jobTitle = 'Clerk' } } else { H-Del 'a' $cy }; [void](RunA $w -Live *> $null); [IO.File]::Delete($go) }
  Start-Sleep -Milliseconds 50
}
Start-Sleep 4; [void](RunA $w -Live *> $null); $last = (Find-By 'a' 'Ann Lee')['jobTitle']      # the send that was started while closing needs a moment
$t = [IO.File]::ReadAllText($out); $j = ConvertTo-Hashtable ([IO.File]::ReadAllText($box) | ConvertFrom-Json); function Box($n) { @($j.Values | Where-Object { $_['displayName'] -eq $n })[0] }
Check ($t -match 'saved=Saved\. Not on the shared folder yet' -and $t -match 'sent=.*Sent to the shared folder\. Pat gets it.*page=PeoplePage' -and $annAtA -eq 'Judge') 'a save is sent by itself, and the colleague has it at their next sync' $annAtA
Check ($t -match 'new=Sync.*There are changes to look at\. Press Sync\. page=PeoplePage' -and $t -match 'list=1 change to look at apply Sync') 'automatic sync off: the window only says that there is something to look at'
Check ($t -match 'auto=.*1 contact updated from Pat old=True' -and (Box 'Bob Ray')['jobTitle'] -eq 'Clerk') 'automatic sync on: a small update comes in by itself'
Check ($t -match 'heldlist=1 delete needs your decision' -and $t -match 'alert=Pat deleted 1 contact\. Your copy stays' -and (Box 'Cy Fox')) 'automatic sync on: a delete by the colleague waits and is shown'
Check ($t -match 'queued=True BusyPage' -and $t -match 'afterqueue=PeoplePage .*Saved' -and $t -notmatch 'A sync is running') 'saving while a quiet sync runs just waits for it'
Check ($t -match 'sending=Visible Sending your changes to the shared folder\.\.\. full=False' -and $t -match 'donebar=Your changes are on the shared folder 100') 'the bar stays unfinished until the upload is done, then says so'
Check ($t -match 'bar=Visible Not on the shared folder yet 10 Try now' -and $t -match 'ask=Close before it is sent\?') 'sending failed: the bar stays unfinished, and closing asks first'
Check ($t -match 'watcher=True') 'the background watcher is started again when it stops'
Check ($t -match 'waits=True' -and $t -match 'back=.*Sent to the shared folder.* unsent=True') 'the connection is back: what could not be sent goes out at once'
Check ($t -match 'offline=.*not sent to Pat yet.* again=True' -and $last -eq 'Lord') 'sending failed: the person is told, and it still goes out later' $last
if ($fail) { Write-Host $t; Write-Host ([IO.File]::ReadAllText((Join-Path $w.dirA 'err.txt'))) }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
