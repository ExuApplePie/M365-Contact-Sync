<#  What was just accepted, linked, saved or added in Outlook is on the Contacts page. Real window, pretend Outlook that answers slowly.   .\tests\UpToDate.Tests.ps1 [-Shots <folder>]  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
function P($n, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @("$($n.Replace(' ', '.'))@h.example"); companyName = 'Harbour Legal'; jobTitle = 'Partner'; mobilePhone = ''; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
$w = New-World; [void](H-Add 'a' (P 'Ann Lee')); [void](H-Add 'a' (P 'Bob Ray')); Round $w *> $null
[void](H-Add 'a' (P 'New Person')); [void](H-Add 'a' (P 'Dana Cole')); [void](RunA $w -Live *> $null); [void](H-Add 'b' (P 'Dana Cole' @{ categories = @() }))
$app = Join-Path $w.dirA 'app'; [void](New-Item -ItemType Directory $app); $data = $w.sB.Root
[IO.File]::WriteAllText((Join-Path $data 'mailbox.json'), ($global:M['b'].items | ConvertTo-Json -Depth 8)); [IO.File]::WriteAllText((Join-Path $data 'auth.cache'), '{}')
[IO.File]::WriteAllText((Join-Path $app 'config.json'), (@{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json))
if (-not $Shots) { $Shots = $w.dirA }; $hook = Join-Path $w.dirA 'hook.ps1'; $out = Join-Path $w.dirA 'result.txt'
[IO.File]::WriteAllText($hook, @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.ShowInTaskbar = $false; $win.ShowActivated = $false
$live.Interval = [TimeSpan]::FromMilliseconds(200); function Get-AutoSync { $false }; function Show-Alert($a, $b) {}
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Shot([string]$n) { $win.UpdateLayout(); $r = $win.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$r.ActualWidth), ([int]$r.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32); $b.Render($r); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create("@SHOTS@\$n.png"); $e.Save($f); $f.Dispose() }
function Names { (@($ui.PeopleList.Items | ForEach-Object { "$($_.name)$(if ($_.shared) {'*'})" }) -join ',') }
function In-Data([string]$n) { Join-Path $S.Store.Root $n }
function Signal([int]$mine) { [IO.File]::WriteAllText((In-Data 'watch.json'), "{`"peer`":`"1`",`"mine`":$mine}") }
function Add-InOutlook([string]$n) { $f = In-Data 'mailbox.json'; $h = ConvertTo-Hashtable ([IO.File]::ReadAllText($f) | ConvertFrom-Json); $c = @{}; $one = @($h.Values)[0]; foreach ($k in $one.Keys) { $c[$k] = $one[$k] }; $c.displayName = $n; $c._id = "x$n"; $c._etag = "e$n"; $c._syncId = ''; $c.categories = @(); $c.emailAddresses = @("$($n.Replace(' ', '.'))@z.example"); $h[$c._id] = $c; [IO.File]::WriteAllText($f, ($h | ConvertTo-Json -Depth 8)) }
$global:asked = @(); $global:answer = $false; function Confirm-Box([string]$Text, [string]$Title, [string]$Yes = 'Yes', [string]$No = 'Cancel', [string]$Alt = '') { $global:asked += $Title; $global:answer }
$steps = @(
  { Press $ui.PeopleBtn; $global:until = { $S.People -and -not $S.Fresh } },
  { Say "before=$(Names)"; Press $ui.HomeBtn; Start-Check; $global:until = { $S.View -and $S.View.mode -eq 'dry-run' } },
  # linking: an answer is not yet a change, and the window says so
  { Say "first=$($ui.Headline.Text)"; $d = @($S.View.attention.duplicates)[0]; $S.Choices["dup:$($d.sid)"] = "same:$(@($d.candidates)[0].id)"; Update-Buttons; $S.View = $null; Press $ui.PrimaryBtn; $global:until = { $S.View } },
  { Say "answered=$($ui.Headline.Text) [$($ui.Sub.Text)] $($ui.PrimaryBtn.Tag)"; Shot 'uptodate-answer'; Press $ui.PeopleBtn; Say "leave=$($S.Page) asked=$($global:asked.Count) $($global:asked -join ',')"; Press $ui.HomeBtn; Press $ui.PeopleBtn; Say "again=$($S.Page) asked=$($global:asked.Count)"
    $global:until = { -not $S.Fresh } },
  { [IO.File]::WriteAllText((In-Data 'slow.txt'), ''); $S.LeftHash = ''; $global:answer = $true; Press $ui.HomeBtn; Press $ui.PeopleBtn; $global:until = { $S.View -and $S.View.applied } },
  # accepted and linked: there at once, while Outlook still answers
  { Press $ui.PeopleBtn; $win.UpdateLayout(); Say "accepted=$(Names) reading=$([bool]$S.Fresh) bar=$($ui.PeopleUpdating.Visibility)"; Shot 'uptodate-accepted'; $global:until = { -not $S.Fresh } },
  { Say "settled=$(Names) bar=$($ui.PeopleUpdating.Visibility)"; [IO.File]::Delete((In-Data 'slow.txt')); Signal 0; $global:until = { $S.SeenMine -eq '0' } },
  # added in Outlook while the page is open
  { Add-InOutlook 'Olga Outlook'; Signal 1; $global:until = { (Names) -match 'Olga' -and -not $S.Quiet -and -not $S.Want } },      # the pretend sync writes the pretend mailbox back: let it finish
  { Say "outlook=$(Names)"; Add-InOutlook 'Sven Scheduled'; $global:other = Start-Hidden $PeopleEngine '-List -Quiet'; $global:until = { (Names) -match 'Sven' } },      # another program read the mailbox, as the scheduled sync does
  { Say "elsewhere=$(Names)"; $ui.PeopleSearch.Text = 'zoe'; Show-Edit $null; $ui.FFirst.Text = 'Maria'; $ui.FLast.Text = 'Quist'; Press $ui.PrimaryBtn; $global:until = { $S.Page -eq 'PeoplePage' } },
  { Say "searched=$(Names) search=[$($ui.PeopleSearch.Text)] marked=$($ui.PeopleList.SelectedItem.name)"; Shot 'uptodate-saved'; $ui.PeopleFilter.SelectedIndex = 1; Show-Edit $null; $ui.FFirst.Text = 'Nora'; Press $ui.PrimaryBtn; $global:until = { $S.Page -eq 'PeoplePage' } },
  { Say "filtered=$(Names) filter=$($ui.PeopleFilter.SelectedItem) marked=$($ui.PeopleList.SelectedItem.name)"
    $ui.PeopleSearch.Text = 'maria'; Show-Edit @($ui.PeopleList.Items)[0]; $ui.FJob.Text = 'Judge'; Press $ui.PrimaryBtn; $global:until = { $S.Page -eq 'PeoplePage' } },
  { Say "kept=$(Names) search=[$($ui.PeopleSearch.Text)]"; $S.Send = $false; $S.Leave = $true; $win.Close() })
$script:step = 0; $global:until = $null; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(100)
$drv.add_Tick({ try {
  if ($S.Page -ne 'BusyPage' -and $global:until -and (& $global:until)) { $global:until = $null }
  elseif (((Get-Date) - $script:t0).TotalSeconds -gt 25) { Say "TIMEOUT step $script:step page $($S.Page) $(Names)"; $global:until = $null; if ($S.Page -eq 'BusyPage') { $drv.Stop(); $S.Leave = $true; $win.Close(); return } }      # say so and go on: the checks below show what was missing
  if ($S.Page -eq 'BusyPage' -or $global:until) { return }
  $i = $script:step; $script:step++; $script:t0 = Get-Date; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $S.Leave = $true; $win.Close() } })
$drv.Start()
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots))
$pp = { param($n) Join-Path $PSScriptRoot $n }
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File (& $pp '..\ui\Contact-Sync.ps1') -AppDir $app -Engine (& $pp 'FakeSync.ps1') -RestoreEngine (& $pp 'FakeRestore.ps1') -PeopleEngine (& $pp 'FakePeople.ps1') -WatchEngine (& $pp 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }
Check ($t -match 'before=Ann Lee\*,Bob Ray\*,Dana Cole\r') 'the list before'
Check ($t -match 'answered=One more step: \d+ changes to make \[Your answer is saved, but nothing has been changed yet.*\] apply') 'after an answer the window says that a step is left'
Check ($t -match 'leave=PeoplePage asked=1 Make the changes now\?' -and $t -match 'again=PeoplePage asked=1') 'leaving without that step is asked about, once'
Check ($t -match 'accepted=Ann Lee\*,Bob Ray\*,Dana Cole\*,New Person\* reading=True bar=Visible') 'accepted and linked contacts are listed at once, before Outlook is read again'
Check ($t -match 'settled=Ann Lee\*,Bob Ray\*,Dana Cole\*,New Person\* bar=Collapsed') 'and stay when it has been'
Check ($t -match 'outlook=.*Olga Outlook') 'added in Outlook: appears on the open page'
Check ($t -match 'elsewhere=.*Sven Scheduled') 'found by another program: appears on the open page'
Check ($t -match 'searched=.*Maria Quist.* search=\[\] marked=Maria Quist') 'a new contact is in sight although the search did not match it'
Check ($t -match 'filtered=.*Nora.* filter=All contacts marked=Nora') 'nor the filter'
Check ($t -match 'kept=Maria Quist search=\[maria\]') 'a search that still finds the contact stays'
Check ($t -notmatch 'TIMEOUT|HOOK ERROR') 'no step got stuck'
if ($fail) { Write-Host $t; Write-Host $log }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
