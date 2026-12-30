<#  Somebody who presses anything, in any order: the real window, pretend Outlook. Also a contact with every field filled in.
    .\tests\Monkey.Tests.ps1 [-Seed 1] [-Actions 150]      a failure prints the seed and everything that was pressed  #>
param([int]$Seed = 1, [int]$Actions = 150, [string]$Shots)
. (Join-Path $PSScriptRoot 'PeerHarness.ps1')
$w = New-World
function P($n, $e, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @($e); companyName = 'Harbour Legal'; jobTitle = 'Partner'; mobilePhone = ''; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
$gone = @(1..4 | ForEach-Object { H-Add 'a' (P "Old $_" "old$_@harbour.example") }); [void](H-Add 'a' (P 'Kept One' 'kept@harbour.example')); Round $w *> $null
foreach ($id in $gone) { H-Del 'a' $id }; [void](RunA $w -Live *> $null)
foreach ($i in 1..8) { [void](H-Add 'b' (P "Own $i" "own$i@home.example" @{ categories = @('Golf') })) }
[void](H-Add 'b' (P 'Secret Sam' 'sam@home.example' @{ categories = @(); _private = $true }))
$app = Join-Path $w.dirA 'app & co'; [void](New-Item -ItemType Directory $app); $data = $w.sB.Root
[IO.File]::WriteAllText((Join-Path $data 'mailbox.json'), ($global:M['b'].items | ConvertTo-Json -Depth 8))
$cfg = Join-Path $app 'config.json'; [IO.File]::WriteAllText($cfg, (@{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json))
if (-not $Shots) { $Shots = Join-Path $w.dirA 'shots' }; [void](New-Item -ItemType Directory -Force $Shots)
$hook = Join-Path $w.dirA 'hook.ps1'; $out = Join-Path $w.dirA 'result.txt'
[IO.File]::WriteAllText($hook, @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.Top = 0; $win.ShowInTaskbar = $false; $win.ShowActivated = $false; $live.Stop()      # sending by itself has its own test (Live.Tests.ps1)
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
function Shot([string]$n) { $win.UpdateLayout(); $r = $win.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$r.ActualWidth), ([int]$r.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32); $b.Render($r); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create("@SHOTS@\$n.png"); $e.Save($f); $f.Dispose() }
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Words($e) { if ($e -is [Windows.Controls.TextBlock]) { $e.Text } elseif ($e -is [Windows.Controls.Panel]) { foreach ($c in $e.Children) { Words $c } } elseif ($e -is [Windows.Controls.Border]) { Words $e.Child } }
function All-Buttons($e) { if ($e -is [Windows.Controls.Primitives.ButtonBase]) { $e } elseif ($e -is [Windows.Controls.Panel]) { foreach ($c in $e.Children) { All-Buttons $c } } elseif ($e -is [Windows.Controls.Border]) { All-Buttons $e.Child } }
function Answer([string]$like, $In = $ui.Body) { $b = @(All-Buttons $In | Where-Object { $_.Content.Text -like $like })[0]; if ($b) { Press $b; "yes" } else { "NO BUTTON" } }
function Toast { if ($ui.Toasts.Children.Count) { $ui.Toasts.Children[$ui.Toasts.Children.Count - 1].Children[1].Children[2].Text } else { 'none' } }
function Find-Part($e, $type) { if ($e -is $type) { return $e }; for ($i_ = 0; $i_ -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($e); $i_++) { $r_ = Find-Part ([Windows.Media.VisualTreeHelper]::GetChild($e, $i_)) $type; if ($r_) { return $r_ } } }
function Row-Part($name, $type) { $win.UpdateLayout(); $o = @($ui.PeopleList.ItemsSource | Where-Object { $_.name -eq $name })[0]; $ui.PeopleList.ScrollIntoView($o); $win.UpdateLayout(); Find-Part ($ui.PeopleList.ItemContainerGenerator.ContainerFromItem($o)) $type }
$global:rnd = New-Object System.Random(@SEED@); $script:n = 0; $script:did = New-Object Collections.ArrayList; $script:had = $null; $script:may = $false; $script:pages = New-Object 'Collections.Generic.HashSet[string]'
function Box { ConvertTo-HashtableLocal ([IO.File]::ReadAllText((Join-Path $S.Store.Root 'mailbox.json')) | ConvertFrom-Json) }
function ConvertTo-HashtableLocal($o) { $h = @{}; foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = $p.Value }; $h }
function Pick($l) { $a = @($l); if ($a.Count) { $a[$global:rnd.Next($a.Count)] } }
$odd = '', '   ', 'Zo' + [char]0x00EB + ' ' + [char]0x4E2D + [char]0x6587, "O'Brien; `"Bob`" <b>&amp;", ('x' * 400), "two`r`nlines", 'a@b', 'Shared', 'Deleted', '{0} $env:USERNAME `whoami`', '+44 (0) 7700 900123'
$fields = 'FFirst', 'FLast', 'FName', 'FCompany', 'FJob', 'FDept', 'FMobile', 'FWeb', 'FWork', 'FHome', 'FStreet', 'FCity', 'FState', 'FPost', 'FCountry', 'FNotes'
function Do-Random {
  $script:n++; $on = { param($b) $b.IsVisible -and $b.IsEnabled }
  $what = $global:rnd.Next(20); $done = ''
  if ($S.Page -eq 'PeoplePage' -and $what -lt 9) {
    $win.UpdateLayout(); $p = Pick $ui.PeopleList.Items
    if ($p -and $what -lt 3) { $k = Row-Part $p.name ([Windows.Controls.CheckBox]); if ($k -and $k.IsEnabled) { $k.IsChecked = -not $k.IsChecked; Press $k; $done = "switch $($p.name)" } }
    elseif ($p -and $what -lt 6) { $b = Row-Part $p.name ([Windows.Controls.Button]); if ($b) { Press $b; $done = "open $($p.name)" } }
    elseif ($what -eq 6) { if (& $on $ui.ShareAllBtn) { Press $ui.ShareAllBtn; $done = 'share all' } }
    elseif ($what -eq 7) { if (& $on $ui.UnshareAllBtn) { Press $ui.UnshareAllBtn; $done = 'unshare all' } }
    else { $ui.PeopleSearch.Text = Pick @('', 'own', 'harbour', 'zzz', '7700', '.*', '['); $ui.PeopleFilter.SelectedIndex = $global:rnd.Next(3); $ui.PeopleSort.SelectedIndex = $global:rnd.Next(3); $done = 'search' }
  }
  elseif ($S.Page -eq 'EditPage' -and $what -lt 9) {
    if ($what -lt 6) { $f = Pick $fields; $ui[$f].Text = Pick $odd; $done = "type $f" } elseif ($what -eq 6) { $ui.FShare.IsChecked = -not $ui.FShare.IsChecked; $done = 'share box' } elseif (& $on $ui.DeleteBtn) { $script:may = $true; Press $ui.DeleteBtn; $done = 'DELETE button' }
  }
  elseif ($S.Page -eq 'DeletesPage' -and $what -lt 9) {
    if ($what -lt 7) { $b = Pick @(All-Buttons $ui.DeletesBody); if ($b) { Press $b; $done = "choose $(if ($b.Content -is [string]) { $b.Content } else { $b.Content.Text })" } } else { $ui.DeletesSearch.Text = Pick @('', 'old', 'zzz'); $done = 'search deletes' }
  }
  elseif ($S.Page -eq 'RestorePage' -and $what -lt 9) {
    $c = Pick @($ui.RestoreItems.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] }); if ($c -and $what -lt 6) { $c.IsChecked = -not $c.IsChecked; Press $c; $done = 'restore tick' } elseif (& $on $ui.RestoreAllBtn) { Press $ui.RestoreAllBtn; $done = 'restore all' }
  }
  if (-not $done) {
    $name = Pick @('HomeBtn', 'PeopleBtn', 'PeopleBtn', 'DeletesBtn', 'RestoreBtn', 'ActivityBtn', 'SettingsBtn', 'PrimaryBtn', 'PrimaryBtn', 'PrimaryBtn', 'SecondaryBtn', 'CancelSetupBtn', 'SendNowBtn'); $b = $ui[$name]
    if (-not (& $on $b)) { return }
    if ($name -eq 'PrimaryBtn' -and $b.Tag -in 'deletes', 'restore') { $script:may = $true }
    $done = "$name[$($b.Tag)] $($b.Content)"; Press $b; if (-not $global:rnd.Next(8) -and $S.Page -ne 'BusyPage' -and (& $on $b)) { Press $b; $done += ' twice' }
  }
  if ($done) { [void]$script:did.Add($done) }
}
$steps = @(
  { Press $ui.PrimaryBtn },
  { $script:wait = 'x' },
  { Press $ui.PeopleBtn },
  { Press $ui.PrimaryBtn; $all = @{ FFirst = 'Ivy'; FLast = 'Quinn'; FCompany = 'Quay & Co'; FJob = 'Clerk'; FDept = 'Tax'; FMobile = '07700 900001'; FWeb = 'https://quay.example'; FWork = "0113 496 0000`r`n0113 496 0001"; FHome = '0114 496 0000'; FStreet = '1 Quay Road'; FCity = 'Leeds'; FState = 'West Yorkshire'; FPost = 'LS1 1AA'; FCountry = 'UK'; FNotes = "a`r`nb"; FEmail = 'ivy@quay.example' }; foreach ($k in $all.Keys) { $ui[$k].Text = $all[$k] }; Press $ui.PrimaryBtn },
  { $x = @((Box).Values | Where-Object { $_.displayName -eq 'Ivy Quinn' })[0]; $a_ = $x.businessAddress | ConvertFrom-Json; Say "every=$($x.givenName)|$($x.surname)|$($x.companyName)|$($x.jobTitle)|$($x.department)|$($x.mobilePhone)|$($x.businessHomePage)|$(@($x.businessPhones).Count)|$(@($x.homePhones)[0])|$($a_.street)|$($a_.city)|$($a_.state)|$($a_.postalCode)|$($a_.countryOrRegion)|$($x.personalNotes -replace '\s+', '+')|$(@($x.emailAddresses) -join ',')" }
)
$script:step = 0; $script:wait = ''; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(120)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 420) { Say "TIMEOUT at action $script:n page $($S.Page) step $script:step"; $drv.Stop(); $win.Close(); return }
  if ($S.Frame) { return }
  if ($S.Page -eq 'BusyPage' -or $S.Fresh -or $S.Quiet) { return }
  if ($script:step -lt $steps.Count) { if ($script:step -eq 1 -and $S.Page -ne 'SignInPage') { return }; if ($script:step -gt 1 -and $S.Page -eq 'SignInPage') { return }; $i = $script:step; $script:step++; . $steps[$i]; return }
  if ($S.Page -eq 'SignInPage') { return }
  $have = @((Box).Keys)
  if ($script:had -ne $null -and -not $script:may) { $lost = @($script:had | Where-Object { $have -notcontains $_ }); if ($lost.Count) { Say "LOST contacts without anybody asking: $($lost -join ',') after $($script:did[$script:did.Count - 1])"; $drv.Stop(); $global:closing = $true; $win.Close(); return } }
  $script:had = $have; $script:may = $false; [void]$script:pages.Add($S.Page)      # an allowance covers one press only
  if ($ui.Headline.IsVisible -and $ui.Headline.Text -eq 'Something went wrong') { Say "BROKE: $($ui.Sub.Text)"; $drv.Stop(); $win.Close(); return }
  if ($script:n -ge @ACTIONS@) { Say "done=$script:n pressed=$($script:did.Count) pages=$($script:pages -join ',')"; $drv.Stop(); $global:closing = $true; $win.Close(); return }
  Do-Random
} catch { Say "HOOK ERROR action $script:n $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $global:closing = $true; $win.Close() } })
$drv.Start()
$dlg = New-Object Windows.Threading.DispatcherTimer; $dlg.Interval = [TimeSpan]::FromMilliseconds(100)
$dlg.add_Tick({ if ($S.Frame) { $b = if ($global:closing) { $ui.DialogYes } elseif ($script:step -le $steps.Count -and $script:n -eq 0) { $ui.DialogYes } else { Pick @($ui.DialogYes, $ui.DialogNo, $(if ($ui.DialogAlt.IsVisible) { $ui.DialogAlt } else { $ui.DialogNo })) }; [void]$script:did.Add("dialog '$($ui.DialogTitle.Text)' -> $($b.Content)"); if ($b -ne $ui.DialogNo -and $ui.DialogTitle.Text -match 'Delete|Put back|delete') { $script:may = $true }; Press $b } }); $dlg.Start()
$win.add_Closed({ Say "pressed: $($script:did -join ' ; ')" })
[IO.File]::WriteAllText((Join-Path $S.Store.Root 'control.json'), '{"enabled":true,"dryRun":true}')
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots).Replace('@SEED@', [string]$Seed).Replace('@ACTIONS@', [string]$Actions))
[IO.File]::WriteAllText((Join-Path $data 'signin.txt'), '')
# the second person is called a@f.com in the files; the window only uses the address for the name it shows
$ui_ = Join-Path $PSScriptRoot '..\ui\Contact-Sync.ps1'
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File $ui_ -AppDir $app -Engine (Join-Path $PSScriptRoot 'FakeSync.ps1') -RestoreEngine (Join-Path $PSScriptRoot 'FakeRestore.ps1') -PeopleEngine (Join-Path $PSScriptRoot 'FakePeople.ps1') -WatchEngine (Join-Path $PSScriptRoot 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }
$box = ConvertTo-Hashtable ([IO.File]::ReadAllText((Join-Path $data 'mailbox.json')) | ConvertFrom-Json); function Box($n) { , @($box.Values | Where-Object { $_['displayName'] -eq $n }) }
Check ($t -match 'every=Ivy\|Quinn\|Quay & Co\|Clerk\|Tax\|07700 900001\|https://quay.example\|2\|0114 496 0000\|1 Quay Road\|Leeds\|West Yorkshire\|LS1 1AA\|UK\|a\+b\|ivy@quay\.example') 'every field of a new contact reaches Outlook'
Check ($t -match "done=$Actions pressed=(\d+) pages=(\S+)" -and [int]$Matches[1] -ge $Actions / 2 -and @($Matches[2] -split ',').Count -ge 5) 'the window survives, and really was used: many presses on many pages'
Check ($t -notmatch 'HOOK ERROR|TIMEOUT|LOST contacts|BROKE') 'no error, and no contact disappears unasked'
Check (-not $log.Trim()) 'nothing printed as an error' $log
$box = ConvertTo-Hashtable ([IO.File]::ReadAllText((Join-Path $data 'mailbox.json')) | ConvertFrom-Json); $sam = @($box.Values | Where-Object { $_['_private'] })
Check (($sam.Count -eq 1 -and -not (@($sam[0]['categories']) -contains 'Shared')) -or (-not $sam.Count -and $t -match 'open Secret Sam')) 'a Private contact is never shared'
if ($fail) { "seed $Seed"; $t; $log }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
