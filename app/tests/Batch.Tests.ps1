<#  Many at once: bulk buttons for sharing, deletes and restoring, in the real window.   .\tests\Batch.Tests.ps1 [-Shots <folder>]  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
$w = New-World; $off = @{ mobilePhone = '' }
function P($n, $e, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @($e); companyName = 'Harbour Legal'; jobTitle = 'Partner'; mobilePhone = ''; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
$gone = @(1..12 | ForEach-Object { H-Add 'a' (P ('Old {0:00}' -f $_) "old$_@harbour.example") }); Round $w *> $null
foreach ($half in 0, 6) { foreach ($id in $gone[$half..($half + 5)]) { H-Del 'a' $id }; [void](RunA $w -Live *> $null) }      # in two goes: one run does not delete more than ten
foreach ($i in 1..25) { [void](H-Add 'b' (P ('Own {0:00}' -f $i) "own$i@home.example" @{ categories = @() })) }
[void](H-Add 'b' (P 'Own 99' 'own99@home.example' @{ categories = @(); _private = $true }))      # cannot be shared: the buttons must pass it by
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
$steps = @(
  { Say "v0=$($ui.VersionText.Text)"; Show-Version 'v999.0.0'; Say "v1=$($ui.VersionText.Text)"; Show-Version "v$Version"; Say "v2=$($ui.VersionText.Text)"; Show-Version 'junk'; Say "v3=$($ui.VersionText.Text) asked=$([bool]$S.Asked)"; Press $ui.PrimaryBtn },
  { $script:wait = 'x' },
  { Say "waiting=$(Get-PendingCount)"; Press $ui.DeletesBtn; $b = @(All-Buttons $ui.DeletesBody.Children[2]); Say "bulk=$(($b | ForEach-Object { $_.Content }) -join '/') find=$($ui.DeletesFindRow.Visibility)"; Press $b[1]; Say "allkeep=$(@($S.DelChoices.Values | Where-Object { $_ -eq 'keep' }).Count) $($ui.PrimaryBtn.Content)"; Press $b[0]; Shot 'b1-deletes'
    $ui.DeletesSearch.Text = 'old 1'; $findTimer.Stop(); Show-Deletes; $f = @(All-Buttons $ui.DeletesBody.Children[1]) + @(All-Buttons $ui.DeletesBody.Children[2]); Say "narrow=$(($f | Where-Object { $_.Content -is [string] } | ForEach-Object { $_.Content }) -join '/')"; Press @($f | Where-Object { $_.Content -like 'Choose keep*' })[0]
    Say "mixed=$(@($S.DelChoices.Values | Where-Object { $_ -eq 'approve' }).Count) $(@($S.DelChoices.Values | Where-Object { $_ -eq 'keep' }).Count)"; $ui.DeletesSearch.Text = 'old 05'; $findTimer.Stop(); Show-Deletes; Say "one=$((@(All-Buttons $ui.DeletesBody.Children[1]) + @(All-Buttons $ui.DeletesBody.Children[2]) | Where-Object { $_.Content -is [string] } | ForEach-Object { $_.Content }) -join '/')"; $ui.DeletesSearch.Text = 'zzz'; $findTimer.Stop(); Show-Deletes; Say "none=$((Words $ui.DeletesBody) -join ' ')"; $ui.DeletesSearch.Text = ''; $findTimer.Stop(); Show-Deletes
    $b = @(All-Buttons $ui.DeletesBody.Children[2]); Press $b[0]; $global:refuse = $true; Press $ui.PrimaryBtn; Say "refused=$($S.Page) $($S.DelChoices.Count)"; Press $ui.PrimaryBtn },
  { Say "deleted=$($S.Page) left=$(Get-PendingCount)"; Press $ui.PeopleBtn },
  { $win.UpdateLayout(); $ui.PeopleSearch.Text = 'own'; $win.UpdateLayout(); Say "buttons=$($ui.ShareAllBtn.Content)|$($ui.UnshareAllBtn.IsEnabled)"; Press $ui.ShareAllBtn; $win.UpdateLayout(); Say "all=$($S.Shares.Count) $($ui.PrimaryBtn.Content) box=$((Row-Part 'Own 01' ([Windows.Controls.CheckBox])).IsChecked)"; Shot 'b2-shared'
    Press $ui.UnshareAllBtn; $win.UpdateLayout(); Say "back=$($S.Shares.Count) box=$((Row-Part 'Own 01' ([Windows.Controls.CheckBox])).IsChecked)"
    $l = @($ui.PeopleList.Items); Set-ShareRange $l[2] $true $false; Set-ShareRange $l[13] $true $true; $win.UpdateLayout(); Say "range=$($S.Shares.Count) box=$((Row-Part 'Own 08' ([Windows.Controls.CheckBox])).IsChecked)"
    $ui.PeopleFilter.SelectedIndex = 2; $win.UpdateLayout(); Say "stay=$($ui.PeopleList.Items.Count)"; $ui.PeopleFilter.SelectedIndex = 0; $ui.PeopleSort.SelectedIndex = 1; $win.UpdateLayout(); Say "newest=$($ui.PeopleList.Items[0].name) $($ui.PeopleList.Items[1].name)"; $ui.PeopleSort.SelectedIndex = 0; $win.UpdateLayout(); Say "byname=$($ui.PeopleList.Items[0].name)"; $global:refuse = $true; Press $ui.PrimaryBtn; Say "unsaved=$($S.Page) $($S.Shares.Count)"; Press $ui.PrimaryBtn },
  { Say "saved=$($S.Page) $(Toast)"; Press $ui.RestoreBtn },
  { Say "restorebulk=$($ui.RestoreBulk.Visibility) $($ui.RestoreAllBtn.Content) n=$($ui.RestoreItems.Children.Count)"; Press $ui.RestoreAllBtn; Say "on=$($S.RestoreKeys.Count) $($ui.PrimaryBtn.Content)"; Shot 'b3-restore'; Press $ui.RestoreNoneBtn; Say "off=$($S.RestoreKeys.Count) $($ui.PrimaryBtn.IsEnabled)"
    Show-Restore ([pscustomobject]@{ backups = @(); backup = ''; items = @(1..650 | ForEach-Object { [pscustomobject]@{ key = "k$_"; name = "R $_"; kind = 'missing'; fields = @() } }) }); Press $ui.RestoreAllBtn; Say "page1=$($S.RestoreKeys.Count) $($ui.RestoreAllBtn.Content)"
    Press $ui.RestoreItems.Children[$ui.RestoreItems.Children.Count - 1]; Say "page2=$($S.RestoreKeys.Count) $($ui.RestoreAllBtn.Content)"; Press $ui.RestoreItems.Children[$ui.RestoreItems.Children.Count - 1]; Press $ui.RestoreAllBtn; Say "page3=$($S.RestoreKeys.Count) $($ui.RestoreItems.Children.Count) $($ui.RestoreAllBtn.Content)"
    $global:refuse = $true; Press $ui.PrimaryBtn; Say "rs=$($S.Page) $($S.RestoreKeys.Count)"
    $S.Pending = @{ deletes = @(); sent = @(); missing = @(1..12 | ForEach-Object { [pscustomobject]@{ sid = "m$_"; name = "M $_"; card = $null } }) }; $S.DelChoices.Clear(); Show-Deletes; $b = @(All-Buttons $ui.DeletesBody.Children[2]); Press $b[2]; Say "lost=$(($b | ForEach-Object { $_.Content }) -join '/') $(@($S.DelChoices.Values | Where-Object { $_ -eq 'unshare' }).Count)"; Say "label=$($ui.PrimaryBtn.Content)"; $global:refuse = $true; Press $ui.PrimaryBtn; $win.Close() })
$script:step = 0; $script:wait = ''; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(300)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 75) { Say "TIMEOUT at step $script:step page $($S.Page)"; $drv.Stop(); $win.Close(); return }
  if ($S.Page -eq 'BusyPage' -or $S.Fresh -or $S.Quiet -or ($S.Page -eq 'RestorePage' -and -not $ui.RestoreItems.Children.Count)) { return }; if ($script:step -eq 1 -and $S.Page -ne 'SignInPage') { return }; if ($script:step -gt 1 -and $S.Page -eq 'SignInPage') { return }
  $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $win.Close() } })
$drv.Start()
$dlg = New-Object Windows.Threading.DispatcherTimer; $dlg.Interval = [TimeSpan]::FromMilliseconds(200)      # its own timer: the other one stands still while a question is open
$global:refuse = $false
$dlg.add_Tick({ if ($S.Frame) { Say "dialog=$($ui.DialogTitle.Text) | $($ui.DialogText.Text -replace '\s+', ' ')"; if ($global:refuse) { $global:refuse = $false; Press $ui.DialogNo } else { Press $ui.DialogYes } } }); $dlg.Start()
[IO.File]::WriteAllText((Join-Path $S.Store.Root 'control.json'), '{"enabled":true,"dryRun":true}')      # as on a new PC: the first real sync asks
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots))
[IO.File]::WriteAllText((Join-Path $data 'signin.txt'), '')
# the second person is called a@f.com in the files; the window only uses the address for the name it shows
$ui_ = Join-Path $PSScriptRoot '..\ui\Contact-Sync.ps1'
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File $ui_ -AppDir $app -Engine (Join-Path $PSScriptRoot 'FakeSync.ps1') -RestoreEngine (Join-Path $PSScriptRoot 'FakeRestore.ps1') -PeopleEngine (Join-Path $PSScriptRoot 'FakePeople.ps1') -WatchEngine (Join-Path $PSScriptRoot 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }
$box = ConvertTo-Hashtable ([IO.File]::ReadAllText((Join-Path $data 'mailbox.json')) | ConvertFrom-Json); function Box($n) { , @($box.Values | Where-Object { $_['displayName'] -eq $n }) }
Check ($t -match 'waiting=12' -and $t -match 'bulk=Choose delete for all 12/Choose keep for all 12 find=Visible' -and $t -match 'allkeep=12') 'one press answers every waiting delete'
Check ($t -match 'narrow=Choose delete for the 4 found/Choose keep for the 4 found' -and $t -match 'mixed=8 4' -and $t -match 'none=.*Nothing found') 'search narrows what the buttons act on'
Check ($t -match 'dialog=Delete 12 contacts\?' -and $t -match 'refused=DeletesPage 12' -and $t -match 'deleted=\S+ left=0' -and -not @($box.Values | Where-Object { $_['displayName'] -like 'Old *' }).Count) 'many deletes are asked about once, then carried out'
Check ($t -match 'buttons=Share all 25 shown\|False' -and $t -match 'all=25 .* box=True' -and $t -notmatch 'all=26' -and $t -match 'back=0 box=False') 'share all shown, and back again'
Check ($t -match 'range=12 box=True' -and $t -match 'stay=26') 'shift+click sets a range; switched rows stay in the filtered list'
Check ($t -match 'dialog=Save 12 changes\? \| Share 12 contacts' -and $t -match 'unsaved=PeoplePage 12' -and $t -match 'saved=PeoplePage 12 changes saved' -and @($box.Values | Where-Object { $_['displayName'] -like 'Own *' -and @($_['categories']) -contains 'Shared' }).Count -eq 12) 'many shares are asked about once, then saved'
Check ($t -match 'restorebulk=Visible' -and $t -match 'off=0 False') 'restore: everything on or off at once'
Check ($t -match 'page1=300 Switch on the 300 listed' -and $t -match 'page2=300 Switch on the 600 listed' -and $t -match 'page3=650 650 Switch on all 650') 'restore: only what is listed can be switched on'
Check ($t -match 'lost=Put back all 12/I meant to delete all 12/Only Pat keeps all 12 12' -and $t -match 'dialog=Carry out 12 choices\? \| 12 contacts you removed will stay out') 'bulk answers for removed contacts are asked about too'
Check ($t -match 'label=Leave 12 to Pat') 'the button says what it will do'
Check ($t -match 'v0=Version \d+\.\d+\.\d+\s' -and $t -match 'v1=Version \S+ Update available: 999\.0\.0' -and $t -match 'v2=Version \S+, up to date' -and $t -match 'v3=Version \d+\.\d+\.\d+ asked=False') 'the version is shown, a newer release is pointed out, and tests do not ask GitHub'
Check ($t -match 'newest=Own 99 Own 25' -and $t -match 'byname=Own 01') 'contacts can be put newest first'
Check ($t -match 'one=Choose delete for the 1 found/Choose keep for the 1 found') 'a search that finds one counts one'
Check ($t -match 'dialog=Put back 650 contacts\?' -and $t -match 'rs=RestorePage 650') 'many restores are asked about first'
Check ($t -notmatch 'HOOK ERROR|TIMEOUT') 'no errors in the window'
if ($fail) { $t; $log }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
