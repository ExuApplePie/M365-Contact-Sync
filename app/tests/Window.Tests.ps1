<#  Drives the real window: real engine, pretend Outlook. Opens off-screen.   .\tests\Window.Tests.ps1 [-Shots <folder for screenshots>]  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
$w = New-World; $off = @{ mobilePhone = '' }
function P($n, $e, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @($e); companyName = 'Harbour Legal'; jobTitle = 'Partner'; mobilePhone = ''; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }
$ed = H-Add 'a' (P 'Cara Stone' 'cara@harbour.example'); $cf = H-Add 'a' (P 'Dan Holt' 'dan@harbour.example'); $mi = H-Add 'a' (P 'Eve Marsh' 'eve@harbour.example'); $de = H-Add 'a' (P 'Finn Cole' 'finn@harbour.example'); Round $w *> $null
[void](H-Add 'a' (P 'Ann Lee' 'ann@harbour.example' @{ jobTitle = 'Counsel' })); [void](H-Add 'a' (P 'Robert Ray' 'ray@harbour.example')); [void](H-Add 'b' (P 'Bob Ray' 'ray@harbour.example')); [void](H-Add 'b' (P 'Gwen Park' 'gwen@harbour.example'))
H-Edit 'a' $ed @{ jobTitle = 'Senior Partner'; mobilePhone = '07700 900123' }; H-Edit 'a' $cf @{ jobTitle = 'Director' }; H-Edit 'b' (Find-By 'b' 'Dan Holt')['_id'] @{ jobTitle = 'Associate' }; H-Vanish 'b' (Find-By 'b' 'Eve Marsh')['_id']; H-Del 'a' $de; [void](RunA $w -Live *> $null)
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
function All-Buttons($e) { if ($e -is [Windows.Controls.Primitives.ButtonBase]) { $e } elseif ($e -is [Windows.Controls.Panel]) { foreach ($c in $e.Children) { All-Buttons $c } } elseif ($e -is [Windows.Controls.Border]) { All-Buttons $e.Child } }
function Answer([string]$like, $In = $ui.Body) { $b = @(All-Buttons $In | Where-Object { $_.Content.Text -like $like })[0]; if ($b) { Press $b; "yes" } else { "NO BUTTON" } }
function Toast { if ($ui.Toasts.Children.Count) { $ui.Toasts.Children[$ui.Toasts.Children.Count - 1].Children[1].Children[2].Text } else { 'none' } }
function Find-Part($e, $type) { if ($e -is $type) { return $e }; for ($i_ = 0; $i_ -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($e); $i_++) { $r_ = Find-Part ([Windows.Media.VisualTreeHelper]::GetChild($e, $i_)) $type; if ($r_) { return $r_ } } }
function Row-Part($name, $type) { $win.UpdateLayout(); $o = @($ui.PeopleList.ItemsSource | Where-Object { $_.name -eq $name })[0]; $ui.PeopleList.ScrollIntoView($o); $win.UpdateLayout(); Find-Part ($ui.PeopleList.ItemContainerGenerator.ContainerFromItem($o)) $type }
$global:keepEditing = $false; $global:onlyMine = $false
$steps = @(
  { Say "start=$($ui.Headline.Text)"; Shot '1-start'; Press $ui.PrimaryBtn },
  { Say "signin=$($S.Page) $($ui.Code.Text)"; Shot '2-signin'; $script:wait = 'MainPage' },
  { Say "questions=$(Get-Questions) changes=$(@($S.View.changes).Count) primary=$($ui.PrimaryBtn.Content) nav=$($ui.DeletesBtn.Content -replace '[^ -~]', '-')"; Shot '3-questions'; $ui.MainPage.ScrollToBottom(); Shot '4-changes'
    Say "a1=$(Answer 'Pat*Director')"; Say "a2=$(Answer 'Same person*')"; Say "after=$($ui.PrimaryBtn.Content)"; Press $ui.SettingsBtn; Press $ui.HomeBtn; Say "kept=$($ui.PrimaryBtn.Content)"; $ui.MainPage.ScrollToTop(); Shot '5-answered'; Press $ui.PrimaryBtn },
  { Say "followup=$(Get-Questions) $(Answer 'Pat*Robert Ray')"; Press $ui.PrimaryBtn },                 # linking the two leaves one question: which name?
  { Say "review=$(Get-Questions) $($ui.PrimaryBtn.Tag)"; Shot '6-review'; Press $ui.PrimaryBtn },
  { Say "done=$($S.View.applied) $($S.View.status) $($ui.Headline.Text) toast=$(Toast)"; Shot '7-done'; Press $ui.PrimaryBtn },
  { Say "again=$($ui.Headline.Text)"; Shot '8-uptodate'; Press $ui.DeletesBtn; Say "deletes=$($S.Page) $($ui.PrimaryBtn.Content) $($ui.PrimaryBtn.IsEnabled)"; Say "d1=$(Answer 'Put it back' $ui.DeletesBody) $(Answer 'Delete my copy too' $ui.DeletesBody) $($ui.PrimaryBtn.Content)"; Say "d2=$(Answer 'Keep it just*' $ui.DeletesBody) $($ui.PrimaryBtn.Content)"; Shot '18-deletes'
    [IO.File]::WriteAllText((Join-Path $S.Store.Root 'fail.txt'), ''); Press $ui.PrimaryBtn },
  { $d_ = Get-StoreJson $S.Store 'decisions.json'; Say "dfail=$($S.Page) $($S.DelChoices.Count) $(@($d_.Keys).Count) $(Toast)"; [IO.File]::Delete((Join-Path $S.Store.Root 'fail.txt')); Press $ui.PrimaryBtn },
  { Say "ddone=$($S.Page) $(Toast) nav=$($ui.DeletesBtn.Content) left=$(Get-PendingCount)"; Shot '19-deletes-done'; Press $ui.ActivityBtn; Say "logbtn=$($ui.PrimaryBtn.Visibility) $($ui.SecondaryBtn.Visibility)"; Say "activity=$($S.Page) $($ui.ActivityBody.Children[0].Child.Children[1].Children[0].Text) lines=$($ui.ActivityBody.Children[5].Child.Children.Count) history=$($ui.ActivityBody.Children[3].Child.Children.Count)"; Shot '23-activity'; Press $ui.PeopleBtn },
  { $win.UpdateLayout(); Say "people=$($ui.PeopleList.Items.Count) $($ui.PeopleCount.Text) $($ui.PrimaryBtn.Content) left=$([bool]([IO.File]::ReadAllText((Join-Path $S.Store.Root 'contacts-view.cache')) -match 'Ann|harbour'))"; $ui.PeopleSearch.Text = 'har finn'; $win.UpdateLayout(); Say "found=$($ui.PeopleList.Items.Count)"
    $k = Row-Part 'Finn Cole' ([Windows.Controls.CheckBox]); $k.IsChecked = $true; Press $k; $ui.PeopleSearch.Text = ''; Say "pending=$($ui.PrimaryBtn.Content)"; Shot '13-contacts'; Press $ui.PrimaryBtn },
  { Say "shared=$(Toast) $($ui.PeopleCount.Text)"; Press $ui.PrimaryBtn; Say "form=$($S.Page) $($ui.EditTitle.Text)"; $ui.FFirst.Text = 'Hana'; $ui.FLast.Text = 'Mori'; Say "name=$($ui.FName.Text)"; $ui.FEmail.Text = "hana@"; $ui.FShare.IsChecked = $true; Press $ui.PrimaryBtn; Say "bad=$($ui.EditError.Text)"; Shot '14-new'
    $ui.FEmail.Text = "hana@mori.example`r`nh.mori@home.example"; $ui.FMobile.Text = '07700 900888'; $ui.FCity.Text = 'Leeds'; $ui.FNotes.Text = "Line 1`r`nLine 2"; Press $ui.PrimaryBtn },
  { $win.UpdateLayout(); Say "added=$(Toast) $($S.Page)"; $ui.PeopleSearch.Text = '7700 900 888'; $win.UpdateLayout(); Say "byphone=$($ui.PeopleList.Items.Count)"; $ui.PeopleSearch.Text = ''; $win.UpdateLayout(); Press (Row-Part 'Ann Lee' ([Windows.Controls.Button])); Say "edit=$($ui.EditTitle.Text) $($ui.FJob.Text)"; $ui.FJob.Text = 'Judge'; $ui.EditPage.ScrollToBottom(); Shot '15-edit'
    $global:keepEditing = $true; Press $ui.HomeBtn; Say "stay=$($S.Page) $($ui.FJob.Text)"; Press $ui.PrimaryBtn },
  { $win.UpdateLayout(); Say "edited=$(Toast)"; Press (Row-Part 'Gwen Park' ([Windows.Controls.Button])); Press $ui.DeleteBtn },
  { $win.UpdateLayout(); Say "marked=$(Toast) $($S.People.Values | Where-Object { $_.going } | ForEach-Object { $_.name })"; Shot '16-marked'; Press (Row-Part 'Cara Stone' ([Windows.Controls.Button])); $global:onlyMine = $true; Press $ui.DeleteBtn },
  { Say "mine=$(Toast) $($ui.PeopleList.Items.Count)"; [IO.File]::WriteAllText((Join-Path $S.Store.Root 'run.lock'), [string]$PID); Press (Row-Part 'Ann Lee' ([Windows.Controls.Button])); $ui.FJob.Text = 'Lost?'; Press $ui.PrimaryBtn },
  { Say "failed=$($S.Page) $($ui.FJob.Text) $($ui.EditError.Text)"; [IO.File]::Delete((Join-Path $S.Store.Root 'run.lock')); $ui.FJob.Text = 'Judge'; Press $ui.RestoreBtn },
  { $c = $ui.RestoreItems.Children[0]; $c.IsChecked = $true; Press $c; Say "restore=$($ui.PrimaryBtn.Content)"; Shot '9-restore'; Press $ui.PrimaryBtn },
  { Say "restored=$($ui.Headline.Text)"; $f_ = Join-Path $S.Store.Root 'mailbox.json'; $h_ = ConvertTo-Hashtable ([IO.File]::ReadAllText($f_) | ConvertFrom-Json); foreach ($c_ in $h_.Values) { if ($c_.displayName -eq 'Hana Mori') { $c_.jobTitle = 'Umpire'; $c_._etag = 'W/new' } }; [IO.File]::WriteAllText($f_, ($h_ | ConvertTo-Json -Depth 8))
    $S.People = $null; Press $ui.PeopleBtn; $j_ = { @($S.People.Values | Where-Object { $_.name -eq 'Hana Mori' })[0].fields.jobTitle }; Say "cached=$($S.Page) [$(& $j_)] $($ui.PeopleCount.Text)" },
  { Say "refreshed=$($S.Page) $(@($ui.PeopleList.ItemsSource | Where-Object { $_.name -eq 'Hana Mori' })[0].fields.jobTitle) $($ui.PeopleCount.Text)"; Press $ui.HomeBtn; [IO.File]::WriteAllText((Join-Path $S.Store.Root 'fail.txt'), ''); Press $ui.PrimaryBtn },
  { Say "error=$($ui.Headline.Text) | $($ui.Sub.Text)"; Shot '10-error'; Show-Setup; Say "setup=$($ui.SMe.Text)"; $ui.SPeer.Text = 'b@f.com'; Press $ui.SaveBtn; Say "same=$($ui.SetupError.Text)"; Shot '11-settings'; $ui.SPeer.Text = 'pat.lee@f.com'; $ui.SSite.Text = 'https://x.sharepoint.com/sites/c'; Press $ui.SaveBtn; Say "saved=$(Toast)"; Show-Toast 'bad' 'This one stays.'; Press $ui.HomeBtn },
  { Shot '12-toasts'; $ui.Toasts.Children.Clear(); [void]$win.Dispatcher.BeginInvoke([Action]{ Say "no=$(Confirm-Box 'x' 'Second question')"; $win.Close() }) })
$script:step = 0; $script:wait = ''; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(300)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 75) { Say "TIMEOUT at step $script:step page $($S.Page)"; $drv.Stop(); $win.Close(); return }
  if ($S.Page -eq 'BusyPage' -or $S.Fresh) { return }; if ($script:step -eq 1 -and $S.Page -ne 'SignInPage') { return }; if ($script:step -gt 1 -and $S.Page -eq 'SignInPage') { return }
  $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $win.Close() } })
$drv.Start()
$dlg = New-Object Windows.Threading.DispatcherTimer; $dlg.Interval = [TimeSpan]::FromMilliseconds(200)      # its own timer: the other one stands still while a question is open
$dlg.add_Tick({ if ($S.Frame) { Say "dialog=$($ui.DialogTitle.Text) enabled=$($ui.Shell.IsEnabled)"; if ($ui.DialogTitle.Text -like 'Second*' -or $global:keepEditing) { $global:keepEditing = $false; Press $ui.DialogNo } elseif ($global:onlyMine) { Shot '17-delete'; $global:onlyMine = $false; Press $ui.DialogAlt } else { if ($ui.DialogTitle.Text -like 'First*') { Shot '6b-dialog' }; Press $ui.DialogYes } } }); $dlg.Start()
[IO.File]::WriteAllText((Join-Path $S.Store.Root 'control.json'), '{"enabled":true,"dryRun":true}')      # as on a new PC: the first real sync asks
'@.Replace('@OUT@', $out).Replace('@SHOTS@', $Shots))
[IO.File]::WriteAllText((Join-Path $data 'signin.txt'), '')
# the second person is called a@f.com in the files; the window only uses the address for the name it shows
$ui_ = Join-Path $PSScriptRoot '..\ui\Contact-Sync.ps1'
$log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File $ui_ -AppDir $app -Engine (Join-Path $PSScriptRoot 'FakeSync.ps1') -RestoreEngine (Join-Path $PSScriptRoot 'FakeRestore.ps1') -PeopleEngine (Join-Path $PSScriptRoot 'FakePeople.ps1') -WatchEngine (Join-Path $PSScriptRoot 'FakeWatch.ps1') -TestHook $hook 2>&1 | Out-String
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }
$box = ConvertTo-Hashtable ([IO.File]::ReadAllText((Join-Path $data 'mailbox.json')) | ConvertFrom-Json); function Box($n) { , @($box.Values | Where-Object { $_['displayName'] -eq $n }) }
Check ($t -match 'signin=SignInPage ABCD-1234') 'the sign-in code is shown'
Check ($t -match 'questions=2 .*nav=Deletes  -  2' -and $t -match 'after=Continue with 2 answers') 'questions are asked and answers collected'
Check ($t -match 'followup=1 yes' -and $t -match 'review=0 apply') 'the updated list is shown before anything is done'
Check ($t -match "done=True ok You're all set toast=6 changes made" -and $t -match 'again=Everything is up to date') 'changes are made, then everything is up to date'
Check ((Box 'Ann Lee').Count -eq 1 -and (Box 'Dan Holt')[0]['jobTitle'] -eq 'Director' -and (Box 'Eve Marsh').Count -eq 1) 'Outlook has the new, changed, chosen and restored contacts'
Check (-not (Box 'Bob Ray').Count -and (Box 'Robert Ray').Count -eq 1 -and (Box 'Finn Cole').Count -eq 1) 'same person linked, kept copy kept'
Check ($t -match 'kept=Continue with 2 answers') 'looking at another page does not lose the answers'
Check ($t -match 'deletes=DeletesPage Choose what to do False' -and $t -match 'd1=yes yes Delete 1, put back 1' -and $t -match 'd2=yes Keep 1, put back 1') 'deletes page: each one is a choice, and the button says what will happen'
Check ($t -match 'dfail=DeletesPage 2 0 Not done: No connection' -and $t -match 'ddone=DeletesPage Done: 2 decisions carried out.* nav=Deletes left=0' -and -not @((Box 'Finn Cole')[0]['_syncId'] | Where-Object { $_ }).Count) 'deletes page: a failure deletes nothing later on; trying again works'
Check ($t -match 'activity=ActivityPage Everything is working lines=[4-9] history=([2-9]|\d\d)') 'activity page: says that it works, which contacts changed and what ran'
Check ($t -match 'logbtn=Visible Collapsed') 'activity page: the log button is there, also after the deletes page hid its button'
Check ($t -match 'dialog=First sync on this PC enabled=False' -and $t -match 'dialog=Second question' -and $t -match 'no=False') 'the first real sync asks; Cancel means no'
Check ($t -match 'saved=Settings saved') 'saving is confirmed with a toast'
Check ($t -match 'restore=Put back 1 contact' -and $t -match 'restored=Contacts put back') 'restore page works'
Check ($t -match 'error=That did not work \| No connection' -and $t -match 'same=The two addresses are the same') 'errors and wrong settings are explained in plain words'
Check ($t -match 'people=7 7 contacts, 6 shared New contact left=False' -and $t -match 'found=1' -and $t -match 'byphone=1') 'contacts page: list, search by words and by phone number; the copy on disk is encrypted'
Check ($t -match 'cached=PeoplePage \[\] .*Checking Outlook' -and $t -match 'refreshed=PeoplePage Umpire \d+ contacts, \d+ shared\r?\n') 'contacts page: the saved list shows at once, then what changed in Outlook appears'
Check ($t -match 'pending=Save 1 change' -and $t -match 'shared=1 change saved' -and @((Box 'Finn Cole')[0]['categories']) -contains 'Shared') 'contacts page: a switch shares a contact after Save'
$ha = (Box 'Hana Mori')[0]; Check ($t -match 'name=Hana Mori' -and $t -match 'bad="hana@" does not look' -and $t -match 'added=Saved\. Not on the shared folder yet' -and @($ha['emailAddresses']).Count -eq 2 -and @($ha['categories']) -contains 'Shared') 'contacts page: a new contact, with a wrong address explained first'
Check ($t -match 'edit=Ann Lee Counsel' -and $t -match 'stay=EditPage Judge' -and $t -match 'edited=Saved' -and (Box 'Ann Lee')[0]['jobTitle'] -eq 'Judge') 'contacts page: an edit is saved, and leaving asks first'
Check ($t -match 'marked=Deleting it.* Gwen Park' -and @((Box 'Gwen Park')[0]['categories']) -contains 'Deleted' -and $t -match 'mine=Deleted' -and -not (Box 'Cara Stone').Count) 'contacts page: delete for both marks it, delete mine removes it'
Check ($t -match 'failed=EditPage Lost\? A sync is running') 'contacts page: when saving fails, what was typed is still there'
if ($fail) { Write-Host $t; Write-Host $log }
"$pass passed, $fail failed"; if ($fail) { exit 1 }
