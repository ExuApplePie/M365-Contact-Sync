<# The Contact Sync window. It shows what a sync would do, lets a person approve it, and asks for the decisions only a person can make.
   It never touches Outlook itself: every check and every change is a separate run of Sync-Contacts.ps1 (Restore-Contacts.ps1 for restores,
   Manage-Contacts.ps1 for the Contacts page). #>
param([string]$AppDir, [string]$Engine, [string]$RestoreEngine, [string]$PeopleEngine, [string]$WatchEngine, [string]$TestHook)      # the last five are for the tests
$ErrorActionPreference = 'Stop'
# The window has no console, so an error that ends it has to be said in a message box: otherwise a double-click just does nothing.
trap {
  $m_ = [string]$_.Exception.Message; $log_ = ''
  try { $d_ = if ($S -and $S.Store) { $S.Store.Root } elseif ($env:CONTACTSYNC_HOME) { $env:CONTACTSYNC_HOME } else { Join-Path $env:LOCALAPPDATA 'ContactSync' }; [void][IO.Directory]::CreateDirectory($d_); $log_ = Join-Path $d_ 'errors.log'; [IO.File]::AppendAllText($log_, "$((Get-Date).ToString('s'))  window stopped  $m_  (line $($_.InvocationInfo.ScriptLineNumber))`r`n") } catch { $log_ = '' }
  if (-not $TestHook) { try { Add-Type -AssemblyName System.Windows.Forms; [void][Windows.Forms.MessageBox]::Show("Contact Sync had to stop.`n`n$m_`n`nYour contacts in Outlook are safe. Please open Contact Sync again.$(if ($log_) { "`n`nDetails: $log_" })", 'Contact Sync', 'OK', 'Error') } catch {} }
  exit 1
}
if (-not $AppDir) { $AppDir = Split-Path -Parent $PSScriptRoot }
$CodeDir = Split-Path -Parent $PSScriptRoot
if (-not $Engine) { $Engine = Join-Path $CodeDir 'Sync-Contacts.ps1' }; if (-not $RestoreEngine) { $RestoreEngine = Join-Path $CodeDir 'tools\Restore-Contacts.ps1' }; if (-not $PeopleEngine) { $PeopleEngine = Join-Path $CodeDir 'tools\Manage-Contacts.ps1' }; if (-not $WatchEngine) { $WatchEngine = Join-Path $CodeDir 'tools\Watch-Changes.ps1' }
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
# One window per person: a second start brings the open one forward instead. Windows drops the name when the process ends, however it ends. (A test window has its own.)
$only = 'Local\ContactSync.Window'; if ($TestHook) { $only += '.' + ($AppDir.ToLowerInvariant() -replace '\W', '_') }
$first = $false; $open = New-Object Threading.EventWaitHandle $false, 'AutoReset', $only, ([ref]$first)
if (-not $first) { [void]$open.Set(); return }
foreach ($n in 'Store', 'Paths', 'PeerEngine', 'Schedule', 'Health', 'Contacts', 'Cache') { Import-Module (Join-Path $CodeDir "src\$n.psm1") -Force }

$win = [Windows.Markup.XamlReader]::Parse([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Window.xaml')))
$ui = @{}; foreach ($n in [regex]::Matches([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Window.xaml')), 'x:Name="(\w+)"')) { $k = $n.Groups[1].Value; $c = $win.FindName($k); if ($c) { $ui[$k] = $c } }
$S = @{ Peers = @(); Group = @(); Bad = @(); PeerLastWho = ''; Fresh = $null; FreshAt = [datetime]::MinValue; FreshBad = $false; ViewStamp = ''; Cfg = $null; Store = $null; View = $null; Choices = [ordered]@{}; Proc = $null; Out = ''; Done = $null; Started = $null; Page = 'MainPage'; RestoreKeys = @{}; Loading = $false; Frame = $null; Answer = $false; Leave = $false; People = $null; Shares = @{}; Edit = $null; AutoName = ''; PeopleDone = $null; From = ''; Told = $false
  Watch = $null; Seen = $null; Want = $false; Send = $false; Look = $false; Auto = $false; New = $false; Quiet = $null; QuietMode = ''; QuietAt = $null; Queue = $null; NotBefore = [datetime]::MinValue; Fails = 0; FailedAt = [datetime]::MaxValue; LookKey = ''; HeldKey = ''; Stale = $false; PeopleOld = $false; Shared = $false
  Checking = $false; GoneId = ''; FailKey = ''; AutoKnown = $false; Peek = $null; PeekOut = ''; PeekName = ''; Gone = ''
  Pending = @{ deletes = @(); missing = @(); sent = @() }; DelChoices = [ordered]@{}; KnownDeletes = $null; Health = $null; Issues = @(); Task = $null; TaskAt = [datetime]::MinValue; ToldIssue = ''; WatchAt = [datetime]::MinValue; WatchNext = [datetime]::MinValue; WatchTries = 0; Beat = $null; ErrTries = 0; HealthAt = [datetime]::MinValue; PeerLast = ''; Icon = $null
  SentAt = [datetime]::MinValue; SendFirst = $false; Left = 0; LastClick = ''; RestoreLeft = @(); RestoreKinds = @{}; Asked = $null
  SeenMine = $null; InStep = $false; Mark = ''; Answering = $false; AnsweredHash = ''; LeftHash = ''; Repaired = '' }

# ---------------------------------------------------------------- settings
function Find-Config { Find-Settings $AppDir }
function Read-Config {
  $p = Find-Config; $S.Repaired = ''; if (-not (Test-Path -LiteralPath $p)) { return $false }
  $good = "$p.last-good"
  if (Repair-JsonFile @{ Root = (Split-Path -Parent $p) } (Split-Path -Leaf $p)) {      # damaged: put aside, and use the last one that worked
    if (-not [IO.File]::Exists($good)) { $S.Repaired = 'lost'; return $false }
    [IO.File]::Copy($good, $p); $S.Repaired = 'restored'
  }
  $text = [IO.File]::ReadAllText($p); $S.Cfg = ConvertTo-Hashtable ($text | ConvertFrom-Json)
  $S.Store = New-FileStore (Find-DataFolder $AppDir ([string]$S.Cfg['dataDir']))
  $S.Peers = @(try { Get-Peers $S.Cfg } catch { })      # too many: the Settings page says so
  $ok = [bool]($S.Cfg['me'] -and $S.Peers.Count)
  if ($ok) { try { if (-not [IO.File]::Exists($good) -or [IO.File]::ReadAllText($good) -cne $text) { Write-FileSafely $good $text } } catch {} }
  $ok
}
# What to call the others: one colleague by name, several together "your group". Two people with the same first name get their whole name.
function Get-Name([string]$Address, [switch]$Whole) {
  $w = @(($Address -split '@')[0] -split '[._-]' | Where-Object { $_ } | ForEach-Object { $_.Substring(0, 1).ToUpper() + $_.Substring(1) }); if (-not $w.Count) { return 'your colleague' }
  if ($Whole) { return ($w -join ' ') }; $twins = @($S.Peers | Where-Object { $_ -ne $Address -and (($_ -split '@')[0] -split '[._-]')[0] -eq $w[0] }).Count
  if (-not $twins) { $w[0] } elseif (@($S.Peers | Where-Object { $_ -ne $Address -and ($_ -split '@')[0] -eq ($Address -split '@')[0] }).Count) { $Address } else { $w -join ' ' }
}
function Join-Names($Names) { $n = @($Names | Where-Object { $_ }); if ($n.Count -lt 2) { [string]$n[0] } else { (@($n[0..($n.Count - 2)]) -join ', ') + ' and ' + $n[-1] } }
function Test-Group { $S.Peers.Count -gt 1 }
function Get-Colleague { if (Test-Group) { 'your group' } else { Get-Name ([string]$S.Peers[0]) } }
function Format-Said([string]$T) { [regex]::Replace($T, '(^|[.!?:]\s+|\n)your group', '$1Your group') }      # at the start of a sentence
function Format-Who([string]$T) { foreach ($p in @($S.Peers | Sort-Object Length -Descending)) { $T = [regex]::Replace($T, '(?<![\w.@-])' + [regex]::Escape($p) + '(?![\w-])', (Get-Name $p).Replace('$', '$$'), 'IgnoreCase') }; $T }      # addresses in what the engine says -> names
# Where the files are exchanged, in words
function Get-Place { if ($S.Cfg -and $S.Cfg['exchangeDir']) { 'the shared folder' } else { 'SharePoint' } }
# How far the running sync is (PeerEngine writes it), as a part of the whole. It is full only when the upload has been accepted.
$StageAt = @(10, 20, 40, 55, 70, 85)
function Read-Progress { $p = 0, 0, 0; if ($S.Store) { try { $w = [IO.File]::ReadAllText((Join-Path $S.Store.Root 'progress.txt')) -split ' '; for ($i = 0; $i -lt $w.Count -and $i -lt 3; $i++) { [void][int]::TryParse($w[$i], [ref]$p[$i]) } } catch {} }; $p }      # stage, contacts done, contacts in all
function Read-Stage { $StageAt[[Math]::Max(0, [Math]::Min(5, (Read-Progress)[0]))] }
# The strip above the buttons: is what I saved already where the others can fetch it?
function Set-SendBar([string]$Title, [string]$Sub, [int]$Value, [string]$Color, [string]$Back, [string]$Button = '') {
  if ($ui.SendTitle.Text -cne $Title) { $ui.SendTitle.Text = $Title; Invoke-ReadAloud $ui.SendTitle }; if ($ui.SendSub.Text -cne $Sub) { $ui.SendSub.Text = $Sub }
  $ui.SendProgress.Value = $Value; $ui.SendProgress.Foreground = $Color; $ui.SendBar.Background = $Back
  $ui.SendNowBtn.Content = $Button; $ui.SendNowBtn.Visibility = $(if ($Button) { 'Visible' } else { 'Collapsed' }); $ui.SendBar.Visibility = 'Visible'
}
function Read-Left { $n = 0; if ($S.Store) { try { [void][int]::TryParse([IO.File]::ReadAllText((Join-Path $S.Store.Root 'notsent.txt')), [ref]$n) } catch {} }; $n }
function Update-SendBar { Set-SendState; $ui.Toasts.Margin = New-Object Windows.Thickness 0, 0, 32, $(if ($ui.SendBar.Visibility -eq 'Visible') { 188 } else { 92 }) }      # messages never cover the bar
function Set-SendState {
  if (-not $S.Cfg -or $S.Page -in 'BusyPage', 'SignInPage', 'SetupPage') { $ui.SendBar.Visibility = 'Collapsed'; return }
  $S.Left = Read-Left; $peer = Get-Colleague; $place = Get-Place; $they = if (Test-Group) { 'The others get' } else { "$peer gets" }
  if ($S.Send -and $S.NotBefore -eq [datetime]::MaxValue) { Set-SendBar "Not on $place yet: you need to sign in again" "Saved in your Outlook only. $they nothing until you sign in." 10 '#B77900' '#FFF7E3' 'Sign in' }
  elseif ($S.Send -and -not ($S.Quiet -and $S.QuietMode -in 'send', 'auto') -and $S.NotBefore -gt (Get-Date).AddSeconds(20)) {
    $why = if ($S.Fails -and $S.Health -and $S.Health.failKind) { (Format-Failure $S.Health.failKind).Replace(' It tries again by itself.', '') + ' ' } else { '' }
    Set-SendBar "Not on $place yet" "Saved in your Outlook only. $($why)Next try at $($S.NotBefore.ToString('HH:mm'))." 10 '#B77900' '#FFF7E3' 'Try now' }
  elseif ($S.Send) {
    $on = $S.Quiet -and $S.QuietMode -in 'send', 'auto'
    Set-SendBar "Sending your changes to $place..." "Saved in your Outlook. $(if (Test-Group) { 'The others' } else { $peer }) cannot see it yet: wait until this bar is full.$(if ($on -and ($n_ = Get-CountText)) { " $n_." })" $(if ($on) { Read-Stage } else { 5 }) '#0F5EA8' '#EEF5FC' }
  elseif ($S.Left) { Set-SendBar "$(Get-Plural $S.Left 'shared contact') not on $place yet" "A question on the Sync page may be waiting for your answer, or Outlook did not accept a change. $they nothing of $(if ($S.Left -eq 1) { 'it' } else { 'them' }) until that is solved." 70 '#B77900' '#FFF7E3' 'Show me' }
  elseif (((Get-Date) - $S.SentAt).TotalSeconds -lt 60) { Set-SendBar "Your changes are on $place" "Uploaded at $($S.SentAt.ToString('HH:mm')). $they them at the next sync on $(if (Test-Group) { 'their PCs' } else { 'their PC' }), not instantly." 100 '#1B7F4B' '#EAF6EF' }
  else { $ui.SendBar.Visibility = 'Collapsed' }
}
# ---------------------------------------------------------------- version: shown at the bottom, compared with the newest release on GitHub
$Releases = 'ExuApplePie/M365-Contact-Sync'
$Version = try { [IO.File]::ReadAllText((Join-Path $CodeDir 'version.txt')).Trim() } catch { '' }
function Show-Version([string]$Newest) {      # $Newest = the tag of the latest release, '' when it could not be asked
  $new = $null; $now = $null; $later = [version]::TryParse(($Newest -replace '^v', ''), [ref]$new) -and [version]::TryParse($Version, [ref]$now) -and $new -gt $now
  $ui.VersionText.Text = $(if ($later) { "Version $Version. Update available: $($new). Click to download." } else { "Version $Version$(if ($new -and $now) { ', up to date' })" })
  $ui.VersionText.Foreground = $(if ($later) { '#7A4F00' } else { '#556170' }); $ui.VersionText.FontWeight = $(if ($later) { 'SemiBold' } else { 'Normal' }); $ui.VersionBtn.Background = $(if ($later) { '#FFF1CC' } else { 'Transparent' })
}
# Asked in the background: the window never waits for GitHub, and without an answer only the version is shown. Nothing about the person or their contacts is sent.
function Start-VersionCheck {
  if ($S.Asked) { return }
  try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $w = New-Object Net.WebClient; $w.Headers['User-Agent'] = 'ContactSync'
    $S.Asked = $w.DownloadStringTaskAsync("https://api.github.com/repos/$Releases/releases/latest"); $askTimer.Start()
  } catch {}
}
$askTimer = New-Object Windows.Threading.DispatcherTimer; $askTimer.Interval = [TimeSpan]::FromMilliseconds(500)
$askTimer.add_Tick({
  if (-not $S.Asked.IsCompleted) { return }
  $askTimer.Stop(); $tag = ''; if ($S.Asked.Status -eq 'RanToCompletion') { try { $tag = [string]($S.Asked.Result | ConvertFrom-Json).tag_name } catch {} }; $S.Asked = $null
  if ($tag) { Show-Version $tag }      # a failed look leaves what was found before
})
$daily = New-Object Windows.Threading.DispatcherTimer; $daily.Interval = [TimeSpan]::FromHours(24); $daily.add_Tick({ Start-VersionCheck })      # the window can stay open for days

function Show-Page([string]$Name) {
  foreach ($p in 'MainPage', 'BusyPage', 'SignInPage', 'SetupPage', 'RestorePage', 'PeoplePage', 'EditPage', 'DeletesPage', 'ActivityPage') { $ui[$p].Visibility = $(if ($p -eq $Name) { 'Visible' } else { 'Collapsed' }) }
  $S.Page = $Name; Update-SendBar; $ui.PrimaryBtn.Visibility = 'Visible'; $ui.PrimaryBtn.IsDefault = ($Name -notin 'PeoplePage', 'DeletesPage'); $ui.Footer.Visibility = $(if ($Name -in 'MainPage', 'RestorePage', 'PeoplePage', 'EditPage', 'DeletesPage', 'ActivityPage') { 'Visible' } else { 'Collapsed' })
  $free = $Name -notin 'BusyPage', 'SignInPage'; $ui.NavPanel.IsEnabled = $free; $ui.AutoBox.IsEnabled = $free; $ui.NavPanel.Visibility = $ui.AutoPanel.Visibility = $(if ($S.Cfg) { 'Visible' } else { 'Collapsed' })
  if ($free) { foreach ($k in @{ HomeBtn = 'MainPage'; PeopleBtn = 'PeoplePage'; RestoreBtn = 'RestorePage'; DeletesBtn = 'DeletesPage'; ActivityBtn = 'ActivityPage'; SettingsBtn = 'SetupPage' }.GetEnumerator()) { $ui[$k.Key].Tag = $(if ($k.Value -eq $Name -or ($k.Value -eq 'PeoplePage' -and $Name -eq 'EditPage')) { 'on' } else { '' }) } }
}

# ---------------------------------------------------------------- running the engine without freezing the window
function Start-Engine([string]$Script, [string]$Arguments, [string]$Text, [scriptblock]$Done) {
  $ui.BusyText.Text = $Text; $ui.BusySub.Text = ''; $ui.BusyBar.IsIndeterminate = $true; $ui.Toasts.Children.Clear(); Show-Page 'BusyPage'
  if ($S.Quiet) { $ui.BusySub.Text = 'Finishing a background sync first...'; $S.Queue = @($Script, $Arguments, $Done) } else { Invoke-Engine $Script $Arguments $Done }      # one at a time: a quiet sync finishes first
}
function Get-CountText { $p = Read-Progress; if ($p[2] -gt 0 -and $p[0] -in 0, 4) { "$($p[1]) of $($p[2]) contacts" } }
function Invoke-Engine([string]$Script, [string]$Arguments, [scriptblock]$Done) {
  $S.Out = New-OutputFile
  [IO.File]::Delete((Join-Path $S.Store.Root 'progress.txt')); $ui.BusySub.Text = ''
  $S.Done = $Done; $S.Started = (Get-Date).ToUniversalTime(); $S.Proc = Start-Captured $Script $Arguments $S.Out; $timer.Start()
}
function New-OutputFile { Join-Path ([IO.Path]::GetTempPath()) "contact-sync-$([guid]::NewGuid().ToString('n')).txt" }
function Start-Captured([string]$Script, [string]$Arguments, [string]$Out) {
  $i = New-Object Diagnostics.ProcessStartInfo 'cmd.exe'; $i.UseShellExecute = $false; $i.CreateNoWindow = $true; $i.WorkingDirectory = [IO.Path]::GetTempPath()
  $i.Arguments = "/d /s /c `"powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File `"$Script`" $Arguments > `"$Out`" 2>&1`""
  [Diagnostics.Process]::Start($i)
}
function Read-Output([string]$Path = $S.Out) { try { $f = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite'); try { (New-Object IO.StreamReader($f, [Text.Encoding]::Default)).ReadToEnd() } finally { $f.Dispose() } } catch { '' } }
$timer = New-Object Windows.Threading.DispatcherTimer; $timer.Interval = [TimeSpan]::FromMilliseconds(250)
$timer.add_Tick({
  $o = Read-Output
  if ($o -match 'Type this code:\s+(\S+)' -and $o -notmatch '\[OK\]') { if ($S.Page -ne 'SignInPage') { $ui.Code.Text = $Matches[1]; Show-Page 'SignInPage'; [void]$win.Activate() } }
  elseif ($S.Page -eq 'SignInPage') { Show-Page 'BusyPage' }
  $st = @([regex]::Matches($o, '(?m)^\[(\d)/5\]')); if ($st.Count) { $ui.BusySub.Text = @('', 'Reading your contacts from Outlook', "Reading $(Get-Colleague)'s shared contacts", 'Comparing', 'Updating', "Sending your shared contacts to $(Get-Place)")[[int]$st[-1].Groups[1].Value]; $ui.BusyBar.IsIndeterminate = $false; $ui.BusyBar.Value = $StageAt[[Math]::Min(5, [int]$st[-1].Groups[1].Value)] }
  $p_ = Read-Progress; if ($p_[2] -gt 0 -and $p_[0] -in 0, 4) { $part = [Math]::Min(1, $p_[1] / $p_[2]); $ui.BusyBar.IsIndeterminate = $false; $ui.BusyBar.Value = $(if ($p_[0] -eq 4) { 70 + 15 * $part } else { 100 * $part }); $ui.BusySub.Text = "$($p_[1]) of $($p_[2]) contacts" }      # a large batch says how far it is
  if (-not $S.Proc.HasExited) { if ($S.Page -eq 'BusyPage' -and -not $p_[2] -and ((Get-Date).ToUniversalTime() - $S.Started).TotalMinutes -gt 3) { $ui.BusySub.Text = 'This takes longer than usual, probably because of a slow connection. You can keep waiting, or close the window and try again later: nothing gets lost.' }; return }
  $timer.Stop(); $o = Read-Output; $code = $S.Proc.ExitCode; $S.Proc.Dispose(); $S.Proc = $null; try { [IO.File]::Delete($S.Out) } catch {}
  try { & $S.Done $code $o } catch { Show-Page 'MainPage'; Show-Message 'bad' 'Something went wrong' $_.Exception.Message }
})

# ---------------------------------------------------------------- building blocks
function New-Text([string]$T, [int]$Size = 15, [string]$Color = '#1F2933', [switch]$Bold) { $x = New-Object Windows.Controls.TextBlock; $x.Text = Format-Said $T; $x.FontSize = $Size; $x.Foreground = $Color; $x.TextWrapping = 'Wrap'; if ($Bold) { $x.FontWeight = 'SemiBold' }; $x }
function New-Card { $b = New-Object Windows.Controls.Border; $b.Style = $win.FindResource('Card'); $b.Padding = '22,18'; $b.Margin = '0,0,0,12'; $b.Child = New-Object Windows.Controls.StackPanel; $b }
function Add-Note($Panel, [string]$T) { $x = New-Text $T 13 '#556170'; $x.Margin = '0,4,0,0'; [void]$Panel.Children.Add($x) }
function Add-Heading([string]$T, [string]$Hint = '') { $h = New-Text $T 17 -Bold; $h.Margin = '2,30,0,12'; [void]$ui.Body.Children.Add($h); if ($Hint) { $h.Margin = '2,30,0,2'; $x = New-Text $Hint 13 '#556170'; $x.Margin = '2,0,0,12'; [void]$ui.Body.Children.Add($x) } }
$Looks = @{ good = @('#EAF6EF', '#B5DEC5', '#1B7F4B', 0xE73E); bad = @('#FDEEEE', '#F0BABA', '#B42318', 0xE711); warn = @('#FFF7E3', '#EDD694', '#8A5A00', 0xE7BA); '' = @('White', '#E1E5EA', '#0F5EA8', 0xE895) }
function Show-Message([string]$Kind, [string]$Head, [string]$Sub = '') {
  $c = $Looks[$Kind]; $ui.Banner.Background = $c[0]; $ui.Banner.BorderBrush = $c[1]; $ui.BannerDot.Background = $c[2]; $ui.BannerIcon.Text = [string][char]$c[3]
  $ui.Headline.Text = Format-Said $Head; $ui.Sub.Text = Format-Said $Sub; $ui.Sub.Visibility = $(if ($Sub) { 'Visible' } else { 'Collapsed' })
}
# A short message in the corner that goes away by itself (it waits while the mouse is on it). Only for confirmations: a problem stays until it is closed.
$Motion = [Windows.SystemParameters]::ClientAreaAnimation
# read aloud by screen readers; older .NET does not have it
function Invoke-ReadAloud($E) { try { [Windows.Automation.AutomationProperties]::SetLiveSetting($E, 'Polite'); [Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($E).RaiseAutomationEvent('LiveRegionChanged') } catch {} }
function Show-Toast([string]$Kind, [string]$Text) {
  while ($ui.Toasts.Children.Count -ge 3) { $ui.Toasts.Children.RemoveAt(0) }
  $g = New-Object Windows.Controls.Grid; $g.Margin = '0,10,0,0'
  $back = New-Object Windows.Controls.Border; $back.Background = '#1B2430'; $back.CornerRadius = 10; $e = New-Object Windows.Media.Effects.DropShadowEffect; $e.BlurRadius = 18; $e.ShadowDepth = 4; $e.Direction = 270; $e.Opacity = 0.28; $back.Effect = $e; [void]$g.Children.Add($back)
  $d = New-Object Windows.Controls.DockPanel; $d.Margin = '18,14,10,14'; [void]$g.Children.Add($d)
  $i = New-Text ([string][char]$Looks[$Kind][3]) 15 $(switch ($Kind) { 'good' { '#7FD6A3' } 'bad' { '#FF9C94' } 'warn' { '#F5CE6B' } default { '#8EC5F7' } }); $i.FontFamily = 'Segoe MDL2 Assets'; $i.Margin = '0,3,14,0'; $i.VerticalAlignment = 'Top'; [void]$d.Children.Add($i)
  $x = New-Object Windows.Controls.Button; $x.Style = $win.FindResource('Btn'); $x.Background = '#1B2430'; $x.BorderThickness = 0; $x.Padding = '9,7'; $x.Margin = '8,0,0,0'; $x.VerticalAlignment = 'Top'; $x.Content = New-Text ([string][char]0xE711) 11 'White'; $x.Content.FontFamily = 'Segoe MDL2 Assets'; $x.Tag = $g; $x.add_Click({ $ui.Toasts.Children.Remove($this.Tag) })
  [Windows.Automation.AutomationProperties]::SetName($x, 'Close this message'); [Windows.Controls.DockPanel]::SetDock($x, 'Right'); [void]$d.Children.Add($x)
  $t_ = New-Text $Text 14 'White'; $t_.VerticalAlignment = 'Center'; [void]$d.Children.Add($t_); [void]$ui.Toasts.Children.Add($g)
  if ($Motion) { $a = New-Object Windows.Media.Animation.DoubleAnimation 0, 1, ([Windows.Duration][TimeSpan]::FromMilliseconds(180)); $g.BeginAnimation([Windows.UIElement]::OpacityProperty, $a) }
  Invoke-ReadAloud $t_
  if ($Kind -ne 'bad') { $k = New-Object Windows.Threading.DispatcherTimer; $k.Interval = [TimeSpan]::FromSeconds(6); $k.Tag = $g; $k.add_Tick({ if ($this.Tag.IsMouseOver) { return }; $this.Stop(); $ui.Toasts.Children.Remove($this.Tag) }); $k.Start() }
}
$Verbs = @{ create = @('Add', '#1B7F4B', '#E4F4EA'); edit = @('Update', '#0B4A86', '#E4EEF8'); delete = @('Delete', '#A61B1B', '#FCE8E7'); link = @('Link', '#3D4856', '#EBEEF2'); share = @('Share', '#1B7F4B', '#E4F4EA'); unshare = @('Stop sharing', '#7A4F00', '#FFF1CC'); kept = @('Keep', '#7A4F00', '#FFF1CC') }
$Past = @{ create = 'Added'; edit = 'Updated'; delete = 'Deleted'; link = 'Linked'; share = 'Shared'; unshare = 'Stopped sharing'; kept = 'Kept' }
function Add-Change($List, $Change, [bool]$Applied) {      # one row of a list: a coloured label, the name, what exactly changes
  $row = New-Object Windows.Controls.Border; $row.Padding = '0,14'; if ($List.Children.Count) { $row.BorderBrush = '#E9ECF0'; $row.BorderThickness = '0,1,0,0' }
  $d = New-Object Windows.Controls.DockPanel; $row.Child = $d; $v = $Verbs[$Change.kind]
  $tagBox = New-Object Windows.Controls.Border; $tagBox.Width = 148; $tagBox.VerticalAlignment = 'Top'; $pill = New-Object Windows.Controls.Border; $pill.Background = $v[2]; $pill.CornerRadius = 11; $pill.Padding = '11,3'; $pill.HorizontalAlignment = 'Left'; $pill.Child = New-Text $(if ($Applied) { $Past[$Change.kind] } else { $v[0] }) 13 $v[1] -Bold; $tagBox.Child = $pill; [void]$d.Children.Add($tagBox)
  $p = New-Object Windows.Controls.StackPanel; [void]$d.Children.Add($p); [void]$p.Children.Add((New-Text ([string]$Change.name) 15 -Bold))
  foreach ($t_ in @($Change.details | Select-Object -First 8)) { Add-Note $p ($t_ -replace '^(.+?): was "(.*)", now "(.*)"$', "`$1: `$2  $([char]0x2192)  `$3") }
  if ($Change.kind -eq 'kept') { Add-Note $p 'Somebody deleted this contact while somebody else changed it. The change wins, so nothing is lost.' }
  if ($Change.kind -eq 'unshare') { Add-Note $p $(if (Test-Group) { 'You keep your copy, but later changes no longer travel between you and the others.' } else { 'You both keep your copy, but later changes no longer travel between you.' }) }
  if (-not $Applied -and $Change.kind -eq 'delete' -and $Change['sid']) { [void]$p.Children.Add((New-ChoiceRow "delete:$($Change.sid)" @(, @('Keep my copy instead', 'keep')))) }
  [void]$List.Children.Add($row)
}
# A row of answers to one question. Nothing happens until the person presses Continue, and they can change their mind.
function New-ChoiceRow([string]$Key, $Options, [string]$Bag = 'Choices') {
  $w = New-Object Windows.Controls.WrapPanel; $w.Margin = '0,14,0,-10'
  foreach ($o in $Options) {
    $b = New-Object Windows.Controls.Primitives.ToggleButton; $b.Style = $win.FindResource('Choice'); $t_ = New-Text $o[0] 14; $t_.MaxWidth = 300; $b.Content = $t_; $b.Tag = @($Key, $o[1], $Bag); $b.IsChecked = ($S[$Bag][$Key] -eq $o[1]); [Windows.Automation.AutomationProperties]::SetName($b, $o[0])
    $b.add_Click({ $k, $v, $g = $this.Tag; if ($S[$g][$k] -eq $v) { $S[$g].Remove($k) } else { $S[$g][$k] = $v }
      foreach ($x in $this.Parent.Children) { $x.IsChecked = ($S[$g][$k] -eq $x.Tag[1]) }; if ($g -eq 'DelChoices') { Update-DeleteButtons } else { Update-Buttons } })
    [void]$w.Children.Add($b)
  }
  $w
}
function Add-Question([string]$Title, [string]$Text, [string]$Key, $Options) { $c = New-Card; $p = $c.Child; $c.BorderBrush = '#EDD694'; [void]$p.Children.Add((New-Text $Title 16 -Bold)); if ($Text) { Add-Note $p $Text }; [void]$p.Children.Add((New-ChoiceRow $Key $Options)); [void]$ui.Body.Children.Add($c) }
function Format-Card($P) { (@(@($P.company) + @($P.emails) + @($P.phones) | Where-Object { $_ } | Select-Object -First 4) -join ', ') }

# Two contacts next to each other, field by field. What differs is marked, so it is quick to see whether it is one person.
$CardFields = [ordered]@{ title = 'Title'; givenName = 'First name'; middleName = 'Middle name'; surname = 'Last name'; generation = 'Suffix'; nickName = 'Nickname'; fileAs = 'File as'; birthday = 'Birthday'; officeLocation = 'Office'; profession = 'Profession'; manager = 'Manager'; assistantName = 'Assistant'; spouseName = 'Spouse'; imAddresses = 'IM addresses'; homeAddress = 'Home address'; otherAddress = 'Other address'
}
$CardOrder = @('displayName', 'title', 'givenName', 'middleName', 'surname', 'generation', 'nickName', 'fileAs', 'companyName', 'jobTitle', 'department', 'officeLocation', 'profession', 'manager', 'assistantName', 'spouseName', 'emailAddresses', 'imAddresses', 'mobilePhone', 'businessPhones', 'homePhones', 'businessAddress', 'homeAddress', 'otherAddress', 'businessHomePage', 'birthday', 'personalNotes')
$CardFields += [ordered]@{ displayName = 'Name'; companyName = 'Company'; jobTitle = 'Job title'; department = 'Department'; emailAddresses = 'Email'; mobilePhone = 'Mobile'; businessPhones = 'Work phone'; homePhones = 'Home phone'; businessAddress = 'Work address'; businessHomePage = 'Web page'; personalNotes = 'Notes' }
function Get-CardValue($P, [string]$F) {
  if ($P.PSObject.Properties['fields']) { return $(if ($P.fields.PSObject.Properties[$F]) { [string]$P.fields.$F } else { '' }) }
  switch ($F) { 'displayName' { [string]$P.name } 'companyName' { [string]$P.company } 'emailAddresses' { @($P.emails) -join '; ' } 'mobilePhone' { @($P.phones) -join '; ' } default { '' } }      # a list saved by an older version
}
# The same phone number written differently is not a difference
function Get-Comparable([string]$V) { if ($V -match '^[\d\s()+.\-]+$') { $d = $V -replace '\D', ''; if ($d.Length -gt 10) { $d.Substring($d.Length - 10) } else { $d } } else { $V } }
function New-Comparison($Mine, $Theirs, [string]$TheirTitle) {
  $g = New-Object Windows.Controls.Grid; $g.Margin = '0,12,0,0'
  foreach ($w in '110', '*', '*') { $col = New-Object Windows.Controls.ColumnDefinition; $col.Width = [Windows.GridLengthConverter]::new().ConvertFromString($w); $g.ColumnDefinitions.Add($col) }
  $rows = @(, @('', 'Yours', $TheirTitle)) + @(foreach ($f in $CardOrder) { $a = Get-CardValue $Mine $f; $b = Get-CardValue $Theirs $f; if ($a -or $b) { , @($CardFields[$f], $a, $b) } })
  for ($r = 0; $r -lt $rows.Count; $r++) {
    $rd = New-Object Windows.Controls.RowDefinition; $rd.Height = [Windows.GridLength]::Auto; $g.RowDefinitions.Add($rd); $differs = $r -and (Get-Comparable $rows[$r][1]) -ne (Get-Comparable $rows[$r][2])
    for ($i = 0; $i -lt 3; $i++) {
      $t_ = if (-not $r -or -not $i) { New-Text $rows[$r][$i] 13 '#556170' -Bold:(-not $r) } elseif ($rows[$r][$i]) { New-Text $rows[$r][$i] 14 } else { New-Text ([string][char]0x2014) 14 '#8A94A1' }
      $cell = New-Object Windows.Controls.Border; $cell.Padding = '8,5'; $cell.BorderBrush = '#E9ECF0'; $cell.BorderThickness = '0,0,0,1'; if ($differs -and $i) { $cell.Background = '#FFF7E3' }; $cell.Child = $t_
      [Windows.Controls.Grid]::SetRow($cell, $r); [Windows.Controls.Grid]::SetColumn($cell, $i); [void]$g.Children.Add($cell)
    }
  }
  $g
}

# ---------------------------------------------------------------- the main page
function Get-Ago([string]$Iso) { if (-not $Iso) { return '' }; $d = ((Get-Date).ToUniversalTime() - ([datetime]$Iso).ToUniversalTime()); if ($d.TotalMinutes -lt 90) { 'within the last hour or so' } elseif ($d.TotalHours -lt 24) { "$([int]$d.TotalHours) hours ago" } elseif ($d.TotalDays -lt 2) { 'yesterday' } else { "$([int]$d.TotalDays) days ago" } }
function Update-Header([switch]$Cached) {      # -Cached: asking Windows about its scheduled task is slow, so moving between pages does not
  if (-not $S.Cfg) { $ui.Who.Text = 'Contact Sync'; $ui.LastSync.Text = ''; return }
  $ui.Who.Text = Join-Names (@('You') + @($S.Peers | ForEach-Object { Get-Name $_ })); $ui.Who.ToolTip = $ui.Who.Text
  $ui.LastSync.Text = if ((Test-Group) -and $S.View -and @($S.View['people']).Count) {
    $never = @($S.View.people | Where-Object { $_ -and $_.state -eq 'none' } | ForEach-Object { Get-Name $_.who }); $(if ($never.Count) { "$(Join-Names $never) $(if ($never.Count -eq 1) { 'has' } else { 'have' }) not synced yet." } elseif ($S.View['peerLastSync']) { "Oldest shared file: $(Get-Name $S.View.peerLastWho)'s, updated $(Get-Ago $S.View.peerLastSync)." } else { [string]$S.Cfg['me'] })
  } elseif ($S.View -and $S.View['peerLastSync']) { "$(Get-Colleague)'s shared file was updated $(Get-Ago $S.View.peerLastSync)." } elseif ($S.View -and $S.View.status -eq 'ok') { "$(Get-Colleague) has not synced yet." } else { [string]$S.Cfg['me'] }
  $got = Get-Receipt; if ($got) { $ui.LastSync.Text += "`n$got" }
  if ($S.Checking) { $ui.LastSync.Text = 'Checking Outlook for changes...' }
  if (-not $Cached) { $S.Auto = [bool](Get-AutoSync); $S.AutoKnown = $true }
  $S.Loading = $true; $ui.AutoBox.IsChecked = $S.Auto; $S.Loading = $false
  $ui.AutoHint.Text = if ($ui.AutoBox.IsChecked) { 'Not instant. While this window is open: your colleagues are checked about once a minute, your own Outlook every 5 minutes. Closed: every 3 hours. Deletes and anything unusual wait for you.' } else { 'Off: what you save here is sent. Everything else waits until you sync.' }
}
# Who has really received what I last sent (each colleague's file says what their PC took in)
function Get-Receipt {
  $S.Left = Read-Left
  if ($S.Send -or $S.Left -or ($S.View -and -not $S.View['applied'] -and @($S.View['changes'] | Where-Object { $_.dir -eq 'out' }).Count)) { return '' }
  $g = @($S.Group | Where-Object { $_ }); $no = @($g | Where-Object { $_['got'] -eq 'no' } | ForEach-Object { Get-Name $_.who }); $del = @($g | Where-Object { $_['got'] -eq 'delete' } | ForEach-Object { Get-Name $_.who })
  if ($no.Count) { "$(Join-Names $no) $(if ($no.Count -eq 1) { 'does' } else { 'do' }) not have all your latest changes yet." } elseif ($del.Count) { "$(Join-Names $del) $(if ($del.Count -eq 1) { 'has' } else { 'have' }) not acted on your delete yet." } elseif ($S.Peers.Count -and @($g | Where-Object { $_['got'] -eq 'yes' }).Count -eq $S.Peers.Count) { "$(if (Test-Group) { 'Everybody has' } else { "$(Get-Colleague) has" }) what you last sent." } else { '' }
}
# My answers were taken in, but the changes they lead to still have to be made
function Test-AnswerWaits { [bool]($S.AnsweredHash -and $S.View -and -not $S.View.applied -and @($S.View.changes).Count -and [string]$S.View.hash -ceq $S.AnsweredHash) }
# Going to another page with such changes still to be made: asked once for each list. $false = stay here.
function Test-LeaveSync {
  if ($S.Page -ne 'MainPage' -or -not (Test-AnswerWaits) -or $S.LeftHash -ceq $S.AnsweredHash) { return $true }
  $n = @($S.View.changes).Count; $them = if ($n -eq 1) { 'this change has' } else { "these $n changes have" }
  if (Confirm-Box "Your answer is saved, but $them not been made yet. Until then your contacts stay as they were." 'Make the changes now?' 'Make the changes' 'Not now') { Start-Apply; return $false }
  $S.LeftHash = $S.AnsweredHash; $true
}
function Get-Questions($V = $S.View) { if (-not $V) { return 0 }; $a = $V.attention; @($a.conflicts).Count + @($a.duplicates).Count }
function Update-Buttons {
  $n = if ($S.View -and $S.View.mode -eq 'dry-run' -and $S.View.status -in 'ok') { @($S.View.changes).Count } else { 0 }
  $ui.SecondaryBtn.Visibility = $(if ($n -or $S.Choices.Count) { 'Visible' } else { 'Collapsed' }); $ui.SecondaryBtn.Content = 'Check again'; $ui.PrimaryBtn.IsEnabled = $true
  if ($S.Choices.Count) { $ui.PrimaryBtn.Tag = 'check'; $ui.PrimaryBtn.Content = "Continue with $($S.Choices.Count) answer$(if ($S.Choices.Count -ne 1) { 's' })" }
  elseif ($n) { $ui.PrimaryBtn.Tag = 'apply'; $ui.PrimaryBtn.Content = $(if ($n -eq 1) { 'Make this change' } else { "Make these $n changes" }) }
  else { $ui.PrimaryBtn.Tag = 'check'; $ui.PrimaryBtn.Content = 'Check for changes' }
}
function Show-Home { Set-New $false; if ($S.Stale -and -not $S.Choices.Count) { $S.Stale = $false; Show-View; return }; Update-Header -Cached; Update-Buttons; Show-Page 'MainPage' }      # back to the sync page as it was, answers included
function Show-View {
  $ui.Body.Children.Clear(); $v = $S.View; $peer = Get-Colleague; $group = Test-Group; $bad = if ($group -and $v -and @($v['bad'] | Where-Object { $_ }).Count) { Join-Names @($v.bad | Where-Object { $_ } | ForEach-Object { Get-Name $_ }) } else { $peer }; $S.Choices.Clear(); $S.Stale = $false
  if (-not $v -and $S.Checking) { Show-Message '' 'Looking for changes...' 'You can carry on in the meantime.'; Add-PendingCard; Show-Home; return }
  if (-not $v) { Show-Message '' 'Ready when you are' "Contact Sync compares your shared contacts with $(if ($group) { 'those of your group' } else { "$peer's" }) and shows you every change before it is made."; Add-PendingCard; Show-Home; return }
  $done = [bool]$v.applied; $ch = @($v.changes); $q = Get-Questions
  $del = @($ch | Where-Object { $_.kind -eq 'delete' }).Count
  if ($v['notUploaded']) { Show-Message 'warn' "Your Outlook is updated, but nothing was sent to $(Get-Place) yet" 'Sending is tried again by itself. The bar below shows when it has worked.' }
  elseif ($v.status -eq 'errors') { Show-Message 'warn' "Done, except for $(@($v.failed).Count) contact(s)" ("Everything else was synced. These are tried again next time:`n" + ((@($v.failed) | ForEach-Object { ([string]$_).Trim() }) -join "`n")) }
  elseif ($v.status -eq 'peer-snapshot-old') { Show-Message 'warn' "$bad's file is older than the one you had" "Someone may have restored an old version on SharePoint, so it was not used. Ask $bad to sync once; that repairs it.$(if ($v['partial']) { ' Everybody else was looked at as usual.' })" }
  elseif ($v.status -ne 'ok') { Show-Message 'warn' $(if ($v.status -eq 'plan-changed') { 'The list has changed' } else { 'Not everything could be done' }) (Format-Who ([string]$v.message)) }
  elseif ($done) { Show-Message 'good' $(if ($q) { 'Done, with something left for you' } else { "You're all set" }) $(if ($q) { "$q thing$(if ($q -ne 1) { 's' }) below still need your answer." } else { "$peer gets your changes the next time they sync." }) }
  elseif (Test-AnswerWaits) { Show-Message 'warn' "One more step: $(Get-Plural $ch.Count 'change') to make" "Your answer is saved, but nothing has been changed yet.$(if ($del) { " Careful: $del of them delete$(if ($del -eq 1) { 's' }) a contact." }) Look at the list, then press the blue button." }
  elseif ($ch.Count) { Show-Message '' "$($ch.Count) change$(if ($ch.Count -ne 1) { 's' }) to look at" $(if ($del) { "Nothing has been changed yet. Careful: $del of them delete$(if ($del -eq 1) { 's' }) a contact." } else { 'Nothing has been changed yet. Look at the list, then press the blue button.' }) }
  elseif ($q) { Show-Message 'warn' "$q question$(if ($q -ne 1) { 's' }) for you" 'Everything else is up to date.' }
  elseif (-not $v['peerLastSync']) { Show-Message '' "Waiting for $peer" $(if ($group) { 'Nobody else has synced yet. Your shared contacts are ready for them.' } else { "$peer has not synced yet. Your shared contacts are ready for them." }) }
  else { Show-Message 'good' 'Everything is up to date' "Your shared contacts match $(if ($group) { 'those of the others' } else { "$peer's" })." }

  Add-PendingCard
  if ($v.status -eq 'peer-snapshot-old') { Add-Question 'Do you know why it is older?' "Only choose this if $bad had to start again, for example after losing their PC." 'peer-older' @(, @('Use the older file anyway', 'accept')) }
  if ($q) { Add-Heading 'Your answer is needed' 'Until you answer, every copy stays as it is.' }
  foreach ($c in @($v.attention.conflicts)) {
    $o = @(, @("Mine: $($c.mine)", 'mine')) + @(if ($group) { foreach ($k in @($c.options)) { , @("$(Format-Who $k.by)'s: $($k.value)", [string]$k.pick) } } else { , @("${peer}'s: $($c.theirs)", 'theirs') })
    Add-Question "$($c.name): $($c.label)" $(if ($group) { 'Not everybody has the same here. Which one is right? One answer is enough: it goes to everybody.' } else { "You and $peer have something different here. Which one is right?" }) "conflict:$($c.sid):$($c.field)" $o }
  foreach ($d in @($v.attention['full'] | Where-Object { $_ })) {
    $c = New-Card; [void]$c.Child.Children.Add((New-Text "$($d.name): an email address was not added" 16 -Bold))
    $x = New-Text "Outlook keeps three email addresses for a contact and this one is full, so $(@($d.emails) -join ' and ') is waiting. Remove an address you no longer need and it is added at the next sync." 14; $x.Margin = '0,8,0,0'; [void]$c.Child.Children.Add($x); [void]$ui.Body.Children.Add($c)
  }
  foreach ($d in @($v.attention.duplicates)) {
    $by = if ($group -and $d['by']) { Format-Who $d.by } else { $peer }
    $o = @(foreach ($k in @($d.candidates)) { , @($(if ($k.private) { "Same person, keep my `"$($k.name)`" private" } else { "Same person as my `"$($k.name)`"" }), "same:$($k.id)") }) + , @('Different people', 'different')
    $c = New-Card; $c.BorderBrush = '#EDD694'; [void]$c.Child.Children.Add((New-Text "$(if ($group) { "Shared by ${by}:" } else { "$peer shares" }) `"$($d.theirs.name)`". Do you already have this person?" 16 -Bold))
    foreach ($k in @($d.candidates)) { [void]$c.Child.Children.Add((New-Comparison $k $d.theirs "${by}'s (incoming)")) }
    foreach ($k in @($d.candidates | Where-Object { $_.private })) { $x = New-Text "Your `"$($k.name)`" is marked Private in Outlook, so it is never shared. To link the two, switch Private off in Outlook first." 13 '#556170'; $x.Margin = '0,10,0,0'; [void]$c.Child.Children.Add($x) }
    [void]$c.Child.Children.Add((New-ChoiceRow "dup:$($d.sid)" $o))
    if (@($d.candidates | Where-Object { $_.differs -and -not $_.private }).Count) {
      $x = New-Text 'If it is the same person, their emails, work phones or home phones are not all the same as yours:' 13 '#556170'; $x.Margin = '0,18,0,0'; [void]$c.Child.Children.Add($x)
      [void]$c.Child.Children.Add((New-ChoiceRow "use:$($d.sid)" @(@('Keep all of them', 'keep'), @('Replace mine with theirs', 'theirs'))))
    }
    [void]$ui.Body.Children.Add($c)
  }
  $shown = 0; $max = 200                                                              # a first sync can bring hundreds; the full list is in the log
  foreach ($g in @(@('in', $(if ($done) { 'In your Outlook' } else { 'What changes in your Outlook' })), @('out', $(if ($done) { "Sent to $peer" } else { "What $peer will get" })))) {
    $l = @($ch | Where-Object { $_.dir -eq $g[0] } | Sort-Object { $_.kind -ne 'delete' }); if (-not $l.Count) { continue }
    if ($shown -ge $max) { $shown += $l.Count; continue }
    Add-Heading "$($g[1]) ($($l.Count))"; $card = New-Card; $card.Padding = '22,4'; [void]$ui.Body.Children.Add($card); foreach ($c in $l) { if ($shown -lt $max) { Add-Change $card.Child $c $done }; $shown++ }
  }
  if ($shown -gt $max) { [void]$ui.Body.Children.Add((New-Text "... and $($shown - $max) more. The full log (Activity page) has all of them." 14 '#556170')) }
  Show-Home; $ui.MainPage.ScrollToTop()
}
# Outlook was changed but the upload did not work: it is owed
function Set-Owed { $S.Send = $true; $S.Fails = 1; $S.FailedAt = (Get-Date).ToUniversalTime(); $S.NotBefore = (Get-Date).AddMinutes(1); $S.HealthAt = [datetime]::MinValue; Set-Unsent; Start-Watcher }
function Complete-Run([int]$Code, [string]$Output) {
  $v = Get-StoreJson $S.Store 'reports/preview.json'
  $new = $v -and ([datetime]$v.generated).ToUniversalTime() -ge $S.Started.AddSeconds(-2)
  if ($new -and $v['notUploaded']) { Set-Owed; Set-Pending $v; $S.View = $v; Show-View; Reset-People; return }
  if ($Code -eq 0 -and $new -and $v.status -ne 'interrupted') { if ($S.Answering -and -not $v.applied) { $S.AnsweredHash = [string]$v.hash }; $S.Answering = $false; $S.LookKey = Get-ViewKey $v; if ($S.NotBefore -eq [datetime]::MaxValue) { $S.NotBefore = [datetime]::MinValue }; if ($v.applied) { $S.Send = $false; if (-not (Read-Left) -and @($v.changes | Where-Object { $_.dir -eq 'out' }).Count) { $S.SentAt = Get-Date } }; Start-Watcher; Set-Pending $v; $S.View = $v; Show-View; if ($v.applied) { Reset-People }; if ($v.applied -and $v.status -eq 'ok') { $n = @($v.changes).Count; Show-Toast 'good' $(if ($n) { "$n change$(if ($n -ne 1) { 's' }) made" } else { 'Nothing had to change' }) }; return }
  $S.View = $null; Show-View; $S.HealthAt = [datetime]::MinValue
  $err = if ($Output -match '(?m)^ERROR: (.+?)\s*$') { $Matches[1] } elseif ($Output -match 'switched OFF') { 'Syncing is switched off on this PC ("enabled" is false in data\control.json).' } elseif ($Output -match 'Another run is active') { 'A sync is already running, probably the automatic one. Try again in a minute.' } else { 'It stopped without saying why. Press Activity for details, or try again.' }
  Show-Message 'bad' 'That did not work' "$err`nNothing is lost: the next sync picks up where this one stopped."
}
function Start-Check { $S.Answering = $S.Choices.Count -gt 0; foreach ($k in @($S.Choices.Keys)) { Set-PeerDecision $S.Store $k $S.Choices[$k] }; Start-Engine $Engine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`"" 'Looking for changes...' { param($c, $o) Complete-Run $c $o } }
function Test-Armed { $c = try { Get-StoreJson $S.Store 'control.json' } catch { $null }; [bool]($c -and $c.ContainsKey('dryRun') -and $c['dryRun'] -eq $false) }
# A question inside the window. Waits for the answer like a normal message box; Escape, closing the window and the button that has the focus all mean No.
function Confirm-Box([string]$Text, [string]$Title, [string]$Yes = 'Yes', [string]$No = 'Cancel', [string]$Alt = '') {      # a third button answers 'alt'
  $ui.DialogAlt.Content = $Alt; $ui.DialogAlt.Visibility = $(if ($Alt) { 'Visible' } else { 'Collapsed' })
  $ui.DialogTitle.Text = $Title; $ui.DialogText.Text = Format-Said $Text; $ui.DialogYes.Content = $Yes; $ui.DialogYes.Background = $ui.DialogYes.BorderBrush = $(if ($Title -like 'Delete *') { '#B42318' } else { '#0F5EA8' }); $ui.DialogNo.Content = $No; $S.Answer = $false
  $ui.Shell.IsEnabled = $false; $ui.Dialog.Visibility = 'Visible'; [void]$ui.DialogNo.Focus(); $S.Frame = New-Object Windows.Threading.DispatcherFrame
  try { [Windows.Threading.Dispatcher]::PushFrame($S.Frame) } finally { $S.Frame = $null; $ui.Dialog.Visibility = 'Collapsed'; $ui.Shell.IsEnabled = $true }
  $S.Answer
}
function Close-Dialog($Answer) { if ($S.Frame) { $S.Answer = $Answer; $S.Frame.Continue = $false } }
function Confirm-Armed {
  if (Test-Armed) { return $true }
  if (-not (Confirm-Box "From now on Contact Sync may change your Outlook contacts, but only what you have seen in this list first." 'First sync on this PC' 'Make the changes')) { return $false }
  $c = Get-StoreJson $S.Store 'control.json'; if (-not $c) { $c = @{ enabled = $true } }; $c['dryRun'] = $false; Set-StoreJson $S.Store 'control.json' $c; $true
}
function Start-Apply {
  if (-not (Confirm-Armed)) { return }
  Start-Engine $Engine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -Live -ApprovedHash $($S.View.hash)" 'Making the changes...' { param($c, $o) Complete-Run $c $o }
}

# ---------------------------------------------------------------- contacts page
function Get-RunError([string]$O) { if ($O -match '(?m)^ERROR: (.+?)\s*$') { $Matches[1] } else { 'It stopped without saying why. Please try again.' } }
function Get-Plural([int]$N, [string]$Word) { "$N $Word$(if ($N -ne 1) { 's' })" }
function Start-People([switch]$Refresh) {
  if (-not $S.People) { [void](Read-People) }
  if ($S.Page -ne 'PeoplePage') { $S.Mark = '' }; if ($S.People -and -not $S.Fresh -and (Test-ViewNew)) { [void](Read-People) }      # a sync has saved a newer list
  if ($S.People -and -not ($Refresh -and $S.FreshBad)) { Show-People; if ($Refresh -or $S.PeopleOld -or ((Get-Date) - $S.FreshAt).TotalMinutes -gt 1) { Start-Fresh }; return }      # shown at once, checked behind it
  if (-not $S.People -and (Test-SignedIn)) { Show-People; Start-Fresh; return }      # the page opens at once and fills when Outlook answers
  Read-PeopleNow
}
function Test-SignedIn { [bool](Test-Path -LiteralPath (Join-Path $S.Store.Root 'auth.cache')) }
# Read with the person waiting: needed when a sign-in may be asked for, or to say what is wrong
function Read-PeopleNow {
  Stop-Fresh
  Start-Engine $PeopleEngine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -List" 'Reading your contacts...' { param($c, $o)
    if ($c -ne 0) { $S.People = $null; Show-View; Show-Message 'bad' 'Your contacts could not be read' (Get-RunError $o); return }
    if (-not (Read-People)) { Show-View; Show-Message 'bad' 'Your contacts could not be read' 'Please try again.'; return }
    $S.PeopleOld = $S.FreshBad = $false; $S.FreshAt = Get-Date; Show-People }
}
# The list saved by the last read (Contacts.psm1). $false = there is none.
function Get-ViewStamp { [string](& $S.Store.GetStamp 'contacts-view.cache') }
function Test-ViewNew { $n = Get-ViewStamp; [bool]($n -and $n -cne $S.ViewStamp) }
function Read-People {
    $stamp = Get-ViewStamp; $l = Read-ContactView $S.Store.Root ([string]$S.Cfg['me']); if ($null -eq $l) { return $false }
    $S.ViewStamp = $stamp; $S.People = @{}; foreach ($p in $l) { $p.dates = Format-Who $p.dates; $S.People[$p.id] = $p; if ($S.Shares.Contains($p.id)) { if ($S.Shares[$p.id] -eq $p.shared -or -not $p.canShare) { $S.Shares.Remove($p.id) } else { $p.shared = $S.Shares[$p.id] } } }
    foreach ($k in @($S.Shares.Keys)) { if (-not $S.People.ContainsKey($k)) { $S.Shares.Remove($k) } }
    $true
}
# Bring the list up to date in the background. The person can go on working: every change is checked against Outlook itself before it is written.
function Start-Fresh { if ($S.Fresh) { return }; $S.Fresh = Start-Hidden $PeopleEngine '-List -Quiet'; $S.FreshAt = Get-Date; $freshTimer.Start(); Update-PeopleCount }
function Stop-Fresh { $freshTimer.Stop(); if ($S.Fresh) { try { if (-not $S.Fresh.HasExited) { $S.Fresh.Kill(); [void]$S.Fresh.WaitForExit(2000) } } catch {}; $S.Fresh.Dispose(); $S.Fresh = $null; $S.PeopleOld = $true } }      # what it read may be from before a change
function Reset-People { Stop-Fresh; $S.PeopleOld = $true; if ($S.Page -eq 'PeoplePage') { Update-FromView; Start-Fresh } }
# Another program (a sync, the scheduled one too) saved a newer list while this page is open: show it, at the same place
function Update-FromView { if (-not $S.People) { return }; $n = Get-ViewStamp; if (-not $n -or $n -ceq $S.ViewStamp) { return }; if (Read-People) { Sync-PeopleRows } else { $S.ViewStamp = $n } }      # one that cannot be read is not tried again until it changes
$freshTimer = New-Object Windows.Threading.DispatcherTimer; $freshTimer.Interval = [TimeSpan]::FromMilliseconds(250)
$freshTimer.add_Tick({
  if (-not $S.Fresh) { $freshTimer.Stop(); return }; if ($S.Frame -or $S.Proc) { return }                  # a question is open or a change is being made: not now
  if (-not $S.Fresh.HasExited) { if (((Get-Date) - $S.FreshAt).TotalMinutes -gt 10) { try { $S.Fresh.Kill() } catch {} }; return }
  $code = $S.Fresh.ExitCode; $S.Fresh.Dispose(); $S.Fresh = $null; $freshTimer.Stop(); $S.FreshBad = $code -ne 0; $S.PeopleOld = $S.FreshBad
  if ($S.FreshBad -and -not $S.People) { if ($S.Page -eq 'PeoplePage') { Read-PeopleNow }; return }
  if ($S.FreshBad) { Update-PeopleCount; if ($S.Page -eq 'PeoplePage') { Show-Toast 'warn' 'Outlook could not be checked, so this list may be out of date. Press Refresh to try again.' }; return }
  if ((Get-ViewStamp) -cne $S.ViewStamp -and (Read-People) -and $S.Page -eq 'PeoplePage') { Sync-PeopleRows } else { Update-PeopleCount }
})
function Find-Scroller($E) { if ($E -is [Windows.Controls.ScrollViewer]) { return $E }; for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($E); $i++) { $r = Find-Scroller ([Windows.Media.VisualTreeHelper]::GetChild($E, $i)); if ($r) { return $r } } }
function Show-People { $S.LastClick = ''; $peer = Get-Colleague; $ui.PeopleHint.Text = "Everyone in your Outlook contacts. Switch on who you want to share with $peer, or click a name to edit."
  $S.Loading = $true; if (-not $ui.PeopleFilter.Items.Count) { foreach ($t_ in 'All contacts', 'Shared', 'Not shared') { [void]$ui.PeopleFilter.Items.Add($t_) }; $ui.PeopleFilter.SelectedIndex = 0; foreach ($t_ in 'By name', 'Newest added', 'Recently changed') { [void]$ui.PeopleSort.Items.Add($t_) }; $ui.PeopleSort.SelectedIndex = 0 }; $S.Loading = $false
  Update-PeopleList; Show-Page 'PeoplePage'; Update-PeopleButtons }
function Update-PeopleList {
  if (-not $S.People) { $ui.PeopleList.ItemsSource = $null; $ui.PeopleEmpty.Text = 'Reading your contacts from Outlook...'; $ui.PeopleCount.Text = ''; return }
  $q = @($ui.PeopleSearch.Text.ToLowerInvariant() -split '\s+' | Where-Object { $_ }); $d = ($ui.PeopleSearch.Text -replace '\D', '').TrimStart('0'); $dq = $d.Length -ge 3 -and $ui.PeopleSearch.Text -notmatch '[a-zA-Z]'; $mode = $ui.PeopleFilter.SelectedIndex
  $l = @(foreach ($p in $S.People.Values) {
    $was = if ($S.Shares.Contains($p.id)) { -not $p.shared } else { [bool]$p.shared }      # as saved: a row does not vanish when it is switched
    if (($mode -eq 1 -and -not $was) -or ($mode -eq 2 -and $was)) { continue }
    $hit = $true; foreach ($x in $q) { if (-not $p.search.Contains($x)) { $hit = $false; break } }
    if ($hit -or ($dq -and $p.digits.Contains($d))) { $p }
  })
  $list = New-Object Collections.ArrayList; $by = @('', 'created', 'modified')[[Math]::Max(0, $ui.PeopleSort.SelectedIndex)]
  $sorted = if ($by) { $l | Sort-Object @{ Expression = { [string]$_.$by }; Descending = $true }, @{ Expression = { $_.name } } } else { $l | Sort-Object name }
  foreach ($p in @($sorted)) { [void]$list.Add($p) }; $ui.PeopleList.ItemsSource = $list; $ui.PeopleList.SelectedItem = $(if ($S.Mark) { @($list | Where-Object { $_.id -ceq $S.Mark })[0] })      # the one just saved stays marked
  $ui.PeopleEmpty.Text = if ($list.Count) { '' } elseif ($S.People.Count) { 'Nobody found. Try fewer letters, or show all contacts.' } else { 'Your Outlook contacts folder is empty. Press New contact to add someone.' }
  Update-PeopleCount
}
# What was just saved must be in sight: a search or filter that hides it goes, and the list moves to it
function Show-SavedRow([string]$Id) {
  $in = { @($ui.PeopleList.Items | Where-Object { $_.id -ceq $Id }).Count -gt 0 }; $S.Mark = $Id
  if (-not (& $in) -and $ui.PeopleSearch.Text) { $ui.PeopleSearch.Text = '' }; if (-not (& $in)) { $ui.PeopleFilter.SelectedIndex = 0 }
  $row = @($ui.PeopleList.Items | Where-Object { $_.id -ceq $Id })[0]; if ($row) { $ui.PeopleList.SelectedItem = $row; $win.UpdateLayout(); $ui.PeopleList.ScrollIntoView($row) }
}
function Update-PeopleCount {
  $ui.PeopleUpdating.Visibility = $(if ($S.Fresh -and $S.PeopleOld -and $S.People) { 'Visible' } else { 'Collapsed' })
  if (-not $S.People) { $ui.ShareAllBtn.IsEnabled = $ui.UnshareAllBtn.IsEnabled = $false; return }; $list = $ui.PeopleList.Items
  $on = @($list | Where-Object { $_.canShare -and -not $_.shared }).Count; $off = @($list | Where-Object { $_.canShare -and $_.shared }).Count
  $ui.ShareAllBtn.IsEnabled = $on -gt 0; $ui.ShareAllBtn.Content = $(if ($on) { "Share all $on shown" } else { 'Share all shown' })
  $ui.UnshareAllBtn.IsEnabled = $off -gt 0; $ui.UnshareAllBtn.Content = $(if ($off) { "Stop sharing all $off shown" } else { 'Stop sharing all shown' })
  $ui.PeopleCount.Text = "$(Get-Plural $list.Count 'contact')$(if ($list.Count -ne $S.People.Count) { " of $($S.People.Count)" }), $(@($S.People.Values | Where-Object { $_.shared }).Count) shared$(if ($S.Shares.Count) { ". $($S.Shares.Count) $(if ($S.Shares.Count -eq 1) { 'switch' } else { 'switches' }) not saved yet: press Save" })$(if ($S.Fresh) { '. Checking Outlook for changes...' })"
}
function Update-PeopleButtons { Update-PeopleCount; $n = $S.Shares.Count; $ui.SecondaryBtn.Visibility = $(if ($S.People) { 'Visible' } else { 'Collapsed' }); $ui.PrimaryBtn.IsEnabled = [bool]$S.People
  if ($n) { $ui.SecondaryBtn.Content = 'Undo'; $ui.PrimaryBtn.Content = "Save $(Get-Plural $n 'change')"; $ui.PrimaryBtn.Tag = 'share' } else { $ui.SecondaryBtn.Content = 'Refresh'; $ui.PrimaryBtn.Content = 'New contact'; $ui.PrimaryBtn.Tag = 'new' } }
# A switch that is not saved yet. Switching back again forgets it.
function Set-Share($Row, [bool]$On) { if (-not $Row.canShare -or [bool]$Row.shared -eq $On) { return }; $Row.shared = $On; if ($S.Shares.Contains($Row.id)) { $S.Shares.Remove($Row.id) } else { $S.Shares[$Row.id] = $On } }
# The list again, at the same place (the rows do not notice by themselves that their switch changed)
function Sync-PeopleRows { $v = Find-Scroller $ui.PeopleList; $at = if ($v) { $v.VerticalOffset } else { 0 }; Update-PeopleList; Update-PeopleButtons; if ($v) { $v.ScrollToVerticalOffset($at) } }
function Set-ShownShares([bool]$On) { foreach ($p in @($ui.PeopleList.Items)) { Set-Share $p $On }; Sync-PeopleRows }
# Shift+click: everybody between the last switch and this one gets the same
function Set-ShareRange($Row, [bool]$On, [bool]$Shift) {
  $l = @($ui.PeopleList.Items); $ids = @($l | ForEach-Object { $_.id }); $a = [array]::IndexOf($ids, $S.LastClick); $b = [array]::IndexOf($ids, $Row.id); $S.LastClick = $Row.id
  if ($Shift -and $a -ge 0 -and $b -ge 0) { foreach ($p in $l[[Math]::Min($a, $b)..[Math]::Max($a, $b)]) { Set-Share $p $On }; Sync-PeopleRows } else { Set-Share $Row $On; Update-PeopleButtons }
}
function Undo-Shares { foreach ($k in @($S.Shares.Keys)) { if ($S.People -and $S.People.ContainsKey($k)) { $S.People[$k].shared = -not $S.Shares[$k] } }; $S.Shares.Clear(); Show-People }
# Send one request to the tool that writes to Outlook, then update the list with what it says. $Done gets the result; a failure keeps the page as it is.
function Start-PeopleChange($Change, [string]$Text, [scriptblock]$Done) {
  $f = Join-Path $S.Store.Root 'contact-change.json'; [IO.File]::WriteAllText($f, ($Change | ConvertTo-Json -Depth 6)); Stop-Fresh; $S.InStep = -not (Test-ViewNew); $S.PeopleDone = $Done; $S.From = $S.Page; $S.Shared = $Change.op -in 'share', 'keep' -or $Change['share'] -or ($S.Edit -and $S.Edit.Row -and ($S.Edit.Row.shared -or $S.Edit.Row.linked))
  [IO.File]::Delete((Join-Path $S.Store.Root 'reports\contacts-result.json'))
  Start-Engine $PeopleEngine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -ChangeFile `"$f`"" $Text { param($c, $o)
    [IO.File]::Delete((Join-Path $S.Store.Root 'contact-change.json')); $r = Join-Path $S.Store.Root 'reports\contacts-result.json'
    if ($c -ne 0 -or -not (Test-Path -LiteralPath $r)) { $m = Get-RunError $o; if ($S.From -eq 'EditPage') { Show-Page 'EditPage'; Update-EditButtons; Show-EditError $m } else { Show-People; Show-Toast 'bad' $m }; return }
    $j = [IO.File]::ReadAllText($r) | ConvertFrom-Json; [IO.File]::Delete($r)
    foreach ($p in @($j.rows)) { if ($p) { $p.dates = Format-Who $p.dates; $S.People[$p.id] = $p; $S.Shares.Remove($p.id) } }; foreach ($k in @($j.removed)) { if ($k) { $S.People.Remove($k); $S.Shares.Remove($k) } }
    if ($S.InStep) { $S.ViewStamp = Get-ViewStamp }      # the saved list got the same change
    $S.Edit = $null; if ($S.Shared -and (Test-Armed)) { $S.Send = $true; $S.SentAt = [datetime]::MinValue; Set-Unsent; if ($S.NotBefore -ne [datetime]::MaxValue) { $S.NotBefore = [datetime]::MinValue; $S.Fails = 0 } }; Show-People; if ($S.From -eq 'EditPage' -and @($j.rows | Where-Object { $_ }).Count) { Show-SavedRow ([string]@($j.rows)[0].id) }; if ($S.PeopleOld) { Start-Fresh }; & $S.PeopleDone $j }
}
function Get-SendNote { if ($S.Send) { " Not on $(Get-Place) yet: see the bar below." } else { $(if (Test-Group) { ' The others get it after you and they sync.' } else { " $(Get-Colleague) gets it after you both sync." }) } }
function Save-Shares { $l = @(foreach ($k in $S.Shares.Keys) { @{ id = $k; name = $S.People[$k].name; on = [bool]$S.Shares[$k] } })
  if ($l.Count -ge 10) {
    $on = @($l | Where-Object { $_.on }).Count; $off = $l.Count - $on; $peer = Get-Colleague; $they = if (Test-Group) { 'The others get' } else { "$peer gets" }
    $text = @()
    if ($on) { $text += "Share $(Get-Plural $on 'contact') with $peer. $they everything in them, notes included." }
    if ($off) { $text += "Stop sharing $(Get-Plural $off 'contact'). Everybody keeps the copy they have." }
    $text += "If more than 20 changes wait for $(if (Test-Group) { 'somebody, they are' } else { "$peer, $peer is" }) shown the list to approve, and nothing comes in by itself on that PC until then."
    $text += 'Saving many takes a few minutes. Keep this window open.'
    if (-not (Confirm-Box ($text -join "`n`n") "Save $($l.Count) changes?" 'Save')) { return }
  }
  Start-PeopleChange @{ op = 'share'; items = $l } 'Saving...' { param($j) $bad = @($j.failed | Where-Object { $_ }); $n = @($j.rows).Count; if ($n) { Show-Toast 'good' "$(Get-Plural $n 'change') saved.$(Get-SendNote)" }; if ($bad.Count) { Show-Toast 'bad' ("Not saved:`n" + (@($bad | Select-Object -First 5) -join "`n") + $(if ($bad.Count -gt 5) { "`nand $($bad.Count - 5) more. They stay switched: press Save to try again." })) } } }

# ---- the form
$Boxes = [ordered]@{ givenName = 'FFirst'; surname = 'FLast'; displayName = 'FName'; companyName = 'FCompany'; jobTitle = 'FJob'; department = 'FDept'; mobilePhone = 'FMobile'; businessHomePage = 'FWeb'; personalNotes = 'FNotes'
  title = 'FTitle'; middleName = 'FMiddle'; generation = 'FSuffix'; nickName = 'FNick'; fileAs = 'FFileAs'; birthday = 'FBirthday'; officeLocation = 'FOffice'; profession = 'FProfession'; manager = 'FManager'; assistantName = 'FAssistant'; spouseName = 'FSpouse' }
$ListBoxes = [ordered]@{ emailAddresses = 'FEmail'; businessPhones = 'FWork'; homePhones = 'FHome'; imAddresses = 'FIm' }
$AddressBoxes = [ordered]@{ businessAddress = 'F'; homeAddress = 'FH'; otherAddress = 'FO' }; $AddressParts = [ordered]@{ street = 'Street'; city = 'City'; state = 'State'; postalCode = 'Post'; countryOrRegion = 'Country' }
function Read-Form { $f = [ordered]@{}; foreach ($k in $Boxes.Keys) { $f[$k] = $ui[$Boxes[$k]].Text.Replace("`r`n", "`n").Trim() }; foreach ($k in $ListBoxes.Keys) { $f[$k] = [string[]]@($ui[$ListBoxes[$k]].Text -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
  foreach ($k in $AddressBoxes.Keys) { $a = [ordered]@{}; foreach ($p in $AddressParts.Keys) { $a[$p] = $ui[$AddressBoxes[$k] + $AddressParts[$p]].Text.Replace("`r`n", "`n").Trim() }; $f[$k] = $a }; $f }
function Get-FormKey { (Read-Form | ConvertTo-Json -Depth 4 -Compress) + [string]$ui.FShare.IsChecked }
function Show-EditError([string]$T) { $ui.EditError.Text = $T; $ui.EditErrorBox.Visibility = $(if ($T) { 'Visible' } else { 'Collapsed' }); if ($T) { $ui.EditPage.ScrollToTop() } }
function Update-EditButtons { $ui.SecondaryBtn.Visibility = 'Visible'; $ui.SecondaryBtn.Content = 'Cancel'; $ui.PrimaryBtn.IsEnabled = $true; $ui.PrimaryBtn.Content = 'Save'; $ui.PrimaryBtn.Tag = 'person' }
function Show-Edit($Row) {      # $null = a new contact
  $f = if ($Row) { $Row.fields } else { $null }; $peer = Get-Colleague; $S.Loading = $true
  foreach ($k in $Boxes.Keys) { $ui[$Boxes[$k]].Text = $(if ($f) { [string]$f.$k } else { '' }) }; foreach ($k in $ListBoxes.Keys) { $ui[$ListBoxes[$k]].Text = $(if ($f) { @($f.$k) -join "`r`n" } else { '' }) }; foreach ($k in $AddressBoxes.Keys) { foreach ($p in $AddressParts.Keys) { $ui[$AddressBoxes[$k] + $AddressParts[$p]].Text = $(if ($f) { [string]$f.$k.$p } else { '' }) } }
  $ui.FShare.IsChecked = [bool]($Row -and $Row.shared); $ui.FShare.IsEnabled = (-not $Row -or $Row.canShare); $ui.FShareText.Text = "Share with $peer"
  $ui.FShareHint.Text = Format-Said $(if ($Row -and $Row.going) { "This contact goes at the next sync, and $peer is asked about their copy." } elseif ($Row -and -not $Row.canShare) { 'It is marked Private in Outlook, so it cannot be shared.' } else { "$peer gets everything on this page, notes included. Switch it off and you $(if (Test-Group) { 'keep a copy of your own' } else { 'each keep your own copy' })." })
  $ui.EditDates.Text = $(if ($Row) { [string]$Row.dates } else { '' })
  $ui.EditTitle.Text = if ($Row) { $Row.name } else { 'New contact' }; $ui.EditExtra.Visibility = $(if ($Row) { 'Visible' } else { 'Collapsed' }); $ui.DeleteBtn.Content = $(if ($Row -and $Row.going) { 'Keep it after all' } else { 'Delete contact' })
  $S.AutoName = "$($ui.FFirst.Text) $($ui.FLast.Text)".Trim(); $S.Loading = $false; $S.Edit = @{ Row = $Row; Start = (Read-Form); Key = (Get-FormKey) }; $ui.Toasts.Children.Clear(); Show-EditError ''; Show-Page 'EditPage'; Update-EditButtons; $ui.EditPage.ScrollToTop(); [void]$ui.FFirst.Focus()
}
function Test-Dirty { $S.Page -eq 'EditPage' -and $S.Edit -and (Get-FormKey) -cne $S.Edit.Key }
function Test-Leave { if (-not (Test-Dirty)) { return $true }; [bool](Confirm-Box 'What you typed on this page has not been saved.' 'Discard your changes?' 'Discard' 'Keep editing') }
function Save-Person {
  if (-not (Test-Dirty)) { if ($S.Edit.Row) { Show-People } else { Show-EditError 'Fill in at least a name, a company or an email address.' }; return }
  $f = Read-Form; $row = $S.Edit.Row; $start = $S.Edit.Start
  if (-not $f.displayName) { $f.displayName = if ($f.companyName) { $f.companyName } elseif ($f.emailAddresses.Count) { $f.emailAddresses[0] } else { '' } }
  if (-not $f.displayName) { Show-EditError 'Fill in at least a name, a company or an email address.'; return }
  if ($f.birthday) { $d = [datetime]::MinValue; if (-not [datetime]::TryParseExact($f.birthday, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { Show-EditError 'Write the birthday as year-month-day, for example 1980-02-03.'; return } }
  $new = @($f.emailAddresses | Where-Object { -not $row -or @($row.fields.emailAddresses) -notcontains $_ })
  foreach ($m_ in $new) { if ($m_ -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Show-EditError "`"$m_`" does not look like an email address."; return } }
  if ($f.emailAddresses.Count -gt 3) { Show-EditError 'Outlook keeps at most three email addresses per contact.'; return }
  foreach ($m_ in $new) { $twin = @($S.People.Values | Where-Object { (-not $row -or $_.id -ne $row.id) -and @($_.fields.emailAddresses) -contains $m_ })[0]
    if ($twin) { if (-not (Confirm-Box "$($twin.name) already has the email address $m_." 'You may already have this person' 'Save anyway' 'Go back')) { return }; break } }
  $share = [bool]$ui.FShare.IsChecked
  if (-not $row) { $ch = @{ op = 'create'; fields = $f; share = $share } }
  else { $same = { param($a, $b) (ConvertTo-Json @($a) -Compress) -ceq (ConvertTo-Json @($b) -Compress) }; $w = @{}; $b4 = @{}; foreach ($k in $f.Keys) { if (-not (& $same $f[$k] $start[$k])) { $w[$k] = $f[$k]; $b4[$k] = $start[$k] } }
    $ch = @{ op = 'save'; id = $row.id; fields = $w; before = $b4; share = $(if ($ui.FShare.IsEnabled) { $share } else { $null }) } }
  $S.Told = $share; Start-PeopleChange $ch 'Saving...' { param($j) Show-Toast 'good' "Saved.$(if ($S.Told) { Get-SendNote })" }
}
function Remove-Person {
  $row = $S.Edit.Row; $peer = Get-Colleague
  if ($row.going) { Start-PeopleChange @{ op = 'keep'; id = $row.id } 'Saving...' { param($j) Show-Toast 'good' 'The contact stays' }; return }
  if ($row.linked -and $row.shared) {
    $for = if (Test-Group) { 'For everybody' } else { 'For both of us' }
    $a = Confirm-Box "$peer has this contact too.`n`n${for}: it leaves your Outlook now, and $peer is asked whether to delete it too or keep it privately. If $peer has just changed it, it is kept.`n`nOnly my copy: it is deleted from your Outlook now, and $peer keeps theirs." "Delete $($row.name)?" $for 'Cancel' 'Only my copy'
  } else { $a = Confirm-Box 'It is deleted from your Outlook now. You can put it back later with Restore contacts.' "Delete $($row.name)?" 'Delete'; if ($a) { $a = 'alt' } }
  if (-not $a) { return }; $S.Told = ($a -isnot [string])
  $S.Gone = $row.name; $S.GoneId = $row.id
  Start-PeopleChange @{ op = 'delete'; id = $row.id; both = $S.Told; asked = [bool]($row.linked -and $row.shared) } 'Deleting...' { param($j) if ($j.PSObject.Properties['ask']) { Show-Edit $S.People[$S.GoneId]; Remove-Person; return }; if (-not $S.Told) { Add-ChangeLog $S.Store @(@{ dir = 'in'; kind = 'delete'; name = $S.Gone; details = @('You deleted your own copy on the Contacts page.') }) '' }; Show-Toast 'good' $(if ($S.Told) { "Deleting it, and asking $(Get-Colleague) about their copy..." } else { 'Deleted. Restore contacts can bring it back.' }) }
}

# ---------------------------------------------------------------- deletes page
# A delete made by the colleague never happens by itself: it waits here. Also here: contacts that vanished on my side, and my own deletes the colleague has not answered.
function Set-Pending($V) {
  if ($V) { $S.Group = @($V['people'] | Where-Object { $_ }); $S.Bad = @($V['bad'] | Where-Object { $_ }); if ($V['peerLastWho']) { $S.PeerLastWho = $V.peerLastWho } }
  if (-not $V -or ($V.status -notin 'ok', 'errors', 'needs-approval', 'plan-changed' -and -not $V['partial'] -and -not $V['notUploaded'])) { return }      # without a readable file from the colleague nothing is known
  $n = Get-PendingCount; $S.Pending = @{ deletes = @($V.attention.deletes | Where-Object { $_ }); missing = @($V.attention.missing | Where-Object { $_ }); sent = @($V['sentDeletes'] | Where-Object { $_ }) }; if ($V['peerLastSync']) { $S.PeerLast = $V.peerLastSync }
  $keys = @(@($S.Pending.deletes | ForEach-Object { "delete:$($_.sid)" }) + @($S.Pending.missing | ForEach-Object { "missing:$($_.sid)" })); foreach ($k in @($S.DelChoices.Keys)) { if ($keys -notcontains $k) { $S.DelChoices.Remove($k) } }
  if ($n -ne (Get-PendingCount) -and $S.View) { $S.Stale = $true }; Update-Badges
}
function Get-PendingCount { $S.Pending.deletes.Count + $S.Pending.missing.Count }
function Update-Badges { $n = Get-PendingCount; $dot = [char]0x2022; $ui.DeletesBtn.Content = $(if ($n) { "Deletes  $dot  $n" } else { 'Deletes' }); $p = @($S.Issues).Count; $ui.ActivityBtn.Content = $(if ($p) { "Activity  $dot  $(Get-Plural $p 'problem')" } else { 'Activity' }) }
function Add-PendingCard {
  $n = Get-PendingCount; if (-not $n) { return }; $c = New-Card; $c.Margin = '0,16,0,0'; $c.BorderBrush = '#EDD694'; $d = New-Object Windows.Controls.DockPanel
  $b = New-Object Windows.Controls.Button; $b.Style = $win.FindResource('Btn'); $b.Content = 'Look at them'; $b.Margin = '20,0,0,0'; $b.VerticalAlignment = 'Center'; $b.add_Click({ $ui.DeletesSearch.Text = ''; Show-Deletes }); [Windows.Controls.DockPanel]::SetDock($b, 'Right'); [void]$d.Children.Add($b)
  $p = New-Object Windows.Controls.StackPanel; [void]$d.Children.Add($p); [void]$p.Children.Add((New-Text "$(Get-Plural $n 'delete') need$(if ($n -eq 1) { 's' }) your decision" 16 -Bold)); Add-Note $p 'Nothing is removed from your Outlook until you say so.'
  $c.Child = $d; [void]$ui.Body.Children.Add($c)
}
function Format-Day([string]$Iso) { if (-not $Iso) { return '' }; $t_ = ([datetime]$Iso).ToLocalTime(); $n = ((Get-Date).Date - $t_.Date).Days; if ($n -le 0) { 'today' } elseif ($n -eq 1) { 'yesterday' } else { "on $($t_.ToString('d MMMM', [Globalization.CultureInfo]::InvariantCulture))" } }
function Add-DeleteHeading([string]$T, [string]$Hint) { $h = New-Text $T 17 -Bold; $h.Margin = $(if ($ui.DeletesBody.Children.Count) { '2,28,0,2' } else { '2,4,0,2' }); [void]$ui.DeletesBody.Children.Add($h); $x = New-Text $Hint 13 '#556170'; $x.Margin = '2,0,0,12'; [void]$ui.DeletesBody.Children.Add($x) }
# Search, and one press for everything the search shows
function Select-Found($Items) {
  $q = @($ui.DeletesSearch.Text.ToLowerInvariant() -split '\s+' | Where-Object { $_ }); if (-not $q.Count) { return @($Items) }
  @($Items | Where-Object { $t_ = "$($_.name) $(if ($_['card']) { Format-Card $_.card })".ToLowerInvariant(); $hit = $true; foreach ($w in $q) { if (-not $t_.Contains($w)) { $hit = $false; break } }; $hit })
}
function Add-BulkRow($Found, [int]$All, [string]$Kind, $Options) {
  if ($All -lt 2 -or -not $Found.Count) { return }
  $w = New-Object Windows.Controls.WrapPanel; $w.Margin = '0,0,0,8'; $which = if ($Found.Count -lt $All) { "the $($Found.Count) found" } else { "all $All" }
  foreach ($o in $Options) { $b = New-Object Windows.Controls.Button; $b.Style = $win.FindResource('Btn'); $b.Padding = '14,7'; $b.Margin = '0,0,10,6'; $b.Content = "$($o[0]) $which"; $b.Tag = @($Kind, $o[1], @($Found | ForEach-Object { $_.sid }))
    $b.add_Click({ $k, $v, $ids = $this.Tag; foreach ($id in $ids) { $S.DelChoices["${k}:$id"] = $v }; Show-Deletes }); [void]$w.Children.Add($b) }
  [void]$ui.DeletesBody.Children.Add($w)
}
function Add-DeleteCard($X, [string]$Kind, [string]$Since, $Options) {
  $c = New-Card; $c.Padding = '18,12'; $c.Margin = '0,0,0,8'; $p = $c.Child; [void]$p.Children.Add((New-Text ([string]$X.name) 15 -Bold))
  $l = @((Format-Card $X.card), $Since | Where-Object { $_ }) -join "  $([char]0x2022)  "; if ($l) { Add-Note $p $l }
  $row = New-ChoiceRow "${Kind}:$($X.sid)" $Options 'DelChoices'; $row.Margin = '0,8,0,-10'; [void]$p.Children.Add($row); [void]$ui.DeletesBody.Children.Add($c)
}
function Add-More([int]$Count, [int]$Max) { if ($Count -gt $Max) { [void]$ui.DeletesBody.Children.Add((New-Text "... and $($Count - $Max) more. Search to find them; the buttons for all include them." 14 '#556170')) } }
function Show-Deletes {
  $peer = Get-Colleague; $P_ = $S.Pending; $ui.DeletesBody.Children.Clear(); $ui.DeletesHint.Text = "When $(if (Test-Group) { 'somebody' } else { $peer }) deletes a contact you share, your copy stays until you decide here."; $max = 200
  $ui.DeletesFindRow.Visibility = $(if ((Get-PendingCount) -gt 5 -or $ui.DeletesSearch.Text) { 'Visible' } else { 'Collapsed' })
  $gone = @(Select-Found $P_.deletes); $lost = @(Select-Found $P_.missing)      # one found must count as one, not as its number of fields
  if ($gone.Count) {
    Add-DeleteHeading "Deleted by $peer ($($P_.deletes.Count))" "Delete your copy too, or keep it for yourself. A copy you keep is no longer shared$(if (-not (Test-Group)) { " with $peer" })."
    Add-BulkRow $gone $P_.deletes.Count 'delete' @(@('Choose delete for', 'approve'), @('Choose keep for', 'keep'))
    foreach ($x in @($gone | Select-Object -First $max)) { Add-DeleteCard $x 'delete' "$(if ((Test-Group) -and $x['by']) { "Deleted by $(Format-Who $x.by). " })Waiting since $((Format-Day $x.since) -replace '^on ', '')" @(@('Delete my copy too', 'approve'), @('Keep it just for me', 'keep')) }
    Add-More $gone.Count $max
  }
  if ($lost.Count) {
    Add-DeleteHeading "No longer in your Contacts ($($P_.missing.Count))" "These were deleted or moved in your Outlook. $(if (Test-Group) { 'The others are asked about their copies.' } else { "$peer is asked about their copy." }) You can still put them back. When many disappear at once, nobody is asked until you say so."
    $only = if (Test-Group) { 'Only the others keep' } else { "Only $peer keeps" }
    Add-BulkRow $lost $P_.missing.Count 'missing' @(@('Put back', 'restore'), @('I meant to delete', 'delete'), @($only, 'unshare'))
    foreach ($x in @($lost | Select-Object -First $max)) { Add-DeleteCard $x 'missing' '' @(@('Put it back', 'restore'), @('I meant to delete it', 'delete'), @("$only it", 'unshare')) }
    Add-More $lost.Count $max
  }
  if (-not $gone.Count -and -not $lost.Count -and (Get-PendingCount)) { [void]$ui.DeletesBody.Children.Add((New-Text 'Nothing found. Try fewer letters.' 14 '#556170')) }
  if ($P_.sent.Count -and -not $ui.DeletesSearch.Text) {
    Add-DeleteHeading "Waiting for $peer ($($P_.sent.Count))" "You deleted these. $(if (Test-Group) { 'Everybody decides for their own copy.' } else { "$peer decides whether to delete their copy or keep it for themselves." }) There is nothing for you to do."
    $c = New-Card; $c.Padding = '22,6'; [void]$ui.DeletesBody.Children.Add($c)
    foreach ($x in @($P_.sent | Select-Object -First $max)) { $t_ = New-Text "$($x.name)" 15; $t_.Margin = '0,8'; $r = New-Object Windows.Documents.Run "    deleted $(Format-Day $x.at)$(if ((Test-Group) -and $x['who']) { ", waiting for $(Join-Names @($x.who | ForEach-Object { Get-Name $_ }))" })"; $r.Foreground = '#556170'; $r.FontSize = 13; [void]$t_.Inlines.Add($r); [void]$c.Child.Children.Add($t_) }
  }
  if (-not $ui.DeletesBody.Children.Count) { $c = New-Card; [void]$c.Child.Children.Add((New-Text 'No deletes are waiting' 16 -Bold)); Add-Note $c.Child "If $(if (Test-Group) { 'somebody' } else { $peer }) deletes a shared contact, it appears here and you decide what happens to your copy."; [void]$ui.DeletesBody.Children.Add($c) }
  Show-Page 'DeletesPage'; Update-DeleteButtons
}
$findTimer = New-Object Windows.Threading.DispatcherTimer; $findTimer.Interval = [TimeSpan]::FromMilliseconds(250); $findTimer.add_Tick({ $findTimer.Stop(); if ($S.Page -eq 'DeletesPage') { Show-Deletes } })      # not at every letter: the list can be long
function Update-DeleteButtons {
  $v = @($S.DelChoices.Values); $c = @{}; foreach ($x in $v) { $c[$x] = 1 + [int]$c[$x] }; $peer = Get-Colleague
  $t_ = @(if ($c['approve']) { "delete $($c['approve'])" }; if ($c['keep']) { "keep $($c['keep'])" }; if ($c['restore']) { "put back $($c['restore'])" }; if ($c['delete']) { "confirm $($c['delete'])" }; if ($c['unshare']) { "leave $($c['unshare']) to $peer" }) -join ', '
  $ui.PrimaryBtn.Tag = 'deletes'; $ui.PrimaryBtn.IsEnabled = [bool]$v.Count; $ui.PrimaryBtn.Content = $(if ($t_) { $t_.Substring(0, 1).ToUpper() + $t_.Substring(1) } elseif (Get-PendingCount) { 'Choose what to do' } else { 'Nothing to decide' })
  $ui.PrimaryBtn.Visibility = $(if (Get-PendingCount) { 'Visible' } else { 'Collapsed' })
  $ui.SecondaryBtn.Content = 'Clear my choices'; $ui.SecondaryBtn.Visibility = $(if ($v.Count) { 'Visible' } else { 'Collapsed' })
}
function Start-Deletes {
  if (-not $S.DelChoices.Count) { return }
  if ($S.DelChoices.Count -ge 10) {
    $n = @{}; foreach ($v_ in $S.DelChoices.Values) { $n[$v_]++ }; $peer = Get-Colleague; $asked = if (Test-Group) { 'the others are' } else { "$peer is" }
    $text = @()
    if ($n['approve']) { $text += "$(Get-Plural $n['approve'] 'contact') will be removed from your Outlook. A backup is made first, and Restore contacts can bring them back." }
    if ($n['keep']) { $text += "$(Get-Plural $n['keep'] 'contact') will be kept just for you and no longer shared." }
    if ($n['delete']) { $text += "For $(Get-Plural $n['delete'] 'contact') you removed yourself, $asked asked to delete their copies." }
    if ($n['unshare']) { $text += "$(Get-Plural $n['unshare'] 'contact') you removed will stay out of your Outlook and stop being shared. $(if (Test-Group) { 'The others keep' } else { "$peer keeps" }) them." }
    if ($n['restore']) { $text += "$(Get-Plural $n['restore'] 'contact') will be put back in your Outlook." }
    $title = if ($n['approve']) { "Delete $(Get-Plural $n['approve'] 'contact')?" } else { "Carry out $($S.DelChoices.Count) choices?" }
    if (-not (Confirm-Box ($text -join "`n`n") $title $(if ($n['approve']) { 'Delete' } else { 'Carry out' }))) { return }
  }
  if (-not (Confirm-Armed)) { return }
  Set-PeerDecisions $S.Store $S.DelChoices
  Start-Engine $Engine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -Live -DeletesOnly" 'Making the changes...' { param($c, $o)
    $v = Get-StoreJson $S.Store 'reports/preview.json'; $S.HealthAt = [datetime]::MinValue
    if ($v -and $v['notUploaded'] -and ([datetime]$v.generated).ToUniversalTime() -ge $S.Started.AddSeconds(-2)) { $S.DelChoices.Clear(); Reset-People; Set-Owed; $S.View = $null; Set-Pending $v; $S.Stale = $true; Show-Deletes; Show-Toast 'warn' "Your Outlook is updated, but it was not sent to $(Get-Place) yet. It is tried again."; return }
    if ($c -ne 0 -or -not $v -or -not $v['deletesOnly'] -or ([datetime]$v.generated).ToUniversalTime() -lt $S.Started.AddSeconds(-2) -or -not $v.applied -or ($v.status -like 'peer-snapshot*' -and -not $v['partial'])) {
      $none = @{}; foreach ($k in @($S.DelChoices.Keys)) { $none[$k] = '' }; Set-PeerDecisions $S.Store $none      # nothing may be deleted later on, unseen
      Show-Deletes; Show-Toast 'bad' "Not done: $(if ($c -ne 0) { Get-RunError $o } elseif ($o -match 'Another run is active') { 'a sync is running, probably the automatic one. Try again in a minute.' } else { [string]$v.message })`nYour choices are still here." ; return
    }
    $n = $S.DelChoices.Count; $bad = @($v.failed).Count; $S.DelChoices.Clear(); $ui.DeletesSearch.Text = ''; $S.Send = $false; if (-not (Read-Left)) { $S.SentAt = Get-Date }; Reset-People; $S.Look = $true; if ($S.View -and -not $S.View.applied) { $S.View = $null }; Set-Pending $v; $S.Stale = $true; Show-Deletes
    if ($bad) { Show-Toast 'bad' "$(Get-Plural $bad 'contact') could not be changed. They are still listed here; please try again." } else { Show-Toast 'good' "Done: $(Get-Plural $n 'decision') carried out. Restore contacts can bring back what was deleted." }
  }
}

# ---------------------------------------------------------------- activity page: does everything work, what happened, what to send to someone who helps
function Update-Health([switch]$Task, [switch]$NoTask) {
  $S.HealthAt = Get-Date; $S.Health = Get-Health $S.Store
  if (-not $NoTask -and ($Task -or ((Get-Date) - $S.TaskAt).TotalMinutes -gt 30)) { $S.TaskAt = Get-Date; $S.Task = Get-AutoSyncInfo; if ($S.Task -and ($S.Task.moved -or $S.Task.old) -and -not $TestHook) { try { Enable-AutoSync $CodeDir; $S.Task = Get-AutoSyncInfo } catch {} } }      # the program was moved to another folder and Windows still started it at the old place, or the task is from an older version
  $S.Issues = @(Get-Issues $S.Health (Format-Said (Get-Colleague)) $S.PeerLast $S.Task -Silent $(if ((Test-Group) -and $S.PeerLastWho) { Get-Name $S.PeerLastWho }) -Bad $(if (Test-Group) { Join-Names @($S.Bad | ForEach-Object { Get-Name $_ }) })); foreach ($l in @($S.Issues | Where-Object { $_.id -eq 'lists' })) { $t = $l.text; if ($S.Cfg -and $S.Cfg['me']) { $t = [regex]::Replace($t, '(?<![\w.@-])' + [regex]::Escape($S.Cfg['me']) + '(?![\w-])', 'you') }; $l.text = Format-Who $t }; Update-Badges
  $i = @($S.Issues | Where-Object { $_.level -eq 'bad' -or $_.id -in 'offline', 'busy', 'lists' })[0]; $id = if ($i) { $i.id } else { '' }
  if ($id -ne $S.ToldIssue) { $S.ToldIssue = $id; if ($id -and $S.Page -ne 'ActivityPage') { $say = if ($id -eq 'lists') { 'The Activity page says who is missing.' } else { $i.text }; Show-Toast 'warn' "$($i.title). $say"; Show-Alert $i.title $say } }
}
# A Windows notification while the window is minimised or behind something else
function Show-Alert([string]$Title, [string]$Text) {
  if ($win.IsActive -or $TestHook) { return }
  try { Add-Type -AssemblyName System.Windows.Forms, System.Drawing; if ($S.Icon) { $S.Icon.Dispose() }; $S.Icon = New-Object Windows.Forms.NotifyIcon; $S.Icon.Icon = [Drawing.SystemIcons]::Information; $S.Icon.Text = 'Contact Sync'; $S.Icon.Visible = $true
    $S.Icon.add_BalloonTipClicked({ if ($win.WindowState -eq 'Minimized') { $win.WindowState = 'Normal' }; [void]$win.Activate() }); $S.Icon.ShowBalloonTip(10000, $Title, $Text, 'Info')
    $k = New-Object Windows.Threading.DispatcherTimer; $k.Interval = [TimeSpan]::FromSeconds(20); $k.Tag = $S.Icon; $k.add_Tick({ $this.Stop(); $this.Tag.Dispose() }); $k.Start() } catch {}
}
function Format-When($Utc) { if (-not $Utc) { return 'Not yet' }; $t_ = ([datetime]$Utc).ToLocalTime(); $n = ((Get-Date).Date - $t_.Date).Days; $c = [Globalization.CultureInfo]::InvariantCulture; $(if ($n -eq 0) { 'Today' } elseif ($n -eq 1) { 'Yesterday' } else { $t_.ToString('dddd d MMMM', $c) }) + $t_.ToString(', HH:mm', $c) }
function Add-Fact($Panel, [string]$Label, [string]$Value) { $r = New-Object Windows.Controls.DockPanel; $r.Margin = '0,7'; $a = New-Text $Label 14 '#556170'; $a.Width = 210; [void]$r.Children.Add($a); [void]$r.Children.Add((New-Text $Value 14)); [void]$Panel.Children.Add($r) }
function New-Dot([string]$Level) { $b = New-Object Windows.Controls.Border; $b.Width = $b.Height = 26; $b.CornerRadius = 13; $b.Margin = '0,1,14,0'; $b.VerticalAlignment = 'Top'; $b.Background = $Looks[$Level][2]; $x = New-Text ([string][char]$Looks[$Level][3]) 12 'White'; $x.FontFamily = 'Segoe MDL2 Assets'; $x.HorizontalAlignment = 'Center'; $x.VerticalAlignment = 'Center'; $b.Child = $x; $b }
# Shown at once with what is already known; then Windows is asked about its scheduled task, and the page is redrawn only if the answer is new.
function Show-Activity {
  Update-Health -NoTask; Write-ActivityPage; $ui.ActivityPage.ScrollToTop()
  [void]$win.Dispatcher.BeginInvoke([Action]{ if ($S.Page -ne 'ActivityPage') { return }; $first = $S.TaskAt -eq [datetime]::MinValue; $was = $S.Task | ConvertTo-Json -Compress; Update-Health -Task; if ($first -or ($S.Task | ConvertTo-Json -Compress) -cne $was) { Write-ActivityPage } }, [Windows.Threading.DispatcherPriority]::Background)
}
function Add-HistoryCard($Panel) {
  $h_ = New-Text 'Your contacts: what was synced, linked and deleted' 17 -Bold; $h_.Margin = '2,26,0,12'; [void]$Panel.Children.Add($h_)
  $c = New-Card; $c.Padding = '22,4'; [void]$Panel.Children.Add($c); $n = 0
  foreach ($e in @(Read-ChangeLog $S.Store 100)) {
    $way = if ($e['dir'] -eq 'out') { "Sent to $(Get-Colleague)" } else { 'In your Outlook' }
    Add-Change $c.Child @{ kind = $e['kind']; name = $e['name']; details = @(@("$way, $((Format-When $e['at']).Replace('Today', 'today').Replace('Yesterday', 'yesterday'))") + @($e['details'] | Where-Object { $_ } | Select-Object -First 5)) } $true; $n++
  }
  if (-not $n) { $x = New-Text 'Nothing yet. Contacts appear here after a sync changes them.' 14 '#556170'; $x.Margin = '0,12'; [void]$c.Child.Children.Add($x) }
}
function Write-ActivityPage {
  $peer = Get-Colleague; $B_ = $ui.ActivityBody; $B_.Children.Clear(); $h = $S.Health
  $cards = @(if (@($S.Issues).Count) { $S.Issues } elseif ($h.fails) { @{ level = 'warn'; title = 'The last try did not work'; text = (Format-Failure $h.failKind) } } elseif ($h.count) { @{ level = 'good'; title = 'Everything is working'; text = '' } } else { @{ level = ''; title = 'Nothing has happened yet'; text = 'Press Sync, then Check for changes.' } })
  foreach ($i in $cards) { $c = New-Card; $c.Background = $Looks[$i.level][0]; $c.BorderBrush = $Looks[$i.level][1]; $d = New-Object Windows.Controls.DockPanel; $c.Child = $d; [void]$d.Children.Add((New-Dot $i.level)); $p = New-Object Windows.Controls.StackPanel; [void]$d.Children.Add($p); [void]$p.Children.Add((New-Text $i.title 16 -Bold)); if ($i.text) { $x = New-Text $i.text 14 '#3D4856'; $x.Margin = '0,3,0,0'; [void]$p.Children.Add($x) }; [void]$B_.Children.Add($c) }
  $c = New-Card; $c.Padding = '22,11'; [void]$B_.Children.Add($c); $p = $c.Child; Read-Beat
  Add-Fact $p 'Last sync or check that worked' (Format-When $h.lastOk); if (Test-Group) { foreach ($q in $S.Peers) { $i = @($S.Group | Where-Object { $_.who -eq $q })[0]; Add-Fact $p "$(Get-Name $q)'s file updated" $(if (-not $i) { 'Not known yet' } elseif ($i.last) { Format-When $i.last } elseif ($i.state -eq 'none') { 'Not yet' } else { 'File cannot be read' }) } }
  else { Add-Fact $p "$peer's file updated" $(if ($S.PeerLast) { Format-When $S.PeerLast } else { 'Not known yet' }) }
  $got = Get-Receipt; Add-Fact $p 'What you sent' $(if ($got) { $got } elseif ($S.Send -or $S.Left) { "Not all on $(Get-Place) yet" } else { 'Not known whether they have arrived' })
  Add-Fact $p 'While this window is open' $(if (-not $S.Watch) { 'Starts after your first check' } elseif ($S.Beat -and $S.Beat['ok']) { "Watching for changes, last look $((Format-When $S.Beat.at) -replace '^Today, ', 'at ')" } elseif ($S.Beat) { 'No connection right now, trying again by itself' } else { 'Starting' })
  Add-Fact $p 'While it is closed' $(if ($S.TaskAt -eq [datetime]::MinValue) { 'Looking...' } elseif (-not $S.Task) { 'Nothing: automatic sync is off' } elseif (-not $S.Task.works) { 'Automatic sync is on, but Windows does not start it' } else { "Automatic sync, next at $($S.Task.next)" })
  Add-Fact $p 'Waiting for your decision' $(if ((Get-PendingCount) -or (Get-Questions)) { @($(if (Get-PendingCount) { Get-Plural (Get-PendingCount) 'delete' }), $(if (Get-Questions) { Get-Plural (Get-Questions) 'question' }) | Where-Object { $_ }) -join ', ' } else { 'Nothing' })
  Add-HistoryCard $B_
  $h_ = New-Text 'Sync runs' 17 -Bold; $h_.Margin = '2,26,0,12'; [void]$B_.Children.Add($h_)
  $l = @(Read-Activity $S.Store | Where-Object { -not ($_['kind'] -in 'look', 'live' -and $_['status'] -eq 'ok' -and -not [int]$_['in'] -and -not [int]$_['out'] -and -not $_['repaired']) } | Select-Object -First 60)      # background checks that found nothing say nothing
  $c = New-Card; $c.Padding = '22,4'; [void]$B_.Children.Add($c); if (-not $l.Count) { $x = New-Text 'Nothing yet.' 14 '#556170'; $x.Margin = '0,12'; [void]$c.Child.Children.Add($x) }
  foreach ($e in $l) { $f = Format-Activity $e $peer; $r = New-Object Windows.Controls.Border; $r.Padding = '0,12'; if ($c.Child.Children.Count) { $r.BorderBrush = '#E9ECF0'; $r.BorderThickness = '0,1,0,0' }; $d = New-Object Windows.Controls.DockPanel; $r.Child = $d; [void]$d.Children.Add((New-Dot $f.level))
    $w = New-Text (Format-When $e['at']) 13 '#556170'; $w.Margin = '16,2,0,0'; [Windows.Controls.DockPanel]::SetDock($w, 'Right'); [void]$d.Children.Add($w); $p = New-Object Windows.Controls.StackPanel; [void]$d.Children.Add($p); [void]$p.Children.Add((New-Text $f.title 15 -Bold)); if ($f.text) { Add-Note $p $f.text }; [void]$c.Child.Children.Add($r) }
  Show-Page 'ActivityPage'; $ui.PrimaryBtn.IsEnabled = $true; $ui.PrimaryBtn.Tag = 'log'; $ui.PrimaryBtn.Content = 'Open the full log'; $ui.SecondaryBtn.Visibility = 'Collapsed'
}
# Everything that opens something outside the window goes through here. A test run opens nothing on the PC it runs on.
function Start-Outside([string]$What, [string]$With) { if ($TestHook) { return }; if ($With) { Start-Process $What $With } else { Start-Process $What } }
function Open-Log { $f = Join-Path $S.Store.Root 'logs\latest.txt'; if (Test-Path -LiteralPath $f) { Start-Outside notepad.exe "`"$f`"" } else { Show-Toast '' 'There is no log yet. The first check writes it.' } }

# ---------------------------------------------------------------- live: send after a save, notice what the colleague sends
# A small background process (Watch-Changes.ps1) writes watch.json when something changed. Then a "quiet" sync runs without disturbing the person:
#   auto  automatic sync is on: the same careful run as the scheduled one (small adds and updates; deletes and anything unusual wait)
#   send  after a save, automatic sync off: only publishes what I share (-SendOnly)
#   look  automatic sync off: changes nothing, only finds out whether there is something to show
function Start-Watcher {
  if ($S.Watch -and -not $S.Watch.HasExited) { return }; if (-not (Test-Armed)) { return }; if ($S.Watch) { $S.Watch.Dispose() }; $S.WatchAt = Get-Date
  [IO.File]::Delete((Join-Path $S.Store.Root 'watch.json')); $S.Seen = $null; $S.Watch = Start-Hidden $WatchEngine "-ParentId $PID"
}
function Stop-Watcher { if ($S.Watch) { try { if (-not $S.Watch.HasExited) { $S.Watch.Kill() } } catch {}; $S.Watch.Dispose(); $S.Watch = $null }; $S.Want = $S.Look = $false }      # what still has to be sent stays owed
function Start-Hidden([string]$Script, [string]$More) {
  $i = New-Object Diagnostics.ProcessStartInfo 'powershell.exe'; $i.UseShellExecute = $false; $i.CreateNoWindow = $true; $i.WorkingDirectory = [IO.Path]::GetTempPath()
  $i.Arguments = "-STA -NoProfile -ExecutionPolicy Bypass -File `"$Script`" -Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" $More"; [Diagnostics.Process]::Start($i)
}
function Read-Beat { $f = Join-Path $S.Store.Root 'watch-beat.json'; $S.Beat = $null; if ($S.Watch -and [IO.File]::Exists($f) -and [IO.File]::GetLastWriteTime($f) -ge $S.WatchAt) { try { $S.Beat = ConvertTo-Hashtable ([IO.File]::ReadAllText($f) | ConvertFrom-Json) } catch {} } }
# The watcher must not die or hang unnoticed: start it again, later and later if it keeps failing. Without a sign-in it cannot work, so then it waits for the person.
function Test-Watcher {
  if (-not $S.Watch) { return }
  if ($S.Watch.HasExited) {
    if ($S.Watch.ExitCode -eq 3) { if ($S.WatchNext -ne [datetime]::MaxValue) { $S.WatchNext = [datetime]::MaxValue; $S.Want = $true }; return }      # one quiet sync notes the reason, and that tells the person
    if ($S.WatchNext -eq [datetime]::MaxValue -or $S.WatchNext -lt $S.WatchAt) { if (((Get-Date) - $S.WatchAt).TotalMinutes -gt 30) { $S.WatchTries = 0 }; $S.WatchNext = (Get-Date).AddSeconds([Math]::Min(900, $WatchWait * [Math]::Pow(2, $S.WatchTries))); $S.WatchTries++ }
    if ((Get-Date) -ge $S.WatchNext) { $seen = $S.Seen; $S.WatchNext = [datetime]::MinValue; Start-Watcher; $S.Seen = $seen }; return      # what was already seen stays seen, what changed meanwhile is noticed
  }
  if (((Get-Date) - $S.WatchAt).TotalMinutes -gt 12) { $f = Join-Path $S.Store.Root 'watch-beat.json'; if (-not [IO.File]::Exists($f) -or ((Get-Date) - [IO.File]::GetLastWriteTime($f)).TotalMinutes -gt 12) { try { $S.Watch.Kill(); [void]$S.Watch.WaitForExit(2000) } catch {} } }
}
$WatchWait = 5
function Set-Unsent { try { [IO.File]::WriteAllText((Join-Path $S.Store.Root 'unsent.txt'), 'A save still has to be sent to the colleague.') } catch {} }      # removed by the sync that sends it; still there at the next start = send it then
function Set-New([bool]$On) { $S.New = $On; $ui.HomeBtn.Content = $(if ($On) { "Sync  $([char]0x2022)  new" } else { 'Sync' }) }
function Get-ViewKey($V) { if (-not $V) { return '' }; $a = $V.attention; "$($V.hash)|" + ((@(@($a.conflicts) | ForEach-Object { "$($_.sid)$($_.field)$($_.mine)$($_.theirs)" }) + @(@($a.duplicates) + @($a.missing) + @($a.deletes) | ForEach-Object { $_.sid }) + @($a['full'] | Where-Object { $_ } | ForEach-Object { "$($_.sid)$(@($_.emails) -join ' ')" }) | Sort-Object) -join ',') }
function Read-Signal {
  $f = Join-Path $S.Store.Root 'watch.json'; if (-not [IO.File]::Exists($f)) { return }
  try { $j = [IO.File]::ReadAllText($f) | ConvertFrom-Json } catch { return }; $k = "$($j.peer)|$($j.mine)"
  $own = [string]$j.mine; if ($null -ne $S.SeenMine -and $own -cne $S.SeenMine) { Reset-People }; $S.SeenMine = $own      # my own contacts changed in Outlook
  if ($k -ceq $S.Seen) { return }; if ($null -ne $S.Seen -or $S.Auto) { $S.Want = $true }; $S.Seen = $k      # the window has just checked by itself: the first signal is only the starting point
}
function Step-Live {
  if ($S.Frame) { return }                                                            # a question is open: nothing may change behind it
  if ($S.Page -eq 'PeoplePage' -and -not $S.Fresh -and -not $S.Proc) { Update-FromView }
  if ($S.Quiet) {
    if ($S.Queue -and $S.QuietMode -ne 'look' -and ($n_ = Get-CountText)) { $ui.BusySub.Text = "Finishing a background sync first: $n_" }
    if (-not $S.Quiet.HasExited) { if (((Get-Date).ToUniversalTime() - $S.QuietAt).TotalMinutes -gt 20 -and ((Get-Date).ToUniversalTime() - [IO.File]::GetLastWriteTimeUtc((Join-Path $S.Store.Root 'progress.txt'))).TotalMinutes -gt 10) { try { $S.Quiet.Kill(); Write-Activity $S.Store @{ kind = $(if ($S.QuietMode -eq 'auto') { 'live' } else { $S.QuietMode }); status = 'failed'; error = 'timed out: it hung and was stopped' } } catch {} }; return }
    $c = $S.Quiet.ExitCode; $S.Quiet.Dispose(); $S.Quiet = $null; try { Complete-Quiet $c } catch { $S.NotBefore = (Get-Date).AddMinutes(5) }
    if ($S.Queue) { $q = $S.Queue; $S.Queue = $null; Invoke-Engine $q[0] $q[1] $q[2] }; return
  }
  if ($S.Proc -or -not $S.Store -or -not $S.Cfg) { return }
  Test-Watcher; if (((Get-Date) - $S.HealthAt).TotalMinutes -ge 5) { Update-Health }
  Read-Signal; if ($S.Fails -and $S.NotBefore -ne [datetime]::MaxValue -and (-not $S.Health -or $S.Health.failKind -in '', 'offline', 'busy')) { Read-Beat; if ($S.Beat -and $S.Beat['ok'] -and ([datetime]$S.Beat.at).ToUniversalTime() -gt $S.FailedAt) { $S.NotBefore = [datetime]::MinValue; $S.FailedAt = [datetime]::MaxValue } }      # the connection is back: do not wait any longer
  if ((Get-Date) -lt $S.NotBefore) { return }
  $mode = if ($S.Look) { 'look' } elseif ($S.Send -and $S.SendFirst) { 'send' } elseif ($S.Auto -and ($S.Send -or $S.Want)) { 'auto' } elseif ($S.Send) { 'send' } elseif ($S.Want) { 'look' } else { return }
  if (-not (Test-Armed)) { $S.Send = $S.Want = $S.Look = $false; return }
  $S.QuietMode = $mode; $S.QuietAt = (Get-Date).ToUniversalTime(); if ($mode -ne 'look') { [IO.File]::Delete((Join-Path $S.Store.Root 'progress.txt')) }; if ($mode -eq 'send') { $S.SendFirst = $false }; $S.Quiet = Start-Hidden $Engine $(switch ($mode) { 'auto' { '-Live -Auto -Quiet' } 'send' { '-Live -SendOnly -Quiet' } default { '-Quiet' } })
}
# At the start: the list from last time is on screen, and Outlook is checked behind it.
function Start-BackgroundCheck {
  $S.Checking = $true; $S.QuietMode = 'look'; $S.QuietAt = (Get-Date).ToUniversalTime(); $S.Quiet = Start-Hidden $Engine '-Quiet'; Show-View
  if (-not (Read-People)) { Start-Fresh }
}
function Complete-Startup([int]$Code) {
  $S.Checking = $false; $v = Get-StoreJson $S.Store 'reports/preview.json'; $free = -not $S.Queue -and $S.Page -eq 'MainPage' -and -not $S.Choices.Count
  if ($Code -eq 3 -and $free) { Start-Check; return }                                   # a sign-in is needed: that has to be in front of the person
  if ($Code -ne 0 -or -not $v -or ([datetime]$v.generated).ToUniversalTime() -lt $S.QuietAt.AddSeconds(-2)) {
    Update-Header -Cached; if ($free) { if (-not $S.View) { Show-View }; Show-Message 'warn' 'Outlook could not be checked' 'This may be out of date. Press Check for changes to try again.' }; return }
  $S.LookKey = Get-ViewKey $v; Set-Pending $v; $S.View = $v; Start-Watcher
  if ($free) { Show-View } else { $S.Stale = $true; Update-Header -Cached }
}
function Complete-Quiet([int]$Code) {
  if ($S.Checking) { Complete-Startup $Code; return }
  $mode = $S.QuietMode; $f = Join-Path $S.Store.Root 'last-run.json'; $r = if ([IO.File]::Exists($f) -and [IO.File]::GetLastWriteTimeUtc($f) -ge $S.QuietAt.AddSeconds(-2)) { Get-StoreJson $S.Store 'last-run.json' } else { $null }
  if ($Code -eq 0 -and $r -and $r['Status'] -eq 'locked') { $S.NotBefore = (Get-Date).AddSeconds(20); return }      # the scheduled sync is busy
  if ($Code -ne 0 -or -not $r) {
    if ($mode -ne 'look' -and [IO.File]::Exists((Join-Path $S.Store.Root 'unsent.txt'))) { $S.Send = $true }
    $S.Fails++; $S.HealthAt = [datetime]::MinValue; $S.FailedAt = (Get-Date).ToUniversalTime(); $S.NotBefore = (Get-Date).AddMinutes([Math]::Min(15, [Math]::Pow(2, $S.Fails - 1)))
    if ($S.Send -and $S.Fails -eq 1) { Show-Toast 'warn' $(if ($Code -eq 3) { 'Saved in your Outlook, but not sent yet: you need to sign in again. Press Sync, then Check for changes.' } else { "Saved in your Outlook, but not sent to $(Get-Colleague) yet. It is tried again by itself." }) }
    if ($Code -eq 3) { $S.NotBefore = [datetime]::MaxValue }; return                   # only a check by hand can sign in
  }
  $up = $mode -ne 'look' -and $r['Uploaded']; $sent = $up -and $r['Status'] -ne 'errors' -and -not $r['NotSent'] -and ($S.Send -or $r['Published']); $S.Fails = 0
  if ($up -and $S.View -and $S.View['notUploaded']) { $S.View.notUploaded = $false; $S.View.status = $(if (@($S.View['failed'] | Where-Object { $_ }).Count) { 'errors' } else { 'ok' }); $S.Stale = $true }      # it got through after all
  if ($up) { $S.Send = $false; if ($sent) { $S.SentAt = Get-Date } }
  elseif ($mode -eq 'auto' -and $S.Send) { $S.SendFirst = $true }      # the automatic sync stopped before sending (too much waiting for a person): what was saved here goes out on its own
  elseif ($mode -eq 'send') { $S.Fails = 1; $S.NotBefore = (Get-Date).AddMinutes(5) }      # it ran and did not send: say so, try later
  $S.Want = $S.Look = $false; $peer = Get-Colleague; $S.HealthAt = [datetime]::MinValue
  if ($mode -ne 'look' -and $r['Status'] -eq 'errors') { if ($S.ErrTries -lt 3) { $S.ErrTries++; if ($mode -eq 'send') { $S.Send = $true } else { $S.Want = $true }; $S.NotBefore = (Get-Date).AddMinutes(5) } } elseif ($mode -ne 'look') { $S.ErrTries = 0 }      # some contacts could not be written: try those again
  if ($S.Send -eq $false -or $r['Status'] -eq 'errors') { foreach ($t_ in @($ui.Toasts.Children)) { if ($t_.Children[1].Children[2].Text -like '*see the bar below*') { $ui.Toasts.Children.Remove($t_) } } }      # replaced by what became of it
  if ($sent) { Show-Toast 'good' "Sent to $(Get-Place). $peer gets it at the next sync." }
  $v = Get-StoreJson $S.Store 'reports/preview.json'; $free = -not $S.Queue -and $S.Page -eq 'MainPage' -and -not $S.Choices.Count; $key = Get-ViewKey $v
  $all = { @(@($S.Pending.deletes) + @($S.Pending.missing) + @($S.Pending.sent) | ForEach-Object { $_.sid } | Sort-Object) -join ',' }; $was = & $all; $before = @($S.Pending.deletes | ForEach-Object { $_.sid }); Set-Pending $v; $new = @($S.Pending.deletes | Where-Object { $before -notcontains $_.sid }); $fresh = $new.Count
  if ($fresh) { $from = if (Test-Group) { Join-Names @($new | ForEach-Object { Format-Who ([string]$_['by']) } | Select-Object -Unique) } else { $peer }; $t_ = "$from deleted $(Get-Plural $fresh 'contact'). Your $(if ($fresh -eq 1) { 'copy stays' } else { 'copies stay' }) until you decide on the Deletes page."; Show-Toast 'warn' $t_; Show-Alert 'Contact Sync needs you' $t_ }
  if ($S.Page -eq 'DeletesPage' -and -not $S.Queue -and $was -cne (& $all)) { Show-Deletes }
  $bad = @(if ($v) { $v['failed'] | Where-Object { $_ } }); $why = (@($bad | Select-Object -First 3 | ForEach-Object { ([string]$_ -replace '^\s*FAILED\s+', '').Trim() }) -join "`n")
  if ($mode -ne 'look') {
    if ($why -and $why -cne $S.FailKey) { $t_ = "$(Get-Plural $bad.Count 'contact') $(if ($mode -eq 'send') { "could not be sent to $peer" } else { "from $peer could not be saved in your Outlook" }). It is tried again.`n$why"; Show-Toast 'bad' $t_; Show-Alert 'Contact Sync could not save a contact' $t_ }      # said once, not at every retry
    $S.FailKey = $why }
  if ($mode -eq 'send') { if ($S.View -and -not $S.View.applied) { $S.View = $null; $S.Stale = $true }; if ([int]$v['waiting'] -or [int]$v['notSent']) { $S.Look = $true } }      # what waits is worth showing
  elseif ($mode -eq 'look') {
    $a = $v.attention; $some = @($v.changes).Count + @($a.conflicts).Count + @($a.duplicates).Count + @($a['full'] | Where-Object { $_ }).Count
    if ($key -cne $S.LookKey) { $S.LookKey = $key; if ($some) { $S.View = $v; $S.Stale = $true; if (-not $free) { Set-New $true; Show-Toast '' 'There are changes to look at. Press Sync.' } } elseif ($S.View -and -not $S.View.applied) { $S.View = $v; $S.Stale = $true } }
  } else {
    $in = @($v.changes | Where-Object { $_.dir -eq 'in' -and $_.kind -ne 'kept' }).Count; $held = $v.status -eq 'needs-approval'
    if ($v.applied -and $in) {
      $kinds = @($v.changes | Where-Object { $_.dir -eq 'in' -and $_.kind -ne 'kept' } | ForEach-Object { $_.kind } | Select-Object -Unique); $verb = if ($kinds.Count -eq 1 -and $kinds[0] -eq 'create') { 'added' } else { 'updated' }
      Show-Toast 'good' "$(Get-Plural $in 'contact') $verb from $peer"; Reset-People }
    if ($held) { if ($key -cne $S.HeldKey) { $S.HeldKey = $key; $S.Look = $true; $S.LookKey = '' } }      # show it with its buttons
    elseif (@($v.changes).Count -or $why -or $key -cne (Get-ViewKey $S.View)) { if (@($v.changes).Count -or $why -or -not ($S.View -and $S.View.applied) -or (Get-Questions $v) -ne (Get-Questions)) { $S.View = $v; $S.Stale = $true; if ((Get-Questions) -and -not $free) { Set-New $true; Show-Toast '' "$peer's changes raise a question for you. Press Sync." } } }
  }
  if ($S.View -and $v['peerLastSync']) { $S.View.peerLastSync = $v.peerLastSync }
  if ($S.Stale -and $free) { Show-Home } else { Update-Header -Cached }
}
$live = New-Object Windows.Threading.DispatcherTimer; $live.Interval = [TimeSpan]::FromSeconds(1); $live.add_Tick({ try { Update-SendBar; Step-Live; Update-SendBar } catch { $S.NotBefore = (Get-Date).AddMinutes(5); try { Add-CappedLine (Join-Path $S.Store.Root 'errors.log') "$((Get-Date).ToString('s'))  window  $($_.Exception.Message)  (line $($_.InvocationInfo.ScriptLineNumber))" } catch {} } })

# ---------------------------------------------------------------- restore page
# The restore page opens at once, showing the last comparison (not yet clickable) while a fresh one is made behind it.
function Start-RestoreList([string]$Name) {
  if (-not (Test-SignedIn) -or $S.Quiet) { Start-RestoreWait $Name; return }
  Stop-Peek; $old = Get-StoreJson $S.Store 'reports/restore.json'
  if ($old -and (-not $Name -or $old.backup -eq $Name)) { Show-Restore $old } else { $ui.RestoreItems.Children.Clear(); $S.RestoreKeys = @{}; Show-Page 'RestorePage'; Update-RestoreButtons }
  $ui.RestoreItems.IsEnabled = $false; $ui.RestoreBulk.Visibility = 'Collapsed'; $x = New-Text 'Comparing the backup with your contacts...' 14 '#556170'; $x.Margin = '0,14'; $ui.RestoreItems.Children.Insert(0, $x)
  $ui.PrimaryBtn.IsEnabled = $false; $ui.PrimaryBtn.Content = 'Comparing...'
  $S.PeekName = $Name; $S.PeekOut = New-OutputFile; $pick = if ($Name) { '-Backup "' + $Name + '"' } else { '' }
  $S.Peek = Start-Captured $RestoreEngine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -List $pick" $S.PeekOut; $peekTimer.Start()
}
function Stop-Peek { $peekTimer.Stop(); if ($S.Peek) { try { if (-not $S.Peek.HasExited) { $S.Peek.Kill() } } catch {}; $S.Peek.Dispose(); $S.Peek = $null; try { [IO.File]::Delete($S.PeekOut) } catch {} } }
$peekTimer = New-Object Windows.Threading.DispatcherTimer; $peekTimer.Interval = [TimeSpan]::FromMilliseconds(250)
$peekTimer.add_Tick({
  if (-not $S.Peek) { $peekTimer.Stop(); return }; if ($S.Frame) { return }
  if ($S.Page -ne 'RestorePage') { Stop-Peek; return }                                  # the person went elsewhere
  $ask = (Read-Output $S.PeekOut) -match 'Type this code'
  if (-not $S.Peek.HasExited -and -not $ask) { return }
  $ok = -not $ask -and $S.Peek.ExitCode -eq 0; $name = $S.PeekName; Stop-Peek
  if ($ok) { $ui.RestoreItems.IsEnabled = $true; Show-Restore (Get-StoreJson $S.Store 'reports/restore.json') } else { Start-RestoreWait $name }      # sign-in or an error: the ordinary way shows it
})
function Start-RestoreWait([string]$Name) { Stop-Peek; $ui.RestoreItems.IsEnabled = $true; $pick = if ($Name) { '-Backup "' + $Name + '"' } else { '' }; Start-Engine $RestoreEngine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -List $pick" 'Comparing the backup with your contacts...' { param($c, $o)
    if ($c -ne 0) { Show-Page 'MainPage'; $ui.Body.Children.Clear(); Show-Message 'warn' 'Restore is not possible right now' $(if ($o -match '(?m)^ERROR: (.+?)\s*$') { $Matches[1] } else { 'Please try again.' }); $S.View = $null; Update-Buttons; return }
    Show-Restore (Get-StoreJson $S.Store 'reports/restore.json') } }
# The next 300 of the comparison, with a button for the rest. Nothing is ever switched on that is not in the list.
function Add-RestoreItems {
  if ($ui.RestoreItems.Children.Count -and $ui.RestoreItems.Children[$ui.RestoreItems.Children.Count - 1] -is [Windows.Controls.Button]) { $ui.RestoreItems.Children.RemoveAt($ui.RestoreItems.Children.Count - 1) }
  foreach ($it in @($S.RestoreLeft | Select-Object -First 300)) {
    $c = New-Object Windows.Controls.CheckBox; $c.Tag = $it.key; $c.Padding = '0,14'; if ($ui.RestoreItems.Children.Count) { $c.BorderBrush = '#E9ECF0'; $c.BorderThickness = '0,1,0,0' } else { $c.BorderThickness = 0 }
    $p = New-Object Windows.Controls.StackPanel; $c.Content = $p; [void]$p.Children.Add((New-Text ([string]$it.name) 15 -Bold)); Add-Note $p $(if ($it.kind -eq 'missing') { 'No longer in your contacts' } else { "Changed since: $((@($it.fields) | ForEach-Object { ($_ -creplace '([A-Z])', ' $1').ToLower() }) -join ', ')" }); [Windows.Automation.AutomationProperties]::SetName($c, "Put back $($it.name)")
    $c.add_Click({ if ($this.IsChecked) { $S.RestoreKeys[$this.Tag] = 1 } else { [void]$S.RestoreKeys.Remove($this.Tag) }; Update-RestoreButtons }); [void]$ui.RestoreItems.Children.Add($c)
  }
  $S.RestoreLeft = @($S.RestoreLeft | Select-Object -Skip 300); $listed = @($ui.RestoreItems.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] }).Count
  if ($S.RestoreLeft.Count) { $b = New-Object Windows.Controls.Button; $b.Style = $win.FindResource('Btn'); $b.Margin = '0,12'; $b.HorizontalAlignment = 'Left'; $b.Content = "Show $([Math]::Min(300, $S.RestoreLeft.Count)) more ($($S.RestoreLeft.Count) not listed yet)"; $b.add_Click({ Add-RestoreItems }); [void]$ui.RestoreItems.Children.Add($b) }
  $ui.RestoreBulk.Visibility = $(if ($listed -gt 1) { 'Visible' } else { 'Collapsed' }); $ui.RestoreAllBtn.Content = $(if ($S.RestoreLeft.Count) { "Switch on the $listed listed" } else { "Switch on all $listed" })
}
function Set-RestoreAll([bool]$On) {
  if (-not $ui.RestoreItems.IsEnabled) { return }
  foreach ($c in $ui.RestoreItems.Children) { if ($c -is [Windows.Controls.CheckBox]) { $c.IsChecked = $On; if ($On) { $S.RestoreKeys[$c.Tag] = 1 } else { [void]$S.RestoreKeys.Remove($c.Tag) } } }; Update-RestoreButtons
}
function Show-Restore($R) {
  $S.Loading = $true; $ui.BackupList.Items.Clear(); foreach ($b in @($R.backups)) { $i = New-Object Windows.Controls.ComboBoxItem; $i.Content = $b.when; $i.Tag = $b.name; [void]$ui.BackupList.Items.Add($i); if ($b.name -eq $R.backup) { $ui.BackupList.SelectedItem = $i } }; $S.Loading = $false
  $S.RestoreKeys = @{}; $ui.RestoreItems.Children.Clear(); $ui.RestoreBulk.Visibility = 'Collapsed'
  if (-not @($R.items).Count) { [void]$ui.RestoreItems.Children.Add((& { $x = New-Text 'Your contacts are the same as in this backup. Try an older one.'; $x.Margin = '0,14'; $x })) }
  $S.RestoreLeft = @($R.items); $S.RestoreKinds = @{}; foreach ($it in @($R.items)) { $S.RestoreKinds[[string]$it.key] = $it.kind }; Add-RestoreItems
  Show-Page 'RestorePage'; Update-RestoreButtons
}
function Update-RestoreButtons { $n = $S.RestoreKeys.Count; $ui.SecondaryBtn.Visibility = 'Visible'; $ui.SecondaryBtn.Content = 'Back'; $ui.PrimaryBtn.Tag = 'restore'; $ui.PrimaryBtn.IsEnabled = ($n -gt 0); $ui.PrimaryBtn.Content = $(if ($n) { "Put back $n contact$(if ($n -ne 1) { 's' })" } else { 'Switch on what you want back' }) }
function Start-RestoreApply {
  if ($S.RestoreKeys.Count -ge 10) {
    $back = @($S.RestoreKeys.Keys | Where-Object { $S.RestoreKinds[$_] -eq 'missing' }).Count; $old = $S.RestoreKeys.Count - $back
    $text = @("From the copy of $($ui.BackupList.SelectedItem.Content):")
    if ($old) { $text += "$(Get-Plural $old 'contact') changed back to how $(if ($old -eq 1) { 'it was' } else { 'they were' }). Newer changes are replaced, and for shared contacts $(if (Test-Group) { 'the others get' } else { "$(Get-Colleague) gets" }) the older details too." }
    if ($back) { $text += "$(Get-Plural $back 'contact') no longer in your contacts $(if ($back -eq 1) { 'comes' } else { 'come' }) back." }
    $text += "Today's contacts are saved first."
    if (-not (Confirm-Box ($text -join "`n`n") "Put back $($S.RestoreKeys.Count) contacts?" 'Put back')) { return }
  }
  $f = Join-Path $S.Store.Root 'restore-choice.txt'; [IO.File]::WriteAllLines($f, [string[]]@($S.RestoreKeys.Keys))
  Start-Engine $RestoreEngine "-Config `"$(Find-Config)`" -DataDir `"$($S.Store.Root)`" -Backup `"$($ui.BackupList.SelectedItem.Tag)`" -ApplyFile `"$f`"" 'Putting contacts back...' { param($c, $o)
    Reset-People; $S.View = $null; Show-View; if ($o -match '(?m)^RESTORED: (.+?)\s*$') { Show-Message $(if ($o -match 'FAILED') { 'warn' } else { 'good' }) 'Contacts put back' "$($Matches[1])`nContacts that had been deleted for everybody come back as private ones. Give them the Shared category to share them again." } else { Show-Message 'bad' 'That did not work' $(if ($o -match '(?m)^ERROR: (.+?)\s*$') { $Matches[1] } else { 'Please try again.' }) } }
}

# ---------------------------------------------------------------- settings page
function Split-Addresses($T) { @($T | ForEach-Object { ([string]$_) -split '[\s,;]+' } | Where-Object { $_ } | Select-Object -Unique) }
function Show-Setup { $c = if ($S.Cfg) { $S.Cfg } else { @{} }; $ui.SMe.Text = [string]$c['me']; $ui.SPeer.Text = (Split-Addresses (@($c['peers']) + @($c['peer']))) -join "`r`n"; $ui.SSite.Text = [string]$c['sharePointSite']; $ui.SClient.Text = [string]$c['clientId']; $ui.STenant.Text = [string]$c['tenant']
  $ui.SetupError.Text = ''; $ui.SetupTitle.Text = $(if ($S.Cfg) { 'Settings' } else { 'Set up Contact Sync' }); foreach ($b in 'CancelSetupBtn', 'PcPanel') { $ui[$b].Visibility = $(if ($S.Cfg) { 'Visible' } else { 'Collapsed' }) }; Show-Page 'SetupPage' }
function Save-Setup {
  $me = $ui.SMe.Text.Trim(); $pe = @(Split-Addresses $ui.SPeer.Text); $si = $ui.SSite.Text.Trim().TrimEnd('/'); $cl = $ui.SClient.Text.Trim(); $te = $ui.STenant.Text.Trim(); $mail = '^[^@\s]+@[^@\s]+\.[^@\s]+$'; $guid = '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$'
  if ($pe.Count -gt 1) { $pe = @($pe | Where-Object { $_ -ne $me }) }      # the same list can be pasted on every PC
  $odd = @($pe | Where-Object { $_ -notmatch $mail })[0]; $exDir = $S.Cfg -and $S.Cfg['exchangeDir']
  $e = if ($me -notmatch $mail) { 'Your own email address does not look right.' } elseif (-not $pe.Count) { "Fill in your colleague's email address." } elseif ($odd) { "`"$odd`" does not look like an email address." } elseif ($me -eq $pe[0]) { 'The two addresses are the same. The second one must be your colleague.' } elseif ($pe.Count -gt 4) { "You can sync with at most four colleagues. There are $($pe.Count) addresses here." }
       elseif (-not $exDir -and $si -notmatch '^https://[^/\s]+\.sharepoint\.com(/\S*)?$') { 'The SharePoint address should start with https:// and contain .sharepoint.com' } elseif ($cl -and $cl -notmatch $guid) { 'The Application ID should look like 00000000-0000-0000-0000-000000000000.' } elseif ($te -and $te -notmatch $guid -and $te -notmatch '\.') { 'The Tenant ID should look like 00000000-0000-0000-0000-000000000000.' }
  if ($e) { $ui.SetupError.Text = $e; return }
  $c = @{}; if ($S.Cfg) { foreach ($k in $S.Cfg.Keys) { $c[$k] = $S.Cfg[$k] } }; $c['me'] = $me; $c.Remove('peer'); $c.Remove('peers'); if ($pe.Count -eq 1) { $c['peer'] = $pe[0] } else { $c['peers'] = $pe }; if ($si) { $c['sharePointSite'] = $si }
  if ($cl) { $c['clientId'] = $cl; $c['sitesSelected'] = $true } else { $c.Remove('clientId'); $c.Remove('sitesSelected') }; if ($te) { $c['tenant'] = $te } else { $c.Remove('tenant') }
  try { [void][IO.Directory]::CreateDirectory((Split-Path -Parent (Find-Config))); Write-FileSafely (Find-Config) ($c | ConvertTo-Json) } catch { $ui.SetupError.Text = "The settings could not be saved: $($_.Exception.Message)"; return }
  Stop-Watcher; Stop-Fresh; $S.Fails = 0; $S.Group = @(); $S.Bad = @(); if ($S.Store) { [IO.File]::Delete((Join-Path $S.Store.Root 'notsent.txt')); [IO.File]::Delete((Join-Path $S.Store.Root 'lists.json')) }; $S.NotBefore = [datetime]::MinValue; $S.Pending = @{ deletes = @(); missing = @(); sent = @() }; $S.DelChoices.Clear(); Update-Badges; [void](Read-Config); $S.View = $null; $S.People = $null; $S.Shares.Clear(); Show-View; Show-Toast 'good' 'Settings saved'
}

# ---------------------------------------------------------------- buttons
$ui.PrimaryBtn.add_Click({ switch ($ui.PrimaryBtn.Tag) { 'apply' { Start-Apply } 'restore' { Start-RestoreApply } 'share' { Save-Shares } 'new' { Show-Edit $null } 'person' { Save-Person } 'deletes' { Start-Deletes } 'log' { Open-Log } default { Start-Check } } })
$ui.SecondaryBtn.add_Click({ if ($S.Page -eq 'RestorePage') { Show-Home } elseif ($S.Page -eq 'DeletesPage') { $S.DelChoices.Clear(); Show-Deletes } elseif ($S.Page -eq 'EditPage') { if (Test-Leave) { Show-People } } elseif ($S.Page -eq 'PeoplePage') { if ($S.Shares.Count) { Undo-Shares } else { Start-People -Refresh } } else { $S.Choices.Clear(); Start-Check } })
$ui.HomeBtn.add_Click({ if (Test-Leave) { Show-Home } }); $ui.DeletesBtn.add_Click({ if ((Test-Leave) -and (Test-LeaveSync)) { $ui.DeletesSearch.Text = ''; Show-Deletes } }); $ui.ActivityBtn.add_Click({ if ((Test-Leave) -and (Test-LeaveSync)) { Show-Activity } }); $ui.RestoreBtn.add_Click({ if ((Test-Leave) -and (Test-LeaveSync)) { Start-RestoreList '' } }); $ui.PeopleBtn.add_Click({ if ((Test-Leave) -and (Test-LeaveSync)) { Start-People } })
$ui.PeopleSearch.add_TextChanged({ $S.LastClick = ''; if ($ui.PeopleSearch.Text) { $S.Mark = '' }; $ui.SearchGhost.Visibility = $(if ($ui.PeopleSearch.Text) { 'Collapsed' } else { 'Visible' }); Update-PeopleList }); $ui.PeopleSort.add_SelectionChanged({ if (-not $S.Loading) { $S.LastClick = ''; Update-PeopleList } })
$ui.PeopleFilter.add_SelectionChanged({ if (-not $S.Loading) { $S.LastClick = ''; Update-PeopleList } })
$ui.PeopleList.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($from, $ev)      # one handler for every row: its switch or its name
  $c = $ev.OriginalSource; $row = $c.DataContext; if (-not $row -or -not $S.People -or -not $S.People.ContainsKey([string]$row.id)) { return }
  if ($c -is [Windows.Controls.CheckBox]) { Set-ShareRange $row ([bool]$c.IsChecked) ([bool]([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Shift)) }
  elseif ($c -is [Windows.Controls.Button]) { if ($S.Shares.Count) { Show-Toast 'warn' 'Save or undo your sharing changes first.' } else { Show-Edit $row } } })
$follow = { if (-not $S.Loading) { $n = "$($ui.FFirst.Text) $($ui.FLast.Text)".Trim(); if ($ui.FName.Text -ceq $S.AutoName) { $ui.FName.Text = $n }; $S.AutoName = $n } }; $ui.FFirst.add_TextChanged($follow); $ui.FLast.add_TextChanged($follow)      # the shown name follows until the person gives it their own
$ui.DeletesSearch.add_TextChanged({ $ui.DeletesGhost.Visibility = $(if ($ui.DeletesSearch.Text) { 'Collapsed' } else { 'Visible' }); $findTimer.Stop(); $findTimer.Start() })
$ui.RestoreAllBtn.add_Click({ Set-RestoreAll $true }); $ui.RestoreNoneBtn.add_Click({ Set-RestoreAll $false })
$ui.ShareAllBtn.add_Click({ Set-ShownShares $true }); $ui.UnshareAllBtn.add_Click({ Set-ShownShares $false })
$ui.DeleteBtn.add_Click({ if (Test-Leave) { Remove-Person } })
$ui.BackupList.add_SelectionChanged({ if (-not $S.Loading -and $ui.BackupList.SelectedItem) { Start-RestoreList $ui.BackupList.SelectedItem.Tag } })
$ui.SettingsBtn.add_Click({ if ((Test-Leave) -and (Test-LeaveSync)) { Show-Setup } }); $ui.CancelSetupBtn.add_Click({ Show-Home }); $ui.SaveBtn.add_Click({ Save-Setup })
$ui.LoadBtn.add_Click({ $d = New-Object Microsoft.Win32.OpenFileDialog; $d.Filter = 'Settings (config.json)|*.json'; if ($d.ShowDialog($win)) { try { $c = ConvertTo-Hashtable ([IO.File]::ReadAllText($d.FileName) | ConvertFrom-Json); $them = @(Split-Addresses (@($c['peers']) + @($c['peer']))); if ($them.Count -eq 1) { $ui.SMe.Text = $them[0]; $them = @() } elseif ($them -notcontains $ui.SMe.Text.Trim()) { $ui.SMe.Text = '' }
    $ui.SPeer.Text = @(@([string]$c['me']) + $them | Where-Object { $_ -and $_ -ne $ui.SMe.Text.Trim() }) -join "`r`n"; $ui.SSite.Text = [string]$c['sharePointSite']; $ui.SClient.Text = [string]$c['clientId']; $ui.STenant.Text = [string]$c['tenant']; $ui.SetupError.Text = ''; Show-Toast 'good' $(if ($ui.SMe.Text) { 'Filled in. Check it, then press Save.' } else { 'Filled in. Now type your own address at the top, then press Save.' }) } catch { $ui.SetupError.Text = 'That file could not be read.' } } })
$ui.VersionBtn.add_Click({ try { Start-Outside "https://github.com/$Releases/releases/latest" } catch {} })
$ui.SignOutBtn.add_Click({ if (Confirm-Box 'The saved sign-in on this PC is removed. You sign in again at the next check.' 'Sign out?' 'Sign out') { Stop-Watcher; Stop-Fresh; [IO.File]::Delete((Join-Path $S.Store.Root 'auth.cache')); Clear-ContactCache $S.Store.Root; $S.View = $null; $S.People = $null; $S.Shares.Clear(); Show-View; Show-Toast 'good' 'You are signed out' } })
$ScriptPath = $PSCommandPath
function Get-Shortcut { (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Contact Sync.lnk')) }
function Set-ShortcutTarget($L) { $L.TargetPath = "$env:SystemRoot\System32\conhost.exe"; $L.Arguments = "--headless powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File `"$ScriptPath`""; $L.IconLocation = "$env:SystemRoot\System32\imageres.dll,124"; $L.WindowStyle = 1 }      # conhost --headless: no console window next to this one
if (-not $TestHook) { try { $l = Get-Shortcut; if ($l.TargetPath -like '*powershell.exe' -and $l.Arguments -like "*`"$ScriptPath`"*") { Set-ShortcutTarget $l; $l.Save() } } catch {} }      # an icon made by an older version
$ui.ShortcutBtn.add_Click({ if ($TestHook) { return }; $l = Get-Shortcut; Set-ShortcutTarget $l; $l.Save(); Show-Toast 'good' 'The icon is on your desktop' })
$ui.CopyCodeBtn.add_Click({ try { if (-not $TestHook) { [Windows.Clipboard]::SetText($ui.Code.Text) }; Show-Toast 'good' 'Code copied' } catch { Show-Toast 'warn' 'Copying did not work. Please type the code.' } }); $ui.OpenCodeBtn.add_Click({ Start-Outside 'https://microsoft.com/devicelogin' })
$ui.AutoBox.add_Click({
  if ($S.Loading) { return }
  try {
    if ($ui.AutoBox.IsChecked) {
      if (-not (Test-Armed)) { Show-Toast 'warn' 'Do one sync by hand first. After that you can switch this on.' }
      elseif (Confirm-Box "Contact Sync will run by itself while you are logged on: about once a minute while this window is open, otherwise every 3 hours.`n`nBy itself it only adds and updates up to 20 contacts at a time. Deletes by $(Get-Colleague) wait on the Deletes page. Questions and anything unusual wait too, and you get a message." 'Sync automatically?' 'Switch on') { Enable-AutoSync $CodeDir; Show-Toast 'good' 'Automatic sync is on' }
    } else { Disable-AutoSync; Show-Toast '' 'Automatic sync is off' }
  } catch { Show-Toast 'bad' "The automatic sync could not be changed. Your organisation may not allow it; you can keep syncing by hand.`n$($_.Exception.Message)" }
  Update-Header
})
$ui.SendNowBtn.add_Click({ if ($ui.SendNowBtn.Content -eq 'Show me') { if (Test-Leave) { if (Get-Questions) { Show-Home } else { Start-Check } } } elseif ($S.NotBefore -eq [datetime]::MaxValue) { if (Test-Leave) { Start-Check } } else { $S.NotBefore = [datetime]::MinValue; Update-SendBar } })
$ui.DialogYes.add_Click({ Close-Dialog $true }); $ui.DialogNo.add_Click({ Close-Dialog $false }); $ui.DialogAlt.add_Click({ Close-Dialog 'alt' }); $ui.Dialog.add_PreviewKeyDown({ if ($_.Key -eq 'Escape') { $_.Handled = $true; Close-Dialog $false } })
# Everything that would be lost or left unsent by closing now, one question at a time. $false = stay.
function Confirm-Close {
  if (Test-Dirty) { if (-not (Test-Leave)) { return $false } } elseif (($S.Proc -or $S.Queue) -and $ui.BusyText.Text -match '^(Making|Saving|Deleting|Putting)') { if (-not (Confirm-Box 'Changes are being made right now. It is better to wait until it is finished.' 'Close anyway?' 'Close' 'Wait')) { return $false } }
  if ($S.Shares.Count -and -not (Confirm-Box "You switched sharing for $(Get-Plural $S.Shares.Count 'contact') but did not press Save. Nothing has been shared or stopped yet." 'Close without saving?' 'Close without saving' 'Go back')) { return $false }
  if ($S.Send -and (Test-Armed)) {
    $then = if ($S.NotBefore -eq [datetime]::MaxValue) { 'It cannot be sent until you sign in again. It is kept, and sent after that.' } else { 'If you close now, it is tried once more in the background and you will not see whether it worked. If it did not, it is sent when you next open Contact Sync.' }
    if (-not (Confirm-Box "What you saved is not on $(Get-Place) yet. $then" 'Close before it is sent?' 'Close anyway' 'Wait')) { return $false }
  }
  $true
}
$win.add_Closing({
  $busy = ($S.Queue -or ($S.Proc -and -not $S.Proc.HasExited)) -and $S.Page -ne 'SignInPage' -and $ui.BusyText.Text -match '^(Making|Saving|Deleting|Putting)'
  $typed = Test-Dirty
  $unsent = $S.Send -and (Test-Armed)
  if (($busy -or $typed -or $unsent -or $S.Shares.Count) -and -not $S.Leave) {      # ask after this event has ended: a window cannot wait for an answer while it is closing
    $_.Cancel = $true
    if (-not $S.Frame) { [void]$win.Dispatcher.BeginInvoke([Action]{ Show-Existing; if (Confirm-Close) { $S.Leave = $true; $win.Close() } }) }
  } else { Close-Dialog $false; $live.Stop(); Stop-Fresh; Stop-Peek; if ($S.Store) { if ($S.Send -and (Test-Armed)) { if ($S.Quiet -and $S.QuietMode -eq 'look') { try { $S.Quiet.Kill(); [void]$S.Quiet.WaitForExit(2000) } catch {} }; if (-not $S.Quiet -or $S.QuietMode -eq 'look') { try { [void](Start-Hidden $Engine '-Live -SendOnly -Quiet') } catch {} } }; Stop-Watcher } }      # a save that was not sent yet still goes out
})

$moved = Move-ToDataHome $AppDir      # from the program folder, once
if (Read-Config) { try { $v0 = Get-StoreJson $S.Store 'reports/preview.json'; if ($v0) { Set-Pending $v0 } } catch {}; if ((Test-Armed) -and (Test-Path (Join-Path $S.Store.Root 'unsent.txt'))) { $S.Send = $true }; if ($v0 -and $v0.status -ne 'interrupted') { $S.View = $v0; $S.LookKey = Get-ViewKey $v0 }; Show-View; if (Test-SignedIn) { $win.add_ContentRendered({ if (-not $TestHook) { Start-BackgroundCheck } }) } } else { $S.Cfg = $null; Update-Header; Show-Setup }
if ($moved.Moved) { Show-Toast 'good' "Your settings and data have moved out of the program folder, to $(Get-DataHome). Nothing else changes." }
if ($moved.Why -and $S.Store) { try { Add-CappedLine (Join-Path $S.Store.Root 'errors.log') "$((Get-Date).ToString('s'))  data not moved yet  $($moved.Why)" } catch {} }
if ($S.Repaired -eq 'restored') { Show-Toast 'bad' 'The settings file was damaged, so the last good copy is used. Please check that Settings is right.' }
elseif ($S.Repaired) { Show-Toast 'bad' "The settings file was damaged and could not be used. Please fill in your settings again. Your contacts are safe.`nThe damaged file is kept next to it: config.json.damaged-..." }
$win.add_ContentRendered({ [void]$win.Dispatcher.BeginInvoke([Action]{ if ($S.Cfg -and -not $S.AutoKnown) { Update-Header }; if ($S.Store -and $S.Cfg -and -not $S.People) { try { [void](Read-People) } catch {} } }, [Windows.Threading.DispatcherPriority]::ApplicationIdle) })      # the saved list is ready before anyone asks for it
# Never larger than the screen: a laptop at 150 % has less room than it seems. In a narrow window the search gets a line of its own.
function Set-WindowSize([double]$W, [double]$H) { $win.MinWidth = [Math]::Min(780, $W); $win.MinHeight = [Math]::Min(520, $H); $win.Width = [Math]::Min(1000, $W); $win.Height = [Math]::Min(740, $H) }
Set-WindowSize ([Windows.SystemParameters]::WorkArea.Width) ([Windows.SystemParameters]::WorkArea.Height)
function Set-PeopleLayout([bool]$Narrow) {
  $g = [Windows.Controls.Grid]; $r = [int]$Narrow
  $g::SetColumnSpan($ui.PeopleFind, $(if ($Narrow) { 3 } else { 1 })); $g::SetRow($ui.PeopleFilter, $r); $g::SetRow($ui.PeopleSort, $r); $g::SetColumn($ui.PeopleFilter, 1 - $r)
  $ui.PeopleFilter.Width = $(if ($Narrow) { [double]::NaN } else { 160 }); $ui.PeopleFilter.Margin = $(if ($Narrow) { '0,10,0,0' } else { '14,0,0,0' }); $ui.PeopleSort.Margin = $(if ($Narrow) { '10,10,0,0' } else { '10,0,0,0' })
}
$win.add_SizeChanged({ Set-PeopleLayout ($win.ActualWidth -lt 940) })
function Show-Existing { if ($win.WindowState -eq 'Minimized') { $win.WindowState = 'Normal' }; $win.Topmost = $true; $win.Topmost = $false; [void]$win.Activate() }
$raise = New-Object Windows.Threading.DispatcherTimer; $raise.Interval = [TimeSpan]::FromMilliseconds(500); $raise.add_Tick({ if ($open.WaitOne(0)) { Show-Existing } }); $raise.Start()
Show-Version ''; if (-not $TestHook) { Start-VersionCheck; $daily.Start() }
$live.Start(); if ($TestHook) { . $TestHook }
[void]$win.ShowDialog()
$raise.Stop(); $open.Dispose()
