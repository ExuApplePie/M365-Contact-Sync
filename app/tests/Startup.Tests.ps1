<#  Starting with a damaged settings file, one saved sign-in used by several programs, and small screens.   .\tests\Startup.Tests.ps1 [-Shots <folder>]  #>
param([string]$Shots)
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
$w = New-World; if (-not $Shots) { $Shots = $w.dirA }; $pp = { param($n) Join-Path $PSScriptRoot $n }
$good = @{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x' } | ConvertTo-Json
function Open-Window([string]$Name, [string]$Config, [string]$LastGood, [string]$Do) {
  $d = Join-Path $w.dirA $Name; [void](New-Item -ItemType Directory $d); $env:CONTACTSYNC_HOME = $d; [IO.File]::WriteAllText("$d\config.json", $Config); if ($LastGood) { [IO.File]::WriteAllText("$d\config.json.last-good", $LastGood) }
  [IO.File]::WriteAllText("$d\hook.ps1", @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.ShowInTaskbar = $false; $win.ShowActivated = $false; $live.Stop(); function Get-AutoSync { $false }
function Say([string]$t) { [IO.File]::AppendAllText('@D@\out.txt', "$t`r`n") }
function Shot([string]$n) { $win.UpdateLayout(); $r = $win.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$r.ActualWidth), ([int]$r.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32); $b.Render($r); $e = New-Object Windows.Media.Imaging.PngBitmapEncoder; $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $f = [IO.File]::Create("@SHOTS@\$n.png"); $e.Save($f); $f.Dispose() }
function Toasts { (@($ui.Toasts.Children | ForEach-Object { $_.Children[1].Children[2].Text }) -join ' / ') -replace '\s+', ' ' }
$win.add_ContentRendered({ try { @DO@ } catch { Say "HOOK ERROR $($_.Exception.Message)" }; $S.Leave = $true; $win.Close() })
'@.Replace('@D@', $d).Replace('@SHOTS@', $Shots).Replace('@DO@', $Do))
  $p = Start-Process powershell.exe -PassThru -WindowStyle Hidden -RedirectStandardError "$d\err.txt" -ArgumentList "-STA -NoProfile -ExecutionPolicy Bypass -File `"$(& $pp '..\ui\Contact-Sync.ps1')`" -AppDir `"$d`" -TestHook `"$d\hook.ps1`""
  [void]$p.Handle; if (-not $p.WaitForExit(40000)) { $p.Kill() }; $o = if (Test-Path "$d\out.txt") { [IO.File]::ReadAllText("$d\out.txt") } else { '' }
  @{ Dir = $d; Text = $o; Code = $p.ExitCode; Err = [IO.File]::ReadAllText("$d\err.txt") }
}
# ---- settings
$say = 'Say "page=$($S.Page) me=$($S.Cfg.me) told=$(Toasts)"'
$r = Open-Window 'cut off' '{ "me": "b@f.com", ' '' "$say; Shot 'startup-damaged'"
Check ($r.Text -match 'page=SetupPage me= told=.*damaged.*fill in your settings again') 'cut-off settings: the window opens and says what to do' "$($r.Text) $($r.Err)"
Check (@(Get-ChildItem $r.Dir -Filter 'config.json.damaged-*').Count -eq 1) 'and the damaged file is kept'
$r = Open-Window 'empty' '' $good $say
Check ($r.Text -match 'page=MainPage me=b@f\.com told=.*last good copy is used') 'empty settings: the last good copy is used' "$($r.Text) $($r.Err)"
$r = Open-Window 'fine' $good '' "$say; Show-Setup; `$ui.SMe.Text = 'c@f.com'; Save-Setup; Say `"saved=`$(`$S.Cfg.me)`""
Check ($r.Text -match 'page=MainPage me=b@f\.com told=\r' -and $r.Text -match 'saved=c@f\.com' -and [IO.File]::ReadAllText("$($r.Dir)\config.json.last-good") -match 'c@f\.com' -and -not @(Get-ChildItem $r.Dir -Filter '*.tmp').Count) 'good settings: nothing is said, and saving keeps a copy' "$($r.Text) $($r.Err)"
$r = Open-Window 'cannot save' $good '' "Show-Setup; `$ui.SMe.Text = 'c@f.com'; function Write-FileSafely { throw 'No space left.' }; Save-Setup; Say `"page=`$(`$S.Page) me=`$(`$S.Cfg.me) error=`$(`$ui.SetupError.Text)`""
Check ($r.Text -match 'page=SetupPage me=b@f\.com error=The settings could not be saved: No space left') 'settings that cannot be saved: said on the page, the old ones stay' "$($r.Text) $($r.Err)"
$r = Open-Window 'stops' '{ "me": "b@f.com", "peer": "a@f.com", "dataDir": "Q:\\not there\\<>" }' '' $say
Check ($r.Code -eq 1 -and (Test-Path "$($r.Dir)\errors.log") -and [IO.File]::ReadAllText("$($r.Dir)\errors.log") -match 'window stopped') 'an error that ends the window is written down' "$($r.Code) $($r.Err)"

# ---- small screens
$r = Open-Window 'small' $good '' @'
Set-WindowSize 1280 680; $win.UpdateLayout(); Say "laptop=$($win.Height)"
Set-WindowSize 700 460; $win.UpdateLayout(); Say "tiny=$($win.Width)x$($win.Height)"
Set-WindowSize 2000 1400; Say "large=$($win.Width)x$($win.Height)"; $win.UpdateLayout(); $wide = $ui.PeopleFind; Show-Page 'PeoplePage'; $win.UpdateLayout(); Say "rows=$([Windows.Controls.Grid]::GetRow($ui.PeopleFilter))"; Shot 'startup-wide'
$win.Width = 780; $win.Height = 520; $win.UpdateLayout(); Shot 'startup-small'
Say "search=$([int]$ui.PeopleSearch.ActualWidth) rows=$([Windows.Controls.Grid]::GetRow($ui.PeopleFilter))"
$ui.SettingsBtn.BringIntoView(); $win.UpdateLayout(); $v = $ui.NavPanel.Parent; $y = $ui.SettingsBtn.TranslatePoint((New-Object Windows.Point 0, 0), $v).Y; Say "settings=$($v -is [Windows.Controls.ScrollViewer] -and $y -ge 0 -and $y + $ui.SettingsBtn.ActualHeight -le $v.ActualHeight + 1)"; Shot 'startup-small-scrolled'
'@
Check ($r.Text -match 'laptop=680' -and $r.Text -match 'tiny=700x460' -and $r.Text -match 'large=1000x740') 'the window is never larger than the screen' "$($r.Text) $($r.Err)"
Check ($r.Text -match 'rows=0' -and $r.Text -match 'search=(\d+) rows=1' -and [int]$Matches[1] -gt 300) 'narrow window: the search has room' $r.Text
Check ($r.Text -match 'settings=True') 'low window: every page can be reached' $r.Text

# ---- the saved sign-in
Import-Module (& $pp '..\src\DeviceAuth.psm1') -Force; $m = Get-Module DeviceAuth; $f = Join-Path $w.dirA 'auth.cache'
function Read-It { & $m { param($f) Read-AuthCache $f 't' 'c' 's' } $f }
Check ($null -eq (Read-It)) 'no saved sign-in: not signed in'
& $m { param($f) $script:Auth = @{ Tenant = 't'; ClientId = 'c'; Scope = 's'; CachePath = $f; Refresh = 'secret' }; Save-AuthCache } $f
Check ((Read-It) -eq 'secret' -and [IO.File]::ReadAllText($f) -notmatch 'secret') 'saved, and encrypted'
Check ($null -eq (& $m { param($f) Read-AuthCache $f 't' 'other' 's' } $f)) 'not used for another application'
$whole = [IO.File]::ReadAllText($f); $half = Join-Path $w.dirA 'whole.txt'; [IO.File]::WriteAllText($half, $whole); [IO.File]::WriteAllText($f, $whole.Substring(0, 40))
$rs = [powershell]::Create(); [void]$rs.AddScript('param($f, $h) Start-Sleep -Milliseconds 400; [IO.File]::WriteAllText($f, [IO.File]::ReadAllText($h))').AddArgument($f).AddArgument($half); $go = $rs.BeginInvoke()
Check ((Read-It) -eq 'secret') 'caught half written: it is read again, not taken for signed out'; [void]$rs.EndInvoke($go); $rs.Dispose()
$go = "$($w.dirA)\saver.ps1"; [IO.File]::WriteAllText($go, "Import-Module '$((& $pp '..\src\DeviceAuth.psm1') -replace "'", "''")'; & (Get-Module DeviceAuth) { param(`$f) `$script:Auth = @{ Tenant = 't'; ClientId = 'c'; Scope = 's'; CachePath = `$f; Refresh = 'secret' }; [IO.File]::WriteAllText(`"`$f.on`", ''); `$e = (Get-Date).AddSeconds(8); while ((Get-Date) -lt `$e) { Save-AuthCache } } '$f'")
$two = @(1..2 | ForEach-Object { Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$go`"" }); $t0 = Get-Date; while (-not (Test-Path "$f.on") -and ((Get-Date) - $t0).TotalSeconds -lt 20) { Start-Sleep -Milliseconds 50 }
$n = 0; $lost = 0; $e = (Get-Date).AddSeconds(6); while ((Get-Date) -lt $e) { $n++; if ((Read-It) -ne 'secret') { $lost++ } }; foreach ($p in $two) { [void]$p.WaitForExit(20000) }
Check ($n -gt 20 -and $lost -eq 0) 'two programs saving all the time: never lost' "$lost of $n"
"$pass passed, $fail failed"; if ($fail) { exit 1 }
