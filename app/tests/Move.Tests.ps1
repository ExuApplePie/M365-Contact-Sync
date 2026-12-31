<#  Settings and data move from the program folder to the Windows profile: once, completely, and never under a running sync.   .\tests\Move.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); $src = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $src 'src\Paths.psm1') -Force; $m = Get-Module Paths; $base = Join-Path ([IO.Path]::GetTempPath()) "peer-$([guid]::NewGuid().ToString('n'))"
$cfg = @{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x' }
# a program folder as version 1.2 left it, and an empty profile
function New-Case([string]$Name, [string]$Data = 'app\data', $Cfg = $cfg, [string]$CfgAt = 'app\config.json') {
  $c = @{ Root = Join-Path $base $Name }; $c.App = Join-Path $c.Root 'app'; $c.Home = Join-Path $c.Root 'profile'; $c.Old = Join-Path $c.Root $Data; $c.New = Join-Path $c.Home 'data'
  foreach ($d in $c.App, "$($c.Old)\backups\deep", "$($c.Old)\logs") { [void][IO.Directory]::CreateDirectory($d) }; $env:CONTACTSYNC_HOME = $c.Home
  [IO.File]::WriteAllText("$($c.Old)\state.json", "state of $Name"); [IO.File]::WriteAllText("$($c.Old)\control.json", '{"enabled":true,"dryRun":false}'); [IO.File]::WriteAllText("$($c.Old)\backups\20261201-090000-x.json", '[]'); [IO.File]::WriteAllText("$($c.Old)\backups\deep\empty.txt", '')
  [IO.File]::SetLastWriteTime("$($c.Old)\backups\20261201-090000-x.json", [datetime]'2026-12-01 09:00'); if ($Cfg) { [IO.File]::WriteAllText((Join-Path $c.Root $CfgAt), ($Cfg | ConvertTo-Json)) }
  $c.Print = Get-Print $c.Old; $c
}
function Get-Print([string]$Dir) { if (-not (Test-Path $Dir)) { return 'gone' }; (@(Get-ChildItem $Dir -Recurse -File | Where-Object { $_.Name -notin 'in-use', 'errors.log' } | Sort-Object FullName | ForEach-Object { "$($_.FullName.Substring($Dir.Length)) $((Get-FileHash -LiteralPath $_.FullName).Hash) $($_.LastWriteTime.Ticks)" }) -join "`n") }
function Test-Moved($c) { (Get-Print $c.New) -ceq $c.Print -and -not (Test-Path $c.Old) -and -not (Test-Path "$($c.Old).moving") -and -not (Test-Path "$($c.Old).moved") }
function Test-Stayed($c) { (Get-Print $c.Old) -ceq $c.Print -and -not (Test-Path $c.New) -and -not (Test-Path "$($c.New).partial") }

# ---- where things are
$c = New-Case 'plain'; Check ((Find-Settings $c.App) -eq "$($c.App)\config.json") 'before moving: the settings in the program folder'
$r = Move-ToDataHome $c.App
Check ($r.Moved -and -not $r.Why -and (Test-Moved $c)) 'everything moves, byte for byte, dates too' $r.Why
Check ((Find-DataFolder $c.App '') -eq $c.New -and (Find-Settings $c.App) -eq "$($c.Home)\config.json" -and -not (Test-Path "$($c.App)\config.json")) 'and is found in the new place, settings too'
$r = Move-ToDataHome $c.App; Check (-not $r.Moved -and -not $r.Why -and (Get-Print $c.New) -ceq $c.Print) 'a second start does nothing'
Check ((Find-DataFolder $c.App $c.Old) -eq $c.New -and -not (Test-Path $c.Old)) 'a program that still asks for the old folder gets the new one'
Check ((Find-DataFolder $c.App "$base\elsewhere") -eq "$base\elsewhere") 'a folder that was chosen wins'
Check ((Find-DataFolder (Join-Path $base 'new version\app') '') -eq $c.New -and (Find-Settings (Join-Path $base 'new version\app')) -eq "$($c.Home)\config.json") 'a new program folder finds everything'
$c = New-Case 'oldest' 'data' $cfg 'config.json'; $r = Move-ToDataHome $c.App; Check ((Test-Moved $c) -and (Test-Path "$($c.Home)\config.json")) 'from next to the program too (the oldest versions)' $r.Why
$c = New-Case 'foreign' 'data' $null; [void](Get-ChildItem $c.Old -File | Remove-Item); [IO.File]::WriteAllText("$($c.Old)\thesis.txt", 'x'); [IO.File]::WriteAllText("$($c.Root)\config.json", '{"port":80}')
$r = Move-ToDataHome $c.App; Check ((Test-Path "$($c.Old)\thesis.txt") -and (Test-Path "$($c.Root)\config.json") -and (Find-DataFolder $c.App '') -eq $c.New) 'somebody else''s "data" and "config.json" next to the program are left alone'
$c = New-Case 'chosen' 'app\data' (@{ me = 'b@f.com'; peer = 'a@f.com'; dataDir = "$base\mine" }); $r = Move-ToDataHome $c.App; Check ((Test-Stayed $c) -and (Test-Path "$($c.Home)\config.json")) 'own data folder in the settings: only the settings move' $r.Why

# ---- when it cannot be done
$c = New-Case 'two'; [void][IO.Directory]::CreateDirectory($c.New); [IO.File]::WriteAllText("$($c.New)\state.json", 'other'); $r = Move-ToDataHome $c.App
Check ((Get-Print $c.Old) -ceq $c.Print -and [IO.File]::ReadAllText("$($c.New)\state.json") -eq 'other' -and (Find-DataFolder $c.App '') -eq $c.Old -and (Find-Settings $c.App) -eq "$($c.App)\config.json") 'two sets of data are never mixed'
[AppDomain]::CurrentDomain.GetData('ContactSync.InUse').Close(); [AppDomain]::CurrentDomain.SetData('ContactSync.InUse', $null)
$c = New-Case 'syncing'; [IO.File]::WriteAllText("$($c.Old)\run.lock", "$PID"); $r = Move-ToDataHome $c.App; [IO.File]::Delete("$($c.Old)\run.lock")
Check ($r.Why -match 'sync is running' -and (Test-Stayed $c) -and (Test-Path "$($c.App)\config.json")) 'not while a sync is running' $r.Why
$c = New-Case 'in use'; $go = "$($c.Root)\user.ps1"; [IO.File]::WriteAllText($go, "Import-Module '$($src -replace "'", "''")\src\Paths.psm1'; [IO.File]::WriteAllText('$($c.Root)\on.txt', (Find-DataFolder '$($c.App)' '')); Start-Sleep 60")
$p = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$go`""; $t0 = Get-Date; while (-not (Test-Path "$($c.Root)\on.txt") -and ((Get-Date) - $t0).TotalSeconds -lt 30) { Start-Sleep -Milliseconds 100 }
$r = Move-ToDataHome $c.App; Check ($r.Why -and (Test-Stayed $c) -and (Find-Settings $c.App) -eq "$($c.App)\config.json") 'nor while a program that has not started syncing yet uses the folder' $r.Why
$p.Kill(); [void]$p.WaitForExit(5000); $r = Move-ToDataHome $c.App; Check ($r.Moved -and -not (Test-Path $c.Old) -and [IO.File]::ReadAllText("$($c.New)\state.json") -eq 'state of in use') 'the next start moves it' $r.Why

# ---- to another disk: by copying
$c = New-Case 'copy'; [void][IO.Directory]::CreateDirectory($c.Home); & $m { param($o, $n) Move-ByCopy $o $n } $c.Old $c.New; [void](Move-ToDataHome $c.App); Check (Test-Moved $c) 'by copying: everything arrives, and the old folder goes'
$c = New-Case 'full'; [void][IO.Directory]::CreateDirectory($c.Home); $e = ''
& $m { function script:Get-FileHash { param($LiteralPath) @{ Hash = [guid]::NewGuid().ToString() } } }; try { & $m { param($o, $n) Move-ByCopy $o $n } $c.Old $c.New } catch { $e = "$_" }; & $m { Remove-Item function:script:Get-FileHash }
Check ($e -match 'not the same' -and (Test-Stayed $c)) 'a copy that went wrong: the old folder is back, nothing half in the new place' $e
$c = New-Case 'power cut'; [IO.Directory]::Move($c.Old, "$($c.Old).moving"); [void][IO.Directory]::CreateDirectory("$($c.New).partial"); [IO.File]::WriteAllText("$($c.New).partial\state.json", 'half')
$d = Find-DataFolder $c.App ''; Check ($d -eq $c.Old -and (Get-Print $c.Old) -ceq $c.Print) 'switched off while copying: the next program goes on with the old folder' $d
[AppDomain]::CurrentDomain.GetData('ContactSync.InUse').Close(); [AppDomain]::CurrentDomain.SetData('ContactSync.InUse', $null); [IO.File]::Delete("$($c.Old)\in-use")
[void](Move-ToDataHome $c.App); Check (Test-Moved $c) 'and then it moves after all'

# ---- the real window, then the real sync
$c = New-Case 'window'; [IO.File]::WriteAllText("$($c.Old)\state.json", '{}'); [IO.File]::WriteAllText("$($c.App)\config.json.last-good", '{}'); $c.Print = Get-Print $c.Old
[IO.File]::WriteAllText("$($c.Root)\hook.ps1", @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.ShowInTaskbar = $false; $win.ShowActivated = $false; $live.Stop(); function Get-AutoSync { $false }
$win.add_ContentRendered({ [IO.File]::AppendAllText('@OUT@', "page=$($S.Page) me=$($S.Cfg.me) data=$($S.Store.Root) armed=$(Test-Armed) told=$(@($ui.Toasts.Children | ForEach-Object { $_.Children[1].Children[2].Text }) -join '/')`r`n"); $S.Leave = $true; $win.Close() })
'@.Replace('@OUT@', "$($c.Root)\out.txt"))
foreach ($n in 1, 2) { $log = & powershell.exe -STA -NoProfile -ExecutionPolicy Bypass -File (Join-Path $src 'ui\Contact-Sync.ps1') -AppDir $c.App -TestHook "$($c.Root)\hook.ps1" 2>&1 | Out-String }
$t = @(if (Test-Path "$($c.Root)\out.txt") { [IO.File]::ReadAllLines("$($c.Root)\out.txt") }); $want = "page=MainPage me=b@f.com data=$($c.New) armed=True told="
Check ($t.Count -eq 2 -and $t[0].StartsWith($want) -and $t[0] -match 'have moved out of the program folder' -and $t[1] -ceq $want -and -not (Test-Path $c.Old)) 'the window moves it, says so once, and goes on as before' "$t $log"
$app = Join-Path $c.Root 'version 2\app'; [void][IO.Directory]::CreateDirectory($app); Copy-Item (Join-Path $src 'src') $app -Recurse; Copy-Item (Join-Path $src 'Sync-Contacts.ps1') $app
[IO.File]::WriteAllText("$app\src\DeviceAuth.psm1", "function Connect-Delegated { param(`$Tenant, `$ClientId, `$Scope, `$CachePath, [switch]`$NoPrompt) throw `"asked for `$CachePath`" }; function Get-DelegatedAccessToken { 'x' }; Export-ModuleMember -Function *")
$log = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$app\Sync-Contacts.ps1" 2>&1 | Out-String
Check (($log -replace '\s', '').Contains(("askedfor$($c.New)\auth.cache" -replace '\s', '')) -and -not (Test-Path "$app\data")) 'a sync from a replaced program folder uses the same settings, sign-in and data' $log
"$pass passed, $fail failed"; if ($fail) { exit 1 }; exit 0      # not the exit code of the sync above, which was meant to stop
