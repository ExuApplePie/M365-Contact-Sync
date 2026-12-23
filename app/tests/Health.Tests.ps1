<#  Logs, problems, notifications, repair of damaged files, support report.   .\tests\Health.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); foreach ($m_ in 'Health', 'Notify', 'Schedule') { Import-Module (Join-Path $PSScriptRoot "..\src\$m_.psm1") -Force }
$w = New-World; $st = $w.sB; $log = Join-Path $st.Root 'logs\activity.jsonl'; $now = (Get-Date).ToUniversalTime()
function Put([double]$HoursAgo, $E) { $l = [ordered]@{ at = $now.AddHours(-$HoursAgo).ToString('o') }; foreach ($k in $E.Keys) { $l[$k] = $E[$k] }; if ($E['error']) { $l['failKind'] = Get-FailureKind $E['error'] }; Add-CappedLine $log ($l | ConvertTo-Json -Compress) }
function Fresh { if (Test-Path $log) { Remove-Item $log } }
function Iss($Peer = '', $Task = $null) { @(Get-Issues (Get-Health $st) 'Pat' $Peer $Task) }

foreach ($c in @(@('No connection to Microsoft 365. Check', 'offline'), @('The remote name could not be resolved', 'offline'), @('SIGN-IN-NEEDED: please open', 'signin'), @('The remote server returned an error: (403) Forbidden.', 'access'), @('The remote server returned an error: (503) Server Unavailable.', 'busy'), @('config.json: unknown setting', 'settings'), @('Cannot index into a null array.', 'other'))) { Check ((Get-FailureKind $c[0]) -eq $c[1]) "kind of failure: $($c[1])" (Get-FailureKind $c[0]) }

Fresh; Check (-not @(Iss).Count -and -not (Get-Health $st).count) 'nothing has happened yet: no problem'
$bad = @{ kind = 'auto'; status = 'failed'; error = 'No connection' }; Put 30 @{ kind = 'sync'; status = 'ok' }; Put 3 $bad
$h = Get-Health $st; Check ($h.fails -eq 1 -and $h.lastOk) 'one failure is counted since the last success'
Fresh; Put 5 @{ kind = 'sync'; status = 'ok' }; Put 3 $bad; Check (-not @(Iss).Count -and -not (Get-Notice (Get-Health $st) (Iss) @())) 'one lost connection: nobody is disturbed'
Put 2 $bad; Put 1 $bad; Check (@(Iss)[0].id -eq 'offline' -and -not (Get-Notice (Get-Health $st) (Iss) @())) 'three in a row: shown in the window, still no notification'
Fresh; Put 26 @{ kind = 'auto'; status = 'ok' }; Put 1 $bad; Check ((Get-Notice (Get-Health $st) (Iss) @()).key -eq 'problem:offline') 'no success for a day: notification'
Fresh; Put 1 @{ kind = 'auto'; status = 'failed'; error = 'SIGN-IN-NEEDED: x' }; Check ((Get-Notice (Get-Health $st) (Iss) @()).title -match 'sign in') 'sign-in needed: notification at once'
Put 0.5 @{ kind = 'check'; status = 'ok' }; Check (-not @(Iss).Count) 'one success and the problem is gone'
Put 0.4 @{ kind = 'contacts'; status = 'failed'; error = 'x' }; Put 0.3 @{ kind = 'auto'; status = 'locked' }; Check (-not (Get-Health $st).fails) 'a contact that could not be saved, or a busy lock, is not a failed sync'
Put 0.2 @{ kind = 'auto'; status = 'errors'; failed = 2 }; Check (@(Iss)[0].id -eq 'errors' -and (Get-Notice (Get-Health $st) (Iss) @())) 'contacts that could not be updated are reported'
Fresh; Put 1 @{ kind = 'auto'; status = 'ok' }; $n = Get-Notice (Get-Health $st) (Iss $now.AddDays(-9).ToString('o')) @(); Check ($n.key -eq 'peer-silent' -and $n.hours -eq 168) 'a silent colleague: once a week'
Check ((Get-Notice (Get-Health $st) (Iss) @('1 delete(s) waiting')).text -match 'waiting') 'something to decide: notification'
$t = ConvertTo-TaskSummary 'Ready' (Get-Date) (Get-Date).AddHours(2) 0 $PSCommandPath; Check ($t.works -and -not @(Iss '' $t).Count) 'scheduled task in order'
Check (@(Iss '' (ConvertTo-TaskSummary 'Disabled' $null $null 0 $PSCommandPath))[0].id -eq 'task' -and (ConvertTo-TaskSummary 'Ready' ([datetime]'1999-11-30') (Get-Date) 0 'C:\gone\x.ps1').moved -and (ConvertTo-TaskSummary 'Ready' $null (Get-Date) 0 $PSCommandPath 'powershell.exe').old -and -not $t.old) 'a disabled or lost scheduled task is noticed'

# notifications do not nag
$dd = $st.Root; Check ((Test-NoticeDue $dd 'a') -and -not (Test-NoticeDue $dd 'a') -and (Test-NoticeDue $dd 'b') -and -not (Test-NoticeDue $dd 'a') -and (Test-NoticeDue $dd 'peer-silent' 168)) 'the same notification is not repeated, also when two take turns'
Clear-SyncNotice $dd; Check ((Test-NoticeDue $dd 'a') -and -not (Test-NoticeDue $dd 'peer-silent' 168)) 'after a success the next problem is news again'

# the log: several writers, cut-off lines, a maximum size
Fresh; $jobs = 1..4 | ForEach-Object { Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -Command `"Import-Module '$(Join-Path $PSScriptRoot '..\src\Health.psm1')'; 1..40 | ForEach-Object { Add-CappedLine '$log' '{}' }`"" }; $jobs | ForEach-Object { $_.WaitForExit(40000) } | Out-Null
Check (@([IO.File]::ReadAllLines($log)).Count -eq 160) 'four programs writing at once: no line is lost' @([IO.File]::ReadAllLines($log)).Count
[IO.File]::AppendAllText($log, '{"at":"cut'); Write-Activity $st @{ kind = 'sync'; status = 'ok' }; $a = @(Read-Activity $st); Check ($a.Count -eq 1 -and $a[0]['kind'] -eq 'sync') 'a cut-off line does not spoil the next one'
$big = Join-Path $dd 'logs\big.txt'; 1..300 | ForEach-Object { Add-CappedLine $big "line $_ xxxxxxxxxxxxxxxxxxxx" 2000 }; $l = [IO.File]::ReadAllLines($big); Check ((Get-Item $big).Length -lt 2200 -and $l[-1] -like 'line 300 *' -and $l[0] -like 'line *') 'a log cannot grow for ever'

# damaged files: the sync goes on, nothing is lost or deleted
$w = New-World; 1..5 | ForEach-Object { [void](H-Add 'a' (Ann @{ displayName = "Person $_"; emailAddresses = @("p$_@x.com"); mobilePhone = '' })) }; Round $w *> $null; $x = Find-By 'b' 'Person 1'; H-Edit 'b' $x['_id'] @{ jobTitle = 'New job' }
$p = Join-Path $w.sB.Root 'state.json'; [IO.File]::WriteAllText($p, ([IO.File]::ReadAllText($p).Substring(0, 200))); [IO.File]::WriteAllBytes((Join-Path $w.sB.Root 'decisions.json'), (New-Object byte[] 50))
$r = @(RunB $w -Live 6>$null)[-1]; Round $w *> $null
Check ($r.Status -eq 'ok' -and $r.Repaired -match 'state' -and $r.Repaired -match 'decisions' -and (Count 'a') -eq 5 -and (Count 'b') -eq 5 -and (Find-By 'a' 'Person 1')['jobTitle'] -eq 'New job' -and @(Get-ChildItem $w.sB.Root -Filter 'state.json.damaged-*').Count -eq 1) 'damaged memory: put aside, rebuilt, and my edit still arrives' "$($r.Status) $($r.Repaired)"
Check ([IO.File]::ReadAllText((Join-Path $w.sB.Root 'logs\latest.txt')) -match 'Run: +\w{8}.*took') 'the readable log names the run'
$f = [IO.File]::Open($p, 'Open', 'Read', 'None'); try { Check (-not (Repair-JsonFile $w.sB 'state.json') -and (Test-Path $p)) 'a file that is in use is not mistaken for a damaged one' } finally { $f.Dispose() }
[IO.File]::WriteAllText((Join-Path $w.sB.Root 'run.lock'), [string]$PID); (Get-Item (Join-Path $w.sB.Root 'run.lock')).LastWriteTime = (Get-Date).AddDays(-1); Check ((& $w.sB.Lock 'run.lock' 30)) 'a lock left by a crash is recognised, even if Windows gave its number to a new program'; & $w.sB.Unlock 'run.lock'

# the report for support says enough and gives nothing away
Write-Activity $w.sB @{ kind = 'sync'; status = 'failed'; error = 'Read of snapshot-pat.lee@firm.co.uk.json failed at https://firm.sharepoint.com/x C:\Users\Pat Lee\y (HTTP 500)' }; Write-Activity $w.sB @{ kind = 'contacts'; status = 'failed'; error = 'Person 1 was changed in Outlook' }
$t = New-SupportReport $w.sB @{ me = 'b@f.com'; peer = 'pat.lee@firm.co.uk'; sharePointSite = 'https://firm.sharepoint.com/sites/a'; clientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e' } (Split-Path -Parent $PSScriptRoot) (Iss) $null
Check ($t -match 'HTTP 500' -and $t -match 'Program code: +[0-9a-f]{8}' -and $t -match 'Linked contacts: 5' -and $t -notmatch '@|firm|Pat|Lee|Person|14d82eec') 'support report: useful, and no names, addresses or ids' $t
foreach ($e in 'ok', 'errors', 'failed', 'locked', 'disabled', 'needs-approval', 'plan-changed', 'peer-snapshot-old', 'peer-snapshot-newer') { foreach ($k in 'auto', 'live', 'send', 'look', 'check', 'sync', 'deletes', 'contacts', 'restore', 'watch') { $f = Format-Activity @{ kind = $k; status = $e; in = 1; out = 2; failKind = 'offline' } 'Pat'; if (-not $f -or -not $f.title) { Check $false "no text for $k $e" } } }; Check $true 'every kind of run has a text'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
