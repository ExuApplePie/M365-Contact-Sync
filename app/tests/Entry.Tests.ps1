<#  Runs the real Sync-Contacts.ps1 as its own process, with sign-in and Outlook replaced by stand-ins.   .\tests\Entry.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
$w = New-World; $a = H-Add 'a' (Ann); $b = H-Add 'a' (Ann @{ displayName = 'Bob Ray'; emailAddresses = @('bob@x.com'); mobilePhone = '07700 900555' }); Round $w *> $null
H-Edit 'a' $a @{ jobTitle = 'Boss' }; [void](RunA $w -Live *> $null)
$app = Join-Path $w.dirA 'copy of app'; [void](New-Item -ItemType Directory $app); $src = Split-Path -Parent $PSScriptRoot
Copy-Item (Join-Path $src 'src') $app -Recurse; Copy-Item (Join-Path $src 'Sync-Contacts.ps1') $app; Copy-Item (Join-Path $src 'tools') $app -Recurse
Copy-Item $w.sB.Root (Join-Path $app 'data') -Recurse; $data = Join-Path $app 'data'; $box = Join-Path $data 'mailbox.json'
function Save-Box { [IO.File]::WriteAllText($box, ($global:M['b'].items | ConvertTo-Json -Depth 8)) }; Save-Box
function Box($n) { $j = ConvertTo-Hashtable ([IO.File]::ReadAllText($box) | ConvertFrom-Json); @($j.Values | Where-Object { $_['displayName'] -eq $n })[0] }
@'
function Connect-Delegated { param($Tenant, $ClientId, $Scope, $CachePath, [switch]$NoPrompt) if (Test-Path "$(Split-Path $CachePath)\expired.txt") { if ($NoPrompt) { throw 'SIGN-IN-NEEDED: please open Contact Sync and sign in.' } }; @{ Upn = 'b@f.com'; Mail = 'b@f.com' } }
function Get-DelegatedAccessToken { 'x' }
function Disconnect-Delegated { }
Export-ModuleMember -Function *
'@ | Set-Content (Join-Path $app 'src\DeviceAuth.psm1')
@'
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')
$script:F = Join-Path $PSScriptRoot '..\data\mailbox.json'
function Load { ConvertTo-Hashtable ([IO.File]::ReadAllText($script:F) | ConvertFrom-Json) }
function Save($h) { [IO.File]::WriteAllText($script:F, ($h | ConvertTo-Json -Depth 8)) }
function New-GraphClient { param($Token, $MailboxA, $CachePath)
  @{ ListAll = { param($s) $h = Load; , @($h.Values) }; Get = { param($s, $id) (Load)[$id] }
     Create = { param($s, $c, $sid) $h = Load; $n = @{}; foreach ($k in $c.Keys) { $n[$k] = $c[$k] }; $n['_id'] = [guid]::NewGuid().ToString(); $n['_etag'] = 'n'; $n['_syncId'] = $sid; $n['_private'] = $false; $n['_created'] = 'z'; $h[$n['_id']] = $n; Save $h; $n }
     Patch = { param($s, $id, $c, $f, $e, $d) $h = Load; foreach ($k in $f) { $h[$id][$k] = $c[$k] }; if ($null -ne $d) { $h[$id]['_syncId'] = $d }; Save $h; $h[$id] }
     Delta = { param($s, $l) @{ Changed = @('1'); Removed = @(); Link = 'L' } }
     Delete = { param($s, $id) $h = Load; $h.Remove($id); Save $h } } }
function ConvertFrom-GraphContact($g) { ConvertTo-Hashtable $g }
Export-ModuleMember -Function New-GraphClient, ConvertFrom-GraphContact
'@ | Set-Content (Join-Path $app 'src\GraphClient.psm1')
[IO.File]::WriteAllText((Join-Path $app 'config.json'), (@{ me = 'b@f.com'; peer = 'a@f.com'; exchangeDir = $w.ex.Root; maxDeletes = 7 } | ConvertTo-Json))
function Go([string]$Say, [string[]]$More) { $o = ($Say | & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $app 'Sync-Contacts.ps1') @More 2>&1 | Out-String); @{ Text = $o; Code = $LASTEXITCODE } }

$r = Go '' @(); Check ($r.Code -eq 0 -and $r.Text -match 'TEST RUN FINISHED' -and $r.Text -match 'now "Boss"' -and (Box 'Ann Lee')['jobTitle'] -eq 'CFO') 'test run shows the change and does nothing' $r.Text
$r = Go 'n' @('-Live'); Check ($r.Code -eq 0 -and $r.Text -match 'THESE CHANGES WILL BE MADE' -and $r.Text -match 'NOT SYNCED' -and (Box 'Ann Lee')['jobTitle'] -eq 'CFO') 'live run asks first; No changes nothing' $r.Text
$r = Go 'Y' @('-Live'); Check ($r.Code -eq 0 -and $r.Text -match 'SYNC FINISHED' -and (Box 'Ann Lee')['jobTitle'] -eq 'Boss') 'live run: Yes makes the change' $r.Text
[void](RunA $w -Live *> $null); H-Edit 'a' $a @{ jobTitle = 'Chair' }; H-Del 'a' $b; [void](RunA $w -Live *> $null)
function Told([string]$Key) { [IO.File]::WriteAllText((Join-Path $data 'notified.json'), (@{ $Key = (Get-Date).ToUniversalTime().ToString('o') } | ConvertTo-Json)) }
Told 'todo:1 delete(s) by your colleague waiting for your decision'      # already shown today: no pop-up while testing
$r = Go '' @('-Live', '-Auto'); Check ($r.Code -eq 0 -and $r.Text -match 'waiting for your decision' -and (Box 'Ann Lee')['jobTitle'] -eq 'Chair' -and (Box 'Bob Ray')) 'automatic run: update made without asking, delete waits' $r.Text
[IO.File]::WriteAllText((Join-Path $data 'expired.txt'), ''); Told 'problem:signin'
$r = Go '' @('-Live', '-Auto'); Check ($r.Code -eq 3 -and $r.Text -match 'please open Contact Sync and sign in' -and $r.Text -notmatch 'CategoryInfo') 'automatic run without a sign-in stops at once, in plain words' $r.Text
Remove-Item (Join-Path $data 'expired.txt'); $r = Go '' @('-Reconcile'); Check ($r.Text -match 'RECONCILIATION') 'reconcile still works' $r.Text
function Tool([string]$Name, [string[]]$More) { $o = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $app "tools\$Name") -Config (Join-Path $app 'config.json') -DataDir $data @More 2>&1 | Out-String); @{ Text = $o; Code = $LASTEXITCODE } }
$r = Tool 'Manage-Contacts.ps1' @('-List'); Import-Module (Join-Path $PSScriptRoot '..\src\Contacts.psm1') -Force; $l = Read-ContactView $data 'b@f.com'; $an = @($l | Where-Object { $_.name -eq 'Ann Lee' })[0]; Check ($r.Code -eq 0 -and $an -and $an.shared) 'contacts tool: lists the contacts' $r.Text
$ch = Join-Path $app 'my change.json'; [IO.File]::WriteAllText($ch, (@{ op = 'save'; id = $an.id; fields = @{ companyName = 'Bolt' }; before = @{ companyName = $an.fields.companyName } } | ConvertTo-Json)); $r = Tool 'Manage-Contacts.ps1' @('-ChangeFile', $ch); Check ($r.Code -eq 0 -and (Box 'Ann Lee')['companyName'] -eq 'Bolt') 'contacts tool: saves a change' $r.Text
[IO.File]::WriteAllText($ch, '{"op":"keep","id":"nope"}'); $r = Tool 'Manage-Contacts.ps1' @('-ChangeFile', $ch); Check ($r.Code -eq 1 -and $r.Text -match 'ERROR: This contact is no longer' -and $r.Text -notmatch 'CategoryInfo') 'contacts tool: explains a problem in plain words' $r.Text
[void](New-Item -ItemType Directory -Force (Join-Path $data 'backups')); [IO.File]::WriteAllText((Join-Path $data 'backups\29990101-000000-deleted.json'), '[{"_id":"z","displayName":"Zoe Zed","_syncId":""}]'); $r = Tool 'Restore-Contacts.ps1' @('-List'); $l = Get-StoreJson (New-FileStore $data) 'reports/restore.json'; Check ($r.Code -eq 0 -and $l.items[0].name -eq 'Zoe Zed' -and $l.backups[0].when -match 'one contact you deleted') 'restore tool: starts and lists' $r.Text
# the watcher: says what changed, and ends with the window it belongs to
$win = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile -Command Start-Sleep 60'; $wf = Join-Path $data 'watch.json'
$wp = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $app 'tools\Watch-Changes.ps1')`" -Config `"$(Join-Path $app 'config.json')`" -DataDir `"$data`" -ParentId $($win.Id) -PeerSeconds 1 -MineSeconds 2"; [void]$wp.Handle
function Wait-For([scriptblock]$If) { $t = Get-Date; while (((Get-Date) - $t).TotalSeconds -lt 15) { try { if (& $If) { return $true } } catch {}; Start-Sleep -Milliseconds 100 }; $false }
Check (Wait-For { Test-Path $wf }) 'watcher: starts and reports'; $one = ([IO.File]::ReadAllText($wf) | ConvertFrom-Json).peer
H-Edit 'a' $a @{ jobTitle = 'Dean' }; [void](RunA $w -Live *> $null); Check ($one -and (Wait-For { $n = [IO.File]::ReadAllText($wf) | ConvertFrom-Json; $n.peer -ne $one -and $n.mine -ge 1 })) 'watcher: notices the colleague and my own changes'
Stop-Process -Id $win.Id; Check (Wait-For { $wp.HasExited }) 'watcher: ends when the window is gone'; if (-not $wp.HasExited) { Stop-Process -Id $wp.Id }
[IO.File]::WriteAllText((Join-Path $data 'expired.txt'), ''); $r = Tool 'Watch-Changes.ps1' @('-ParentId', "$PID"); Check ($r.Code -eq 3) 'watcher: never asks for a sign-in'; Remove-Item (Join-Path $data 'expired.txt')
$job = (Box 'Ann Lee')['jobTitle']; $r = Go '' @('-Live', '-SendOnly', '-Quiet'); Check ($r.Code -eq 0 -and (Box 'Ann Lee')['jobTitle'] -eq $job -and (Get-StoreJson (New-FileStore $data) 'last-run.json')['Waiting'] -ge 1) 'send-only run: asks nothing, brings nothing in' $r.Text
# logs and trying again
$log = { @([IO.File]::ReadAllLines((Join-Path $data 'logs\activity.jsonl')) | ForEach-Object { $_ | ConvertFrom-Json }) }
Check ((Test-Path (Join-Path $data 'watch-beat.json')) -and @(& $log | Where-Object { $_.kind -eq 'auto' -and $_.status -eq 'ok' -and $_.todo -eq 1 }).Count -eq 1 -and @(& $log | Where-Object { $_.kind -eq 'auto' -and $_.failKind -eq 'signin' }).Count -eq 1 -and @(& $log | Where-Object { $_.kind -eq 'contacts' }).Count -eq 2 -and @(& $log | Where-Object { $_.kind -eq 'send' }).Count -eq 1) 'every run leaves a line in the activity log'
$dm = Join-Path $app 'src\DeviceAuth.psm1'; $good = [IO.File]::ReadAllText($dm); [IO.File]::WriteAllText($dm, $good.Replace('function Connect-Delegated { param(', 'function Connect-Delegated { param([int]$Zero, ').Replace('[switch]$NoPrompt) if', '[switch]$NoPrompt) $c = Join-Path (Split-Path $CachePath) "tries.txt"; Add-Content $c x; if (@(Get-Content $c).Count -lt 3) { throw "No connection to Microsoft 365." }; if'))
[IO.File]::WriteAllText((Join-Path $data 'unsent.txt'), 'x'); $r = Go '' @('-Live', '-Auto', '-RetrySeconds', '0'); $l = @(& $log)[-1]; Check ($r.Code -eq 0 -and $l.attempt -eq 3 -and $l.status -eq 'ok' -and $r.Text -notmatch 'NOTICE: Contact Sync: ' -and -not (Test-Path (Join-Path $data 'unsent.txt'))) 'automatic run: tries again by itself when the connection fails, without disturbing anybody' $r.Text
[IO.File]::WriteAllText($dm, $good.Replace('{ param($Tenant', '{ throw "No connection to Microsoft 365."; param($Tenant').Replace('throw "No connection to Microsoft 365."; param($Tenant, $ClientId, $Scope, $CachePath, [switch]$NoPrompt)', 'param($Tenant, $ClientId, $Scope, $CachePath, [switch]$NoPrompt) throw "No connection to Microsoft 365.";')); $n0 = @(& $log).Count
$r = Go '' @('-Live', '-Auto', '-RetrySeconds', '0'); Check ($r.Code -eq 1 -and @(& $log).Count -eq $n0 + 3 -and $r.Text -notmatch 'NOTICE') 'automatic run: gives up after three tries' $r.Text; [IO.File]::WriteAllText($dm, $good)
[IO.File]::WriteAllText((Join-Path $data 'control.json'), '{"enab'); $r = Go '' @('-Live', '-Quiet'); Check ($r.Code -eq 0 -and $r.Text -match 'control.json was damaged' -and $r.Text -match 'TEST RUN FINISHED') 'a damaged control file: nothing is changed until a person says so again' $r.Text; Set-StoreJson (New-FileStore $data) 'control.json' @{ enabled = $true; dryRun = $false }
if (Get-Command New-ScheduledTask -ErrorAction SilentlyContinue) {      # only builds the task, never registers it
  Import-Module (Join-Path $src 'src\Schedule.psm1') -Force; $t = New-AutoSyncTask 'C:\My Tools\app'
  Check ($t.Actions[0].Arguments -match '-File "C:\\My Tools\\app\\Sync-Contacts.ps1" -Live -Auto' -and "$($t.Principal.RunLevel)" -eq 'Limited' -and $t.Triggers[0].Repetition.Interval -eq 'PT3H') 'scheduled task: right command, every 3 hours, no administrator rights'
}
"$pass passed, $fail failed"; if ($fail) { exit 1 }
