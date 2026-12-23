# The automatic sync: an ordinary Windows scheduled task for the signed-in user (no administrator needed, runs only while they are logged on).
Set-StrictMode -Version 2.0
$script:TaskName = 'Contact Sync (automatic)'
# conhost --headless: no console window, not even for a moment. (-WindowStyle Hidden is ignored by Windows Terminal.) It does not pass on the exit code; what went wrong is in the activity log.
function New-AutoSyncTask([string]$AppDir, [int]$EveryHours = 3) {
  $a = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $AppDir 'Sync-Contacts.ps1')`" -Live -Auto" -WorkingDirectory $AppDir
  $t = New-ScheduledTaskTrigger -Once -At (Get-Date).Date.AddHours(8) -RepetitionInterval (New-TimeSpan -Hours $EveryHours)
  $s = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -RunOnlyIfNetworkAvailable
  $p = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited
  New-ScheduledTask -Action $a -Trigger $t -Settings $s -Principal $p -Description 'Keeps shared contacts up to date. Only small, everyday changes; everything else waits for you in the Contact Sync window.'
}
function Get-AutoSync { [bool](Get-ScheduledTask -TaskName $script:TaskName -ErrorAction SilentlyContinue) }
function Enable-AutoSync([string]$AppDir) { [void](Register-ScheduledTask -TaskName $script:TaskName -InputObject (New-AutoSyncTask $AppDir) -Force -ErrorAction Stop) }
function Disable-AutoSync { if (Get-AutoSync) { Unregister-ScheduledTask -TaskName $script:TaskName -Confirm:$false -ErrorAction Stop } }
# Is Windows really going to start it? $null = automatic sync is off.
function Get-AutoSyncInfo {
  $t = Get-ScheduledTask -TaskName $script:TaskName -ErrorAction SilentlyContinue; if (-not $t) { return $null }
  $i = $t | Get-ScheduledTaskInfo -ErrorAction SilentlyContinue; $file = if ([string]$t.Actions[0].Arguments -match '-File "([^"]+)"') { $Matches[1] } else { '' }
  ConvertTo-TaskSummary ([string]$t.State) $(if ($i) { $i.LastRunTime }) $(if ($i) { $i.NextRunTime }) $(if ($i) { [int64]$i.LastTaskResult } else { 0 }) $file ([string]$t.Actions[0].Execute)
}
function ConvertTo-TaskSummary([string]$State, $Last, $Next, [int64]$Result, [string]$File, [string]$Program = 'conhost.exe') {
  $ran = $Last -and ([datetime]$Last).Year -gt 2000                                  # Windows says 1999 when it has never run
  @{ state = $State; file = $File; result = $Result; last = $(if ($ran) { ([datetime]$Last).ToString('yyyy-MM-dd HH:mm') } else { 'never' }); next = $(if ($Next) { ([datetime]$Next).ToString('yyyy-MM-dd HH:mm') } else { '' })
     moved = [bool]($File -and -not [IO.File]::Exists($File)); old = ($Program -notlike '*conhost*')      # old: made by a version that showed a console window
     works = ($State -ne 'Disabled' -and [bool]$Next -and $File -and [IO.File]::Exists($File) -and $Result -ne 4294770688) }      # the program is there and Windows has planned the next start; 0xFFFD0000 = PowerShell could not open the script
}
Export-ModuleMember -Function Get-AutoSyncInfo, ConvertTo-TaskSummary, New-AutoSyncTask, Get-AutoSync, Enable-AutoSync, Disable-AutoSync
