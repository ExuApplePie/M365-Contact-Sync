<#
.SYNOPSIS
  Put contacts back from one of the automatic backups. Your own mailbox only. Never deletes anything.
.DESCRIPTION
  Without parameters it asks which backup and which contacts. The window (Contact-Sync.cmd) uses -List / -Apply instead of asking.
.EXAMPLE
  .\tools\Restore-Contacts.ps1
#>
param([string]$Config, [string]$DataDir, [string]$Backup, [switch]$List, [string]$ApplyFile)
$ErrorActionPreference = 'Stop'
$own = $null; $op = ''; $clock = [Diagnostics.Stopwatch]::StartNew()
trap { $msg = $_.Exception.Message; if ($own -and -not $List) { Write-Activity $own.Store @{ kind = 'restore'; op = $op; status = 'failed'; error = $msg; ms = [int]$clock.ElapsedMilliseconds } }; Write-Host ''; Write-Host "ERROR: $msg" -ForegroundColor Red; exit 1 }
$app = Split-Path -Parent $PSScriptRoot
foreach ($m in 'ContactMerge', 'Store', 'DeviceAuth', 'GraphClient', 'PeerEngine', 'Restore', 'Health') { Import-Module (Join-Path $app "src\$m.psm1") -Force }
. (Join-Path $PSScriptRoot 'Open-Mailbox.ps1')
$own = Open-OwnStore $app $Config $DataDir; $store = $own.Store; $dir = Join-Path $store.Root 'backups'
$files = @(Get-ChildItem $dir -Filter '*.json' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^\d{8}-\d{6}' } | Sort-Object Name -Descending)
if (-not $files.Count) { throw 'There are no backups yet. A backup is made before every sync that changes something.' }
if (-not $Backup -and -not $List) {
  Write-Host 'Backups of your contacts, newest first:'; for ($i = 0; $i -lt [Math]::Min(20, $files.Count); $i++) { Write-Host "   $($i + 1). $($files[$i].LastWriteTime.ToString('dddd d MMMM yyyy, HH:mm'))" }
  $n = Read-Host 'Which one (number)'; if ($n -notmatch '^\d+$' -or [int]$n -lt 1 -or [int]$n -gt $files.Count) { Write-Host 'Nothing done.'; exit 0 }; $Backup = $files[[int]$n - 1].Name
}
if (-not $Backup) { $Backup = $files[0].Name }
$file = @($files | Where-Object { $_.Name -eq $Backup })[0]; if (-not $file) { throw "Backup $Backup not found." }
$client = Connect-OwnMailbox $own.Cfg $store
. (Join-Path $PSScriptRoot 'Restore-Core.ps1')
if (-not $List -and -not (& $store.Lock 'run.lock' 30)) { throw 'A sync is running right now, probably the automatic one. Try again in a minute.' }      # never at the same time as a sync
try { Invoke-RestoreRun -Client $client -Store $store -File $file -Files $files -List:$List -ApplyFile $ApplyFile } finally { if (-not $List) { & $store.Unlock 'run.lock' } }
if (-not $List) { Write-Activity $own.Store @{ kind = 'restore'; status = 'ok'; ms = [int]$clock.ElapsedMilliseconds } }
