<# Reads or changes contacts in your own mailbox for the Contacts page of the window (Contact-Sync.cmd). The rules are in src\Contacts.psm1. #>
param([string]$Config, [string]$DataDir, [switch]$List, [string]$ChangeFile, [switch]$Quiet)      # -Quiet: runs in the background, so never asks to sign in
$ErrorActionPreference = 'Stop'
$own = $null; $op = ''; $clock = [Diagnostics.Stopwatch]::StartNew()
trap { $msg = $_.Exception.Message; if ($own -and $ChangeFile) { Write-Activity $own.Store @{ kind = 'contacts'; op = $op; status = 'failed'; error = $msg; ms = [int]$clock.ElapsedMilliseconds } }; Write-Host ''; Write-Host "ERROR: $msg" -ForegroundColor Red; exit 1 }
$app = Split-Path -Parent $PSScriptRoot
foreach ($m in 'ContactMerge', 'Store', 'DeviceAuth', 'GraphClient', 'Contacts', 'Health') { Import-Module (Join-Path $app "src\$m.psm1") -Force }
. (Join-Path $PSScriptRoot 'Open-Mailbox.ps1')
$own = Open-OwnStore $app $Config $DataDir
if ($ChangeFile) { $op = [string]([IO.File]::ReadAllText($ChangeFile) | ConvertFrom-Json).op }
Invoke-ContactsRun -Client (Connect-OwnMailbox $own.Cfg $own.Store -NoPrompt:$Quiet) -Store $own.Store -List:$List -ChangeFile $ChangeFile -Me $own.Cfg['me']
if ($ChangeFile) { $r = Get-StoreJson $own.Store 'reports/contacts-result.json'; Write-Activity $own.Store @{ kind = 'contacts'; op = $op; status = 'ok'; failed = @($r['failed']).Count; ms = [int]$clock.ElapsedMilliseconds } }
