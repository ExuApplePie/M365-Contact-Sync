<#
  Azure Automation (PowerShell 7.4) / Functions entry point. Managed identity only; no secrets.
  Default = DRY RUN. Real writes need BOTH -Live here AND {"enabled":true,"dryRun":false} in control.json in the storage container.
  Off switch: set control.json enabled=false (or disable the schedule). Nothing is written if disabled.
#>
param(
  [Parameter(Mandatory)][string]$MailboxA, [Parameter(Mandatory)][string]$MailboxB,
  [Parameter(Mandatory)][string]$StorageAccount, [string]$Container = 'contactsync',
  [switch]$Live, [switch]$EmailConflicts, [int]$MaxWrites = 50
)
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src'
Import-Module (Join-Path $src 'Store.psm1') -Force
Import-Module (Join-Path $src 'GraphClient.psm1') -Force
Import-Module (Join-Path $src 'SyncEngine.psm1') -Force

$token  = { Get-ManagedIdentityToken 'https://graph.microsoft.com/' }
$client = New-GraphClient -Token $token -MailboxA $MailboxA -MailboxB $MailboxB
$store  = New-BlobStore -Account $StorageAccount -Container $Container
$result = Invoke-ContactSync -Client $client -Store $store -Live:$Live -EmailConflicts:$EmailConflicts -MaxWrites $MaxWrites
$result | ConvertTo-Json -Compress
if ($result.Status -notin 'ok', 'disabled', 'locked') { throw "Sync finished with status: $($result.Status)" }
