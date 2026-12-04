<# Read-only. Writes reports/reconciliation.json to the store and prints it. Run as a second runbook (same managed identity) or on demand. #>
param([Parameter(Mandatory)][string]$MailboxA, [Parameter(Mandatory)][string]$MailboxB,
      [Parameter(Mandatory)][string]$StorageAccount, [string]$Container = 'contactsync')
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src'
Import-Module (Join-Path $src 'Store.psm1') -Force; Import-Module (Join-Path $src 'GraphClient.psm1') -Force; Import-Module (Join-Path $src 'SyncEngine.psm1') -Force
$client = New-GraphClient -Token { Get-ManagedIdentityToken 'https://graph.microsoft.com/' } -MailboxA $MailboxA -MailboxB $MailboxB
$report = Get-ReconciliationReport -Client $client -Store (New-BlobStore -Account $StorageAccount -Container $Container)
$report | ConvertTo-Json -Depth 6
if (-not $report.pass) { throw 'Reconciliation FAILED: see mismatches / sharedButUnlinked' }
