<#
.SYNOPSIS
  Sync shared contacts with your colleague WITHOUT ever touching their mailbox. Each of you runs this on your own PC.
  No Azure, no server, no installs: stock Windows PowerShell 5.1.

.DESCRIPTION
  A run does two things, both to YOUR mailbox only:
    1. publishes your "Shared" contacts to  <ExchangeDir>\snapshot-<you>.json   (you are the only writer of that file)
    2. imports your colleague's            <ExchangeDir>\snapshot-<them>.json   into YOUR default Contacts folder
  The exchange location is a SharePoint document library (-SharePointSite: the tool reads/writes it directly, nothing to sync)
  or any shared folder (-ExchangeDir), for example a OneDrive-synced library
  (see docs\LOCAL.md). You sign in as yourself; you never need any permission on their mailbox.

  DEFAULT IS A DRY RUN: shows what it would do, changes nothing, publishes nothing.
  Real changes need BOTH  -Live  here AND  "dryRun": false  in <DataDir>\control.json.
  Off switch: "enabled": false in <DataDir>\control.json.

.EXAMPLE
  .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm          # dry run
  .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm -Live    # real
  .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm -Reconcile
#>
[CmdletBinding()]
param(
  [string]$Me,                                   # your address: must be the account you sign in with (or set "me" in config.json)
  [string]$Peer,                                 # your colleague's address (or "peer" in config.json)
  [string]$Config,   # optional settings file, see config.example.json (git-ignored)
  # WHERE you and your colleague exchange files. Use ONE of these two:
  [string]$SharePointSite,                       # e.g. https://yourfirm.sharepoint.com/sites/Firm : reads/writes the document library directly via Graph
  [string]$Library = 'Documents',                #   ...which library on that site
  [string]$Folder = 'ContactSync',               #   ...and which folder in it (created if missing)
  [string]$ExchangeDir,                          # alternative: any folder you both can reach (e.g. a OneDrive-synced library)
  [string]$DataDir,   # YOUR private state, backups, logs, conflict report (contains contact data)
  [switch]$SitesSelected,                        # narrow SharePoint access: only the one site an admin granted to YOUR app (needs -ClientId, see docs\LOCAL.md)
  [switch]$Live,
  [switch]$SignOut,                              # forget the saved sign-in on this PC
  [switch]$DisarmLive,                           # switch live runs off again
  [switch]$ArmLive,                              # one-time: allow live runs on this PC (sets dryRun=false in control.json), then exit
  [switch]$Reconcile,
  [int]$MaxWrites = 50,
  [string]$Tenant = 'organizations',
  [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
)
$ErrorActionPreference = 'Stop'
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
# (Defaults are set here, not in param(): on Windows PowerShell 5.1 $PSScriptRoot is empty in param defaults under -File.)
if (-not $Config) { $Config = Join-Path $PSScriptRoot 'config.json'; $old = Join-Path $PSScriptRoot '..\config.json'; if (-not (Test-Path $Config) -and (Test-Path $old)) { $Config = $old } }   # settings file from before the app\ folder existed
# Optional config.json: any setting not given on the command line is read from it. The command line always wins.
if (Test-Path -LiteralPath $Config) {
  $cfg = Get-Content -LiteralPath $Config -Raw | ConvertFrom-Json
  $map = @{ me = 'Me'; peer = 'Peer'; sharePointSite = 'SharePointSite'; library = 'Library'; folder = 'Folder'; exchangeDir = 'ExchangeDir'
            dataDir = 'DataDir'; tenant = 'Tenant'; clientId = 'ClientId'; maxWrites = 'MaxWrites'; sitesSelected = 'SitesSelected' }
  foreach ($prop in $cfg.PSObject.Properties) {
    if ($prop.Name -like '_*') { continue }
    if (-not $map.ContainsKey($prop.Name)) { throw "config.json: unknown setting '$($prop.Name)'. Allowed: $($map.Keys -join ', ')" }
    $pn = $map[$prop.Name]
    if ($PSBoundParameters.ContainsKey($pn)) { continue }
    if ($pn -eq 'SitesSelected') { $SitesSelected = [bool]$prop.Value } elseif ($pn -eq 'MaxWrites') { $MaxWrites = [int]$prop.Value } else { Set-Variable -Name $pn -Value ([string]$prop.Value) }
  }
}
if (-not $DataDir) { $DataDir = Join-Path $PSScriptRoot 'data'; $oldData = Join-Path $PSScriptRoot '..\data'; if (-not (Test-Path $DataDir) -and (Test-Path $oldData)) { $DataDir = $oldData } }; $DataDir = [IO.Path]::GetFullPath($DataDir)   # data folder from before the app\ folder existed
if (-not $Me -or -not $Peer) { throw 'Say who you are and who your colleague is: -Me and -Peer, or "me" and "peer" in config.json.' }
foreach ($m in 'ContactMerge', 'Store', 'DeviceAuth', 'GraphClient', 'SharePointStore', 'SyncEngine', 'PeerEngine') { Import-Module (Join-Path $PSScriptRoot "src\$m.psm1") -Force }

$store = New-FileStore $DataDir
if ($SharePointSite -and $ExchangeDir) { throw 'Use either -SharePointSite or -ExchangeDir, not both.' }
if (-not $SharePointSite -and -not $ExchangeDir) { throw 'Say where to exchange files: -SharePointSite <site url> (recommended) or -ExchangeDir <folder>.' }
if (-not (& $store.GetText 'control.json')) {
  Set-StoreJson $store 'control.json' @{ enabled = $true; dryRun = $true }
  Write-Host "Created $DataDir\control.json (dry-run). Change dryRun to false only when you are ready to go live." -ForegroundColor Cyan
}

if ($ArmLive) {
  Write-Host ''
  Write-Host 'This allows contact-sync to CHANGE your Outlook contacts and to publish your shared contacts.' -ForegroundColor Yellow
  Write-Host 'Only do this once a dry-run looked right. You can switch it off again by running Turn-Off-Live.cmd.' -ForegroundColor Yellow
  $ans = Read-Host 'Type YES to allow live runs'
  if ($ans -ceq 'YES') { Set-StoreJson $store 'control.json' @{ enabled = $true; dryRun = $false }; Write-Host 'Live runs are now allowed on this PC. Use Sync-Now.cmd to sync.' -ForegroundColor Green }
  else { Write-Host 'Nothing changed.' }
  return
}
if ($DisarmLive) {
  Set-StoreJson $store 'control.json' @{ enabled = $true; dryRun = $true }; Write-Host 'Live runs are switched OFF. Sync-Now.cmd will only do a dry-run.' -ForegroundColor Green; return
}

if ($SignOut) { Disconnect-Delegated (Join-Path $DataDir 'auth.cache'); Write-Host 'Saved sign-in removed. You will be asked to sign in next time.' -ForegroundColor Green; return }

$scope = 'https://graph.microsoft.com/Contacts.ReadWrite offline_access'
if ($SharePointSite) {
  if ($SitesSelected) {
    if ($ClientId -eq '14d82eec-204b-4c2f-b7e8-296a70dab67e') { throw '-SitesSelected needs your own app registration: pass its -ClientId (see docs\LOCAL.md, "Narrow access").' }
    $scope = 'https://graph.microsoft.com/Contacts.ReadWrite https://graph.microsoft.com/Sites.Selected offline_access'
  } else { $scope = 'https://graph.microsoft.com/Contacts.ReadWrite https://graph.microsoft.com/Files.ReadWrite.All offline_access' }
}
Write-Host ('=== contact-sync: ' + $(if ($Live) { 'LIVE RUN (will change your mailbox if control.json allows)' } else { 'DRY RUN (changes nothing)' }) + ' ===') -ForegroundColor White
$who = Connect-Delegated -Tenant $Tenant -ClientId $ClientId -Scope $scope -CachePath (Join-Path $DataDir 'auth.cache')
if ($who.Upn -ne $Me -and $who.Mail -ne $Me) { throw "You signed in as $($who.Upn) but -Me is $Me. Sign in as yourself." }
$client = New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $Me   # single mailbox: yours. The colleague's mailbox is not reachable from here.
$exchange = if ($SharePointSite) { New-SharePointStore -SiteUrl $SharePointSite -Library $Library -Folder $Folder -Token { Get-DelegatedAccessToken } } else { New-FileStore $ExchangeDir }

if ($Reconcile) {
  $rep = Get-PeerReconciliation -Client $client -Exchange $exchange -Peer $Peer -Store $store
  $rep | ConvertTo-Json -Depth 6
  if ($rep.pass) { Write-Host 'RECONCILIATION PASSED' -ForegroundColor Green } else { Write-Host 'RECONCILIATION: differences found (see above). If your colleague has not run the sync since your last change, that is normal.' -ForegroundColor Yellow }
  return
}

Write-Host ">> Connected. Starting the sync for $Me..." -ForegroundColor Cyan
$result = Invoke-PeerSync -Client $client -Store $store -Exchange $exchange -Me $Me -Peer $Peer -Live:$Live -MaxWrites $MaxWrites
& $store.PutText 'last-run.json' ($result | ConvertTo-Json -Depth 6)   # technical details, for troubleshooting
Write-Host ''
switch ($result.Status) {
  'disabled'                { Write-Host 'Sync is switched OFF in control.json.' -ForegroundColor Yellow }
  'locked'                  { Write-Host "Another run is active (or died recently). If you are sure, delete $DataDir\run.lock." -ForegroundColor Yellow }
  'aborted-write-cap'       { Write-Host "More than $MaxWrites changes were planned for YOUR mailbox; nothing was written. Review $DataDir\audit\, then re-run with a higher -MaxWrites if it is right." -ForegroundColor Yellow }
  'aborted-snapshot-shrink' { Write-Host "More than $MaxWrites of your shared contacts disappeared since last time; NOT publishing (it would delete them for your colleague too). Check what happened; use -MaxWrites to override if intended." -ForegroundColor Red }
  'peer-snapshot-invalid'   { Write-Host "Your colleague's file looked incomplete or damaged (maybe OneDrive is still syncing). Nothing was imported or deleted. Try again in a few minutes." -ForegroundColor Yellow }
  'errors'                  { Write-Host "Some contacts failed; see the newest file in $DataDir\audit\." -ForegroundColor Red }
}
if ($result.Mode -eq 'dry-run') { Write-Host "DRY RUN: nothing was changed or published. Report: $DataDir\reports\dry-run-latest.json" -ForegroundColor Green }
if ($result.Published) { Write-Host 'Published your shared contacts for your colleague.' -ForegroundColor Green }
if ($result.Conflicts -gt 0) { Write-Host "$($result.Conflicts) conflict(s): see $DataDir\conflicts\open.md" -ForegroundColor Yellow }
if ($result.Review -gt 0) { Write-Host "$($result.Review) possible duplicate(s) were left alone: merge each by hand in Outlook, or mark your existing copy as Shared so it gets linked. Names are in $DataDir\logs\latest.txt." -ForegroundColor Yellow }

# ---- plain-English summary
Write-Host ''
Write-Host '  ------------------------------------------------------------' -ForegroundColor Cyan
if ($result.Status -in 'ok', 'errors') {
  if ($result.Mode -eq 'dry-run') {
    Write-Host '   TEST RUN FINISHED. Nothing in Outlook or SharePoint was changed.' -ForegroundColor Green
    Write-Host "   $($result.Planned) change(s) would be made to your contacts if this were a live run."
  } else {
    Write-Host '   SYNC FINISHED.' -ForegroundColor Green
    Write-Host "   $($result.Writes) change(s) made to your contacts."
    if ($result.Published) { Write-Host '   Your shared contacts were published for your colleague.' }
  }
  if ($result.Conflicts -gt 0) { Write-Host "   $($result.Conflicts) contact(s) were edited on both sides: see $DataDir\conflicts\open.md" -ForegroundColor Yellow }
  if ($result.Review -gt 0) { Write-Host "   $($result.Review) possible duplicate(s): merge each by hand in Outlook, or mark your existing copy as Shared so it gets linked." -ForegroundColor Yellow }
}
Write-Host "   Full readable log of this run: $DataDir\logs\latest.txt"
Write-Host '  ------------------------------------------------------------' -ForegroundColor Cyan
