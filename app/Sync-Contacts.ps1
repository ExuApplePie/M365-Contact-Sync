<#
.SYNOPSIS
  Sync shared contacts with one to four colleagues WITHOUT ever touching their mailboxes. Each of you runs this on your own PC.
  No Azure, no server, no installs: stock Windows PowerShell 5.1.

.DESCRIPTION
  A run does two things, both to YOUR mailbox only:
    1. publishes your "Shared" contacts to  <ExchangeDir>\snapshot-<you>.json   (you are the only writer of that file)
    2. imports each colleague's            <ExchangeDir>\snapshot-<them>.json   into YOUR default Contacts folder
  The exchange location is a SharePoint document library (-SharePointSite: the tool reads/writes it directly, nothing to sync)
  or any shared folder (-ExchangeDir), for example a OneDrive-synced library
  (see docs\LOCAL.md). You sign in as yourself; you never need any permission on their mailbox.

  DEFAULT IS A DRY RUN: shows what it would do, changes nothing, publishes nothing.
  Real changes need BOTH  -Live  here AND  "dryRun": false  in <DataDir>\control.json. A live run first shows the changes and asks Y/N.
  -Auto is for the scheduled task: nobody is asked, only small everyday changes are made, anything else waits for a person.
  Off switch: "enabled": false in <DataDir>\control.json.

.EXAMPLE
  .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm          # dry run
  .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm -Live    # real
  .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm -Reconcile
#>
[CmdletBinding()]
param(
  [string]$Me,                                   # your address: must be the account you sign in with (or set "me" in config.json)
  [string[]]$Peer,                               # your colleagues' addresses, separated by commas (or "peer" / "peers" in config.json)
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
  [switch]$Auto,                                 # run without a person: strict limits, never asks, deletes by the colleague wait for an OK
  [switch]$SendOnly,                             # used by the window after a save: publish my shared contacts, bring nothing in, delete nothing
  [switch]$DeletesOnly,                          # used by the window: carry out the decisions about deletes, nothing else
  [int]$Attempt = 1, [int]$RetrySeconds = 120,   # automatic runs try again by themselves when the connection failed: after 2 and 8 minutes
  [switch]$Quiet,                                # used by the window: no Windows notification, the window tells the person itself
  [string]$ApprovedHash,                         # used by the window: carry out exactly the preview with this fingerprint, or nothing
  [int]$MaxWrites = 50,                          # only for unattended runs: a person who says Y has seen the list
  [int]$MaxDeletes = 10,
  [int]$RetentionDays = 90,                      # backups, logs and history older than this are removed
  [string]$Tenant = 'organizations',
  [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
)
$ErrorActionPreference = 'Stop'; $given = $PSBoundParameters; $clock = [Diagnostics.Stopwatch]::StartNew(); $store = $null
$kind = if ($DeletesOnly) { 'deletes' } elseif ($SendOnly) { 'send' } elseif ($Auto) { if ($Quiet) { 'live' } else { 'auto' } } elseif ($Quiet) { 'look' } elseif ($Live) { 'sync' } else { 'check' }
# Any failure ends in one plain sentence instead of a PowerShell stack trace. Exit codes: 0 done, 1 failed, 3 sign-in needed.
trap {
  $msg = [string]$_.Exception.Message; $code = if ($msg -like 'SIGN-IN-NEEDED*') { 3 } else { 1 }
  $where = "line $($_.InvocationInfo.ScriptLineNumber) of $(Split-Path -Leaf ([string]$_.InvocationInfo.ScriptName))"
  Write-Host ''; Write-Host "ERROR: $msg" -ForegroundColor Red
  try {
    Import-Module (Join-Path $PSScriptRoot 'src\Health.psm1')
    if ($DataDir -and (Test-Path -LiteralPath $DataDir)) {
      Add-CappedLine (Join-Path $DataDir 'errors.log') "$((Get-Date).ToString('s'))  $kind  $msg  ($where)"
      if (-not $store) { Import-Module (Join-Path $PSScriptRoot 'src\Store.psm1'); $store = New-FileStore $DataDir }
      Write-Activity $store @{ kind = $kind; status = 'failed'; error = $msg; ms = [int]$clock.ElapsedMilliseconds; attempt = $(if ($Attempt -gt 1) { $Attempt } else { $null }) }
    }
  } catch {}
  if ($Auto -and -not $Quiet) {
    if ($Attempt -lt 3 -and (Get-FailureKind $msg) -in 'offline', 'busy') {
      $wait = $RetrySeconds * $Attempt * $Attempt * $Attempt; Write-Host "Trying again in $wait seconds."; Start-Sleep -Seconds $wait; $again = @()
      foreach ($k in $given.Keys) { if ($k -eq 'Attempt') { continue }; $v = $given[$k]; if ($v -is [switch]) { if ($v) { $again += "-$k" } } elseif ("$v" -ne '') { $again += "-$k"; $again += "$v" } }
      & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath @again -Attempt ($Attempt + 1); exit $LASTEXITCODE
    }
    try { Import-Module (Join-Path $PSScriptRoot 'src\Notify.psm1'); $h = Get-Health $store; $nt = Get-Notice $h (Get-Issues $h $(if (@($Peer).Count -gt 1) { 'Your group' } else { 'Your colleague' }) '' $null) @(); if ($nt) { Write-Host "NOTICE: $($nt.title)"; Show-SyncNotice $DataDir $nt.title $nt.text $nt.key $nt.hours } } catch {}
  }
  exit $code
}
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
# (Defaults are set here, not in param(): on Windows PowerShell 5.1 $PSScriptRoot is empty in param defaults under -File.)
if (-not $Config) { $Config = Join-Path $PSScriptRoot 'config.json'; $old = Join-Path $PSScriptRoot '..\config.json'; if (-not (Test-Path $Config) -and (Test-Path $old)) { $Config = $old } }   # settings file from before the app\ folder existed
# Optional config.json: any setting not given on the command line is read from it. The command line always wins.
if (Test-Path -LiteralPath $Config) {
  $cfg = Get-Content -LiteralPath $Config -Raw | ConvertFrom-Json
  $map = @{ me = 'Me'; peer = 'Peer'; peers = 'Peer'; sharePointSite = 'SharePointSite'; library = 'Library'; folder = 'Folder'; exchangeDir = 'ExchangeDir'
            dataDir = 'DataDir'; tenant = 'Tenant'; clientId = 'ClientId'; maxWrites = 'MaxWrites'; maxDeletes = 'MaxDeletes'; retentionDays = 'RetentionDays'; sitesSelected = 'SitesSelected' }
  foreach ($prop in $cfg.PSObject.Properties) {
    if ($prop.Name -like '_*') { continue }
    if (-not $map.ContainsKey($prop.Name)) { throw "config.json: unknown setting '$($prop.Name)'. Allowed: $($map.Keys -join ', ')" }
    $pn = $map[$prop.Name]
    if ($PSBoundParameters.ContainsKey($pn)) { continue }; if ($pn -eq 'Peer') { $Peer = @(@($Peer) + @($prop.Value) | Where-Object { $_ }); continue }
    if ($pn -eq 'SitesSelected') { $SitesSelected = [bool]$prop.Value } elseif ($pn -in 'MaxWrites', 'MaxDeletes', 'RetentionDays') { Set-Variable -Name $pn -Value ([int]$prop.Value) } else { Set-Variable -Name $pn -Value ([string]$prop.Value) }
  }
}
if (-not $DataDir) { $DataDir = Join-Path $PSScriptRoot 'data'; $oldData = Join-Path $PSScriptRoot '..\data'; if (-not (Test-Path $DataDir) -and (Test-Path $oldData)) { $DataDir = $oldData } }; $DataDir = [IO.Path]::GetFullPath($DataDir)   # data folder from before the app\ folder existed
Import-Module (Join-Path $PSScriptRoot 'src\Store.psm1') -Force; $Peer = @(Get-Peers @{ peers = $Peer }); $many = $Peer.Count -gt 1; $Others = if ($many) { 'Your group' } else { 'Your colleague' }
if ($Me -and $Peer -contains $Me) { throw 'Your address and your colleague''s address are the same. Check config.json.' }
if (-not $Me -or -not $Peer.Count) { throw 'Say who you are and who your colleague is: -Me and -Peer, or "me" and "peer" ("peers" for several) in config.json.' }
foreach ($m in 'ContactMerge', 'Store', 'DeviceAuth', 'GraphClient', 'SharePointStore', 'SyncEngine', 'PeerEngine', 'Notify', 'Health') { Import-Module (Join-Path $PSScriptRoot "src\$m.psm1") -Force }

$store = New-FileStore $DataDir
if ($SharePointSite -and $ExchangeDir) { throw 'Use either -SharePointSite or -ExchangeDir, not both.' }
if (-not $SharePointSite -and -not $ExchangeDir) { throw 'Say where to exchange files: -SharePointSite <site url> (recommended) or -ExchangeDir <folder>.' }
$damaged = Repair-JsonFile $store 'control.json'; if ($damaged) { Write-Host 'The file control.json was damaged. It was put aside; syncing by itself is off until you do one sync by hand.' -ForegroundColor Yellow }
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

if ($SignOut) { Disconnect-Delegated (Join-Path $DataDir 'auth.cache'); Import-Module (Join-Path $PSScriptRoot 'src\Cache.psm1'); Clear-ContactCache $DataDir; Write-Host 'Saved sign-in removed. You will be asked to sign in next time.' -ForegroundColor Green; return }

$scope = 'https://graph.microsoft.com/Contacts.ReadWrite offline_access'
if ($SharePointSite) {
  if ($SitesSelected) {
    if ($ClientId -eq '14d82eec-204b-4c2f-b7e8-296a70dab67e') { throw '-SitesSelected needs your own app registration: pass its -ClientId (see docs\LOCAL.md, "Narrow access").' }
    $scope = 'https://graph.microsoft.com/Contacts.ReadWrite https://graph.microsoft.com/Sites.Selected offline_access'
  } else { $scope = 'https://graph.microsoft.com/Contacts.ReadWrite https://graph.microsoft.com/Files.ReadWrite.All offline_access' }
}
Write-Host ('=== contact-sync: ' + $(if ($Live) { 'LIVE RUN (will change your mailbox if control.json allows)' } else { 'DRY RUN (changes nothing)' }) + ' ===') -ForegroundColor White
$who = Connect-Delegated -Tenant $Tenant -ClientId $ClientId -Scope $scope -CachePath (Join-Path $DataDir 'auth.cache') -NoPrompt:($Auto -or $SendOnly -or $Quiet)
if ($who.Upn -ne $Me -and $who.Mail -ne $Me) { throw "You signed in as $($who.Upn) but -Me is $Me. Sign in as yourself." }
$client = New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $Me -CachePath (Join-Path $DataDir 'contacts.cache')   # single mailbox: yours. The colleague's mailbox is not reachable from here.
$exchange = if ($SharePointSite) { New-SharePointStore -SiteUrl $SharePointSite -Library $Library -Folder $Folder -Token { Get-DelegatedAccessToken } } else { New-FileStore $ExchangeDir }

if ($Reconcile) {
  $rep = Get-PeerReconciliation -Client $client -Exchange $exchange -Peer $Peer -Store $store
  $rep | ConvertTo-Json -Depth 6
  if ($rep.pass) { Write-Host 'RECONCILIATION PASSED' -ForegroundColor Green } else { Write-Host 'RECONCILIATION: differences found (see above). If the others have not run the sync since your last change, that is normal.' -ForegroundColor Yellow }
  return
}

Write-Host ">> Connected. Starting the sync for $Me..." -ForegroundColor Cyan
$extra = @{}
if ($Auto) { $extra.Auto = $true; $MaxWrites = [Math]::Min($MaxWrites, 20) }
elseif ($DeletesOnly) { $extra.DeletesOnly = $true }
elseif ($SendOnly) { $extra.SendOnly = $true }
elseif ($ApprovedHash) { $extra.ApprovedHash = $ApprovedHash }
elseif ($Live) {
  $extra.Approve = { param($p)
    Write-Host ''; Write-Host 'THESE CHANGES WILL BE MADE:' -ForegroundColor White
    foreach ($l in $p.Lines) { Write-Host "$l" -ForegroundColor $(if ("$l" -match 'WOULD DELETE|^  DELETE') { 'Red' } else { 'Gray' }) }
    if ($p.Deletes) { Write-Host "  $($p.Deletes) of them DELETE a contact." -ForegroundColor Red }
    (Read-Host 'Go ahead? Type Y for yes, anything else for no').Trim() -in 'Y', 'YES' }
}
$result = Invoke-PeerSync -Client $client -Store $store -Exchange $exchange -Me $Me -Peer $Peer -Live:$Live -MaxWrites $MaxWrites -MaxDeletes $MaxDeletes -RetentionDays $RetentionDays -StartedBy $(switch ($kind) { 'auto' { 'the automatic sync' } 'live' { 'the open window by itself' } 'send' { 'a save in the window' } 'look' { 'the open window by itself' } 'deletes' { 'your decisions about deletes' } default { 'you' } }) @extra
& $store.PutText 'last-run.json' ($result | ConvertTo-Json -Depth 6)   # technical details, for troubleshooting
Write-Host ''
switch ($result.Status) {
  'disabled'                { Write-Host 'Sync is switched OFF in control.json.' -ForegroundColor Yellow }
  'locked'                  { Write-Host "Another run is active (or died recently). If you are sure, delete $DataDir\run.lock." -ForegroundColor Yellow }
  'aborted-write-cap'       { Write-Host "Stopped: more than $MaxWrites changes or $MaxDeletes deletes. Nothing was changed." -ForegroundColor Yellow }
  'needs-approval'          { Write-Host 'Too many changes for an automatic sync. Nothing was changed. Open Contact Sync and look at the list.' -ForegroundColor Yellow }
  'cancelled'               { Write-Host 'Cancelled. Nothing was changed.' -ForegroundColor Yellow }
  'plan-changed'            { Write-Host 'Something changed since you looked at the list, so nothing was done. Look at the new list first.' -ForegroundColor Yellow }
  { $result.Partial }       { Write-Host "Only partly done: the file of $($result.Bad -join ', ') could not be used (see the log). Everybody else was synced." -ForegroundColor Yellow; break }
  'peer-snapshot-invalid'   { Write-Host "Your colleague's file looked incomplete or damaged. Nothing was imported or deleted. Try again in a few minutes." -ForegroundColor Yellow }
  'peer-snapshot-newer'     { Write-Host "Your colleague has a newer version of this tool. Update this PC too; until then nothing is imported." -ForegroundColor Yellow }
  'peer-snapshot-outdated'  { Write-Host "Your colleague still has an older version of this tool. Update that PC too; until then nothing is imported." -ForegroundColor Yellow }
  'peer-snapshot-old'       { Write-Host "Your colleague's file is older than the one you last received, so it was not used. Ask them to sync once; that repairs it." -ForegroundColor Yellow }
  'errors'                  { Write-Host "Some contacts failed; see the newest file in $DataDir\audit\." -ForegroundColor Red }
}
if ($result.Mode -eq 'dry-run') { Write-Host "DRY RUN: nothing was changed or published. Report: $DataDir\reports\dry-run-latest.json" -ForegroundColor Green }
if ($result.Published) { Write-Host "Published your shared contacts for $(if ($many) { 'your group' } else { 'your colleague' })." -ForegroundColor Green }

# ---- plain-English summary
Write-Host ''
Write-Host '  ------------------------------------------------------------' -ForegroundColor Cyan
if ($result.Mode -eq 'dry-run' -and $result.Status -notin 'disabled', 'locked') { Write-Host '   TEST RUN FINISHED. Nothing in Outlook or SharePoint was changed.' -ForegroundColor Green }
elseif ($result.Status -eq 'ok') { Write-Host "   SYNC FINISHED. $($result.Writes) change(s) made to your contacts." -ForegroundColor Green }
elseif ($result.Status -eq 'errors') { Write-Host "   FINISHED WITH PROBLEMS. $($result.Writes) change(s) made; some contacts could not be updated (see FAILED above). They are tried again next time." -ForegroundColor Yellow }
elseif ($result.Partial) { Write-Host "   PARTLY DONE. $($result.Writes) change(s) made; nothing was received from $($result.Bad -join ', ')." -ForegroundColor Yellow }
elseif ($result.Status -like 'peer-snapshot-*') { Write-Host '   ONLY HALF DONE: your contacts were sent, but nothing was received.' -ForegroundColor Yellow }
else { Write-Host '   NOT SYNCED. Nothing was changed.' -ForegroundColor Yellow }
$todo = @()
if ($result.Conflicts) { $todo += "$($result.Conflicts) field(s) edited by more than one person" }
if ($result.Review)    { $todo += "$($result.Review) possible duplicate(s)" }
if ($result.Missing)   { $todo += "$($result.Missing) contact(s) missing from your Outlook" }
if ($result.Held)      { $todo += "$($result.Held) delete(s) by $(if ($many) { 'your group' } else { 'your colleague' }) waiting for your decision" }
if ($todo.Count) { Write-Host "   NEEDS YOU: $($todo -join ', '). Open Contact Sync to decide." -ForegroundColor Yellow }
Write-Host "   Full readable log of this run: $DataDir\logs\latest.txt"
Write-Host '  ------------------------------------------------------------' -ForegroundColor Cyan
Write-Activity $store @{ kind = $kind; status = $result.Status; run = $result.RunId; ms = [int]$clock.ElapsedMilliseconds; in = $result.In; out = $result.Out; failed = $result.Failed; repaired = $(if ($damaged) { 'control.json' } else { $result.Repaired })
  todo = ($result.Conflicts + $result.Review + $result.Missing + $result.Held); attempt = $(if ($Attempt -gt 1) { $Attempt } else { $null }) }
if ($result.Mode -eq 'live' -and $result.Uploaded -and -not $result.NotSent) { [IO.File]::Delete((Join-Path $DataDir 'unsent.txt')) }      # the window's reminder that a save still has to be sent
if ($Auto -and -not $Quiet) {
  if ($result.Status -eq 'needs-approval') { $todo = @('more changes than usual are waiting') + $todo }
  $h = Get-Health $store; $nt = Get-Notice $h (Get-Issues $h $Others $result.PeerLast $null -Silent $(if ($many) { $result.PeerLastWho }) -Bad $(if ($many) { $result.Bad -join ', ' })) $todo
  if (-not $h.fails -and -not $h.failed -and -not $todo.Count) { Clear-SyncNotice $DataDir }
  if ($nt) { Write-Host "NOTICE: $($nt.title)"; Show-SyncNotice $DataDir $nt.title $nt.text $nt.key $nt.hours }
}
exit 0
