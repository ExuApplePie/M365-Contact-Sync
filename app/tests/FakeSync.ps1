# Stand-in for Sync-Contacts.ps1 in the window test: the real engine, with a pretend Outlook kept in <DataDir>\mailbox.json.
param([string]$Config, [string]$DataDir, [switch]$Live, [switch]$Auto, [switch]$SendOnly, [switch]$Quiet, [switch]$DeletesOnly, [string]$ApprovedHash)
$ErrorActionPreference = 'Stop'; $Seed = 1
. (Join-Path $PSScriptRoot 'PeerHarness.ps1')
Import-Module (Join-Path $PSScriptRoot '..\src\Health.psm1'); Import-Module (Join-Path $PSScriptRoot '..\src\Contacts.psm1'); $kind = if ($DeletesOnly) { 'deletes' } elseif ($SendOnly) { 'send' } elseif ($Auto) { 'live' } elseif ($Quiet) { 'look' } elseif ($Live) { 'sync' } else { 'check' }
if (Test-Path (Join-Path $DataDir 'fail.txt')) { Write-Activity (New-FileStore $DataDir) @{ kind = $kind; status = 'failed'; error = 'No connection to Microsoft 365.' }; Write-Host 'ERROR: No connection to Microsoft 365. Check the internet connection and try again.'; exit 1 }
if (Test-Path (Join-Path $DataDir 'signin.txt')) { Write-Host '   2. Type this code:   ABCD-1234'; Start-Sleep 3; Write-Host '[OK] Authentication successful'; Remove-Item (Join-Path $DataDir 'signin.txt') }
$cl = New-Person 'b'; $box = Join-Path $DataDir 'mailbox.json'
$j = ConvertTo-Hashtable ([IO.File]::ReadAllText($box) | ConvertFrom-Json); $global:M['b'].items = $j; $global:M['b'].ver = Get-Random -Minimum 1000 -Maximum 900000; $global:M['b'].seq = $global:M['b'].ver
if (Test-Path (Join-Path $DataDir 'refuse.txt')) { $cl.Create = { throw 'Outlook refused this contact.' } }      # a write that does not work
if (Test-Path (Join-Path $DataDir 'refusepatch.txt')) { $cl.Patch = { throw 'Outlook refused this change.' } }
$x = @{}; if ($DeletesOnly) { $x.DeletesOnly = $true } elseif ($SendOnly) { $x.SendOnly = $true } elseif ($Auto) { $x.Auto = $true; $x.MaxWrites = 20 } elseif ($ApprovedHash) { $x.ApprovedHash = $ApprovedHash }
$r = @(Invoke-PeerSync -Client $cl -Store (New-FileStore $DataDir) -Exchange (New-FileStore (Join-Path $DataDir '..\exchange')) -Me 'b@f.com' -Peer $(if (Test-Path (Join-Path $DataDir 'peers.txt')) { [IO.File]::ReadAllLines((Join-Path $DataDir 'peers.txt')) } else { 'a@f.com' }) -Live:$Live -OnList { param($l) Update-ContactList $DataDir 'b@f.com' $l } @x)[-1]; Set-StoreJson (New-FileStore $DataDir) 'last-run.json' $r; Write-Activity (New-FileStore $DataDir) @{ kind = $kind; status = $r.Status; run = $r.RunId; in = $r.In; out = $r.Out; failed = $r.Failed; todo = ($r.Conflicts + $r.Review + $r.Missing + $r.Held) }
[IO.File]::WriteAllText($box, ($global:M['b'].items | ConvertTo-Json -Depth 8)); exit 0
