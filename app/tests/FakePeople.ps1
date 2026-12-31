# Stand-in for Manage-Contacts.ps1 in the window test: the real rules, with the pretend Outlook in <DataDir>\mailbox.json.
param([string]$Config, [string]$DataDir, [switch]$List, [string]$ChangeFile, [switch]$Quiet)
$ErrorActionPreference = 'Stop'; $Seed = 1
trap { Write-Host "ERROR: $($_.Exception.Message)"; exit 1 }
if ($List -and (Test-Path (Join-Path $DataDir 'slow.txt'))) { Start-Sleep 4 }      # a slow connection
. (Join-Path $PSScriptRoot 'PeerHarness.ps1'); Import-Module (Join-Path $PSScriptRoot '..\src\Contacts.psm1') -Force
$cl = New-Person 'b'; $box = Join-Path $DataDir 'mailbox.json'; $global:M['b'].items = ConvertTo-Hashtable ([IO.File]::ReadAllText($box) | ConvertFrom-Json); $global:M['b'].ver = Get-Random -Minimum 1000000 -Maximum 1900000; $global:M['b'].seq = $global:M['b'].ver
Invoke-ContactsRun -Client $cl -Store (New-FileStore $DataDir) -List:$List -ChangeFile $ChangeFile -Me 'b@f.com'
if ($ChangeFile) { [IO.File]::WriteAllText($box, ($global:M['b'].items | ConvertTo-Json -Depth 8)) }; exit 0
