<#
.SYNOPSIS
  Test restoring from a backup against ONE real mailbox. Makes a few contacts named ZZ-Auto, backs them up, spoils them, restores them and compares.
.DESCRIPTION
  Only its own test contacts are looked at, changed or removed (they end up in Deleted Items). They are not tagged Shared, so a sync never picks them up.
  The backup it restores from lives in a temporary folder that is removed afterwards. No sign-in is saved.
.EXAMPLE
  .\tools\Test-LiveRestore.ps1 -Personal      # an Outlook.com / Hotmail account; leave -Personal out for a work account
#>
param([switch]$Personal, $Client, [string]$Result)      # $Client: the tests run it against a pretend mailbox
$ErrorActionPreference = 'Stop'
$app = Split-Path -Parent $PSScriptRoot
foreach ($mod in 'ContactMerge', 'Store', 'DeviceAuth', 'GraphClient', 'PeerEngine', 'Restore') { Import-Module (Join-Path $app "src\$mod.psm1") -Force }
. (Join-Path $PSScriptRoot 'Restore-Core.ps1')
if (-not $Result) { $Result = Join-Path ([IO.Path]::GetTempPath()) 'contact-sync-restore-test.txt' }
[IO.File]::WriteAllText($Result, '')
function Say($line) { Write-Host $line; Add-Content -LiteralPath $Result -Value $line }
function Check($ok, $what, $got = '') { Say "$(if ($ok) { 'PASS' } else { 'FAIL' })  $what$(if (-not $ok -and $got) { "  (got: $got)" })" }

$dir = Join-Path ([IO.Path]::GetTempPath()) ('restore-test-' + [guid]::NewGuid().ToString('n'))
$tag = [guid]::NewGuid().ToString('N').Substring(0, 6); $global:RealBox = $null; $global:Prefix = "ZZ-Auto restore $tag "
try {
  if (-not $Client) {
    $how = @{}; if ($Personal) { $how = @{ Tenant = 'consumers'; Scope = 'https://graph.microsoft.com/User.Read https://graph.microsoft.com/Contacts.ReadWrite offline_access' } }
    $who = Connect-Delegated @how
    $Client = New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $who.Upn
  }
  $global:RealBox = $Client
  # the restore only ever gets to see the test contacts, so nothing else can be touched by it
  $ours = @{
    ListAll = { param($s) $all = & $global:RealBox.ListAll 'A'; , @($all | Where-Object { ([string]$_['displayName']).StartsWith($global:Prefix) }) }
    Create = { param($s, $c, $sid) if (-not ([string]$c['displayName']).StartsWith($global:Prefix)) { throw 'Refusing: not a test contact.' }; & $global:RealBox.Create 'A' $c $sid }
    Patch = { param($s, $id, $c, $f, $e, $d) $now = & $global:RealBox.Get 'A' $id; if (-not ([string]$now['displayName']).StartsWith($global:Prefix)) { throw 'Refusing: not a test contact.' }; & $global:RealBox.Patch 'A' $id $c $f $e $d }
  }
  $address = '{"street":"1 Quay Road","city":"Leeds","state":"West Yorkshire","postalCode":"LS1 1AA","countryOrRegion":"UK"}'
  $full = @{ displayName = "$($global:Prefix)Full"; givenName = 'Ren' + [char]0xE9 + 'e'; middleName = 'Q'; surname = 'Test'; nickName = 'Ren'; title = 'Dr'; generation = 'Jr'; companyName = 'Quay & Co'; jobTitle = 'Judge'; department = 'Tax'; officeLocation = 'Room 4'; profession = 'Law'; manager = 'Sam Hill'; assistantName = 'Kim Lee'; spouseName = 'Pat'
    mobilePhone = '+1 (403) 555-0100'; businessHomePage = 'https://quay.example'; personalNotes = "Line one`r`nLine two"; birthday = '1980-02-03'; emailAddresses = @("full-$tag@example.com", "second-$tag@example.com"); businessPhones = @('(403) 555-0101', '(403) 555-0102'); homePhones = @('403-555-0103'); categories = @('Golf'); businessAddress = $address; homeAddress = $address; _from = 'pat@example.com' }
  $plain = @{ displayName = "$($global:Prefix)Plain"; jobTitle = 'Clerk'; emailAddresses = @("plain-$tag@example.com"); mobilePhone = '403-555-0104' }
  $a = & $ours.Create 'A' $full $null; [void](& $ours.Create 'A' $plain "livetest-$tag")
  $start = @(& $ours.ListAll 'A' | ForEach-Object { $_ }); Check ($start.Count -eq 2) 'two test contacts are in the mailbox' $start.Count
  $was = @{}; foreach ($c in $start) { $was[[string]$c['displayName']] = $c }

  $store = New-FileStore $dir; [void](New-Item -ItemType Directory -Force (Join-Path $dir 'backups'))
  $backup = Join-Path $dir 'backups\20000101-000000.json'
  [IO.File]::WriteAllText($backup, (ConvertTo-Json -Depth 20 -InputObject @($start | ForEach-Object { $_['_raw'] })))
  Set-StoreJson $store 'state.json' @{ pairs = @{}; published = @{ sids = @("livetest-$tag") } }      # as if the plain one were still shared

  # spoil: change the full one, lose the plain one
  $f = $was["$($global:Prefix)Full"]
  [void](& $ours.Patch 'A' $f['_id'] @{ jobTitle = 'Wrong'; mobilePhone = ''; personalNotes = 'gone'; birthday = ''; emailAddresses = @("wrong-$tag@example.com"); businessPhones = @(); businessAddress = '' } @('jobTitle', 'mobilePhone', 'personalNotes', 'birthday', 'emailAddresses', 'businessPhones', 'businessAddress') $f['_etag'] $null)
  & $global:RealBox.Delete 'A' $was["$($global:Prefix)Plain"]['_id']

  Invoke-RestoreRun -Client $ours -Store $store -File (Get-Item $backup) -Files @(Get-Item $backup) -List 6>$null
  $listed = @((Get-StoreJson $store 'reports/restore.json').items)
  Check (@($listed | Where-Object { $_.kind -eq 'missing' }).Count -eq 1 -and @($listed | Where-Object { $_.kind -eq 'changed' }).Count -eq 1) 'the list shows one missing and one changed' (($listed | ForEach-Object { "$($_.kind): $($_.fields -join ',')" }) -join ' / ')
  $keys = Join-Path $dir 'keys.txt'; [IO.File]::WriteAllLines($keys, [string[]]@($listed | ForEach-Object { $_.key }))
  Invoke-RestoreRun -Client $ours -Store $store -File (Get-Item $backup) -Files @(Get-Item $backup) -ApplyFile $keys

  $after = @(& $ours.ListAll 'A' | ForEach-Object { $_ }); Check ($after.Count -eq 2) 'both are there again, once each' $after.Count
  foreach ($c in $after) {
    $name = [string]$c['displayName']; $short = $name.Substring($global:Prefix.Length); if (-not $was[$name]) { continue }
    $bad = @(Get-ChangedFields $was[$name] $c | Where-Object { $_ -ne 'fileAs' })
    Check (-not $bad.Count) "$short is as it was, field by field" ($bad -join ', ')
  }
  $back = @($after | Where-Object { $_['displayName'] -eq "$($global:Prefix)Plain" })[0]
  Check ($back -and $back['_syncId'] -eq "livetest-$tag") 'the one that was still shared got its link back' $(if ($back) { $back['_syncId'] })
  Invoke-RestoreRun -Client $ours -Store $store -File (Get-Item $backup) -Files @(Get-Item $backup) -List 6>$null
  $left = @((Get-StoreJson $store 'reports/restore.json').items | Where-Object { $_ }); Check (-not $left.Count) 'nothing is left to restore' (($left | ForEach-Object { "$($_.kind): $($_.fields -join ',')" }) -join ' / ')
}
catch { Say "ERROR  $($_.Exception.Message)" }
finally {
  if ($global:RealBox) {
    try {
      $n = 0; $all = & $global:RealBox.ListAll 'A'
      foreach ($c in @($all | Where-Object { ([string]$_['displayName']).StartsWith($global:Prefix) })) { try { & $global:RealBox.Delete 'A' $c['_id']; $n++ } catch { Say "ERROR  could not remove '$($c['displayName'])': $($_.Exception.Message)" } }
      Say "finished, $n test contacts removed (they are in Deleted Items)"
    }
    catch { Say "ERROR  test contacts named '$($global:Prefix)...' could not be removed: $($_.Exception.Message)" }
  }
  if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
}
