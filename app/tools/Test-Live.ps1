<#
.SYNOPSIS
  Automatic end-to-end test against two REAL mailboxes, from one PC: sharing, edits, conflicts, deletes and duplicates.

.DESCRIPTION
  You sign in as both people (each in turn, once; the sign-ins are saved). The script then makes its own throw-away contacts, changes them, syncs
  with the real engine and checks what is in the two mailboxes afterwards.

  Safety:
    * The sync engine is given a view of each mailbox that holds ONLY contacts whose name starts with "ZZ-Auto". It cannot see, change or publish any other.
    * The files are exchanged in a folder of their own (ContactSync-LiveTest\<run>), never in the one your real sync uses.
    * It keeps its own data folder (app\data\livetest), and removes its test contacts at the end (they go to Deleted Items).
  Turn "Sync automatically" OFF for both people on every PC first: a real sync running meanwhile would pick up the test contacts, which are tagged Shared.

  Start it with Test-Live.cmd (in the app folder). -A and -B default to "me" and the first colleague in config.json.
#>
param(
  [string]$A, [string]$B, [string]$Config, [string]$SharePointSite, [switch]$SitesSelected, [string]$Folder = 'ContactSync-LiveTest',
  [string]$Tenant = 'organizations', [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
)
$ErrorActionPreference = 'Stop'
$src = Join-Path (Split-Path -Parent $PSScriptRoot) 'src'
foreach ($mod in 'ContactMerge', 'Store', 'PeerEngine') { Import-Module (Join-Path $src "$mod.psm1") -Force }

$global:LiveTest = $null
$Prefix = 'ZZ-Auto'

function Test-Ours($Contact) { $Contact -and ([string]$Contact['displayName']).StartsWith('ZZ-Auto', [StringComparison]::Ordinal) }
function Assert-OurId([string]$Who, $Id) { if (-not $global:LiveTest.ids[$Who].ContainsKey([string]$Id)) { throw "Refusing to touch a contact that is not a test contact ($Who)." } }

# Each person's view of their own mailbox. Built from text (not closures), so the blocks can still call module functions.
$script:ClientTemplate = @'
@{
  ListAll = { param($s) & $global:LiveTest.use '@W@'; $all = & $global:LiveTest.real.ListAll '@S@'; $ours = @($all | Where-Object { Test-Ours $_ }); foreach ($c in $ours) { $global:LiveTest.ids['@W@'][[string]$c['_id']] = 1 }; , $ours }
  Get     = { param($s, $id) & $global:LiveTest.use '@W@'; $c = & $global:LiveTest.real.Get '@S@' $id; if (Test-Ours $c) { $global:LiveTest.ids['@W@'][[string]$c['_id']] = 1; $c } else { $null } }
  Create  = { param($s, $c, $sid) if (-not (Test-Ours $c)) { throw 'Refusing to create a contact that is not a test contact.' }
              & $global:LiveTest.use '@W@'; $n = & $global:LiveTest.real.Create '@S@' $c $sid; $global:LiveTest.ids['@W@'][[string]$n['_id']] = 1; $n }
  Patch   = { param($s, $id, $c, $fields, $etag, $desired) Assert-OurId '@W@' $id
              if (@($fields) -contains 'displayName' -and -not (Test-Ours $c)) { throw 'Refusing to rename a test contact to a real-looking name.' }
              & $global:LiveTest.use '@W@'; & $global:LiveTest.real.Patch '@S@' $id $c $fields $etag $desired }
  Delete  = { param($s, $id) Assert-OurId '@W@' $id; & $global:LiveTest.use '@W@'; & $global:LiveTest.real.Delete '@S@' $id }
}
'@
# The exchange folder as one person: the same files, read and written with that person's sign-in.
$script:ExchangeTemplate = @'
@{
  GetText = { param($n) & $global:LiveTest.use '@W@'; & $global:LiveTest.exchange.GetText $n }
  PutText = { param($n, $t) & $global:LiveTest.use '@W@'; & $global:LiveTest.exchange.PutText $n $t }
  Lock    = { param($n, $staleMinutes) $true }
  Unlock  = { param($n) }
}
'@

# $Real: a client that knows the mailboxes as sides 'A' and 'B'. $Use: switches to a person's sign-in ('a' or 'b').
function Initialize-LiveTest($Real, $Exchange, [string]$AddressA, [string]$AddressB, [string]$Dir, [scriptblock]$Use) {
  $global:LiveTest = @{ real = $Real; exchange = $Exchange; use = $Use; ids = @{ a = @{}; b = @{} }; addr = @{ a = $AddressA; b = $AddressB }; c = @{}; x = @{}; s = @{}
                        pass = 0; fail = 0; report = New-Object System.Collections.ArrayList; run = [guid]::NewGuid().ToString('n').Substring(0, 6); n = 0 }
  foreach ($w in 'a', 'b') {
    $side = $w.ToUpper()
    $global:LiveTest.c[$w] = [scriptblock]::Create($script:ClientTemplate.Replace('@W@', $w).Replace('@S@', $side)).Invoke()[0]
    $global:LiveTest.x[$w] = [scriptblock]::Create($script:ExchangeTemplate.Replace('@W@', $w)).Invoke()[0]
    $global:LiveTest.s[$w] = New-FileStore (Join-Path $Dir "data-$w"); Set-StoreJson $global:LiveTest.s[$w] 'control.json' @{ enabled = $true; dryRun = $false }
  }
}

# ---------------------------------------------------------------- what the scenarios are written with
function Say-Result([bool]$Ok, [string]$Name, $Detail = '') {
  if ($Ok) { $global:LiveTest.pass++; $line = "   PASS  $Name" } else { $global:LiveTest.fail++; $line = "   FAIL  $Name $Detail" }
  [void]$global:LiveTest.report.Add($line); Write-Host $line -ForegroundColor $(if ($Ok) { 'Green' } else { 'Red' })
}
function Invoke-Sync([string]$Who) {
  $other = if ($Who -eq 'a') { 'b' } else { 'a' }
  $r = @(Invoke-PeerSync -Client $global:LiveTest.c[$Who] -Store $global:LiveTest.s[$Who] -Exchange $global:LiveTest.x[$Who] -Me $global:LiveTest.addr[$Who] -Peer $global:LiveTest.addr[$other] -Live -MaxWrites 200 -MaxDeletes 100 6>$null)[-1]
  if ($r.Status -ne 'ok') { throw "The sync for $($global:LiveTest.addr[$Who]) ended with status '$($r.Status)'. Its log is in $(Join-Path $global:LiveTest.s[$Who].Root 'logs')." }
}
function Sync-Both([int]$Rounds = 2) { for ($i = 0; $i -lt $Rounds; $i++) { Invoke-Sync 'a'; Invoke-Sync 'b' } }
# A new contact, different in name, email and phone from every other one, so no scenario can be mistaken for another's duplicate.
function New-Spec([string]$What, [bool]$Shared = $true) {
  $global:LiveTest.n++; $key = "$What-$($global:LiveTest.run)"
  @{ displayName = "ZZ-Auto $key"; givenName = 'ZZ-Auto'; surname = $key; companyName = 'Test Co'; jobTitle = 'Tester'
     emailAddresses = @("zz-auto-$($global:LiveTest.n)-$($global:LiveTest.run)@example.com"); categories = @(if ($Shared) { 'Shared' }) }
}
function Add-Contact([string]$Who, $Spec) { $n = & $global:LiveTest.c[$Who].Create 'A' $Spec ''; [string]$n['displayName'] }
function Get-Copies([string]$Who, [string]$Name) { $all = & $global:LiveTest.c[$Who].ListAll 'A'; @($all | Where-Object { $_['displayName'] -eq $Name }) }
function Get-Contact([string]$Who, [string]$Name) { @(Get-Copies $Who $Name)[0] }
function Set-Contact([string]$Who, [string]$Name, $Changes) { $c = Get-Contact $Who $Name; if (-not $c) { throw "$Name is not in the mailbox of $($global:LiveTest.addr[$Who])." }; [void](& $global:LiveTest.c[$Who].Patch 'A' $c['_id'] $Changes @($Changes.Keys) $c['_etag'] $null) }
function Add-Category([string]$Who, [string]$Name, [string]$Category) { Set-Contact $Who $Name @{ categories = @(@((Get-Contact $Who $Name)['categories']) + $Category | Where-Object { $_ }) } }
function Remove-Contact([string]$Who, [string]$Name) { $c = Get-Contact $Who $Name; & $global:LiveTest.c[$Who].Delete 'A' $c['_id'] }
function Get-Attention([string]$Who, [string]$Kind, [string]$Name) {
  $v = Get-StoreJson $global:LiveTest.s[$Who] 'reports/preview.json'
  @($v['attention'][$Kind] | Where-Object { $_ -and ($_['name'] -eq $Name -or ($_['theirs'] -and $_['theirs']['name'] -eq $Name)) })
}
function Set-Answer([string]$Who, [string]$Key, [string]$Value) { Set-PeerDecision $global:LiveTest.s[$Who] $Key $Value }
function Test-Shared_($C) { $C -and @($C['categories']) -contains 'Shared' }
# A contact both people have, in step with each other
function New-Pair([string]$What, $Extra = @{}) { $s = New-Spec $What; foreach ($k in $Extra.Keys) { $s[$k] = $Extra[$k] }; $n = Add-Contact 'a' $s; Sync-Both; if (-not (Get-Contact 'b' $n)) { throw "$n did not arrive at B." }; $n }

# ---------------------------------------------------------------- the scenarios
$Scenarios = [ordered]@{
  'Sharing copies every field, and nothing else' = {
    $s = New-Spec 'share'
    $s += @{ middleName = 'Q'; department = 'Legal'; mobilePhone = '07700 900111'; businessPhones = @('020 7946 0001'); homePhones = @('020 7946 0002'); imAddresses = @('sip:zz@example.com'); birthday = '1980-02-29'
             businessHomePage = 'https://example.com'; personalNotes = "line one`nline two"; businessAddress = (@{ street = '1 High Street'; city = 'Leeds'; state = ''; postalCode = 'LS1 1AA'; countryOrRegion = 'UK' } | ConvertTo-Json -Compress) }
    $s['categories'] = @('Shared', 'Red category')
    $n = Add-Contact 'a' $s; $private = Add-Contact 'a' (New-Spec 'notshared' $false)
    Sync-Both
    $mine = Get-Contact 'a' $n; $theirs = Get-Contact 'b' $n
    Say-Result ([bool]$theirs) 'a shared contact arrives'
    if ($theirs) {
      $differ = @(foreach ($f in 'middleName', 'companyName', 'jobTitle', 'department', 'mobilePhone', 'birthday', 'businessHomePage', 'personalNotes', 'businessAddress', 'emailAddresses', 'businessPhones', 'homePhones', 'imAddresses') {
        if ((@($mine[$f]) -join '|') -cne (@($theirs[$f]) -join '|')) { $f } })
      Say-Result (-not $differ.Count) 'every field is the same in both mailboxes' ($differ -join ', ')
      Say-Result (@($theirs['categories']) -notcontains 'Red category') 'my other categories stay private'
    }
    Say-Result (-not (Get-Contact 'b' $private)) 'a contact without Shared stays private'
    $before = [string]$mine['_etag'] + [string]$theirs['_etag']; Sync-Both 1
    Say-Result (([string](Get-Contact 'a' $n)['_etag'] + [string](Get-Contact 'b' $n)['_etag']) -ceq $before) 'syncing again changes nothing'
  }
  'Edits travel both ways, and different fields are merged' = {
    $n = New-Pair 'merge'
    Set-Contact 'a' $n @{ jobTitle = 'From A' }; Sync-Both
    Say-Result ((Get-Contact 'b' $n)['jobTitle'] -ceq 'From A') 'an edit by A reaches B'
    Set-Contact 'b' $n @{ jobTitle = 'From B' }; Sync-Both
    Say-Result ((Get-Contact 'a' $n)['jobTitle'] -ceq 'From B') 'an edit by B reaches A'
    Set-Contact 'a' $n @{ companyName = 'New Company' }; Set-Contact 'b' $n @{ department = 'New Department' }; Sync-Both
    foreach ($w in 'a', 'b') { $c = Get-Contact $w $n; Say-Result ($c['companyName'] -ceq 'New Company' -and $c['department'] -ceq 'New Department') "both edits are kept at $($w.ToUpper())" }
  }
  'The same field edited by both is a conflict, settled by one person' = {
    foreach ($choice in 'mine', 'theirs') {
      $n = New-Pair "conflict-$choice"
      Set-Contact 'a' $n @{ jobTitle = 'Alpha' }; Set-Contact 'b' $n @{ jobTitle = 'Beta' }; Sync-Both
      Say-Result ((Get-Contact 'a' $n)['jobTitle'] -ceq 'Alpha' -and (Get-Contact 'b' $n)['jobTitle'] -ceq 'Beta') "[$choice] nobody is overwritten"
      $ca = @(Get-Attention 'a' 'conflicts' $n); $cb = @(Get-Attention 'b' 'conflicts' $n)
      Say-Result ($ca.Count -eq 1 -and $cb.Count -eq 1) "[$choice] both are told about it"
      if (-not $ca.Count) { continue }
      $pick = if ($choice -eq 'mine') { 'mine' } else { [string]@($ca[0]['options'])[0]['pick'] }
      Set-Answer 'a' "conflict:$($ca[0]['sid']):jobTitle" $pick; Sync-Both 3
      $want = if ($choice -eq 'mine') { 'Alpha' } else { 'Beta' }
      Say-Result ((Get-Contact 'a' $n)['jobTitle'] -ceq $want -and (Get-Contact 'b' $n)['jobTitle'] -ceq $want) "[$choice] A's answer settles it for both"
      Say-Result (-not @(Get-Attention 'a' 'conflicts' $n).Count -and -not @(Get-Attention 'b' 'conflicts' $n).Count) "[$choice] the conflict is closed"
    }
  }
  'A delete for both waits for the other person' = {
    foreach ($answer in 'approve', 'keep') {
      $n = New-Pair "delete-$answer"
      Add-Category 'a' $n 'Deleted'; Sync-Both
      Say-Result (-not (Get-Contact 'a' $n)) "[$answer] it leaves A's mailbox"
      Say-Result ([bool](Get-Contact 'b' $n)) "[$answer] B still has it until B decides"
      $d = @(Get-Attention 'b' 'deletes' $n); Say-Result ($d.Count -eq 1) "[$answer] B is asked"
      if (-not $d.Count) { continue }
      Set-Answer 'b' "delete:$($d[0]['sid'])" $answer; Sync-Both 3
      if ($answer -eq 'approve') { Say-Result (-not (Get-Contact 'a' $n) -and -not (Get-Contact 'b' $n)) '[approve] it is gone from both and does not come back' }
      else { Say-Result ([bool](Get-Contact 'b' $n) -and -not (Get-Contact 'a' $n)) '[keep] B keeps it, and it does not come back to A' }
    }
  }
  'An edit beats a delete' = {
    $n = New-Pair 'editwins'
    Add-Category 'a' $n 'Deleted'; Set-Contact 'b' $n @{ jobTitle = 'Edited' }; Sync-Both 3
    $x = Get-Contact 'a' $n; $y = Get-Contact 'b' $n
    Say-Result ($x -and $y -and $x['jobTitle'] -ceq 'Edited' -and $y['jobTitle'] -ceq 'Edited') 'the edited contact is kept by both'
  }
  'A contact that just disappears never deletes the other copy' = {
    foreach ($answer in 'restore', 'delete') {
      $n = New-Pair "vanish-$answer"
      Remove-Contact 'a' $n; Sync-Both
      Say-Result ([bool](Get-Contact 'b' $n)) "[$answer] B keeps the copy"
      $m = @(Get-Attention 'a' 'missing' $n); Say-Result ($m.Count -eq 1) "[$answer] A is asked what happened"
      if (-not $m.Count) { continue }
      Set-Answer 'a' "missing:$($m[0]['sid'])" $answer; Sync-Both
      if ($answer -eq 'restore') { Say-Result ([bool](Get-Contact 'a' $n)) '[restore] A has it again' }
      else { Say-Result ([bool](Get-Contact 'b' $n) -and @(Get-Attention 'b' 'deletes' $n).Count -eq 1) '[delete] B is asked about their copy' }
    }
  }
  'Unsharing leaves both copies' = {
    $n = New-Pair 'unshare'
    Set-Contact 'a' $n @{ categories = @() }; Sync-Both
    $x = Get-Contact 'a' $n; $y = Get-Contact 'b' $n
    Say-Result ($x -and $y) 'both keep the contact'
    Say-Result (-not (Test-Shared_ $x) -and -not (Test-Shared_ $y)) 'neither copy is tagged Shared any more'
    Set-Contact 'a' $n @{ jobTitle = 'Private now' }; Sync-Both
    Say-Result ((Get-Contact 'b' $n)['jobTitle'] -ceq 'Tester') 'later edits stay private'
  }
  'The same person added by both' = {
    $s = New-Spec 'twice'; $n = Add-Contact 'a' $s; [void](Add-Contact 'b' $s); Sync-Both
    Say-Result (@(Get-Copies 'a' $n).Count -eq 1 -and @(Get-Copies 'b' $n).Count -eq 1) 'both tagged Shared: linked, not duplicated'
    Set-Contact 'a' $n @{ jobTitle = 'Linked' }; Sync-Both
    Say-Result ((Get-Contact 'b' $n)['jobTitle'] -ceq 'Linked') 'and they are then kept in step'

    $s = New-Spec 'lookalike'; $n = Add-Contact 'a' $s; $u = New-Spec 'lookalike-other' $false; $u['emailAddresses'] = $s['emailAddresses']; $other = Add-Contact 'b' $u; Sync-Both
    $d = @(Get-Attention 'b' 'duplicates' $n)
    Say-Result ($d.Count -eq 1 -and -not (Get-Contact 'b' $n)) 'same email, other name, not tagged: B is asked, nothing is merged'
    if ($d.Count) {
      Set-Answer 'b' "dup:$($d[0]['sid'])" "same:$(@($d[0]['candidates'])[0]['id'])"; Sync-Both 3
      $mine = & $global:LiveTest.c['b'].ListAll 'A'; $same = @($mine | Where-Object { @($_['emailAddresses']) -contains $s['emailAddresses'][0] })
      Say-Result ($same.Count -eq 1) 'after "same person" B has exactly one' "found $($same.Count)"
    }
  }
}

function Invoke-LiveScenarios {
  foreach ($title in $Scenarios.Keys) {
    Write-Host ''; Write-Host "  $title" -ForegroundColor White; [void]$global:LiveTest.report.Add("`r`n  $title")
    try { & $Scenarios[$title] } catch { Say-Result $false 'the scenario stopped' $_.Exception.Message }
  }
}
# Takes out every test contact, also ones left by an earlier run that was broken off.
function Remove-LiveContacts {
  foreach ($w in 'a', 'b') {
    $l = & $global:LiveTest.c[$w].ListAll 'A'
    foreach ($c in @($l)) { try { & $global:LiveTest.c[$w].Delete 'A' $c['_id'] } catch { Write-Host "   Could not remove '$($c['displayName'])' from $($global:LiveTest.addr[$w]): $($_.Exception.Message)" -ForegroundColor Yellow } }
  }
}

# ---------------------------------------------------------------- main (skipped when this file is dot-sourced by the tests)
if ($MyInvocation.InvocationName -eq '.') { return }

try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
foreach ($mod in 'DeviceAuth', 'GraphClient', 'SharePointStore', 'Schedule') { Import-Module (Join-Path $src "$mod.psm1") -Force }
$app = Split-Path -Parent $PSScriptRoot
if (-not $Config) { $Config = Join-Path $app 'config.json'; $old = Join-Path $app '..\config.json'; if (-not (Test-Path $Config) -and (Test-Path $old)) { $Config = $old } }
if (Test-Path -LiteralPath $Config) {
  $cfg = ConvertTo-Hashtable (Get-Content -LiteralPath $Config -Raw | ConvertFrom-Json)
  if (-not $A) { $A = [string]$cfg['me'] }
  if (-not $B) { $B = [string]@(Get-Peers $cfg)[0] }
  if (-not $SharePointSite) { $SharePointSite = [string]$cfg['sharePointSite'] }
  if (-not $PSBoundParameters.ContainsKey('SitesSelected') -and $cfg['sitesSelected']) { $SitesSelected = $true }
  if (-not $PSBoundParameters.ContainsKey('Tenant') -and $cfg['tenant']) { $Tenant = [string]$cfg['tenant'] }
  if (-not $PSBoundParameters.ContainsKey('ClientId') -and $cfg['clientId']) { $ClientId = [string]$cfg['clientId'] }
}
if (-not $A -or -not $B -or $A -eq $B) { throw 'Say which two people: -A and -B (two different addresses), or "me" and "peers" in config.json.' }
if (-not $SharePointSite) { throw 'Say which SharePoint site: -SharePointSite, or "sharePointSite" in config.json.' }
if (Get-AutoSync) { throw 'Automatic sync is on for this PC. Switch it off in Contact Sync (bottom left), then run this again.' }

Write-Host "=== Live end-to-end test: $A and $B ===" -ForegroundColor White
Write-Host "It makes, changes and removes contacts named '$Prefix ...' in BOTH mailboxes. No other contact is touched."
Write-Host 'First switch "Sync automatically" OFF for both people on every PC, and do not sync until this has finished.' -ForegroundColor Yellow
if ((Read-Host 'Type YES to go on') -cne 'YES') { Write-Host 'Nothing done.'; return }

$root = Join-Path $app 'data\livetest'
$scope = 'https://graph.microsoft.com/Contacts.ReadWrite ' + $(if ($SitesSelected) { 'https://graph.microsoft.com/Sites.Selected' } else { 'https://graph.microsoft.com/Files.ReadWrite.All' }) + ' offline_access'
$sessions = @{}
foreach ($p in @(@('a', $A), @('b', $B))) {
  Write-Host ''; Write-Host "Sign in as $($p[1])   (if the browser offers another account, choose 'Use another account' or use a private window)" -ForegroundColor Cyan
  $who = Connect-Delegated -Tenant $Tenant -ClientId $ClientId -Scope $scope -CachePath (Join-Path $root "auth-$($p[0]).cache")
  if ($who.Upn -ne $p[1] -and $who.Mail -ne $p[1]) { Disconnect-Delegated (Join-Path $root "auth-$($p[0]).cache"); throw "You signed in as $($who.Upn), but $($p[1]) was wanted. Run it again." }
  $sessions[$p[0]] = Get-DelegatedSession
}
$global:LiveSessions = $sessions

$real = New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $A -MailboxB $B
$runDir = Join-Path $root (Get-Date -Format 'yyyyMMdd-HHmmss')
$runFolder = "$Folder/$(Split-Path -Leaf $runDir)"
$exchange = New-SharePointStore -SiteUrl $SharePointSite -Folder $runFolder -Token { Get-DelegatedAccessToken }
Initialize-LiveTest $real $exchange $A $B $runDir { param($w) Use-DelegatedSession $global:LiveSessions[$w] }
try {
  Remove-LiveContacts
  Invoke-LiveScenarios
}
finally {
  Write-Host ''; Write-Host 'Removing the test contacts...' -ForegroundColor Cyan
  Remove-LiveContacts
  $report = Join-Path $runDir 'result.txt'
  [IO.File]::WriteAllText($report, ((@($global:LiveTest.report) + "`r`n$($global:LiveTest.pass) passed, $($global:LiveTest.fail) failed") -join "`r`n"))
  Write-Host ''; Write-Host "$($global:LiveTest.pass) passed, $($global:LiveTest.fail) failed" -ForegroundColor $(if ($global:LiveTest.fail) { 'Red' } else { 'Green' })
  Write-Host "Result: $report"
  Write-Host "The sync logs are next to it. The test files on SharePoint are in '$runFolder': delete that folder when you are done."
}
if ($global:LiveTest.fail) { exit 1 }
