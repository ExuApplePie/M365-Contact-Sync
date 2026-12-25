<#
.SYNOPSIS
  Automatic end-to-end test against two REAL mailboxes, on two PCs: sharing, edits, conflicts, deletes and duplicates.

.DESCRIPTION
  Each person runs it on their own PC, at the same time, with their own saved sign-in:
    one PC      Test-Live.cmd            runs the scenarios and shows the results
    other PC    Test-Live.cmd -Helper    does what the first one asks, in its own mailbox
  The two talk through files in the SharePoint folder ContactSync-LiveTest. Nobody signs in as anybody else.

  Safety:
    * Each PC only sees and changes contacts whose name starts with "ZZ-Auto". The helper enforces that itself, whatever it is asked.
    * The test never touches the files of your real sync.
    * It keeps its own data folder (livetest, inside the data folder), and removes its test contacts at the end (they go to Deleted Items).
  Turn "Sync automatically" OFF for both people first: a real sync running meanwhile would pick up the test contacts, which are tagged Shared.

  -With is the other person's address (default: the first colleague in config.json).
#>
param(
  [switch]$Helper, [string]$With, [string]$Config, [string]$SharePointSite, [switch]$SitesSelected, [string]$Folder = 'ContactSync-LiveTest',
  [string]$Tenant = 'organizations', [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e', [string]$DataDir
)
$ErrorActionPreference = 'Stop'
$src = Join-Path (Split-Path -Parent $PSScriptRoot) 'src'
foreach ($mod in 'ContactMerge', 'Store', 'PeerEngine', 'Contacts') { Import-Module (Join-Path $src "$mod.psm1") -Force }

$global:LiveTest = $null; $global:LiveSide = $null
$Prefix = 'ZZ-Auto'

function Test-Ours($Contact) { $Contact -and ([string]$Contact['displayName']).StartsWith('ZZ-Auto', [StringComparison]::Ordinal) }
function Assert-OurId($Id) { if (-not $global:LiveSide.ids.ContainsKey([string]$Id)) { throw 'Refusing to touch a contact that is not a test contact.' } }

# This PC's view of its own mailbox. Built from text (not closures), so the blocks can still call module functions.
$script:ClientText = @'
@{
  ListAll = { param($s) $all = & $global:LiveSide.real.ListAll 'A'; $ours = @($all | Where-Object { Test-Ours $_ }); foreach ($c in $ours) { $global:LiveSide.ids[[string]$c['_id']] = 1 }; , $ours }
  Get     = { param($s, $id) $c = & $global:LiveSide.real.Get 'A' $id; if (Test-Ours $c) { $global:LiveSide.ids[[string]$c['_id']] = 1; $c } else { $null } }
  Create  = { param($s, $c, $sid) if (-not (Test-Ours $c)) { throw 'Refusing to create a contact that is not a test contact.' }
              $n = & $global:LiveSide.real.Create 'A' $c $sid; $global:LiveSide.ids[[string]$n['_id']] = 1; $n }
  Patch   = { param($s, $id, $c, $fields, $etag, $desired) Assert-OurId $id
              if (@($fields) -contains 'displayName' -and -not (Test-Ours $c)) { throw 'Refusing to rename a test contact to a real-looking name.' }
              & $global:LiveSide.real.Patch 'A' $id $c $fields $etag $desired }
  Delete  = { param($s, $id) Assert-OurId $id; & $global:LiveSide.real.Delete 'A' $id }
}
'@
# The other person's mailbox, as the scenarios see it: every call is a request to their PC.
$script:RemoteText = @'
@{
  ListAll = { param($s) , @((& $global:LiveTest.send 'list' @{}).contacts | Where-Object { $_ }) }
  Create  = { param($s, $c, $sid) (& $global:LiveTest.send 'create' @{ contact = $c }).contact }
  Patch   = { param($s, $id, $c, $fields, $etag, $desired) [void](& $global:LiveTest.send 'patch' @{ id = $id; contact = $c; fields = @($fields); etag = $etag }) }
  Delete  = { param($s, $id) [void](& $global:LiveTest.send 'delete' @{ id = $id }) }
}
'@
# The exchange folder for one run: the run's name goes in front of every file, so nothing from an earlier run is ever read.
$script:ExchangeText = @'
@{
  GetText = { param($n) & $global:LiveSide.exchange.GetText "$($global:LiveSide.run)-$n" }
  PutText = { param($n, $t) & $global:LiveSide.exchange.PutText "$($global:LiveSide.run)-$n" $t }
  Lock    = { param($n, $staleMinutes) $true }
  Unlock  = { param($n) }
}
'@
function New-FromText([string]$Text) { [scriptblock]::Create($Text).Invoke()[0] }

# $Real: the client for MY mailbox (side 'A'). $Exchange: the folder both PCs can reach.
function Initialize-LiveSide($Real, $Exchange, [string]$Me, [string]$Other, [string]$Dir) {
  $global:LiveSide = @{ real = $Real; exchange = $Exchange; me = $Me; other = $Other; dir = $Dir; run = ''; ids = @{}; store = $null; client = $null; files = $null }
  $global:LiveSide.client = New-FromText $script:ClientText
  $global:LiveSide.files = New-FromText $script:ExchangeText
}
function Use-Run([string]$Run) {
  if ($Run -notmatch '^[0-9a-f]{6}$') { throw 'Not a valid run.' }
  $global:LiveSide.run = $Run
  $global:LiveSide.store = New-FileStore (Join-Path $global:LiveSide.dir "data-$Run"); Set-StoreJson $global:LiveSide.store 'control.json' @{ enabled = $true; dryRun = $false }
}
function Invoke-MySync([switch]$SendOnly) {      # -SendOnly: what the window does right after a save
  $r = @(Invoke-PeerSync -Client $global:LiveSide.client -Store $global:LiveSide.store -Exchange $global:LiveSide.files -Me $global:LiveSide.me -Peer $global:LiveSide.other -Live -SendOnly:$SendOnly -MaxWrites 200 -MaxDeletes 100 6>$null)[-1]
  if ($r.Status -ne 'ok') { throw "The sync for $($global:LiveSide.me) ended with status '$($r.Status)'. Its log is in $(Join-Path $global:LiveSide.store.Root 'logs')." }
}

# ---------------------------------------------------------------- the two PCs talking: request.json is written only by the lead, response.json only by the helper
# (waiting goes on over a passing SharePoint problem: an unreadable message counts as not there yet, and writing is tried again)
function Read-Message([string]$Name) { try { $t = & $global:LiveSide.exchange.GetText $Name; if ($t) { ConvertTo-Hashtable ($t | ConvertFrom-Json) } } catch {} }
function Write-Message([string]$Name, $Message) {
  $text = $Message | ConvertTo-Json -Depth 20 -Compress
  for ($n = 1; ; $n++) { try { & $global:LiveSide.exchange.PutText $Name $text; return } catch { if ($n -ge 5) { throw }; Start-Sleep -Seconds $n } }
}
function Get-Plain($Contact) { if (-not $Contact) { return $null }; $c = @{}; foreach ($k in $Contact.Keys) { if ($k -ne '_raw') { $c[$k] = $Contact[$k] } }; $c }

# What the helper is willing to do. Nothing else can be asked of it.
function Invoke-Request($R) {
  $a = $R['args']
  switch ([string]$R['op']) {
    'hello'   { @{} }
    'list'    { $l = & $global:LiveSide.client.ListAll 'A'; @{ contacts = @($l | ForEach-Object { Get-Plain $_ }) } }
    'create'  { @{ contact = (Get-Plain (& $global:LiveSide.client.Create 'A' $a['contact'] '')) } }
    'patch'   { [void](& $global:LiveSide.client.Patch 'A' $a['id'] $a['contact'] @($a['fields']) $a['etag'] $null); @{} }
    'delete'  { & $global:LiveSide.client.Delete 'A' $a['id']; @{} }
    'sync'    { Invoke-MySync; @{} }
    'preview' { $v = Get-StoreJson $global:LiveSide.store 'reports/preview.json'; @{ attention = $v['attention']; changes = @($v['changes']) } }
    'answer'  { Set-PeerDecision $global:LiveSide.store $a['key'] $a['value']; @{} }
    'done'    { @{} }
    default   { throw "Unknown request '$($R['op'])'." }
  }
}
# The helper: answer requests until the lead says it is done. $false = nothing was asked for too long.
function Start-Helper([double]$IdleMinutes = 30, [int]$PollMs = 2000) {
  $last = Get-Date; $served = @{}
  while (((Get-Date) - $last).TotalMinutes -lt $IdleMinutes) {
    $r = Read-Message 'request.json'
    if ($r -and $r['to'] -eq $global:LiveSide.me -and $r['from'] -eq $global:LiveSide.other) {
      $key = "$($r['run'])/$($r['seq'])"; $old = Read-Message 'response.json'
      $answered = $old -and "$($old['run'])/$($old['seq'])" -eq $key
      if (-not $answered -and ($r['op'] -ne 'done' -or $served.ContainsKey([string]$r['run']))) {
        $reply = @{ run = $r['run']; seq = $r['seq'] }
        try {
          if ($r['run'] -ne $global:LiveSide.run) { Use-Run $r['run']; Write-Host "   $($r['from']) started a test." -ForegroundColor Cyan }
          $reply['result'] = Invoke-Request $r
        } catch { $reply['error'] = $_.Exception.Message }
        Write-Message 'response.json' $reply; $served[[string]$r['run']] = 1; $last = Get-Date
        Write-Host "   done: $($r['op'])" -ForegroundColor DarkGray
        if ($r['op'] -eq 'done') { return $true }
        continue
      }
    }
    Start-Sleep -Milliseconds $PollMs
  }
  $false
}
# The lead: ask the helper and wait for the answer.
function Send-Request([string]$Op, $Arguments, [double]$Minutes = 10) {
  $global:LiveTest.seq++; $seq = $global:LiveTest.seq
  Write-Message 'request.json' @{ run = $global:LiveSide.run; seq = $seq; from = $global:LiveSide.me; to = $global:LiveSide.other; op = $Op; args = $Arguments }
  $until = (Get-Date).AddMinutes($Minutes)
  while ((Get-Date) -lt $until) {
    $r = Read-Message 'response.json'
    if ($r -and $r['run'] -eq $global:LiveSide.run -and [int]$r['seq'] -eq $seq) { if ($r['error']) { throw "On the other PC: $($r['error'])" }; return $r['result'] }
    Start-Sleep -Milliseconds $global:LiveTest.poll
  }
  $global:LiveTest.gone = $true; throw "No answer from the other PC. Is 'Test-Live.cmd -Helper' still running there?"
}

function Initialize-LiveTest([int]$PollMs = 2000) {
  $global:LiveTest = @{ send = { param($op, $arguments) Send-Request $op $arguments }; poll = $PollMs; seq = 0; gone = $false; c = @{}; pass = 0; fail = 0; report = New-Object System.Collections.ArrayList; n = 0 }
  Use-Run ([guid]::NewGuid().ToString('n').Substring(0, 6))
  $global:LiveTest.c['a'] = $global:LiveSide.client; $global:LiveTest.c['b'] = New-FromText $script:RemoteText
}

# ---------------------------------------------------------------- what the scenarios are written with
function Say-Result([bool]$Ok, [string]$Name, $Detail = '') {
  if ($Ok) { $global:LiveTest.pass++; $line = "   PASS  $Name" } else { $global:LiveTest.fail++; $line = "   FAIL  $Name $Detail" }
  [void]$global:LiveTest.report.Add($line); Write-Host $line -ForegroundColor $(if ($Ok) { 'Green' } else { 'Red' })
}
function Invoke-Sync([string]$Who) { if ($Who -eq 'a') { Invoke-MySync } else { [void](& $global:LiveTest.send 'sync' @{}) } }
function Sync-Both([int]$Rounds = 2) { for ($i = 0; $i -lt $Rounds; $i++) { Invoke-Sync 'a'; Invoke-Sync 'b' } }
# A new contact, different in name, email and phone from every other one, so no scenario can be mistaken for another's duplicate.
function New-Spec([string]$What, [bool]$Shared = $true) {
  $global:LiveTest.n++; $key = "$What-$($global:LiveSide.run)"
  @{ displayName = "ZZ-Auto $key"; givenName = 'ZZ-Auto'; surname = $key; companyName = 'Test Co'; jobTitle = 'Tester'
     emailAddresses = @("zz-auto-$($global:LiveTest.n)-$($global:LiveSide.run)@example.com"); categories = @(if ($Shared) { 'Shared' }) }
}
function Add-Contact([string]$Who, $Spec) { $n = & $global:LiveTest.c[$Who].Create 'A' $Spec ''; [string]$n['displayName'] }
function Get-Copies([string]$Who, [string]$Name) { $all = & $global:LiveTest.c[$Who].ListAll 'A'; @($all | Where-Object { $_['displayName'] -eq $Name }) }
function Get-Contact([string]$Who, [string]$Name) { @(Get-Copies $Who $Name)[0] }
function Set-Contact([string]$Who, [string]$Name, $Changes) { $c = Get-Contact $Who $Name; if (-not $c) { throw "$Name is not in the mailbox of person $($Who.ToUpper())." }; [void](& $global:LiveTest.c[$Who].Patch 'A' $c['_id'] $Changes @($Changes.Keys) $c['_etag'] $null) }
function Add-Category([string]$Who, [string]$Name, [string]$Category) { Set-Contact $Who $Name @{ categories = @(@((Get-Contact $Who $Name)['categories']) + $Category | Where-Object { $_ }) } }
function Remove-Contact([string]$Who, [string]$Name) { $c = Get-Contact $Who $Name; & $global:LiveTest.c[$Who].Delete 'A' $c['_id'] }
function Get-Attention([string]$Who, [string]$Kind, [string]$Name) {
  $att = if ($Who -eq 'a') { (Get-StoreJson $global:LiveSide.store 'reports/preview.json')['attention'] } else { (& $global:LiveTest.send 'preview' @{}).attention }
  @($att[$Kind] | Where-Object { $_ -and ($_['name'] -eq $Name -or ($_['theirs'] -and $_['theirs']['name'] -eq $Name)) })
}
function Set-Answer([string]$Who, [string]$Key, [string]$Value) { if ($Who -eq 'a') { Set-PeerDecision $global:LiveSide.store $Key $Value } else { [void](& $global:LiveTest.send 'answer' @{ key = $Key; value = $Value }) } }
# The list of changes a person is shown after their last sync
function Get-Changes([string]$Who) { $c = if ($Who -eq 'a') { (Get-StoreJson $global:LiveSide.store 'reports/preview.json')['changes'] } else { (& $global:LiveTest.send 'preview' @{}).changes }; @($c | Where-Object { $_ }) }
# What a button on the app's Contacts page does, on this PC: the same code the window runs
function Invoke-App($Change) { Invoke-ContactChange $global:LiveSide.client $global:LiveSide.store $Change }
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
      Say-Result (@(Get-Attention 'b' 'deletes' $n).Count -eq 1) "[$answer] B is asked about their copy without A doing anything"
      if (-not $m.Count) { continue }
      Set-Answer 'a' "missing:$($m[0]['sid'])" $answer; Sync-Both
      if ($answer -eq 'restore') { Say-Result ([bool](Get-Contact 'a' $n) -and -not @(Get-Attention 'b' 'deletes' $n).Count) '[restore] A has it again, and B is no longer asked' }
      else { Say-Result ([bool](Get-Contact 'b' $n) -and @(Get-Attention 'b' 'deletes' $n).Count -eq 1) '[delete] B is asked about their copy' }
    }
  }
  'Delete contact in the app reaches the other person' = {
    $n = New-Pair 'appdelete'
    [void](Invoke-App @{ op = 'delete'; id = (Get-Contact 'a' $n)['_id']; both = $true; asked = $true })
    Invoke-MySync -SendOnly; Invoke-Sync 'b'
    Say-Result (-not (Get-Contact 'a' $n)) 'it leaves A as soon as it is sent'
    Say-Result ([bool](Get-Contact 'b' $n) -and @(Get-Attention 'b' 'deletes' $n).Count -eq 1) 'B still has it and is asked about it'
  }
  'Share in the app, then delete before the list is refreshed' = {
    $s = New-Spec 'appshare'; $n = $s['displayName']; $s.Remove('categories')
    [void](Invoke-App @{ op = 'create'; fields = $s; share = $true }); Invoke-MySync -SendOnly; Invoke-Sync 'b'
    Say-Result ([bool](Get-Contact 'b' $n)) 'a contact saved in the app arrives after the send'
    $id = (Get-Contact 'a' $n)['_id']
    $r = Invoke-App @{ op = 'delete'; id = $id; both = $false; asked = $false }      # the window's list still says it was never sent
    Say-Result ([bool]$r['ask'] -and [bool](Get-Contact 'a' $n)) 'nothing is deleted before the person has had the choice for both'
    [void](Invoke-App @{ op = 'delete'; id = $id; both = $true; asked = $true }); Invoke-MySync -SendOnly; Invoke-Sync 'b'
    Say-Result (@(Get-Attention 'b' 'deletes' $n).Count -eq 1) 'B is asked about their copy'
  }
  'Empty fields are not reported as differences' = {
    $n = New-Pair 'empty'      # no phone numbers, chat addresses or address at all
    Set-Contact 'a' $n @{ jobTitle = 'Changed' }; Sync-Both 1
    $seen = @(Get-Changes 'b' | Where-Object { $_['name'] -eq $n })
    Say-Result ($seen.Count -eq 1 -and ((@($seen[0]['details']) -join ' ') -notmatch 'System\.|phone|IM address|Business address')) 'B is told about the edit and nothing else' (@($seen | ForEach-Object { $_['details'] }) -join '; ')
    Sync-Both
    $left = @(foreach ($w in 'a', 'b') { Get-Changes $w | Where-Object { $_['name'] -eq $n } })
    Say-Result (-not $left.Count) 'after that there is nothing left to change' (@($left | ForEach-Object { $_['details'] }) -join '; ')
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
    if ($global:LiveTest.gone) { Say-Result $false 'not run: the other PC stopped answering'; continue }
    try { & $Scenarios[$title] } catch { Say-Result $false 'the scenario stopped' $_.Exception.Message }
  }
}
# Takes out every test contact, also ones left by an earlier run that was broken off.
function Remove-LiveContacts {
  foreach ($w in 'a', 'b') {
    if ($w -eq 'b' -and $global:LiveTest.gone) { Write-Host '   The other PC is not answering, so its test contacts stay. The next run removes them.' -ForegroundColor Yellow; continue }
    $l = & $global:LiveTest.c[$w].ListAll 'A'
    foreach ($c in @($l)) { if ($c) { try { & $global:LiveTest.c[$w].Delete 'A' $c['_id'] } catch { Write-Host "   Could not remove '$($c['displayName'])': $($_.Exception.Message)" -ForegroundColor Yellow } } }
  }
}
# The whole run on the lead PC
function Invoke-Lead([double]$HelperMinutes = 15) {
  Write-Host "Waiting for the other PC: run 'Test-Live.cmd -Helper' there..." -ForegroundColor Cyan
  [void](Send-Request 'hello' @{} $HelperMinutes)
  try { Remove-LiveContacts; Invoke-LiveScenarios }
  finally {
    Write-Host ''; Write-Host 'Removing the test contacts...' -ForegroundColor Cyan
    Remove-LiveContacts
    if (-not $global:LiveTest.gone) { [void](Send-Request 'done' @{} 1) }
  }
}

# ---------------------------------------------------------------- main (skipped when this file is dot-sourced by the tests)
if ($MyInvocation.InvocationName -eq '.') { return }

try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
foreach ($mod in 'DeviceAuth', 'GraphClient', 'SharePointStore', 'Schedule') { Import-Module (Join-Path $src "$mod.psm1") -Force }
$app = Split-Path -Parent $PSScriptRoot
if (-not $Config) { $Config = Join-Path $app 'config.json'; $old = Join-Path $app '..\config.json'; if (-not (Test-Path $Config) -and (Test-Path $old)) { $Config = $old } }
$Me = ''
if (Test-Path -LiteralPath $Config) {
  $cfg = ConvertTo-Hashtable (Get-Content -LiteralPath $Config -Raw | ConvertFrom-Json)
  $Me = [string]$cfg['me']
  if (-not $With) { $With = [string]@(Get-Peers $cfg)[0] }
  if (-not $SharePointSite) { $SharePointSite = [string]$cfg['sharePointSite'] }
  if (-not $DataDir) { $DataDir = [string]$cfg['dataDir'] }
  if (-not $PSBoundParameters.ContainsKey('SitesSelected') -and $cfg['sitesSelected']) { $SitesSelected = $true }
  if (-not $PSBoundParameters.ContainsKey('Tenant') -and $cfg['tenant']) { $Tenant = [string]$cfg['tenant'] }
  if (-not $PSBoundParameters.ContainsKey('ClientId') -and $cfg['clientId']) { $ClientId = [string]$cfg['clientId'] }
}
if (-not $Me -or -not $With -or $Me -eq $With) { throw 'Set "me" and your colleague in config.json (open Contact Sync and fill in Settings).' }
if (-not $SharePointSite) { throw 'Say which SharePoint site: -SharePointSite, or "sharePointSite" in config.json.' }
if (-not $DataDir) { $DataDir = Join-Path $app 'data'; $oldData = Join-Path $app '..\data'; if (-not (Test-Path $DataDir) -and (Test-Path $oldData)) { $DataDir = $oldData } }; $DataDir = [IO.Path]::GetFullPath($DataDir)
if (Get-AutoSync) { throw 'Automatic sync is on for this PC. Switch it off in Contact Sync (bottom left), then run this again.' }

Write-Host "=== Live end-to-end test: $Me and $With ($(if ($Helper) { 'helper' } else { 'lead' })) ===" -ForegroundColor White
Write-Host "It makes, changes and removes contacts named '$Prefix ...' in your mailbox. No other contact is touched."
Write-Host 'Switch "Sync automatically" OFF for both people, and do not sync until this has finished.' -ForegroundColor Yellow
if ((Read-Host 'Type YES to go on') -cne 'YES') { Write-Host 'Nothing done.'; return }

# The same saved sign-in as Contact Sync (same file, same permissions), so there is no second sign-in.
$scope = 'https://graph.microsoft.com/Contacts.ReadWrite ' + $(if ($SitesSelected) { 'https://graph.microsoft.com/Sites.Selected' } else { 'https://graph.microsoft.com/Files.ReadWrite.All' }) + ' offline_access'
$who = Connect-Delegated -Tenant $Tenant -ClientId $ClientId -Scope $scope -CachePath (Join-Path $DataDir 'auth.cache')
if ($who.Upn -ne $Me -and $who.Mail -ne $Me) { throw "You signed in as $($who.Upn) but config.json says $Me." }

$dir = Join-Path $DataDir 'livetest'
$real = New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $Me -CachePath (Join-Path $dir 'contacts.cache')
$exchange = New-SharePointStore -SiteUrl $SharePointSite -Folder $Folder -Token { Get-DelegatedAccessToken }
Initialize-LiveSide $real $exchange $Me $With $dir

if ($Helper) {
  Write-Host "Waiting for $With to run Test-Live.cmd. Leave this window open." -ForegroundColor Cyan
  if (Start-Helper) { Write-Host 'The test is finished. The result is shown on the other PC.' -ForegroundColor Green } else { Write-Host 'Nothing was asked for 30 minutes, so this stopped.' -ForegroundColor Yellow }
  return
}

Initialize-LiveTest
try { Invoke-Lead }
finally {
  $report = Join-Path $dir "result-$(Get-Date -Format 'yyyyMMdd-HHmmss').txt"
  [IO.File]::WriteAllText($report, ((@($global:LiveTest.report) + "`r`n$($global:LiveTest.pass) passed, $($global:LiveTest.fail) failed") -join "`r`n"))
  Write-Host ''; Write-Host "$($global:LiveTest.pass) passed, $($global:LiveTest.fail) failed" -ForegroundColor $(if ($global:LiveTest.fail) { 'Red' } else { 'Green' })
  Write-Host "Result: $report"
  Write-Host "The sync logs are in $($global:LiveSide.store.Root). The test files on SharePoint are in '$Folder': delete that folder when you are done."
}
if ($global:LiveTest.fail) { exit 1 }
