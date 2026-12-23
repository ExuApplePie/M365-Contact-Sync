<#
.SYNOPSIS
  Helper for testing conflicts, duplicates and deletes with throw-away "ZZ-Test" contacts. Menu-driven: it makes the test contacts in YOUR OWN mailbox,
  changes them for you, and prints step-by-step instructions saying which PC does what and what you should see.

.DESCRIPTION
  It only ever touches contacts whose name starts with "ZZ-Test" in your own mailbox. Real contacts are never read for changes, edited or deleted.
  Deleted contacts go to Outlook's Deleted Items (recoverable). It never syncs anything by itself: syncing is still Sync-Now.cmd / Test-Sync.cmd.
  Start it with Test-Scenarios.cmd (in the app folder) on each PC.
#>
param(
  [string]$Me, [string]$Config, [string]$SharePointSite, [switch]$SitesSelected,
  [string]$Tenant = 'organizations', [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e', [string]$DataDir
)
$ErrorActionPreference = 'Stop'
$Prefix = 'ZZ-Test'
$TestEmail = 'zz-test-one@example.com'

# ---------------------------------------------------------------- actions (each works on YOUR mailbox, ZZ-Test contacts only)
function Get-TestContacts($Client) { $all = & $Client.ListAll 'A'; @($all | Where-Object { [string]$_['displayName'] -like "$Prefix*" }) }   # (assign first: the client returns the list wrapped in one array)

function Select-TestContact($Client, [string]$Ask) {
  $l = @(Get-TestContacts $Client)
  if ($l.Count -eq 0) { Write-Host "   You have no $Prefix contacts here. Use option 1 first." -ForegroundColor Yellow; return $null }
  if ($l.Count -eq 1) { return $l[0] }
  for ($i = 0; $i -lt $l.Count; $i++) { Write-Host "   $($i + 1). $($l[$i]['displayName'])  ($($l[$i]['emailAddresses'] -join ', '))" }
  $n = Read-Host "   $Ask (number)"; if ($n -match '^\d+$' -and [int]$n -ge 1 -and [int]$n -le $l.Count) { return $l[[int]$n - 1] }
  Write-Host '   Not a valid number; nothing done.' -ForegroundColor Yellow; return $null
}

function Add-TestContact($Client, [switch]$Untagged) {
  $have = @(Get-TestContacts $Client | Where-Object { [string]$_['displayName'] -eq "$Prefix One" })
  if ($have.Count -and -not $Untagged) { Write-Host "   '$Prefix One' already exists here; nothing created." -ForegroundColor Yellow; return }
  $c = @{ displayName = "$Prefix One"; givenName = $Prefix; surname = 'One'; companyName = 'Test Co'; jobTitle = 'Tester'; emailAddresses = @($TestEmail) }
  if (-not $Untagged) { $c['categories'] = @('Shared') }
  [void](& $Client.Create 'A' $c $null)
  Write-Host "   Created '$Prefix One' in YOUR Outlook $(if ($Untagged) { 'WITHOUT the Shared tag (a look-alike of the shared one)' } else { 'tagged Shared' })." -ForegroundColor Green
}

function Edit-TestContact($Client, [string]$Field, [string]$Value) {
  $t = Select-TestContact $Client 'Which contact to change'; if (-not $t) { return }
  [void](& $Client.Patch 'A' $t['_id'] @{ $Field = $Value } @($Field) $t['_etag'] $null)
  Write-Host "   '$($t['displayName'])': $Field is now '$Value'." -ForegroundColor Green
}

function Set-TestShared($Client) {
  $t = Select-TestContact $Client 'Which contact to mark Shared'; if (-not $t) { return }
  $cats = @(@($t['categories']) | Where-Object { $_ }); if ($cats -contains 'Shared') { Write-Host '   It is already marked Shared.' -ForegroundColor Yellow; return }
  [void](& $Client.Patch 'A' $t['_id'] @{ categories = @($cats + 'Shared') } @('categories') $t['_etag'] $null)
  Write-Host "   '$($t['displayName'])' is now marked Shared." -ForegroundColor Green
}

function Remove-TestContact($Client, [switch]$All) {
  $l = if ($All) { @(Get-TestContacts $Client) } else { @(Select-TestContact $Client 'Which contact to delete') | Where-Object { $_ } }
  $l = @($l); if (-not $l.Count) { Write-Host "   Nothing to delete." -ForegroundColor Yellow; return }
  foreach ($t in $l) { if ([string]$t['displayName'] -notlike "$Prefix*") { throw 'Refusing to delete a contact that is not a ZZ-Test contact.' } }
  if ($All) { $ok = Read-Host "   Delete ALL $($l.Count) $Prefix contact(s) here (they go to Deleted Items)? Type YES" ; if ($ok -ne 'YES') { Write-Host '   Cancelled.'; return } }
  if (-not $All -and @($l[0]['categories']) -contains 'Shared') {                # a real delete = the Deleted category next to Shared; the sync does the rest
    [void](& $Client.Patch 'A' $l[0]['_id'] @{ categories = @(@($l[0]['categories']) + 'Deleted' | Select-Object -Unique) } @('categories') $l[0]['_etag'] $null)
    Write-Host "   '$($l[0]['displayName'])' is now tagged Shared + Deleted. The next sync deletes it here and asks on the other PC (Deletes page)." -ForegroundColor Green; return
  }
  foreach ($t in $l) { & $Client.Delete 'A' $t['_id']; Write-Host "   Deleted '$($t['displayName'])' (it is in Deleted Items)." -ForegroundColor Green }
}

function Hide-TestContact($Client) {   # what happens when someone just deletes it in Outlook, or drags it to another folder
  $t = Select-TestContact $Client 'Which contact to remove only here'; if (-not $t) { return }
  if ([string]$t['displayName'] -notlike "$Prefix*") { throw 'Refusing to delete a contact that is not a ZZ-Test contact.' }
  & $Client.Delete 'A' $t['_id']; Write-Host "   Removed '$($t['displayName'])' from this Outlook only, without the Deleted tag." -ForegroundColor Green
}

function Show-TestContacts($Client) {
  $l = @(Get-TestContacts $Client)
  if (-not $l.Count) { Write-Host "   No $Prefix contacts in your Outlook right now." -ForegroundColor Yellow; return }
  foreach ($t in $l) {
    $shared = if (@(@($t['categories'])) -contains 'Shared') { 'Shared' } else { 'NOT shared' }
    $linked = if ($t['_syncId']) { 'linked with colleague' } else { 'not linked yet' }
    Write-Host ("   {0}  |  {1}  |  {2}  |  job title: {3}  |  company: {4}  |  {5}" -f $t['displayName'], ($t['emailAddresses'] -join ','), $shared, $t['jobTitle'], $t['companyName'], $linked)
  }
}

# ---------------------------------------------------------------- guides: what each PC does, in order
$Guides = [ordered]@{
  '1' = @{ Title = 'Two different fields edited on both PCs (should merge, no conflict)'; Steps = @(
    @('SETUP', 'PC 1: option 1 (create ZZ-Test One). Then Sync-Now on PC 1, Sync-Now on PC 2, and once more on each. Both now have it.'),
    @('PC 1',  'Option 2 > Company. Do NOT sync.'),
    @('PC 2',  'Option 2 > Job title. Do NOT sync.'),
    @('BOTH',  'Sync-Now on PC 1, then PC 2, then PC 1.'),
    @('EXPECT','Option 6 on both: both PCs show the new company AND the new job title. No conflict is reported.')) }
  '2' = @{ Title = 'The same field edited on both PCs (real conflict: nobody gets overwritten)'; Steps = @(
    @('SETUP', 'Same setup as guide 1: ZZ-Test One exists on both PCs and is in sync.'),
    @('PC 1',  'Option 2 > Job title > Alpha. Do NOT sync.'),
    @('PC 2',  'Option 2 > Job title > Beta. Do NOT sync.'),
    @('BOTH',  'Sync-Now on PC 1, then PC 2, then PC 1.'),
    @('EXPECT','Each PC keeps its OWN value (Alpha / Beta). The sync prints a yellow conflict warning and data\conflicts\open.md lists the contact, the field and both values.'),
    @('HUMAN', 'YOU decide: on ONE PC set the job title to the value you want (say Alpha) so both match. (Or choose the value in the Contact Sync window.) Then Sync-Now on both PCs twice.'),
    @('EXPECT','The conflict disappears from the list and both PCs show the same job title.')) }
  '3' = @{ Title = 'A plain delete (the other PC is asked)'; Steps = @(
    @('SETUP', 'ZZ-Test One exists on both PCs and is in sync (see guide 1 setup).'),
    @('PC 1',  'Option 3 (delete). Sync-Now.'),
    @('PC 2',  'Open Contact-Sync, press Check for changes, then Deletes: choose Delete my copy too and press the blue button.'),
    @('EXPECT','Option 6 on both: no ZZ-Test One. On PC 2 it is in Deleted Items. The sync log says DELETED.')) }
  '4' = @{ Title = 'Edit beats delete (an edit is never lost to a delete)'; Steps = @(
    @('SETUP', 'ZZ-Test One exists on both PCs and is in sync.'),
    @('PC 1',  'Option 3 (delete). Do NOT sync.'),
    @('PC 2',  'Option 2 > any field. Do NOT sync.'),
    @('BOTH',  'Sync-Now on PC 1, then PC 2, then PC 1.'),
    @('EXPECT','The contact is KEPT or comes back on PC 1 with PC 2''s edit. The log says KEPT and names the fields that differ.')) }
  '5' = @{ Title = 'Delete, edit on the other PC, then delete again (the version-marker case)'; Steps = @(
    @('SETUP', 'ZZ-Test One exists on both PCs and is in sync.'),
    @('PC 2',  'Option 3 (delete). Sync-Now on PC 2.'),
    @('PC 1',  'Option 2 > any field (you have NOT synced since PC 2 deleted). Sync-Now on PC 1.'),
    @('PC 2',  'Sync-Now. The edited contact comes back on PC 2.'),
    @('PC 2',  'Option 3 (delete again). Sync-Now on PC 2.'),
    @('PC 1',  'Open Contact-Sync, press Check for changes, then Deletes: approve it. Then Sync-Now on PC 2 and PC 1.'),
    @('EXPECT','Option 6 on both: no ZZ-Test One on either PC. It does NOT reappear.')) }
  '6' = @{ Title = 'Possible duplicate, NOT tagged (it is left alone until you decide)'; Steps = @(
    @('PC 1',  'Option 1 (create ZZ-Test One, tagged Shared). Sync-Now on PC 1. Do NOT sync PC 2 yet.'),
    @('PC 2',  'Option 4 (create an UNTAGGED look-alike with the same email). Then Sync-Now on PC 2.'),
    @('EXPECT','The sync says "1 possible duplicate" and the log (data\logs\latest.txt) lists ZZ-Test One under POSSIBLE DUPLICATES. Nothing is merged or changed. (The names must differ a little for this question to appear when both are tagged Shared.)'),
    @('HUMAN', 'Choose ONE way to resolve it on PC 2: (a) option 5 (mark it Shared), or (b) merge it with the incoming copy by hand in Outlook.'),
    @('BOTH',  'After (a): Sync-Now on PC 2, then PC 1, then PC 2.'),
    @('EXPECT','The two copies are LINKED: option 6 on both shows "linked with colleague", and there is still only one ZZ-Test One per PC.')) }
  '7' = @{ Title = 'Possible duplicate that is already tagged Shared (linked automatically)'; Steps = @(
    @('PC 1',  'Option 1 (create ZZ-Test One, tagged Shared). Do NOT sync yet.'),
    @('PC 2',  'Option 1 (create ZZ-Test One, tagged Shared, same email). Do NOT sync yet.'),
    @('BOTH',  'Sync-Now on PC 1, then PC 2, then PC 1, then PC 2.'),
    @('EXPECT','They are recognised as the same person and LINKED, not duplicated. Option 6 on both: one ZZ-Test One each.')) }
  '8' = @{ Title = 'A contact disappears by accident (must NOT delete the other copy)'; Steps = @(
    @('SETUP', 'ZZ-Test One exists on both PCs and is in sync.'),
    @('PC 1',  'Option 7 (it disappears only here). Then check for changes in Contact Sync.'),
    @('HUMAN', 'Contact Sync says it is no longer in your Contacts. Choose: put it back, delete it for both of us, or only the other person keeps it.'),
    @('BOTH',  'Sync on PC 1, then PC 2, then PC 1.'),
    @('EXPECT','Until you answer, PC 2 keeps its copy. After your answer, exactly what you chose has happened on both PCs.')) }
}

function Show-Guide($g) {
  Write-Host ''; Write-Host "  $($g.Title)" -ForegroundColor White
  $n = 0
  foreach ($s in $g.Steps) {
    $col = switch ($s[0]) { 'PC 1' { 'Cyan' } 'PC 2' { 'Magenta' } 'BOTH' { 'White' } 'HUMAN' { 'Yellow' } 'EXPECT' { 'Green' } default { 'Gray' } }
    $n++; Write-Host ('   {0}. [{1}] {2}' -f $n, $s[0], $s[1]) -ForegroundColor $col
  }
  Write-Host '   (Option numbers below refer to the menu of this tool. PC 1 / PC 2 are just labels: pick either of your two PCs as PC 1.)' -ForegroundColor DarkGray
}

# ---------------------------------------------------------------- main (skipped when this file is dot-sourced by the tests)
if ($MyInvocation.InvocationName -eq '.') { return }

try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
$app = Split-Path -Parent $PSScriptRoot
if (-not $Config) { $Config = Join-Path $app 'config.json'; $old = Join-Path $app '..\config.json'; if (-not (Test-Path $Config) -and (Test-Path $old)) { $Config = $old } }
if (Test-Path -LiteralPath $Config) {
  $cfg = Get-Content -LiteralPath $Config -Raw | ConvertFrom-Json
  $map = @{ me = 'Me'; sharePointSite = 'SharePointSite'; dataDir = 'DataDir'; tenant = 'Tenant'; clientId = 'ClientId' }
  foreach ($prop in $cfg.PSObject.Properties) {
    if ($prop.Name -eq 'sitesSelected') { if (-not $PSBoundParameters.ContainsKey('SitesSelected')) { $SitesSelected = [bool]$prop.Value }; continue }
    if ($map.ContainsKey($prop.Name) -and -not $PSBoundParameters.ContainsKey($map[$prop.Name])) { Set-Variable -Name $map[$prop.Name] -Value ([string]$prop.Value) }
  }
}
if (-not $Me) { throw 'Your address is not set. Put "me" in config.json or pass -Me.' }
if (-not $DataDir) { $DataDir = Join-Path $app 'data'; $oldData = Join-Path $app '..\data'; if (-not (Test-Path $DataDir) -and (Test-Path $oldData)) { $DataDir = $oldData } }; $DataDir = [IO.Path]::GetFullPath($DataDir)
foreach ($m in 'DeviceAuth', 'GraphClient') { Import-Module (Join-Path $app "src\$m.psm1") -Force }

# Same sign-in scope as the sync, so the saved sign-in is reused (no second sign-in).
$scope = 'https://graph.microsoft.com/Contacts.ReadWrite offline_access'
if ($SharePointSite) {
  if ($SitesSelected) { $scope = 'https://graph.microsoft.com/Contacts.ReadWrite https://graph.microsoft.com/Sites.Selected offline_access' }
  else { $scope = 'https://graph.microsoft.com/Contacts.ReadWrite https://graph.microsoft.com/Files.ReadWrite.All offline_access' }
}
Write-Host "=== contact-sync test helper (works ONLY on contacts named '$Prefix...' in your own mailbox) ===" -ForegroundColor White
$who = Connect-Delegated -Tenant $Tenant -ClientId $ClientId -Scope $scope -CachePath (Join-Path $DataDir 'auth.cache')
if ($who.Upn -ne $Me -and $who.Mail -ne $Me) { throw "You signed in as $($who.Upn) but your address is $Me. Sign in as yourself." }
$client = New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $Me

while ($true) {
  Write-Host ''
  Write-Host "  MAKE / CHANGE test contacts on THIS PC ($Me)" -ForegroundColor White
  Write-Host '   1. Create ZZ-Test One, tagged Shared'
  Write-Host '   2. Change a field of ZZ-Test One (company / job title / mobile)'
  Write-Host '   3. Delete ZZ-Test One for both (tags it Shared + Deleted)'
  Write-Host '   4. Create an UNTAGGED look-alike of ZZ-Test One (same email) to test duplicates'
  Write-Host '   5. Mark ZZ-Test One as Shared (to resolve a possible duplicate)'
  Write-Host '   6. Show my ZZ-Test contacts'
  Write-Host '   7. Make ZZ-Test One disappear only here (as if by accident)'
  Write-Host '   9. Delete ALL ZZ-Test contacts here (clean up at the end)'
  Write-Host '  WHAT TO TEST (step-by-step instructions for both PCs)' -ForegroundColor White
  Write-Host '   G1. Merge: two different fields      G2. Conflict: same field      G3. Plain delete'
  Write-Host '   G4. Edit beats delete                G5. Delete, edit, delete again'
  Write-Host '   G6. Possible duplicate (untagged)    G7. Possible duplicate (already tagged)'
  Write-Host '   G8. A contact disappears by accident'
  Write-Host '   Q. Quit'
  $a = (Read-Host 'Choose').Trim().ToUpper()
  try {
    switch -Regex ($a) {
      '^1$' { Add-TestContact $client }
      '^2$' {
        $f = Read-Host '   Which field? 1 = Company, 2 = Job title, 3 = Mobile phone'
        $field = switch ($f) { '1' { 'companyName' } '2' { 'jobTitle' } '3' { 'mobilePhone' } default { $null } }
        if ($field) { $v = Read-Host '   New value (for example Alpha)'; if ($v) { Edit-TestContact $client $field $v } } else { Write-Host '   Not a valid choice.' -ForegroundColor Yellow }
      }
      '^3$' { Remove-TestContact $client }
      '^4$' { Add-TestContact $client -Untagged }
      '^5$' { Set-TestShared $client }
      '^6$' { Show-TestContacts $client }
      '^7$' { Hide-TestContact $client }
      '^9$' { Remove-TestContact $client -All }
      '^G([1-8])$' { Show-Guide $Guides[$Matches[1]] }
      '^Q$' { return }
      default { Write-Host '   Please type one of the choices above.' -ForegroundColor Yellow }
    }
  } catch { Write-Host "   That did not work: $($_.Exception.Message)" -ForegroundColor Red }
}
