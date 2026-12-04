<#
  END-TO-END TEST against the REAL mailboxes, using throwaway contacts whose names start with "ZZ-Test".
  Run it either (a) as an Automation runbook under the SAME managed identity as production (proves RBAC too), or (b) by hand from your PC:
      .\runbook\E2E-ZZTest.ps1 -MailboxA me@firm.com -MailboxB partner@firm.com        # signs in as you; needs Editor on their Contacts folder

  Safety:
   * The engine runs with -OnlyNamePrefix 'ZZ-Test': it cannot see or change any other contact.
   * It uses its OWN temporary state (not the production container), so it never disturbs real sync state.
   * It refuses to start if ZZ-Test contacts already exist (leftovers), and only ever deletes contacts named ZZ-Test*.
   * Run it BEFORE go-live and again after any code change. Deleted ZZ copies sit in Deleted Items: purge them by hand.

  Params: -OutOfScopeMailbox = any OTHER mailbox in your tenant; the test then proves the identity is refused there.
#>
param(
  [Parameter(Mandatory)][string]$MailboxA, [Parameter(Mandatory)][string]$MailboxB,
  [string]$OutOfScopeMailbox = '', [int]$SettleSeconds = 5,
  [ValidateSet('auto', 'managed', 'device')][string]$Auth = 'auto'   # managed = Azure identity; device = sign in as MailboxA on this PC
)
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot '..\src'
Import-Module (Join-Path $src 'ContactMerge.psm1') -Force
Import-Module (Join-Path $src 'Store.psm1') -Force
Import-Module (Join-Path $src 'DeviceAuth.psm1') -Force
Import-Module (Join-Path $src 'GraphClient.psm1') -Force
Import-Module (Join-Path $src 'SyncEngine.psm1') -Force

$P = 'ZZ-Test'
if ($Auth -eq 'auto') { $Auth = if ($env:IDENTITY_ENDPOINT) { 'managed' } else { 'device' } }
if ($Auth -eq 'device') {
  $me = Connect-Delegated
  if ($me.Upn -ne $MailboxA -and $me.Mail -ne $MailboxA) { throw "Signed in as $($me.Upn), expected $MailboxA." }
  $tokenProvider = { Get-DelegatedAccessToken }
} else { $tokenProvider = { Get-ManagedIdentityToken 'https://graph.microsoft.com/' } }
$client = New-GraphClient -Token $tokenProvider -MailboxA $MailboxA -MailboxB $MailboxB
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("zz-e2e-" + [guid]::NewGuid().ToString('n'))
$store = New-FileStore $tmp
Set-StoreJson $store 'control.json' @{ enabled = $true; dryRun = $false }   # armed, but ONLY for this private store + prefix scope

$results = New-Object System.Collections.ArrayList
function Check([bool]$ok, [string]$name, $detail = '') {
  [void]$results.Add(@{ ok = $ok; name = $name; detail = "$detail" })
  Write-Output ("{0} {1}{2}" -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name, $(if (-not $ok -and $detail) { "  -> $detail" } else { '' }))
}
function Get-ZZ([string]$Side) { $l = & $client.ListAll $Side; @(@($l) | Where-Object { "$($_['displayName'])" -like "$P*" }) }
function Find-ZZ([string]$Side, [string]$Name) { @(Get-ZZ $Side | Where-Object { $_['displayName'] -eq $Name })[0] }
function Run-Sync([switch]$Live) { Start-Sleep -Seconds $SettleSeconds; Invoke-ContactSync -Client $client -Store $store -Live:$Live -MaxWrites 20 -OnlyNamePrefix $P }
function Run-SyncUntil([scriptblock]$Done, [int]$Tries = 3) {
  for ($i = 0; $i -lt $Tries; $i++) { $r = Run-Sync -Live; if (& $Done) { return $r } }; $r
}
function New-ZZ([string]$Name, [hashtable]$Extra = @{}) {
  $slug = ($Name.ToLower() -replace '[^a-z0-9]+', '-')
  $c = @{ displayName = $Name; givenName = 'ZZ'; surname = ($Name -replace "^$P ", ''); companyName = 'ZZ Test Ltd'; jobTitle = 'CFO'
          mobilePhone = '+44 7700 900123'; businessPhones = @('020 7946 0000'); emailAddresses = @("$slug@example.invalid")
          _emailNames = @{ "$slug@example.invalid" = "Display $Name" }; birthday = '1980-05-17'
          businessAddress = '{"street":"1 Test St","city":"London","state":"","postalCode":"E1 1AA","countryOrRegion":"UK"}'
          personalNotes = "Caf$([char]0xE9) $([char]0x2013) na$([char]0xEF)ve"; categories = @('Shared') }
  foreach ($k in $Extra.Keys) { $c[$k] = $Extra[$k] }; $c
}
function Edit-ZZ([string]$Side, [string]$Id, [hashtable]$Changes) {
  $cur = & $client.Get $Side $Id; $new = Copy-Contact $cur; foreach ($k in $Changes.Keys) { $new[$k] = $Changes[$k] }
  [void](& $client.Patch $Side $Id $new @($Changes.Keys) $cur['_etag'] $null)
}
function Remove-AllZZ { foreach ($s in 'A', 'B') { foreach ($c in (Get-ZZ $s)) { if ("$($c['displayName'])" -like "$P*") { & $client.Delete $s $c['_id'] } } } }

try {
  # ---- 0. preflight
  Write-Output "== preflight"
  $left = @(Get-ZZ 'A') + @(Get-ZZ 'B')
  if ($left.Count) { throw "Found $($left.Count) leftover $P contact(s). Delete them (and purge Deleted Items) before running." }
  Check $true 'default Contacts folders found and readable in both mailboxes'
  if ($OutOfScopeMailbox) {
    $refused = $false
    try { Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$OutOfScopeMailbox/contacts?`$top=1" -Headers @{ Authorization = "Bearer $(& $tokenProvider)" } | Out-Null }
    catch { $refused = $true }
    Check $refused "RBAC scope: identity is REFUSED on $OutOfScopeMailbox"
  } else { Write-Output 'SKIP RBAC scope check (no -OutOfScopeMailbox given)' }

  # ---- 1. dry-run plans but writes nothing
  Write-Output "== dry-run"
  $one = & $client.Create 'A' (New-ZZ "$P One") ''
  $r = Run-Sync   # no -Live
  Check ($r.Mode -eq 'dry-run' -and $r.Planned -ge 2 -and -not (Find-ZZ 'B' "$P One")) 'dry-run plans a copy and writes nothing' ($r | ConvertTo-Json -Compress)

  # ---- 2. live create: stamp, counterpart, round trip
  Write-Output "== create and round trip"
  $r = Run-SyncUntil { Find-ZZ 'B' "$P One" }
  $a = Find-ZZ 'A' "$P One"; $b = Find-ZZ 'B' "$P One"
  Check ([bool]$b) 'counterpart created in B' ($r | ConvertTo-Json -Compress)
  if ($b) {
    Check ($a['_syncId'] -and $a['_syncId'] -eq $b['_syncId']) 'sync ID written to BOTH copies (extended-property PATCH/POST works)' "A=$($a['_syncId']) B=$($b['_syncId'])"
    Check (Test-ContactEqual $a $b) 'all fields round-trip equal (phones, address, birthday, notes)' ((Get-ChangedFields $a $b) -join ',')
    Check ($b['personalNotes'] -eq $a['personalNotes']) 'non-ASCII text survives (accents, dash)'
    Check ($b['_emailNames'][("$P One".ToLower() -replace '[^a-z0-9]+', '-') + '@example.invalid'] -eq "Display $P One") 'email display name preserved'
    Check ($b['categories'] -contains 'Shared') 'Shared category present on the copy'
  }

  # ---- 3. echo suppression with REAL etags
  Write-Output "== echo suppression"
  $r1 = Run-Sync -Live; $r2 = Run-Sync -Live
  Check ($r1.Writes -eq 0 -and $r2.Writes -eq 0) 'no writes on re-run: our own changes are recognised via real etags' "writes=$($r1.Writes),$($r2.Writes)"

  # ---- 4. edit flows B -> A; different fields merge; same field conflicts
  Write-Output "== edits, merge, conflict"
  $bId = (Find-ZZ 'B' "$P One")['_id']; $aId = (Find-ZZ 'A' "$P One")['_id']
  Edit-ZZ 'B' $bId @{ jobTitle = 'Director' }
  $r = Run-SyncUntil { (Find-ZZ 'A' "$P One")['jobTitle'] -eq 'Director' }
  Check ((Find-ZZ 'A' "$P One")['jobTitle'] -eq 'Director') 'edit in B arrives in A'
  [void](Run-Sync -Live)
  Edit-ZZ 'A' $aId @{ mobilePhone = '+44 7700 900999' }; Edit-ZZ 'B' $bId @{ department = 'Finance' }
  $r = Run-SyncUntil { $x = Find-ZZ 'A' "$P One"; $y = Find-ZZ 'B' "$P One"; $x['department'] -eq 'Finance' -and $y['mobilePhone'] -match '999' }
  Check ((Find-ZZ 'A' "$P One")['department'] -eq 'Finance' -and (Find-ZZ 'B' "$P One")['mobilePhone'] -match '999' -and $r.Conflicts -eq 0) 'edits to different fields both survive'
  [void](Run-Sync -Live)
  Edit-ZZ 'A' $aId @{ jobTitle = 'Partner' }; Edit-ZZ 'B' $bId @{ jobTitle = 'Manager' }
  $r = Run-Sync -Live
  Check ($r.Conflicts -eq 1 -and (Find-ZZ 'A' "$P One")['jobTitle'] -eq 'Partner' -and (Find-ZZ 'B' "$P One")['jobTitle'] -eq 'Manager') 'same-field edits: conflict reported, nothing overwritten' ($r | ConvertTo-Json -Compress)
  Check ((& $store.GetText 'conflicts/open.md') -match 'jobTitle') 'conflict written to the file log'
  Edit-ZZ 'B' $bId @{ jobTitle = 'Partner' }
  $r = Run-Sync -Live
  Check ($r.Conflicts -eq 0) 'conflict clears once the copies match'

  # ---- 5. unshare keeps both copies
  Write-Output "== unshare"
  Edit-ZZ 'A' $aId @{ categories = @() }
  [void](Run-Sync -Live)
  $a = Find-ZZ 'A' "$P One"; $b = Find-ZZ 'B' "$P One"
  Check ($a -and $b -and -not $a['_syncId'] -and -not $b['_syncId'] -and ($b['categories'] -notcontains 'Shared')) 'unshare: both copies kept, links removed, tag removed from the other copy'
  Check ((Run-Sync -Live).Writes -eq 0) 'unshare: nothing further happens'

  # ---- 6. delete propagates and stays deleted
  Write-Output "== delete"
  [void](& $client.Create 'A' (New-ZZ "$P Two") '')
  [void](Run-SyncUntil { Find-ZZ 'B' "$P Two" })
  Check ([bool](Find-ZZ 'B' "$P Two")) 'second contact shared'
  & $client.Delete 'A' (Find-ZZ 'A' "$P Two")['_id']
  [void](Run-SyncUntil { -not (Find-ZZ 'B' "$P Two") })
  Check (-not (Find-ZZ 'B' "$P Two")) 'delete in A removes the copy in B (check B''s Deleted Items by hand: it should be there)'
  [void](Run-Sync -Live)
  Check (-not (Find-ZZ 'A' "$P Two") -and -not (Find-ZZ 'B' "$P Two")) 'deleted contact stays deleted'

  # ---- 7. Private flag and untagged are never shared / touched
  Write-Output "== private and untagged"
  [void](& $client.Create 'A' (New-ZZ "$P Private" @{ _private = $true }) '')
  $pa = Find-ZZ 'A' "$P Private"
  Check ($pa -and $pa['_private']) 'Private flag can be written and read back (extended property read path works)'
  $ua = & $client.Create 'A' (New-ZZ "$P Untagged" @{ categories = @(); emailAddresses = @('zz-untagged@example.invalid') }) ''
  $ub = & $client.Create 'B' (New-ZZ "$P Untagged" @{ categories = @(); emailAddresses = @('zz-untagged@example.invalid'); jobTitle = 'Other' }) ''
  [void](& $client.Create 'A' (New-ZZ "$P Three") '')
  [void](Run-SyncUntil { Find-ZZ 'B' "$P Three" })
  Check (-not (Find-ZZ 'B' "$P Private")) 'Private contact is never shared even though tagged'
  $ua2 = Find-ZZ 'A' "$P Untagged"; $ub2 = Find-ZZ 'B' "$P Untagged"
  Check ($ua2['_etag'] -eq $ua['_etag'] -and $ub2['_etag'] -eq $ub['_etag']) 'untagged contacts untouched (etags unchanged)'
}
finally {
  Write-Output "== cleanup"
  try { Remove-AllZZ; Check $true "removed all $P contacts from both mailboxes (purge Deleted Items by hand)" }
  catch { Check $false 'cleanup failed: delete the ZZ-Test contacts by hand' $_.Exception.Message }
  Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}
$failed = @($results | Where-Object { -not $_.ok })
Write-Output ("`n{0} passed, {1} failed" -f ($results.Count - $failed.Count), $failed.Count)
if ($failed.Count) { throw "End-to-end test FAILED: $($failed.Count) check(s). Do NOT go live." }
