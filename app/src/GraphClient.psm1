# Thin Microsoft Graph client for the two mailboxes' DEFAULT Contacts folders. Raw REST, no modules.
# Returns a hashtable of scriptblocks (ListAll, Delta, Get, Create, Patch, Delete, SendMail) so the engine can be tested against a fake.
# Run against a live tenant by tools\Test-Live.ps1 (see SPEC.md).
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'Cache.psm1')
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

$script:Graph       = 'https://graph.microsoft.com/v1.0'
$script:Junk        = 'System.Collections.Hashtable'      # what an earlier version could write into Outlook for an empty field
$script:SyncIdProp  = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'
$script:FromProp    = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncFrom'      # who a contact came from; 'me' = the mailbox's owner made it
$script:PrivateProp = 'Boolean {00062008-0000-0000-C000-000000000046} Id 0x8506'
$script:Scalars = @('displayName','givenName','middleName','surname','nickName','title','generation','fileAs','companyName','jobTitle',
  'department','officeLocation','profession','manager','assistantName','spouseName','mobilePhone','businessHomePage','personalNotes')
$script:Sets      = @('emailAddresses','imAddresses','businessPhones','homePhones','categories')
$script:Addresses = @('businessAddress','homeAddress','otherAddress')
$script:Select = (@('id','createdDateTime','lastModifiedDateTime','birthday') + $script:Scalars + $script:Sets + $script:Addresses) -join ','
$script:ExpandQ = "`$expand=singleValueExtendedProperties(`$filter=id eq '$($script:SyncIdProp)' or id eq '$($script:PrivateProp)' or id eq '$($script:FromProp)')"

# A connection-level failure (no HTTP answer at all): worth retrying a few times, unlike a real 401/403/404.
function Test-TransientNetworkError($ErrorRecord) {
  $ex = $ErrorRecord.Exception
  $hasResponse = $false; try { $hasResponse = ($null -ne $ex.Response) } catch {}
  if ($hasResponse) { return $false }
  $msg = ''; $e = $ex; while ($e) { $msg += ' ' + $e.Message; $e = $e.InnerException }
  [bool]($msg -match 'underlying connection was closed|unexpected error occurred on a send|forcibly closed|connection reset|could not be established|timed out|timeout|unable to connect|temporary failure|name could not be resolved|No such host|aborted')
}

function Invoke-GraphRest([string]$Method, [string]$Uri, [scriptblock]$Token, $Body = $null, [hashtable]$Headers = @{}) {
  for ($n = 0; $n -lt 6; $n++) {
    $h = @{ Authorization = "Bearer $(& $Token)" }; foreach ($k in $Headers.Keys) { $h[$k] = $Headers[$k] }
    try {
      if ($null -ne $Body) {
        $bytes = [Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 10 -Compress))
        return Invoke-RestMethod -TimeoutSec 100 -Method $Method -Uri $Uri -Headers $h -Body $bytes -ContentType 'application/json; charset=utf-8'
      }
      return Invoke-RestMethod -TimeoutSec 100 -Method $Method -Uri $Uri -Headers $h
    } catch {
      if ($Method -ne 'POST' -and $n -lt 4 -and (Test-TransientNetworkError $_)) {
        Write-Host "   (connection hiccup, trying again in $([int][math]::Pow(2, $n + 1))s...)" -ForegroundColor DarkYellow; Start-Sleep -Seconds ([int][math]::Pow(2, $n + 1)); continue
      }
      $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
      if ($code -eq 412) { throw 'PRECONDITION: contact changed since it was read' }
      if ($code -in 429, 503, 504) {
        $wait = [math]::Pow(2, $n + 1); try { $ra = $_.Exception.Response.Headers['Retry-After']; if ($ra) { $wait = [int]$ra } } catch {}
        Start-Sleep -Seconds $wait; continue
      }
      throw
    }
  }
  throw "Graph throttled too long: $Method $Uri"
}

# Graph leaves out properties that are empty, and StrictMode throws on a missing property: read them safely.
function Get-Prop($o, [string]$name) { if ($null -ne $o -and $o.PSObject.Properties[$name]) { $o.$name } else { $null } }

# Runs for every contact at every sync: plain loops over one lookup table, because pipelines and function calls are slow in Windows PowerShell.
function ConvertFrom-GraphContact($g) {
  $p = @{}; foreach ($x in $g.PSObject.Properties) { $p[$x.Name] = $x.Value }
  $names = @{}
  $c = @{ _id = $p['id']; _etag = $p['@odata.etag']; _created = [string]$p['createdDateTime']; _modified = [string]$p['lastModifiedDateTime']; _syncId = ''; _private = $false; _raw = $g; _emailNames = $names }
  foreach ($f in $script:Scalars) { $c[$f] = [string]$p[$f]; if ($c[$f] -eq $script:Junk) { $c[$f] = '' } }
  $c['birthday'] = if ($p['birthday']) { ([string]$p['birthday']).Substring(0, 10) } else { '' }
  foreach ($f in $script:Sets) {
    $l = New-Object System.Collections.ArrayList
    foreach ($v in @($p[$f])) {
      if (-not $v -or "$v" -eq $script:Junk) { continue }
      if ($f -ne 'emailAddresses') { [void]$l.Add([string]$v); continue }
      $address = [string](Get-Prop $v 'address'); if ($address) { $names[$address.ToLowerInvariant()] = [string](Get-Prop $v 'name'); [void]$l.Add($address) }
    }
    $c[$f] = $l.ToArray()
  }
  foreach ($f in $script:Addresses) {
    $c[$f] = ''; $a = $p[$f]; if ($null -eq $a) { continue }
    $has = @{}; $any = $false; foreach ($x in $a.PSObject.Properties) { $has[$x.Name] = [string]$x.Value }
    $parts = [ordered]@{}; foreach ($k in 'street', 'city', 'state', 'postalCode', 'countryOrRegion') { $parts[$k] = [string]$has[$k]; if ($parts[$k]) { $any = $true } }
    if ($any) { $c[$f] = ($parts | ConvertTo-Json -Compress) }
  }
  foreach ($e in @($p['singleValueExtendedProperties'])) {
    if (-not $e) { continue }
    if ($e.id -eq $script:SyncIdProp) { $c['_syncId'] = [string]$e.value; if (-not $c['_syncId']) { $c['_wasLinked'] = $true } } elseif ($e.id -eq $script:PrivateProp) { $c['_private'] = ("$($e.value)" -eq 'true') } elseif ($e.id -eq $script:FromProp) { $c['_from'] = [string]$e.value }
  }
  $c
}

# Build a Graph body from our field values. $Fields = names to include (all fields when omitted).
function ConvertTo-GraphBody($Contact, [string[]]$Fields) {
  if (-not $Fields) { $Fields = @($Contact.Keys | Where-Object { $_ -notlike '_*' }) }
  $b = @{}
  foreach ($f in $Fields) {
    $v = if ($Contact.ContainsKey($f)) { $Contact[$f] } else { '' }
    if ($f -in $script:Scalars) { $b[$f] = if ("$v" -eq '') { $null } else { [string]$v } }
    elseif ($f -eq 'birthday') { $b[$f] = if ("$v" -eq '') { $null } else { "$($v)T00:00:00Z" } }
    elseif ($f -eq 'emailAddresses') {
      $names = if ($Contact.ContainsKey('_emailNames')) { $Contact['_emailNames'] } else { @{} }
      $b[$f] = @(@($v) | Where-Object { $_ } | ForEach-Object { $nm = $names[([string]$_).ToLowerInvariant()]; @{ address = [string]$_; name = $(if ($nm) { $nm } else { [string]$_ }) } })
    }
    elseif ($f -in $script:Sets) { $b[$f] = @(@($v) | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
    elseif ($f -in $script:Addresses) { $b[$f] = if ("$v" -eq '') { @{} } else { ConvertTo-HashtableLocal ($v | ConvertFrom-Json) } }
  }
  $b
}
function ConvertTo-HashtableLocal($o) { $h = @{}; foreach ($p in $o.PSObject.Properties) { $h[$p.Name] = $p.Value }; $h }

# NB: scriptblocks must NOT use GetNewClosure(): closures lose access to module functions and $script: state (tested on PS 5.1).
# Per-process client state therefore lives in $script:Ctx (one client per process).
function Get-DefaultFolderId([string]$side) {
  if ($script:Ctx.FolderId[$side]) { return $script:Ctx.FolderId[$side] }
  $u = "$script:Graph/users/$($script:Ctx.Upn[$side])/contactFolders"
  $id = $null
  try { $id = (Invoke-GraphRest GET "$u/contacts`?`$select=id" $script:Ctx.Token).id } catch {}
  if (-not $id) {   # fallback: top-level folder called "Contacts"
    $all = (Invoke-GraphRest GET "$u`?`$top=100&`$select=id,displayName,parentFolderId" $script:Ctx.Token).value
    $id = @($all | Where-Object { $_.displayName -in 'Contacts', 'Kontakter', 'Contactos' } | Select-Object -First 1).id
  }
  if (-not $id) { throw "Cannot find default Contacts folder for $($script:Ctx.Upn[$side])" }
  $script:Ctx.FolderId[$side] = $id; $id
}

function Get-ContactDelta([string]$side, [string]$link) {
  $u = if ($link) { $link } else { "$script:Graph/users/$($script:Ctx.Upn[$side])/contactFolders/$(Get-DefaultFolderId $side)/contacts/delta`?`$select=id" }
  $changed = @(); $removed = @(); $newLink = $null
  while ($u) {
    $d = Invoke-GraphRest GET $u $script:Ctx.Token
    foreach ($v in $d.value) { if ($v.PSObject.Properties['@removed']) { $removed += $v.id } else { $changed += $v.id } }
    if (Get-Prop $d '@odata.deltaLink') { $newLink = $d.'@odata.deltaLink'; $u = $null } else { $u = Get-Prop $d '@odata.nextLink' }
  }
  @{ Changed = $changed; Removed = $removed; Link = $newLink }
}

# ---- reading all contacts. $OnPage gets every page of raw answers.
function Read-Pages([string]$Url, [scriptblock]$OnPage) { while ($Url) { $d = Invoke-GraphRest GET $Url $script:Ctx.Token; . $OnPage @($d.value); $Url = Get-Prop $d '@odata.nextLink' } }
function Read-AllRaw([string]$Base) {
  $all = New-Object System.Collections.ArrayList
  Read-Pages "$Base`?`$top=100&`$select=$script:Select&$script:ExpandQ" { param($page) foreach ($g in $page) { if ($g) { [void]$all.Add($g) } }; Write-Progress -Activity 'Reading your contacts from Outlook' -Status "$($all.Count) read so far" }
  Write-Progress -Activity 'Reading your contacts from Outlook' -Completed
  , $all.ToArray()
}
# With a cache: ask only for every contact's version (its etag, which Outlook changes at every edit), then fetch just the contacts whose version is not the cached one.
# $null = this does not pay or the cache cannot be trusted, read everything.
function Read-ChangedRaw([string]$Base, [string]$User, $Cached) {
  if (-not $Cached -or ([DateTime]::UtcNow - ([datetime]$Cached.full).ToUniversalTime()).TotalDays -gt 7) { return $null }      # once a week everything is read again, just in case
  $old = @{}; foreach ($g in @($Cached.items)) { if ($g) { $old[[string]$g.id] = $g } }
  $now = New-Object System.Collections.ArrayList; Read-Pages "$Base`?`$top=1000&`$select=id" { param($page) foreach ($g in $page) { if ($g) { [void]$now.Add($g) } } }
  $stale = @{}; foreach ($g in $now) { $id = [string]$g.id; $tag = [string](Get-Prop $g '@odata.etag'); if (-not $tag -or -not $old.ContainsKey($id) -or [string](Get-Prop $old[$id] '@odata.etag') -cne $tag) { $stale[$id] = 1 } }
  if ($stale.Count -gt 10 + $now.Count / 100) { return $null }      # a full read takes one request per 100 contacts
  $all = New-Object System.Collections.ArrayList
  foreach ($g in $now) {
    if (-not $stale.ContainsKey([string]$g.id)) { [void]$all.Add($old[[string]$g.id]); continue }
    try { [void]$all.Add((Invoke-GraphRest GET "$script:Graph/users/$User/contacts/$($g.id)`?`$select=$script:Select&$script:ExpandQ" $script:Ctx.Token)) }
    catch { if ($_.Exception.Message -notmatch '404|NotFound|not found') { throw } }      # deleted a moment ago
  }
  @{ items = $all.ToArray(); same = ($stale.Count -eq 0 -and $now.Count -eq $old.Count) }
}
function Get-AllRaw([string]$side) {
  $user = $script:Ctx.Upn[$side]; $folder = Get-DefaultFolderId $side; $base = "$script:Graph/users/$user/contactFolders/$folder/contacts"
  if (-not $script:Ctx.CachePath) { return , (Read-AllRaw $base) }
  $key = "1|$user|$folder|$script:Select|$script:ExpandQ"; $cached = Read-Cache $script:Ctx.CachePath $key; $r = Read-ChangedRaw $base $user $cached
  if ($r) { $items = $r.items; if (-not $r.same) { [void](Write-Cache $script:Ctx.CachePath $key @{ full = $cached.full; items = $items }) } }
  else { $items = Read-AllRaw $base; [void](Write-Cache $script:Ctx.CachePath $key @{ full = [DateTime]::UtcNow.ToString('o'); items = $items }) }
  , $items
}

function New-GraphClient {
  param([Parameter(Mandatory)][scriptblock]$Token, [Parameter(Mandatory)][string]$MailboxA, [string]$MailboxB = '', [string]$CachePath = '')      # $CachePath: keep a local, encrypted copy so ListAll only downloads what changed
  $script:Ctx = @{ Token = $Token; Upn = @{ A = $MailboxA; B = $MailboxB }; FolderId = @{}; CachePath = $CachePath }
  @{
    Mailboxes = $script:Ctx.Upn
    ListAll = { param($side)
      $raw = Get-AllRaw $side; $out = New-Object System.Collections.ArrayList; foreach ($g in $raw) { [void]$out.Add((ConvertFrom-GraphContact $g)) }
      , $out.ToArray() }

    # Returns ids only; full content is read afterwards. $link = previous deltaLink or $null (=> everything). Expired link => full resync.
    Delta = { param($side, $link)
      if ($link) { try { return (Get-ContactDelta $side $link) } catch { Write-Warning "delta link rejected, doing full resync: $($_.Exception.Message)" } }
      Get-ContactDelta $side '' }

    Get = { param($side, $id)
      try { ConvertFrom-GraphContact (Invoke-GraphRest GET "$script:Graph/users/$($script:Ctx.Upn[$side])/contacts/$id`?`$select=$script:Select&$script:ExpandQ" $script:Ctx.Token) }
      catch { if ($_.Exception.Message -match '404|NotFound|not found') { $null } else { throw } } }

    Create = { param($side, $contact, $syncId)
      $body = ConvertTo-GraphBody $contact @($contact.Keys | Where-Object { $_ -notlike '_*' -and "$($contact[$_])" -ne '' })
      $ext = @(); if ($syncId) { $ext += @{ id = $script:SyncIdProp; value = $syncId } }
      if ($contact['_from']) { $ext += @{ id = $script:FromProp; value = [string]$contact['_from'] } }
      if ($contact.ContainsKey('_private') -and $contact['_private']) { $ext += @{ id = $script:PrivateProp; value = 'true' } }   # only used by tests: sync never copies Private contacts
      if ($ext.Count) { $body['singleValueExtendedProperties'] = $ext }
      ConvertFrom-GraphContact (Invoke-GraphRest POST "$script:Graph/users/$($script:Ctx.Upn[$side])/contactFolders/$(Get-DefaultFolderId $side)/contacts" $script:Ctx.Token $body) }

    Patch = { param($side, $id, $contact, [string[]]$fields, $etag, $desiredSyncId)
      $body = ConvertTo-GraphBody $contact $fields
      if ($null -ne $desiredSyncId) { $body['singleValueExtendedProperties'] = @(@{ id = $script:SyncIdProp; value = [string]$desiredSyncId }; if ($contact['_from']) { @{ id = $script:FromProp; value = [string]$contact['_from'] } }) }
      $h = @{}; if ($etag) { $h['If-Match'] = $etag }
      ConvertFrom-GraphContact (Invoke-GraphRest PATCH "$script:Graph/users/$($script:Ctx.Upn[$side])/contacts/$id" $script:Ctx.Token $body $h) }

    # DELETE on a contact moves it to Deleted Items (recoverable). Checked in Outlook after the live test.
    Delete = { param($side, $id) Invoke-GraphRest DELETE "$script:Graph/users/$($script:Ctx.Upn[$side])/contacts/$id" $script:Ctx.Token | Out-Null }

    SendMail = { param($side, $subject, $text)
      $m = @{ message = @{ subject = $subject; body = @{ contentType = 'Text'; content = $text }; toRecipients = @(@{ emailAddress = @{ address = $script:Ctx.Upn[$side] } }) }; saveToSentItems = $false }
      Invoke-GraphRest POST "$script:Graph/users/$($script:Ctx.Upn[$side])/sendMail" $script:Ctx.Token $m | Out-Null }
  }
}

Export-ModuleMember -Function New-GraphClient, ConvertFrom-GraphContact, ConvertTo-GraphBody, Test-TransientNetworkError
