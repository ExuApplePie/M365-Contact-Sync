# Thin Microsoft Graph client for the two mailboxes' DEFAULT Contacts folders. Raw REST, no modules.
# Returns a hashtable of scriptblocks (ListAll, Delta, Get, Create, Patch, Delete, SendMail) so the engine can be tested against a fake.
# UNVERIFIED against a live tenant until the ZZ-Test end-to-end run (see SPEC.md).
Set-StrictMode -Version 2.0
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

$script:Graph       = 'https://graph.microsoft.com/v1.0'
$script:SyncIdProp  = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'
$script:PrivateProp = 'Boolean {00062008-0000-0000-C000-000000000046} Id 0x8506'
$script:Scalars = @('displayName','givenName','middleName','surname','nickName','title','generation','fileAs','companyName','jobTitle',
  'department','officeLocation','profession','manager','assistantName','spouseName','mobilePhone','businessHomePage','personalNotes')
$script:Sets      = @('emailAddresses','imAddresses','businessPhones','homePhones','categories')
$script:Addresses = @('businessAddress','homeAddress','otherAddress')
$script:Select = (@('id','createdDateTime','lastModifiedDateTime','birthday') + $script:Scalars + $script:Sets + $script:Addresses) -join ','
$script:ExpandQ = "`$expand=singleValueExtendedProperties(`$filter=id eq '$($script:SyncIdProp)' or id eq '$($script:PrivateProp)')"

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

function ConvertFrom-GraphContact($g) {
  $c = @{ _id = (Get-Prop $g 'id'); _etag = (Get-Prop $g '@odata.etag'); _created = [string](Get-Prop $g 'createdDateTime'); _modified = [string](Get-Prop $g 'lastModifiedDateTime')
          _syncId = ''; _private = $false; _raw = $g; _emailNames = @{} }
  foreach ($f in $script:Scalars) { $c[$f] = if ($g.PSObject.Properties[$f] -and $null -ne $g.$f) { [string]$g.$f } else { '' } }
  $c['birthday'] = if ($g.PSObject.Properties['birthday'] -and $g.birthday) { ([string]$g.birthday).Substring(0, 10) } else { '' }
  foreach ($f in $script:Sets) {
    $v = if ($g.PSObject.Properties[$f]) { @($g.$f) } else { @() }
    if ($f -eq 'emailAddresses') {
      $c[$f] = @($v | Where-Object { $_ -and (Get-Prop $_ 'address') } | ForEach-Object { $c['_emailNames'][([string]$_.address).ToLowerInvariant()] = [string](Get-Prop $_ 'name'); [string]$_.address })
    } else { $c[$f] = @($v | Where-Object { $_ } | ForEach-Object { [string]$_ }) }
  }
  foreach ($f in $script:Addresses) {
    $a = if ($g.PSObject.Properties[$f]) { $g.$f } else { $null }
    $parts = [ordered]@{}; foreach ($k in 'street', 'city', 'state', 'postalCode', 'countryOrRegion') { $parts[$k] = [string](Get-Prop $a $k) }
    $c[$f] = if (@($parts.Values | Where-Object { $_ }).Count) { ($parts | ConvertTo-Json -Compress) } else { '' }
  }
  if ($g.PSObject.Properties['singleValueExtendedProperties']) {
    foreach ($e in @($g.singleValueExtendedProperties)) {
      if ($e.id -eq $script:SyncIdProp) { $c['_syncId'] = [string]$e.value }
      elseif ($e.id -eq $script:PrivateProp) { $c['_private'] = ("$($e.value)" -eq 'true') }
    }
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

function New-GraphClient {
  param([Parameter(Mandatory)][scriptblock]$Token, [Parameter(Mandatory)][string]$MailboxA, [string]$MailboxB = '')
  $script:Ctx = @{ Token = $Token; Upn = @{ A = $MailboxA; B = $MailboxB }; FolderId = @{} }
  @{
    Mailboxes = $script:Ctx.Upn
    ListAll = { param($side)
      $u = "$script:Graph/users/$($script:Ctx.Upn[$side])/contactFolders/$(Get-DefaultFolderId $side)/contacts`?`$top=100&`$select=$script:Select&$script:ExpandQ"
      $out = New-Object System.Collections.ArrayList
      while ($u) { $d = Invoke-GraphRest GET $u $script:Ctx.Token; foreach ($g in $d.value) { [void]$out.Add((ConvertFrom-GraphContact $g)) }; Write-Progress -Activity 'Reading your contacts from Outlook' -Status "$($out.Count) read so far"; $u = Get-Prop $d '@odata.nextLink' }
      Write-Progress -Activity 'Reading your contacts from Outlook' -Completed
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
      if ($contact.ContainsKey('_private') -and $contact['_private']) { $ext += @{ id = $script:PrivateProp; value = 'true' } }   # only used by tests: sync never copies Private contacts
      if ($ext.Count) { $body['singleValueExtendedProperties'] = $ext }
      ConvertFrom-GraphContact (Invoke-GraphRest POST "$script:Graph/users/$($script:Ctx.Upn[$side])/contactFolders/$(Get-DefaultFolderId $side)/contacts" $script:Ctx.Token $body) }

    Patch = { param($side, $id, $contact, [string[]]$fields, $etag, $desiredSyncId)
      $body = ConvertTo-GraphBody $contact $fields
      if ($null -ne $desiredSyncId) { $body['singleValueExtendedProperties'] = @(@{ id = $script:SyncIdProp; value = [string]$desiredSyncId }) }
      $h = @{}; if ($etag) { $h['If-Match'] = $etag }
      ConvertFrom-GraphContact (Invoke-GraphRest PATCH "$script:Graph/users/$($script:Ctx.Upn[$side])/contacts/$id" $script:Ctx.Token $body $h) }

    # DELETE on a contact moves it to Deleted Items (recoverable). Confirm in the ZZ-Test run.
    Delete = { param($side, $id) Invoke-GraphRest DELETE "$script:Graph/users/$($script:Ctx.Upn[$side])/contacts/$id" $script:Ctx.Token | Out-Null }

    SendMail = { param($side, $subject, $text)
      $m = @{ message = @{ subject = $subject; body = @{ contentType = 'Text'; content = $text }; toRecipients = @(@{ emailAddress = @{ address = $script:Ctx.Upn[$side] } }) }; saveToSentItems = $false }
      Invoke-GraphRest POST "$script:Graph/users/$($script:Ctx.Upn[$side])/sendMail" $script:Ctx.Token $m | Out-Null }
  }
}

Export-ModuleMember -Function New-GraphClient, ConvertFrom-GraphContact, ConvertTo-GraphBody, Test-TransientNetworkError
