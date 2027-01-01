<#
.SYNOPSIS
  READ-ONLY export of ONE mailbox's contacts (all folders) via Microsoft Graph.
  Runs on stock Windows PowerShell 5.1 (already on every Windows PC) or PowerShell 7. No modules, no installs.

.DESCRIPTION
  Signs in with the device-code flow as the mailbox owner (delegated Contacts.Read, nothing else),
  then issues GET requests only. Run once per person:
      .\Export-Contacts.ps1 -Mailbox alice@firm.com -Label alice
      .\Export-Contacts.ps1 -Mailbox bob@firm.com   -Label bob
  Then:  .\Analyze-Contacts.ps1 -Labels alice,bob

  Output: .\exports\<label>\contacts.jsonl + folders.json  (personal data - delete when finished).

.PARAMETER ClientId
  Defaults to Microsoft's public "Microsoft Graph Command Line Tools" app so you need no app registration.
  If your tenant blocks user consent for it, register your own public-client app with delegated
  Contacts.Read ("Allow public client flows" = Yes) and pass its id here.
#>
[CmdletBinding()]
param(
  [string]$Mailbox,      # or "me" in config.json
  [string]$Label,        # defaults to the part of the address before the @
  [string]$Tenant = 'organizations',
  [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e',
  [string]$OutDir,
  [string[]]$ExtProp = @()
)
$ErrorActionPreference = 'Stop'
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
# Optional config.json (same file Sync-Contacts.ps1 uses): fills anything not given on the command line.
Import-Module (Join-Path $PSScriptRoot '..\src\Paths.psm1') -Force; $cfgPath = Find-Settings (Split-Path -Parent $PSScriptRoot)
if (Test-Path -LiteralPath $cfgPath) {
  $cfg = Get-Content -LiteralPath $cfgPath -Raw | ConvertFrom-Json
  foreach ($pair in @(@('me','Mailbox'), @('tenant','Tenant'), @('clientId','ClientId'))) {
    $v = $cfg.PSObject.Properties[$pair[0]]
    if ($v -and $v.Value -and -not $PSBoundParameters.ContainsKey($pair[1])) { Set-Variable -Name $pair[1] -Value ([string]$v.Value) }
  }
}
if (-not $OutDir) { $OutDir = Join-Path $PSScriptRoot '..\exports' }
if (-not $Mailbox) { throw 'Say which mailbox: -Mailbox, or "me" in config.json.' }
if (-not $Label) { $Label = ($Mailbox -split '@')[0] }
$Graph = 'https://graph.microsoft.com/v1.0'

# Graph cannot enumerate extended properties; each must be requested by id.
$ExtProps = [ordered]@{
  PidLidPrivate              = 'Boolean {00062008-0000-0000-C000-000000000046} Id 0x8506'   # Outlook "Private" flag
  PidLidFileUnder            = 'String {00062004-0000-0000-C000-000000000046} Id 0x8005'
  PidLidIMAddress            = 'String {00062004-0000-0000-C000-000000000046} Id 0x8062'
  PidTagCreationTime         = 'SystemTime 0x3007'
  PidTagLastModificationTime = 'SystemTime 0x3008'
}
$i = 0; foreach ($p in $ExtProp) { $ExtProps["custom$i"] = $p; $i++ }

$Select = 'id,changeKey,createdDateTime,lastModifiedDateTime,categories,displayName,givenName,middleName,surname,nickName,title,generation,fileAs,companyName,jobTitle,department,officeLocation,profession,manager,assistantName,spouseName,children,birthday,emailAddresses,imAddresses,businessPhones,homePhones,mobilePhone,businessAddress,homeAddress,otherAddress,businessHomePage,personalNotes,parentFolderId,yomiGivenName,yomiSurname,yomiCompanyName'

function Get-DeviceToken {
  $base = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0"
  $dc = Invoke-RestMethod -Method Post -Uri "$base/devicecode" -Body @{
    client_id = $ClientId; scope = 'https://graph.microsoft.com/Contacts.Read' }
  Write-Host $dc.message -ForegroundColor Yellow
  $deadline = (Get-Date).AddSeconds($dc.expires_in)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Seconds ([int]$dc.interval)
    try {
      $t = Invoke-RestMethod -Method Post -Uri "$base/token" -Body @{
        grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; client_id = $ClientId; device_code = $dc.device_code }
      Write-Host "[OK] Authentication successful. Reading contacts (read-only, nothing will be changed)..." -ForegroundColor Green
      return $t.access_token
    } catch {
      $err = $null
      try { $err = ($_.ErrorDetails.Message | ConvertFrom-Json).error } catch {}
      if ($err -ne 'authorization_pending' -and $err -ne 'slow_down') { throw }
    }
  }
  throw 'Sign-in timed out.'
}

function Invoke-GraphGet([string]$Uri) {
  # The ONLY network call to Graph in this script: GET, with 429/503 back-off.
  for ($n = 0; $n -lt 8; $n++) {
    try { return Invoke-RestMethod -Method Get -Uri $Uri -Headers $script:Headers }
    catch {
      $code = [int]$_.Exception.Response.StatusCode
      if ($code -eq 0 -and $n -lt 4) { Write-Host '   (connection hiccup, trying again...)' -ForegroundColor DarkYellow; Start-Sleep -Seconds (2 * ($n + 1)); continue }
      if ($code -in 429, 503, 504) {
        $wait = 2 * [math]::Pow(2, $n)
        try { $ra = $_.Exception.Response.Headers['Retry-After']; if ($ra) { $wait = [int]$ra } } catch {}
        Start-Sleep -Seconds $wait
      } else { throw }
    }
  }
  throw "Throttled too long: $Uri"
}

function Get-AllPages([string]$Uri) {
  while ($Uri) {
    $d = Invoke-GraphGet $Uri
    foreach ($v in $d.value) { $v }
    $Uri = if ($d.PSObject.Properties['@odata.nextLink']) { $d.'@odata.nextLink' } else { $null }
  }
}

$token = Get-DeviceToken
$script:Headers = @{ Authorization = "Bearer $token"; Prefer = 'outlook.body-content-type="text"' }

$me = Invoke-GraphGet "$Graph/me?`$select=userPrincipalName,mail"
if ($me.userPrincipalName -ne $Mailbox -and $me.mail -ne $Mailbox) {
  throw "Signed in as $($me.userPrincipalName), expected $Mailbox."
}

$defaultId = (Invoke-GraphGet "$Graph/me/contactFolders/contacts?`$select=id").id
$folders = New-Object System.Collections.ArrayList
$queue = New-Object System.Collections.Queue
foreach ($f in (Get-AllPages "$Graph/me/contactFolders?`$top=100")) { $queue.Enqueue(@($f, 0)) }
while ($queue.Count) {
  $f, $depth = $queue.Dequeue()
  $f | Add-Member -NotePropertyName isDefault -NotePropertyValue ($f.id -eq $defaultId) -Force
  $f | Add-Member -NotePropertyName depth -NotePropertyValue $depth -Force
  [void]$folders.Add($f)
  foreach ($c in (Get-AllPages "$Graph/me/contactFolders/$($f.id)/childFolders?`$top=100")) { $queue.Enqueue(@($c, $depth + 1)) }
}

$names = @{}; foreach ($k in $ExtProps.Keys) { $names[$ExtProps[$k].ToLower()] = $k }
$flt = ($ExtProps.Values | ForEach-Object { "id eq '$_'" }) -join ' or '
$qs = "`$select=$Select&`$top=100&`$expand=" + [uri]::EscapeDataString("singleValueExtendedProperties(`$filter=$flt)")

$out = Join-Path $OutDir $Label
New-Item -ItemType Directory -Force -Path $out | Out-Null
$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText((Join-Path $out 'folders.json'), ($folders | ConvertTo-Json -Depth 6), $utf8)

$lines = New-Object System.Collections.ArrayList
foreach ($f in $folders) {
  foreach ($c in (Get-AllPages "$Graph/me/contactFolders/$($f.id)/contacts?$qs")) {
    $ext = [ordered]@{}
    foreach ($e in @($c.singleValueExtendedProperties)) {
      if ($e) { $key = $names[$e.id.ToLower()]; if (-not $key) { $key = $e.id }; $ext[$key] = $e.value }
    }
    $c.PSObject.Properties.Remove('singleValueExtendedProperties')
    $c | Add-Member -NotePropertyName _ext -NotePropertyValue $ext -Force
    $c | Add-Member -NotePropertyName _folder -NotePropertyValue $f.displayName -Force
    $c | Add-Member -NotePropertyName _folderIsDefault -NotePropertyValue $f.isDefault -Force
    $c | Add-Member -NotePropertyName _mailbox -NotePropertyValue $Label -Force
    [void]$lines.Add(($c | ConvertTo-Json -Depth 8 -Compress))
  }
}
[IO.File]::WriteAllText((Join-Path $out 'contacts.jsonl'), (($lines -join "`n") + "`n"), $utf8)
Write-Host "${Label}: $($folders.Count) folders, $($lines.Count) contacts -> $out" -ForegroundColor Green
Write-Host 'This folder contains personal data. Delete it when you are finished.'
