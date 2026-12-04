# Persistent store for state, backups, audit logs, conflict reports, control switch, run lock.
# Two backends with the same shape: file folder (dev, tests, local dry-runs) and Azure Blob (production, managed identity).
Set-StrictMode -Version 2.0

function ConvertTo-Hashtable($Object) {
  if ($null -eq $Object) { return $null }
  if ($Object -is [System.Collections.IDictionary]) { $h = @{}; foreach ($k in $Object.Keys) { $h[$k] = ConvertTo-Hashtable $Object[$k] }; return $h }
  if ($Object -is [pscustomobject]) { $h = @{}; foreach ($p in $Object.PSObject.Properties) { $h[$p.Name] = ConvertTo-Hashtable $p.Value }; return $h }
  if ($Object -is [System.Collections.IEnumerable] -and $Object -isnot [string]) {
    $list = New-Object System.Collections.ArrayList
    foreach ($i in $Object) { [void]$list.Add((ConvertTo-Hashtable $i)) }
    return , $list.ToArray()
  }
  return $Object
}

# File store. Closure-based so TWO stores can exist at once (a local data folder and the shared exchange folder).
# The closures use only .NET calls (no module functions): closures cannot see module functions.
function New-FileStore([Parameter(Mandatory)][string]$Root) {
  [void](New-Item -ItemType Directory -Force -Path $Root)
  $Root = (Resolve-Path $Root).Path
  $utf8 = New-Object System.Text.UTF8Encoding($false)
  $full = { param($n) $p = [IO.Path]::Combine($Root, ($n -replace '/', [string][IO.Path]::DirectorySeparatorChar)); [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($p)); $p }.GetNewClosure()
  @{
    Kind    = 'file'
    Root    = $Root
    GetText = { param($n) $p = & $full $n; if ([IO.File]::Exists($p)) { [IO.File]::ReadAllText($p, $utf8) } else { $null } }.GetNewClosure()
    PutText = { param($n, $t) $p = & $full $n; $tmp = "$p.tmp"; [IO.File]::WriteAllText($tmp, $t, $utf8); if ([IO.File]::Exists($p)) { [IO.File]::Delete($p) }; [IO.File]::Move($tmp, $p) }.GetNewClosure()
    Lock    = { param($n, $staleMinutes)
                $p = & $full $n
                if ([IO.File]::Exists($p)) { if (((Get-Date) - [IO.File]::GetLastWriteTime($p)).TotalMinutes -lt $staleMinutes) { return $false }; [IO.File]::Delete($p) }
                try { $fs = [IO.File]::Open($p, 'CreateNew', 'Write'); $fs.Close(); return $true } catch { return $false } }.GetNewClosure()
    Unlock  = { param($n) $p = & $full $n; if ([IO.File]::Exists($p)) { [IO.File]::Delete($p) } }.GetNewClosure()
  }
}

# Azure Blob via REST, token from the managed identity (Automation/Functions). Needs role "Storage Blob Data Contributor" on the container.
function Get-ManagedIdentityToken([string]$Resource) {
  $uri = "$($env:IDENTITY_ENDPOINT)?resource=$([uri]::EscapeDataString($Resource))&api-version=2019-08-01"
  (Invoke-RestMethod -Uri $uri -Headers @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER }).access_token
}

function Get-BlobHeaders { @{ Authorization = "Bearer $(Get-ManagedIdentityToken 'https://storage.azure.com/')"; 'x-ms-version' = '2021-08-06' } }
function New-BlobStore([Parameter(Mandatory)][string]$Account, [Parameter(Mandatory)][string]$Container) {
  $script:BlobBase = "https://$Account.blob.core.windows.net/$Container"; $script:Utf8 = New-Object System.Text.UTF8Encoding($false)
  @{
    Kind    = 'blob'
    GetText = { param($n)
                try { $r = Invoke-WebRequest -Uri "$script:BlobBase/$n" -Headers (Get-BlobHeaders) -UseBasicParsing; $script:Utf8.GetString($r.RawContentStream.ToArray()) }
                catch { if ([int]$_.Exception.Response.StatusCode -eq 404) { $null } else { throw } } }
    PutText = { param($n, $t) $h = Get-BlobHeaders; $h['x-ms-blob-type'] = 'BlockBlob'
                Invoke-RestMethod -Method Put -Uri "$script:BlobBase/$n" -Headers $h -Body $script:Utf8.GetBytes($t) -ContentType 'application/octet-stream' | Out-Null }
    Lock    = { param($n, $staleMinutes)
                $h = Get-BlobHeaders; $h['x-ms-blob-type'] = 'BlockBlob'; $h['If-None-Match'] = '*'
                try { Invoke-RestMethod -Method Put -Uri "$script:BlobBase/$n" -Headers $h -Body $script:Utf8.GetBytes((Get-Date).ToUniversalTime().ToString('o')) | Out-Null; return $true }
                catch {
                  if ([int]$_.Exception.Response.StatusCode -notin 409, 412) { throw }
                  try { $r = Invoke-WebRequest -Uri "$script:BlobBase/$n" -Headers (Get-BlobHeaders) -UseBasicParsing -Method Head
                        if (((Get-Date) - [datetime]::Parse($r.Headers['Last-Modified'])).TotalMinutes -ge $staleMinutes) { Invoke-RestMethod -Method Delete -Uri "$script:BlobBase/$n" -Headers (Get-BlobHeaders) | Out-Null } } catch {}
                  return $false } }   # a cleared stale lock is picked up by the next scheduled run
    Unlock  = { param($n) try { Invoke-RestMethod -Method Delete -Uri "$script:BlobBase/$n" -Headers (Get-BlobHeaders) | Out-Null } catch {} }
  }
}

function Get-StoreJson($Store, [string]$Name) { $t = & $Store.GetText $Name; if ($t) { ConvertTo-Hashtable ($t | ConvertFrom-Json) } else { $null } }
function Set-StoreJson($Store, [string]$Name, $Object) { & $Store.PutText $Name ($Object | ConvertTo-Json -Depth 20) }

Export-ModuleMember -Function ConvertTo-Hashtable, New-FileStore, New-BlobStore, Get-StoreJson, Set-StoreJson, Get-ManagedIdentityToken
