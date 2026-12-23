# Exchange store backed by a SharePoint document library, via Microsoft Graph (no OneDrive sync client needed).
# Same shape as New-FileStore (GetText / PutText / Lock / Unlock), so it can be passed to Invoke-PeerSync as -Exchange.
# Only the single folder you name is read or written. Run against a real tenant by tools\Test-Live.ps1.
Set-StrictMode -Version 2.0
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

# A connection-level failure (no HTTP answer at all): worth retrying a few times, unlike a real 401/403/404.
function Test-TransientNetworkError($ErrorRecord) {
  $ex = $ErrorRecord.Exception
  $hasResponse = $false; try { $hasResponse = ($null -ne $ex.Response) } catch {}
  if ($hasResponse) { return $false }
  $msg = ''; $e = $ex; while ($e) { $msg += ' ' + $e.Message; $e = $e.InnerException }
  [bool]($msg -match 'underlying connection was closed|unexpected error occurred on a send|forcibly closed|connection reset|could not be established|timed out|timeout|unable to connect|temporary failure|name could not be resolved|No such host|aborted')
}

function Invoke-SPTransport([string]$Method, [string]$Uri, $Body, [string]$Token) {
  for ($n = 0; $n -lt 6; $n++) {
    try {
      $h = @{ Authorization = "Bearer $Token" }
      if ($null -ne $Body) { $r = Invoke-WebRequest -TimeoutSec 100 -Method $Method -Uri $Uri -Headers $h -Body ([Text.Encoding]::UTF8.GetBytes([string]$Body)) -ContentType 'application/json; charset=utf-8' -UseBasicParsing }
      else { $r = Invoke-WebRequest -TimeoutSec 100 -Method $Method -Uri $Uri -Headers $h -UseBasicParsing }
      $text = if ($r.RawContentStream) { [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray()) } else { [string]$r.Content }
      return @{ Status = [int]$r.StatusCode; Text = $text }
    } catch {
      if ($n -lt 4 -and (Test-TransientNetworkError $_)) {
        Write-Host "   (connection hiccup, trying again in $([int][math]::Pow(2, $n + 1))s...)" -ForegroundColor DarkYellow; Start-Sleep -Seconds ([int][math]::Pow(2, $n + 1)); continue
      }
      $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
      if ($code -in 404, 409) { return @{ Status = $code; Text = '' } }
      if ($code -in 429, 503, 504) { Start-Sleep -Seconds ([math]::Pow(2, $n + 1)); continue }
      throw
    }
  }
  throw "SharePoint/Graph throttled too long: $Method $Uri"
}

function Get-SPEncodedPath([string]$Folder, [string]$Name) {
  $parts = @(@($Folder -split '/' | Where-Object { $_ }) + $Name | ForEach-Object { [uri]::EscapeDataString($_) })
  $parts -join '/'
}

function Get-SPDriveId {
  if ($script:SP.DriveId) { return $script:SP.DriveId }
  $u = [uri]$script:SP.SiteUrl
  $site = & $script:SP.Transport 'GET' "https://graph.microsoft.com/v1.0/sites/$($u.Host):$($u.AbsolutePath.TrimEnd('/'))?`$select=id" $null (& $script:SP.Token)
  if ($site.Status -ne 200) { throw "SharePoint site not found or no access: $($script:SP.SiteUrl) (HTTP $($site.Status))" }
  $siteId = ($site.Text | ConvertFrom-Json).id
  $drives = & $script:SP.Transport 'GET' "https://graph.microsoft.com/v1.0/sites/$siteId/drives?`$select=id,name" $null (& $script:SP.Token)
  $match = @(($drives.Text | ConvertFrom-Json).value | Where-Object { $_.name -eq $script:SP.Library })
  if ($match.Count) { $id = $match[0].id }
  elseif ($script:SP.Library -in 'Documents', '') {          # default library, whatever the site language calls it
    $d = & $script:SP.Transport 'GET' "https://graph.microsoft.com/v1.0/sites/$siteId/drive?`$select=id" $null (& $script:SP.Token)
    $id = ($d.Text | ConvertFrom-Json).id
  } else { throw "Document library '$($script:SP.Library)' not found on $($script:SP.SiteUrl)" }
  $script:SP.DriveId = $id; $id
}

function New-SPFolders {
  $drive = Get-SPDriveId; $parent = ''
  foreach ($seg in @($script:SP.Folder -split '/' | Where-Object { $_ })) {
    $uri = if ($parent) { "https://graph.microsoft.com/v1.0/drives/$drive/root:/$parent`:/children" } else { "https://graph.microsoft.com/v1.0/drives/$drive/root/children" }
    $body = @{ name = $seg; folder = @{}; '@microsoft.graph.conflictBehavior' = 'fail' } | ConvertTo-Json -Compress
    $r = & $script:SP.Transport 'POST' $uri $body (& $script:SP.Token)
    if ($r.Status -notin 200, 201, 409) { throw "Could not create folder '$seg' (HTTP $($r.Status))" }
    $parent = if ($parent) { "$parent/$([uri]::EscapeDataString($seg))" } else { [uri]::EscapeDataString($seg) }
  }
}

function New-SharePointStore {
  param(
    [Parameter(Mandatory)][string]$SiteUrl,                 # e.g. https://contoso.sharepoint.com/sites/Firm
    [string]$Library = 'Documents', [string]$Folder = 'ContactSync',
    [Parameter(Mandatory)][scriptblock]$Token,              # returns a Graph access token (e.g. { Get-DelegatedAccessToken })
    [scriptblock]$Transport = $null                         # tests inject a fake; default talks to Graph
  )
  if (-not $Transport) { $Transport = { param($m, $u, $b, $t) Invoke-SPTransport $m $u $b $t } }
  $script:SP = @{ SiteUrl = $SiteUrl; Library = $Library; Folder = $Folder; Token = $Token; Transport = $Transport; DriveId = $null }   # one SharePoint store per process
  @{
    Kind    = 'sharepoint'
    GetText = { param($n)
                $r = & $script:SP.Transport 'GET' "https://graph.microsoft.com/v1.0/drives/$(Get-SPDriveId)/root:/$(Get-SPEncodedPath $script:SP.Folder $n):/content" $null (& $script:SP.Token)
                if ($r.Status -eq 404) { return $null }
                if ($r.Status -ne 200) { throw "Read of $n failed (HTTP $($r.Status))" }
                $r.Text }
    GetStamp = { param($n)                                  # changes whenever the content does; much cheaper than reading the file
                $r = & $script:SP.Transport 'GET' "https://graph.microsoft.com/v1.0/drives/$(Get-SPDriveId)/root:/$(Get-SPEncodedPath $script:SP.Folder $n)?`$select=id,cTag,eTag" $null (& $script:SP.Token)
                if ($r.Status -eq 404) { return '' }
                if ($r.Status -ne 200) { throw "Looking at $n failed (HTTP $($r.Status))" }
                $j = $r.Text | ConvertFrom-Json; if ($j.PSObject.Properties['cTag'] -and $j.cTag) { [string]$j.cTag } else { [string]$j.eTag } }
    PutText = { param($n, $t)
                $uri = "https://graph.microsoft.com/v1.0/drives/$(Get-SPDriveId)/root:/$(Get-SPEncodedPath $script:SP.Folder $n):/content"
                $r = & $script:SP.Transport 'PUT' $uri $t (& $script:SP.Token)
                if ($r.Status -eq 404) { New-SPFolders; $r = & $script:SP.Transport 'PUT' $uri $t (& $script:SP.Token) }
                if ($r.Status -notin 200, 201) { throw "Write of $n failed (HTTP $($r.Status))" } }
    Lock    = { param($n, $staleMinutes) $true }            # single writer per file by design: no lock needed
    Unlock  = { param($n) }
  }
}

Export-ModuleMember -Function New-SharePointStore
