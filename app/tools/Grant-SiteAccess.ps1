<#
.SYNOPSIS
  ADMIN, one-off: let your contact-sync app registration read/write ONE SharePoint site (and nothing else) via Sites.Selected.
  Stock Windows PowerShell 5.1, no modules.

.DESCRIPTION
  Prerequisite (Entra admin centre, once): register an app for contact-sync -
    App registrations > New registration (this tenant only) ; Authentication > "Allow public client flows" = Yes ;
    API permissions > Microsoft Graph > DELEGATED: Contacts.ReadWrite, Sites.Selected, offline_access > "Grant admin consent".
  Note its Application (client) ID. Then run this script as a SharePoint/Global admin:

      .\tools\Grant-SiteAccess.ps1 -SiteUrl https://yourfirm.sharepoint.com/sites/Firm -AppId <client id> -AppName contact-sync -Grant
      .\tools\Grant-SiteAccess.ps1 -SiteUrl ... -List                    # (the default) show who has been granted access
      .\tools\Grant-SiteAccess.ps1 -SiteUrl ... -AppId <id> -Revoke      # remove the grant

  You sign in as the admin; the grant itself needs the admin's consent to "Sites.FullControl.All" for this one-off call only.
  With Sites.Selected a signed-in user can touch the site ONLY if both the app was granted it AND the user can open it.
  Access granted as in the setup guide passed the live test; -Revoke has not been tried on a real tenant.
#>
[CmdletBinding()]
param(
  [string]$SiteUrl,      # or "sharePointSite" in config.json
  [string]$AppId, [string]$AppName = 'contact-sync',
  [ValidateSet('read', 'write')][string]$Role = 'write',     # write is needed: each person publishes a file
  [switch]$Grant, [switch]$List, [switch]$Revoke,
  [string]$Tenant = 'organizations'
)
$ErrorActionPreference = 'Stop'
# Optional config.json (same file Sync-Contacts.ps1 uses): fills anything not given on the command line.
Import-Module (Join-Path $PSScriptRoot '..\src\Paths.psm1') -Force; $cfgPath = Find-Settings (Split-Path -Parent $PSScriptRoot)
if (Test-Path -LiteralPath $cfgPath) {
  $cfg = Get-Content -LiteralPath $cfgPath -Raw | ConvertFrom-Json
  foreach ($pair in @(@('sharePointSite','SiteUrl'), @('clientId','AppId'), @('tenant','Tenant'))) {
    $v = $cfg.PSObject.Properties[$pair[0]]
    if ($v -and $v.Value -and -not $PSBoundParameters.ContainsKey($pair[1])) { Set-Variable -Name $pair[1] -Value ([string]$v.Value) }
  }
}
if (-not $SiteUrl) { throw 'Say which site: -SiteUrl, or "sharePointSite" in config.json.' }
Import-Module (Join-Path $PSScriptRoot '..\src\DeviceAuth.psm1') -Force
[void](Connect-Delegated -Tenant $Tenant -Scope 'https://graph.microsoft.com/Sites.FullControl.All offline_access')
$h = @{ Authorization = "Bearer $(Get-DelegatedAccessToken)" }
$u = [uri]$SiteUrl
$site = Invoke-RestMethod -Headers $h -Uri "https://graph.microsoft.com/v1.0/sites/$($u.Host):$($u.AbsolutePath.TrimEnd('/'))?`$select=id,displayName"
Write-Host "Site: $($site.displayName)  ($($site.id))" -ForegroundColor Cyan
$perms = (Invoke-RestMethod -Headers $h -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/permissions").value
if (-not $Grant -and -not $Revoke) {
  foreach ($p in $perms) { $a = @($p.grantedToIdentitiesV2 + $p.grantedToIdentities | Where-Object { $_ })[0]; "{0}  {1}  {2}" -f $p.id, ($p.roles -join ','), ($a.application.displayName + ' ' + $a.application.id) }
  return
}
$existing = @($perms | Where-Object { (($_.grantedToIdentitiesV2 + $_.grantedToIdentities) | Where-Object { $_ -and $_.application.id -eq $AppId }) })
if ($Revoke) {
  foreach ($p in $existing) { Invoke-RestMethod -Method Delete -Headers $h -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/permissions/$($p.id)"; Write-Host "Revoked $($p.id)" -ForegroundColor Green }
  if (-not $existing) { Write-Host 'Nothing to revoke.' }
  return
}
if (-not $AppId) { throw 'Say which app: -AppId, or "clientId" in config.json.' }
if ($existing) { Write-Host "App $AppId already has: $($existing[0].roles -join ',')" -ForegroundColor Yellow; return }
$body = @{ roles = @($Role); grantedToIdentities = @(@{ application = @{ id = $AppId; displayName = $AppName } }) } | ConvertTo-Json -Depth 6 -Compress
$r = Invoke-RestMethod -Method Post -Headers $h -ContentType 'application/json' -Body $body -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/permissions"
Write-Host "Granted '$Role' on this site to $AppName ($AppId). Permission id: $($r.id)" -ForegroundColor Green
