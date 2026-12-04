# Delegated sign-in for running the sync by hand from a PC: the signed-in person's own rights, nothing more.
# Device-code flow (works in plain Windows PowerShell 5.1, no modules). Refreshes silently while a run is going.
Set-StrictMode -Version 2.0

function Connect-Delegated {
  param(
    [string]$Tenant = 'organizations',
    [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e',   # Microsoft's public "Microsoft Graph Command Line Tools" app
    [string]$Scope = 'https://graph.microsoft.com/Contacts.ReadWrite offline_access'
  )
  $base = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0"
  $dc = Invoke-RestMethod -Method Post -Uri "$base/devicecode" -Body @{ client_id = $ClientId; scope = $Scope }
  $url = if ($dc.PSObject.Properties['verification_uri']) { [string]$dc.verification_uri } else { 'https://microsoft.com/devicelogin' }
  $copied = $false
  try { Set-Clipboard -Value ([string]$dc.user_code); $copied = $true } catch {}
  Write-Host ''
  Write-Host '  ==================================================================' -ForegroundColor Yellow
  Write-Host '   SIGN IN TO MICROSOFT 365' -ForegroundColor Yellow
  Write-Host '  ==================================================================' -ForegroundColor Yellow
  Write-Host "   1. A web page is opening. (If not, go to: $url)"
  Write-Host "   2. Type this code:   $($dc.user_code)" -ForegroundColor White
  if ($copied) { Write-Host '      (It is already copied: just press Ctrl+V on the page.)' -ForegroundColor Green }
  Write-Host '   3. Sign in with your own work account and click Continue/Yes.'
  Write-Host '   Then come back to this window. It carries on by itself.'
  Write-Host '  ==================================================================' -ForegroundColor Yellow
  try { Start-Process $url } catch {}
  Write-Host '   Waiting for you to sign in...' -ForegroundColor Cyan
  $deadline = (Get-Date).AddSeconds($dc.expires_in)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Seconds ([int]$dc.interval)
    try {
      $t = Invoke-RestMethod -Method Post -Uri "$base/token" -Body @{
        grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; client_id = $ClientId; device_code = $dc.device_code }
      $script:Auth = @{ Base = $base; ClientId = $ClientId; Scope = $Scope; Access = $t.access_token; Refresh = $t.refresh_token; Expires = (Get-Date).AddSeconds([int]$t.expires_in) }
      $me = Invoke-RestMethod -Uri 'https://graph.microsoft.com/v1.0/me?$select=userPrincipalName,mail' -Headers @{ Authorization = "Bearer $($t.access_token)" }
      Write-Host "`n[OK] Authentication successful: signed in as $($me.userPrincipalName)" -ForegroundColor Green
      return @{ Upn = $me.userPrincipalName; Mail = $me.mail }
    } catch {
      $err = $null; try { $err = ($_.ErrorDetails.Message | ConvertFrom-Json).error } catch {}
      if ($err -ne 'authorization_pending' -and $err -ne 'slow_down') { throw }
    }
  }
  throw 'Sign-in timed out.'
}

function Get-DelegatedAccessToken {
  if (-not (Get-Variable -Name Auth -Scope Script -ErrorAction SilentlyContinue)) { throw 'Not signed in: call Connect-Delegated first.' }
  if ((Get-Date) -gt $script:Auth.Expires.AddMinutes(-5) -and $script:Auth.Refresh) {
    $t = Invoke-RestMethod -Method Post -Uri "$($script:Auth.Base)/token" -Body @{
      grant_type = 'refresh_token'; client_id = $script:Auth.ClientId; refresh_token = $script:Auth.Refresh; scope = $script:Auth.Scope }
    $script:Auth.Access = $t.access_token; if ($t.refresh_token) { $script:Auth.Refresh = $t.refresh_token }
    $script:Auth.Expires = (Get-Date).AddSeconds([int]$t.expires_in)
  }
  $script:Auth.Access
}

Export-ModuleMember -Function Connect-Delegated, Get-DelegatedAccessToken
