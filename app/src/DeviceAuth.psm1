# Delegated sign-in for running the sync by hand from a PC: the signed-in person's own rights, nothing more.
# Device-code flow (works in plain Windows PowerShell 5.1, no modules). Refreshes silently while a run is going.
Set-StrictMode -Version 2.0
# Windows PowerShell 5.1 defaults to old TLS versions; Microsoft only accepts TLS 1.2+. Without this, requests fail now and then with "underlying connection was closed".
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}

# ---- optional saved sign-in: the refresh token, encrypted with Windows DPAPI (only THIS Windows user on THIS PC can read it)
function Protect-Secret([string]$Text) { ConvertTo-SecureString $Text -AsPlainText -Force | ConvertFrom-SecureString }
function Unprotect-Secret([string]$Blob) {
  $sec = ConvertTo-SecureString $Blob
  $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
  try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}
function Save-AuthCache {
  if (-not $script:Auth.ContainsKey('CachePath') -or -not $script:Auth.CachePath -or -not $script:Auth.Refresh) { return }
  try {
    $o = [ordered]@{ tenant = $script:Auth.Tenant; clientId = $script:Auth.ClientId; scope = $script:Auth.Scope; refresh = (Protect-Secret $script:Auth.Refresh) }
    $dir = Split-Path $script:Auth.CachePath; if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Force $dir) }
    [IO.File]::WriteAllText($script:Auth.CachePath, ($o | ConvertTo-Json))
  } catch { Write-Warning "Could not save the sign-in for next time: $($_.Exception.Message)" }
}
function Read-AuthCache([string]$Path, [string]$Tenant, [string]$ClientId, [string]$Scope) {
  if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
  try {
    $o = [IO.File]::ReadAllText($Path) | ConvertFrom-Json
    if ($o.tenant -ne $Tenant -or $o.clientId -ne $ClientId -or $o.scope -ne $Scope) { return $null }
    Unprotect-Secret $o.refresh
  } catch { $null }
}
function Disconnect-Delegated([string]$CachePath) { if ($CachePath -and (Test-Path -LiteralPath $CachePath)) { Remove-Item -LiteralPath $CachePath -Force } }

function Connect-Delegated {
  param(
    [string]$Tenant = 'organizations',
    [string]$ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e',   # Microsoft's public "Microsoft Graph Command Line Tools" app
    [string]$Scope = 'https://graph.microsoft.com/Contacts.ReadWrite offline_access',
    [string]$CachePath = '',       # when given, the sign-in is saved there (encrypted) so next time no code is needed
    [switch]$NoPrompt              # automatic runs: nobody is there to type a code, so fail instead of waiting
  )
  $base = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0"
  $saved = Read-AuthCache $CachePath $Tenant $ClientId $Scope
  if ($saved) {
    try {
      $t = Invoke-RestMethod -TimeoutSec 100 -Method Post -Uri "$base/token" -Body @{ grant_type = 'refresh_token'; client_id = $ClientId; refresh_token = $saved; scope = $Scope }
      $script:Auth = @{ Base = $base; Tenant = $Tenant; ClientId = $ClientId; Scope = $Scope; CachePath = $CachePath; Access = $t.access_token
                        Refresh = $(if ($t.refresh_token) { $t.refresh_token } else { $saved }); Expires = (Get-Date).AddSeconds([int]$t.expires_in) }
      $me = Invoke-RestMethod -TimeoutSec 100 -Uri 'https://graph.microsoft.com/v1.0/me?$select=userPrincipalName,mail' -Headers @{ Authorization = "Bearer $($t.access_token)" }
      Save-AuthCache
      Write-Host "`n[OK] Signed in automatically as $($me.userPrincipalName) (saved sign-in, no code needed)." -ForegroundColor Green
      return @{ Upn = $me.userPrincipalName; Mail = $me.mail }
    } catch {
      $answered = $false; try { $answered = ($null -ne $_.Exception.Response) } catch {}
      if (-not $answered) { throw "No connection to Microsoft 365. Check the internet connection and try again. ($($_.Exception.Message))" }      # do not ask for a new sign-in just because the PC is offline
      Write-Host '   The saved sign-in is no longer valid (it expired or was revoked). Signing in again.' -ForegroundColor Yellow }
  }
  if ($NoPrompt) { throw 'SIGN-IN-NEEDED: please open Contact Sync and sign in.' }
  $dc = Invoke-RestMethod -TimeoutSec 100 -Method Post -Uri "$base/devicecode" -Body @{ client_id = $ClientId; scope = $Scope }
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
      $t = Invoke-RestMethod -TimeoutSec 100 -Method Post -Uri "$base/token" -Body @{
        grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; client_id = $ClientId; device_code = $dc.device_code }
      $script:Auth = @{ Base = $base; Tenant = $Tenant; ClientId = $ClientId; Scope = $Scope; CachePath = $CachePath; Access = $t.access_token; Refresh = $t.refresh_token; Expires = (Get-Date).AddSeconds([int]$t.expires_in) }
      $me = Invoke-RestMethod -TimeoutSec 100 -Uri 'https://graph.microsoft.com/v1.0/me?$select=userPrincipalName,mail' -Headers @{ Authorization = "Bearer $($t.access_token)" }
      if ($CachePath) { Save-AuthCache }
      $note = if ($CachePath) { ' Saved for next time: no code needed.' } else { '' }
      Write-Host "`n[OK] Authentication successful: signed in as $($me.userPrincipalName).$note" -ForegroundColor Green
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
    $t = $null
    for ($try = 0; $try -lt 4 -and -not $t; $try++) {
      try { $t = Invoke-RestMethod -TimeoutSec 100 -Method Post -Uri "$($script:Auth.Base)/token" -Body @{ grant_type = 'refresh_token'; client_id = $script:Auth.ClientId; refresh_token = $script:Auth.Refresh; scope = $script:Auth.Scope } }
      catch { $hasResp = $false; try { $hasResp = ($null -ne $_.Exception.Response) } catch {}; if ($hasResp -or $try -ge 3) { throw }; Start-Sleep -Seconds (2 * ($try + 1)) }
    }
    $script:Auth.Access = $t.access_token; if ($t.refresh_token) { $script:Auth.Refresh = $t.refresh_token }
    $script:Auth.Expires = (Get-Date).AddSeconds([int]$t.expires_in)
    Save-AuthCache
  }
  $script:Auth.Access
}

# The live test (tools\Test-Live.ps1) is signed in as two people at once: take the current sign-in out, and put it back later.
function Get-DelegatedSession { $script:Auth }
function Use-DelegatedSession($Session) { $script:Auth = $Session }
Export-ModuleMember -Function Connect-Delegated, Get-DelegatedAccessToken, Disconnect-Delegated, Get-DelegatedSession, Use-DelegatedSession
