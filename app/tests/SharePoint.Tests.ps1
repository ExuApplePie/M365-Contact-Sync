<#
  Tests the SharePoint exchange store against an in-memory fake of the Graph/SharePoint calls it makes.
  Proves the logic (site and library lookup, URL building, folder auto-creation, missing file = $null, round trip incl. non-ASCII).
  It cannot prove real SharePoint behaviour: that is checked on the first live run.   .\tests\SharePoint.Tests.ps1
#>
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..\src\SharePointStore.psm1') -Force
$script:pass = 0; $script:fail = 0
function Check($ok, [string]$name, $detail = '') { if ($ok) { $script:pass++ } else { $script:fail++; Write-Host "FAIL: $name $detail" -ForegroundColor Red } }

$global:Drive = @{ files = @{}; folders = @{}; calls = @(); libraryName = 'Documents' }
$fake = {
  param($m, $u, $b, $t)
  $global:Drive.calls += "$m $u"
  if ($t -ne 'tok') { return @{ Status = 401; Text = '' } }
  if ($u -match '/sites/contoso\.sharepoint\.com:/sites/Firm\?') { return @{ Status = 200; Text = '{"id":"site1"}' } }
  if ($u -match '/sites/site1/drives\?') { return @{ Status = 200; Text = (@{ value = @(@{ id = 'drv1'; name = $global:Drive.libraryName }) } | ConvertTo-Json -Compress) } }
  if ($u -match '/sites/site1/drive\?') { return @{ Status = 200; Text = '{"id":"drv1"}' } }
  if ($u -match '/drives/drv1/root/children$' -and $m -eq 'POST') { $n = ($b | ConvertFrom-Json).name; if ($global:Drive.folders.ContainsKey($n)) { return @{ Status = 409; Text = '' } }; $global:Drive.folders[$n] = 1; return @{ Status = 201; Text = '{}' } }
  if ($u -match '/drives/drv1/root:/([^:?]+)\?\$select=id,cTag,eTag$') { $path = [uri]::UnescapeDataString($Matches[1]); if ($global:Drive.files.ContainsKey($path)) { return @{ Status = 200; Text = (@{ id = '1'; cTag = "c$($global:Drive.files[$path].GetHashCode())"; eTag = 'e' } | ConvertTo-Json) } } else { return @{ Status = 404; Text = '' } } }
  if ($u -match '/drives/drv1/root:/([^:]+):/content$') {
    $path = [uri]::UnescapeDataString($Matches[1]); $folder = $path.Split('/')[0]
    if ($m -eq 'GET') { if ($global:Drive.files.ContainsKey($path)) { return @{ Status = 200; Text = $global:Drive.files[$path] } } else { return @{ Status = 404; Text = '' } } }
    if ($m -eq 'PUT') { if (-not $global:Drive.folders.ContainsKey($folder)) { return @{ Status = 404; Text = '' } }; $global:Drive.files[$path] = $b; return @{ Status = 201; Text = '{}' } }
  }
  @{ Status = 400; Text = "unexpected $m $u" }
}
$tokenOk = { 'tok' }

$ex = New-SharePointStore -SiteUrl 'https://contoso.sharepoint.com/sites/Firm' -Library 'Documents' -Folder 'ContactSync' -Token $tokenOk -Transport $fake
Check ($null -eq (& $ex.GetText 'snapshot-a@f.com.json')) 'missing file reads as null (no error)'
$text = "{`"n`":`"Caf$([char]0xE9) $([char]0x2013) na$([char]0xEF)ve`"}"
& $ex.PutText 'snapshot-a@f.com.json' $text
Check ($global:Drive.folders.ContainsKey('ContactSync')) 'missing folder is created on first write'
Check ((& $ex.GetText 'snapshot-a@f.com.json') -eq $text) 'round trip incl. non-ASCII'
Check ($global:Drive.files.ContainsKey('ContactSync/snapshot-a@f.com.json')) 'file lands in the named folder, exact name'
$s1 = & $ex.GetStamp 'snapshot-a@f.com.json'; $s2 = & $ex.GetStamp 'snapshot-a@f.com.json'
& $ex.PutText 'snapshot-a@f.com.json' 'v2'
Check ($s1 -and $s1 -eq $s2 -and (& $ex.GetStamp 'snapshot-a@f.com.json') -ne $s1 -and (& $ex.GetStamp 'nope.json') -eq '') 'the stamp changes only when the file does; no file, no stamp'
Check ((& $ex.GetText 'snapshot-a@f.com.json') -eq 'v2') 'overwrite replaces content'
Check (($global:Drive.calls | Where-Object { $_ -match '/sites/' }).Count -le 3) 'site and library looked up once, then cached' ($global:Drive.calls -join ' | ')
Check ((& $ex.Lock 'x' 30) -eq $true) 'lock is a no-op (single writer per file)'

# library with a localized default name still works
$global:Drive = @{ files = @{}; folders = @{}; calls = @(); libraryName = 'Dokumente' }
$ex2 = New-SharePointStore -SiteUrl 'https://contoso.sharepoint.com/sites/Firm' -Folder 'ContactSync' -Token $tokenOk -Transport $fake
& $ex2.PutText 'a.json' 'x'
Check ((& $ex2.GetText 'a.json') -eq 'x') 'default library found even if the site names it differently'

# nested folder, wrong token surfaces as an error, wrong library is explicit
$global:Drive = @{ files = @{}; folders = @{}; calls = @(); libraryName = 'Documents' }
$ex3 = New-SharePointStore -SiteUrl 'https://contoso.sharepoint.com/sites/Firm' -Library 'Nonexistent' -Token $tokenOk -Transport $fake
$msg = ''; try { & $ex3.GetText 'a.json' } catch { $msg = $_.Exception.Message }
Check ($msg -match "library 'Nonexistent' not found") 'unknown library gives a clear error' $msg
$ex4 = New-SharePointStore -SiteUrl 'https://contoso.sharepoint.com/sites/Firm' -Token { 'bad' } -Transport $fake
$msg = ''; try { & $ex4.GetText 'a.json' } catch { $msg = $_.Exception.Message }
Check ($msg -match 'no access|401') 'bad token is an error, not an empty result' $msg

Write-Host "`n$script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
