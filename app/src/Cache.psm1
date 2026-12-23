# Local caches of my own contacts, so they need not be downloaded again every time. Encrypted with Windows DPAPI: only this Windows user on this PC can read them.
# A cache is never needed: when it is missing, damaged or made for something else, the caller reads from Outlook instead.
#   contacts.cache       the contacts as Outlook sent them, used by GraphClient.psm1
#   contacts-view.cache  the list as the window shows it, used by Contacts.psm1 and the window
Set-StrictMode -Version 2.0
Add-Type -AssemblyName System.Security
$script:Utf8 = New-Object System.Text.UTF8Encoding($false)

# $Key says what the cache was made for (whose mailbox, which fields). Returns $null when there is nothing usable.
function Read-Cache([string]$Path, [string]$Key) {
  if (-not $Path -or -not [IO.File]::Exists($Path)) { return $null }
  try {
    $t = $script:Utf8.GetString([Security.Cryptography.ProtectedData]::Unprotect([IO.File]::ReadAllBytes($Path), $null, 'CurrentUser'))
    $n = $t.IndexOf("`n"); if ($n -lt 0 -or $t.Substring(0, $n) -cne $Key) { return $null }
    $t.Substring($n + 1) | ConvertFrom-Json
  } catch { $null }
}
# Swapped in one step; when another process is writing the same cache, that one wins. Returns whether it was written.
function Write-Cache([string]$Path, [string]$Key, $Object) {
  $tmp = "$Path.tmp"
  try {
    $b = [Security.Cryptography.ProtectedData]::Protect($script:Utf8.GetBytes("$Key`n" + ($Object | ConvertTo-Json -Depth 10 -Compress)), $null, 'CurrentUser')
    [IO.File]::WriteAllBytes($tmp, $b); if ([IO.File]::Exists($Path)) { [IO.File]::Replace($tmp, $Path, [NullString]::Value) } else { [IO.File]::Move($tmp, $Path) }; $true
  } catch { $false }
}
function Clear-ContactCache([string]$DataDir) { foreach ($n in 'contacts.cache', 'contacts-view.cache') { foreach ($x in '', '.tmp') { try { [IO.File]::Delete((Join-Path $DataDir "$n$x")) } catch {} } } }
Export-ModuleMember -Function Read-Cache, Write-Cache, Clear-ContactCache
