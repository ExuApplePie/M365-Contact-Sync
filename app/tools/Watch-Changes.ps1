<# Runs in the background while the Contact Sync window is open. Looks once a minute whether a colleague's file changed, and every few minutes whether
   my own contacts changed. Writes what it saw to <DataDir>\watch.json, and to watch-beat.json that it is alive and whether it could reach everything.
   It changes nothing else. Ends by itself when the window is gone. #>
param([string]$Config, [string]$DataDir, [Parameter(Mandatory)][int]$ParentId, [int]$PeerSeconds = 60, [int]$MineSeconds = 300)
$ErrorActionPreference = 'Stop'; $own = $null
trap { $m = [string]$_.Exception.Message; Write-Host "ERROR: $m"; if ($own) { try { Set-Beat $m } catch {} }; exit $(if ($m -like 'SIGN-IN-NEEDED*') { 3 } else { 1 }) }
$app = Split-Path -Parent $PSScriptRoot
foreach ($m in 'ContactMerge', 'Store', 'DeviceAuth', 'GraphClient', 'SharePointStore', 'Watch', 'Health') { Import-Module (Join-Path $app "src\$m.psm1") -Force }
. (Join-Path $PSScriptRoot 'Open-Mailbox.ps1')
try { [Diagnostics.Process]::GetCurrentProcess().PriorityClass = 'BelowNormal' } catch {}
$fails = 0; $lastOk = ''
function Set-Beat([string]$Problem) { Set-StoreJson $own.Store 'watch-beat.json' @{ at = (Get-Date).ToUniversalTime().ToString('o'); ok = (-not $Problem); lastOk = $script:lastOk; fails = $script:fails; failKind = $(if ($Problem) { Get-FailureKind $Problem } else { '' }) } }
$own = Open-OwnStore $app $Config $DataDir; $cfg = $own.Cfg; $peers = @(Get-Peers $cfg); $parent = [Diagnostics.Process]::GetProcessById($ParentId)
$client = Connect-OwnMailbox $cfg $own.Store -NoPrompt
$exchange = if ($cfg['sharePointSite']) { New-SharePointStore -SiteUrl $cfg['sharePointSite'] -Library $(if ($cfg['library']) { $cfg['library'] } else { 'Documents' }) -Folder $(if ($cfg['folder']) { $cfg['folder'] } else { 'ContactSync' }) -Token { Get-DelegatedAccessToken } } else { New-FileStore $cfg['exchangeDir'] }
$state = @{ peer = $null; mine = 0; link = $null }; $nextPeer = $nextMine = [datetime]::MinValue
while (-not $parent.HasExited) {
  if ((Get-Date) -ge $nextPeer) {
    $mine = (Get-Date) -ge $nextMine; $nextPeer = (Get-Date).AddSeconds($PeerSeconds)
    try {
      if ((Update-WatchState $client $exchange $peers $state -Mine:$mine) -or -not (& $own.Store.GetText 'watch.json')) { Set-StoreJson $own.Store 'watch.json' @{ peer = $state.peer; mine = $state.mine } }; if ($mine) { $nextMine = (Get-Date).AddSeconds($MineSeconds) }
      if ($fails -ge 3) { Write-Activity $own.Store @{ kind = 'watch'; status = 'ok' } }; $fails = 0; $lastOk = (Get-Date).ToUniversalTime().ToString('o'); Set-Beat ''
    } catch {                                                                        # offline, asleep, busy: just wait and try again
      $m = [string]$_.Exception.Message; $fails++; $state.link = $(if ($m -match '\(410\)') { $null } else { $state.link })      # 410: Outlook has forgotten where we were, start again
      if ($fails -eq 3) { Write-Activity $own.Store @{ kind = 'watch'; status = 'failed'; error = $m } }; try { Set-Beat $m } catch {}
      if ((Get-FailureKind $m) -eq 'signin') { throw 'SIGN-IN-NEEDED: please open Contact Sync and sign in.' }
      $nextPeer = (Get-Date).AddSeconds([Math]::Max($PeerSeconds, 5) * [Math]::Min($fails, 5))
    }
  }
  [void]$parent.WaitForExit(1000)
}
