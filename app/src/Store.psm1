# File store for state, backups, audit logs, conflict reports, control switch and the run lock.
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

# Swap a file in one step: a crash, or another program reading it at that moment, never meets half a file.
function Write-FileSafely([string]$Path, [string]$Text) {
  $tmp = "$Path.$PID.tmp"
  try {
    [IO.File]::WriteAllText($tmp, $Text)
    for ($n = 0; ; $n++) {
      try { if ([IO.File]::Exists($Path)) { [IO.File]::Replace($tmp, $Path, [NullString]::Value) } else { [IO.File]::Move($tmp, $Path) }; return }
      catch { if ($n -ge 20) { throw }; Start-Sleep -Milliseconds 50 }      # somebody is reading it
    }
  } finally { if ([IO.File]::Exists($tmp)) { try { [IO.File]::Delete($tmp) } catch {} } }
}

# File store. Closure-based so TWO stores can exist at once (a local data folder and the shared exchange folder).
# The closures use only .NET calls (no module functions): closures cannot see module functions.
function New-FileStore([Parameter(Mandatory)][string]$Root) {
  [void](New-Item -ItemType Directory -Force -Path $Root)
  $Root = (Resolve-Path -LiteralPath $Root).ProviderPath      # ProviderPath: also right for \\server\share folders
  $utf8 = New-Object System.Text.UTF8Encoding($false)
  $full = { param($n) $p = [IO.Path]::Combine($Root, ($n -replace '/', [string][IO.Path]::DirectorySeparatorChar)); [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($p)); $p }.GetNewClosure()
  @{
    Kind    = 'file'
    Root    = $Root
    GetText = { param($n) $p = & $full $n; if ([IO.File]::Exists($p)) { [IO.File]::ReadAllText($p, $utf8) } else { $null } }.GetNewClosure()
    GetStamp = { param($n) $p = & $full $n; if ([IO.File]::Exists($p)) { $i = New-Object IO.FileInfo $p; "$($i.LastWriteTimeUtc.Ticks)-$($i.Length)" } else { '' } }.GetNewClosure()      # changes whenever the file does
    PutText = { param($n, $t) $p = & $full $n; $tmp = "$p.tmp"; [IO.File]::WriteAllText($tmp, $t, $utf8)
                # Replace swaps the file in one step, so a crash or power cut can never leave us without a state file
                if ([IO.File]::Exists($p)) { try { [IO.File]::Replace($tmp, $p, [NullString]::Value) } catch { [IO.File]::Copy($tmp, $p, $true); [IO.File]::Delete($tmp) } } else { [IO.File]::Move($tmp, $p) } }.GetNewClosure()
    Lock    = { param($n, $staleMinutes)
                $p = & $full $n
                if ([IO.File]::Exists($p)) {
                  # the lock names the process that made it: if that process is gone (window closed, crash), the lock is dead and can go
                  $owner = 0; try { [void][int]::TryParse([IO.File]::ReadAllText($p).Trim(), [ref]$owner) } catch { return $false }
                  $alive = $true
                  if ($owner) { try { $pr = [Diagnostics.Process]::GetProcessById($owner); $alive = $pr.ProcessName -match 'powershell|pwsh'; if ($alive) { try { $alive = $pr.StartTime -le [IO.File]::GetLastWriteTime($p).AddSeconds(5) } catch {} } } catch { $alive = $false } }      # started after the lock was made: Windows gave the old number to another program
                  else { $alive = ((Get-Date) - [IO.File]::GetLastWriteTime($p)).TotalMinutes -lt $staleMinutes }
                  if ($alive) { return $false }; [IO.File]::Delete($p)
                }
                try { $fs = [IO.File]::Open($p, 'CreateNew', 'Write'); $b = $utf8.GetBytes([string][Diagnostics.Process]::GetCurrentProcess().Id); $fs.Write($b, 0, $b.Length); $fs.Close(); return $true } catch { return $false } }.GetNewClosure()
    Unlock  = { param($n) $p = & $full $n; if ([IO.File]::Exists($p)) { [IO.File]::Delete($p) } }.GetNewClosure()
    # Delete files in one of my own sub-folders that are older than $days, always keeping the newest $keep
    Prune   = { param($dir, $days, $keep) $d = [IO.Path]::Combine($Root, $dir); if (-not [IO.Directory]::Exists($d)) { return }
                $n = 0; foreach ($f in @([IO.DirectoryInfo]::new($d).GetFiles() | Sort-Object LastWriteTime -Descending)) { $n++; if ($n -gt $keep -and $f.LastWriteTime -lt (Get-Date).AddDays(-$days)) { $f.Delete() } } }.GetNewClosure()
  }
}

function Get-StoreJson($Store, [string]$Name) { $t = & $Store.GetText $Name; if ($t) { ConvertTo-Hashtable ($t | ConvertFrom-Json) } else { $null } }
function Set-StoreJson($Store, [string]$Name, $Object) { & $Store.PutText $Name ($Object | ConvertTo-Json -Depth 20) }

# Everybody I sync with, from the settings: "peers" (a list) or "peer" (one address, or several separated by commas). At most four, so five people with me.
$script:MaxPeers = 4
function Get-Peers($Cfg) {
  $n = @(@($Cfg['peers']) + @($Cfg['peer']) | ForEach-Object { ([string]$_) -split '[\s,;]+' } | Where-Object { $_ } | ForEach-Object { $_.ToLowerInvariant() } | Select-Object -Unique)
  if ($n.Count -gt $script:MaxPeers) { throw "You can sync with at most $script:MaxPeers colleagues, but config.json lists $($n.Count)." }
  $n
}

Export-ModuleMember -Function Write-FileSafely, Get-Peers, ConvertTo-Hashtable, New-FileStore, Get-StoreJson, Set-StoreJson
