# What happened, is everything still working, and when should a person be told? One line per run goes to logs\activity.jsonl (counts and reasons, no
# contact details); everything the Activity page and the notifications say is worked out from those lines, so there is no second record that can disagree.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')

# Add one line to a log that several programs may use at once. Past $MaxBytes the older half goes, so it can never fill the disk.
function Add-CappedLine([string]$Path, [string]$Line, [int]$MaxBytes = 524288) {
  $utf8 = New-Object Text.UTF8Encoding($false); [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
  for ($n = 0; $n -lt 40; $n++) {
    try { $f = [IO.File]::Open($Path, 'OpenOrCreate', 'ReadWrite', 'None') } catch [IO.IOException] { Start-Sleep -Milliseconds 50; continue }
    try {
      if ($f.Length -gt $MaxBytes) {
        $b = New-Object byte[] $f.Length; [void]$f.Read($b, 0, $b.Length); $t = $utf8.GetString($b); $t = $t.Substring($t.IndexOf("`n", [int]($t.Length / 2)) + 1)
        $f.SetLength(0); $b = $utf8.GetBytes($t); $f.Write($b, 0, $b.Length)
      }
      # a line that was cut off by a power cut must not spoil the next one
      if ($f.Length) { [void]$f.Seek(-1, 'End'); if ($f.ReadByte() -ne 10) { $f.WriteByte(10) } }; [void]$f.Seek(0, 'End')
      $b = $utf8.GetBytes(($Line -replace '[\r\n]+', ' ') + "`n"); $f.Write($b, 0, $b.Length); return
    } finally { $f.Dispose() }
  }
}

# The kind of problem decides what to tell the person and whether trying again by itself makes sense.
function Get-FailureKind([string]$Message) {
  if ($Message -match 'SIGN-IN-NEEDED|You signed in as|Sign-in timed out|\binvalid_grant\b') { 'signin' }
  elseif ($Message -match 'A sync is running|Another run is active') { 'busy' }
  elseif ($Message -match 'throttled|\(429\)|\(50[0234]\)|temporarily') { 'busy' }
  elseif ($Message -match 'No connection|underlying connection|unexpected error occurred on a send|forcibly closed|connection reset|could not be established|timed out|timeout|unable to connect|temporary failure|could not be resolved|No such host|request was aborted') { 'offline' }
  elseif ($Message -match '\(40[13]\)|no access|Forbidden|Unauthorized|Access to the path') { 'access' }
  elseif ($Message -match 'config\.json|Say who you are|Say where to exchange|SharePoint site not found|Document library|are the same\. Check|sync with at most') { 'settings' }
  else { 'other' }
}
function Format-Failure([string]$Kind) {
  switch ($Kind) {
    'signin'   { 'You need to sign in again. Open Contact Sync and press Check for changes.' }
    'offline'  { 'There was no connection to Microsoft 365. It tries again by itself.' }
    'busy'     { 'Microsoft 365 or another sync was busy. It tries again by itself.' }
    'access'   { 'Microsoft 365 refused access. Ask your administrator whether your access to the shared site has changed.' }
    'settings' { 'Something in the settings is not right. Open Settings in Contact Sync and check the addresses.' }
    default    { 'Something unexpected went wrong. If it keeps happening, press Report for support on the Activity page.' }
  }
}

# $Entry: kind = auto|live|send|look|check|sync|deletes|contacts|restore|watch, status = failed or what the engine said, plus counts
function Write-Activity($Store, $Entry) {
  try {
    $e = [ordered]@{ at = (Get-Date).ToUniversalTime().ToString('o') }; foreach ($k in $Entry.Keys) { if ($null -ne $Entry[$k] -and "$($Entry[$k])" -ne '') { $e[$k] = $Entry[$k] } }
    if ($e['error']) { $e['failKind'] = Get-FailureKind $e['error'] }
    Add-CappedLine (Join-Path $Store.Root 'logs\activity.jsonl') ($e | ConvertTo-Json -Compress -Depth 4)
  } catch { Write-Warning "Could not write the activity log: $($_.Exception.Message)" }      # logging must never stop a sync
}
function Read-Activity($Store, [int]$Last = 400) {      # newest first
  $p = Join-Path $Store.Root 'logs\activity.jsonl'; if (-not [IO.File]::Exists($p)) { return }
  $l = $null; for ($n = 0; $n -lt 20 -and $null -eq $l; $n++) { try { $l = [IO.File]::ReadAllLines($p) } catch { Start-Sleep -Milliseconds 25 } }; if (-not $l) { return }
  for ($i = $l.Count - 1; $i -ge [Math]::Max(0, $l.Count - $Last); $i--) { try { $e = ConvertTo-Hashtable ($l[$i] | ConvertFrom-Json); if ($e -and $e['at'] -and $e['kind']) { $e } } catch {} }      # a damaged line is skipped
}
$script:SyncKinds = 'auto', 'live', 'send', 'look', 'check', 'sync', 'deletes'
$script:Fine = 'ok', 'errors', 'needs-approval', 'plan-changed', 'cancelled', 'aborted-write-cap'      # the run itself worked: everything could be reached and read
function Get-Health($Store, [datetime]$Now = (Get-Date).ToUniversalTime()) {
  $h = @{ lastOk = $null; fails = 0; since = $null; failKind = ''; status = ''; failed = 0; count = 0 }
  foreach ($e in @(Read-Activity $Store)) {
    if ($e['kind'] -notin $script:SyncKinds -or $e['status'] -in 'locked', 'disabled') { continue }; $h.count++
    if (-not $h.status) { $h.status = $e['status'] }
    if ($e['status'] -in $script:Fine) { $h.lastOk = ([datetime]$e['at']).ToUniversalTime(); if ($h.fails -eq 0 -and $e['status'] -eq 'errors') { $h.failed = [int]$e['failed'] }; break }
    $h.fails++; $h.since = ([datetime]$e['at']).ToUniversalTime(); if ($h.fails -eq 1) { $h.failKind = $(if ($e['status'] -eq 'failed') { [string]$e['failKind'] } else { [string]$e['status'] }) }
  }
  $h.downHours = if ($h.fails) { ($Now - $(if ($h.lastOk) { $h.lastOk } else { $h.since })).TotalHours } else { 0 }
  $h
}
# What is wrong right now, in words. $PeerLast = when the colleague last synced, $Task = what Get-AutoSyncInfo says ($null = automatic sync is off)
function Get-Issues($Health, [string]$Peer, [string]$PeerLast, $Task, [datetime]$Now = (Get-Date).ToUniversalTime(), [string]$Silent = $Peer, [string]$Bad = $Peer) {      # in a group: who has been silent, whose file is bad
  $k = $Health.failKind; if (-not $Silent) { $Silent = $Peer }; if (-not $Bad) { $Bad = $Peer }
  if ($k -eq 'signin') { @{ level = 'bad'; id = 'signin'; title = 'You need to sign in again'; text = 'Until then nothing is sent or received. Press Sync, then Check for changes.' } }
  elseif ($k -in 'peer-snapshot-newer', 'peer-snapshot-outdated', 'peer-snapshot-old', 'peer-snapshot-invalid') {
    if ($k -ne 'peer-snapshot-invalid' -or $Health.fails -ge 3) { @{ level = 'warn'; id = $k; title = "$Bad's file cannot be used"; text = $(switch ($k) { 'peer-snapshot-newer' { "$Bad has a newer version of Contact Sync. Update this PC too." } 'peer-snapshot-outdated' { "$Bad still has an older version of Contact Sync. Update that PC too; until then nothing is received from there." } 'peer-snapshot-old' { "It is older than the one you had. Ask $Bad to sync once; that repairs it." } default { "It has been incomplete or damaged $($Health.fails) times in a row. Ask $Bad to sync once." } }) } } }
  elseif ($Health.fails -and ($k -notin 'offline', 'busy' -or $Health.fails -ge 3 -or $Health.downHours -ge 24)) { @{ level = $(if ($Health.downHours -ge 24 -or $k -notin 'offline', 'busy') { 'bad' } else { 'warn' }); id = $k; title = "Syncing does not work at the moment"; text = (Format-Failure $k) } }
  if ($Health.failed) { @{ level = 'warn'; id = 'errors'; title = "$($Health.failed) contact(s) could not be updated"; text = 'Everything else was synced. They are tried again at every sync. Open the full log to see which ones.' } }
  if ($Task -and -not $Task.works) { @{ level = 'warn'; id = 'task'; title = 'The automatic sync does not start'; text = 'Switch Sync automatically off and on again (bottom left). That sets it up anew.' } }
  if ($PeerLast -and ($Now - ([datetime]$PeerLast).ToUniversalTime()).TotalDays -ge 7) { @{ level = 'warn'; id = 'peer-silent'; title = "$Silent has not synced for $([int][Math]::Floor(($Now - ([datetime]$PeerLast).ToUniversalTime()).TotalDays)) days"; text = "Your changes are ready, but $Silent only gets them after a sync. Ask whether everything works there." } }
}
# Should an automatic run disturb the person? $null = no. A short loss of connection is normal on a laptop, so that is only reported after a day.
function Get-Notice($Health, $Issues, [string[]]$Todo) {
  foreach ($i in @($Issues | Where-Object { $_ })) {
    if ($i.id -in 'offline', 'busy' -and $Health.downHours -lt 24) { continue }
    if ($i.id -in 'peer-silent', 'task') { continue }
    return @{ title = "Contact Sync: $($i.title.Substring(0, 1).ToLower() + $i.title.Substring(1))"; text = "$($i.text) Click to open."; key = "problem:$($i.id)"; hours = 24 }
  }
  if (@($Todo | Where-Object { $_ }).Count) { return @{ title = 'Contact Sync needs you'; text = ($Todo -join ', ') + '. Click to open.'; key = "todo:$($Todo -join '|')"; hours = 24 } }
  $s = @($Issues | Where-Object { $_ -and $_.id -eq 'peer-silent' })[0]; if ($s) { return @{ title = "Contact Sync: $($s.title)"; text = $s.text; key = 'peer-silent'; hours = 168 } }
}

# One line for the Activity page
function Format-Activity($E, [string]$Peer) {
  $n = { param($c, $w) "$c $w$(if ($c -ne 1) { 's' })" }; $in = [int]$E['in']; $out = [int]$E['out']; $kind = $E['kind']
  $who = switch ($kind) { 'auto' { 'Automatic sync' } 'live' { 'Sync while the window was open' } 'send' { 'Sending after a save' } 'look' { 'Background check' } 'check' { 'Check for changes' } 'sync' { 'Sync' } 'deletes' { 'Your decisions about deletes' } 'contacts' { 'Change in Contacts' } 'restore' { 'Restore' } 'watch' { 'Connection' } default { $kind } }
  switch ($E['status']) {
    'failed' { return @{ level = $(if ($E['failKind'] -in 'offline', 'busy') { 'warn' } else { 'bad' }); title = $(if ($kind -eq 'watch') { 'Connection lost' } else { "$who did not work" }); text = $(if ($kind -in 'contacts', 'restore') { [string]$E['error'] } else { $x = Format-Failure $E['failKind']; if ($kind -in 'check', 'sync', 'deletes') { $x.Replace('It tries again by itself.', 'Nothing was lost; please try again.') } else { $x } }) } }
    'locked' { return @{ level = ''; title = "$who skipped"; text = 'Another sync was still running.' } }
    'disabled' { return @{ level = 'warn'; title = "$who skipped"; text = 'Syncing is switched off on this PC.' } }
    'needs-approval' { return @{ level = 'warn'; title = "$who stopped to ask you"; text = 'There were more changes than it may make by itself. Nothing was changed.' } }
    { $_ -in 'plan-changed', 'cancelled', 'aborted-write-cap' } { return @{ level = ''; title = "$who stopped"; text = 'Nothing was changed.' } }
    'peer-snapshot-newer' { return @{ level = 'warn'; title = "${who}: only half done"; text = "Another PC has a newer version of Contact Sync, so not everything was received." } }
    'peer-snapshot-outdated' { return @{ level = 'warn'; title = "${who}: only half done"; text = 'Another PC still has an older version of Contact Sync, so nothing was received from it.' } }
    { $_ -like 'peer-snapshot-*' } { return @{ level = 'warn'; title = "${who}: only half done"; text = "A colleague's file could not be used, so nothing was received from it." } }
  }
  $p = @(); $bad = [int]$E['failed']
  switch ($kind) {
    'watch' { return @{ level = 'good'; title = 'Connection is back'; text = '' } }
    'contacts' { return @{ level = $(if ($bad) { 'warn' } else { 'good' }); title = $(switch ($E['op']) { 'create' { 'Contact added' } 'share' { 'Sharing changed' } 'delete' { 'Contact deleted or marked' } 'keep' { 'Delete taken back' } default { 'Contact edited' } }); text = $(if ($bad) { "$bad could not be saved." } else { '' }) } }
    'restore' { return @{ level = 'good'; title = 'Contacts put back from a backup'; text = '' } }
    'deletes' { $p += "$(& $n ($in + $out) 'decision') carried out" }
    { $_ -in 'look', 'check' } { if ($in) { $p += "$(& $n $in 'change') to receive" }; if ($out) { $p += "$(& $n $out 'change') to send" } }
    default { if ($in) { $p += "$(& $n $in 'change') received" }; if ($out) { $p += "$(& $n $out 'change') sent to $Peer" } }
  }
  if ($bad) { $p += "$bad could not be updated" }; if ([int]$E['todo']) { $p += "$([int]$E['todo']) waiting for you" }; if ($E['repaired']) { $p += 'a damaged file was repaired' }
  @{ level = $(if ($bad) { 'warn' } else { 'good' }); title = $who; text = $(if ($p.Count) { $t = $p -join ', '; $t.Substring(0, 1).ToUpper() + $t.Substring(1) + '.' } else { 'Nothing had changed.' }) }
}

# The same program on all PCs? Compare this short code.
function Get-ProgramCode([string]$AppDir) {
  $sha = [Security.Cryptography.SHA256]::Create(); $t = @(foreach ($d in '', 'src', 'tools', 'ui') { $p = Join-Path $AppDir $d; if ([IO.Directory]::Exists($p)) { foreach ($f in @([IO.Directory]::GetFiles($p) | Where-Object { $_ -match '\.(ps1|psm1|xaml)$' } | Sort-Object { [IO.Path]::GetFileName($_) })) { "$([IO.Path]::GetFileName($f))=" + [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([IO.File]::ReadAllText($f).Replace("`r`n", "`n")))) } } }) -join "`n"
  ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($t))) -replace '-', '').Substring(0, 8).ToLower()
}
function Hide-Private([string]$T) { ($T -replace '[^\s"''<>/\\:;,()=]+@[^\s"''<>/\\:;,()]+', '<address>') -replace 'https://[^\s"'']+', '<web address>' -replace '(?i)\b[A-Z]:\\[^\r\n"''(]*', '<folder> ' -replace '\b[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\b', '<id>' }
# Everything someone needs to help, and nothing about contacts: no names, addresses, notes, web addresses or sign-in data.
function New-SupportReport($Store, $Cfg, [string]$AppDir, $Issues, $Task) {
  $L = New-Object Collections.ArrayList; $add = { param($x) [void]$L.Add([string]$x) }; $h = Get-Health $Store; $iso = { param($d) if ($d) { $d.ToString('yyyy-MM-dd HH:mm') + ' UTC' } else { 'never' } }
  & $add 'CONTACT SYNC: REPORT FOR SUPPORT'; & $add 'Contains no contact details, email addresses or passwords.'; & $add ''
  & $add "Made:            $((Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm')) UTC"; & $add "Program code:    $(Get-ProgramCode $AppDir)   (should be the same on every PC)"
  & $add "Windows:         $([Environment]::OSVersion.Version)   PowerShell $($PSVersionTable.PSVersion)"
  & $add "Exchange by:     $(if ($Cfg['sharePointSite']) { 'SharePoint' } else { 'a folder' }), colleagues: $(@(Get-Peers $Cfg).Count), own app registration: $([bool]$Cfg['clientId']), narrow access: $([bool]$Cfg['sitesSelected'])"
  $c = try { Get-StoreJson $Store 'control.json' } catch { $null }; & $add "Real syncs:      $(if ($c) { "allowed: $($c['dryRun'] -eq $false), switched on: $($c['enabled'] -ne $false)" } else { 'control file missing or damaged' })"
  & $add "Automatic sync:  $(if ($Task) { "on, state $($Task.state), last run $($Task.last), result $($Task.result), next run $($Task.next)" } else { 'off' })"
  & $add "Last success:    $(& $iso $h.lastOk)   failures since then: $($h.fails) $($h.failKind)"
  $s = try { Get-StoreJson $Store 'state.json' } catch { $null }; if ($s) { & $add "Linked contacts: $(@($s['pairs'].Keys).Count)   shared file version: mine $($s['published']['generation']), the others' $(if ($s['peerGenerations']) { @($s['peerGenerations'].Values) -join ', ' })" } else { & $add 'Memory (state):  missing or damaged' }
  & $add ''; & $add 'PROBLEMS NOW'; $any = @($Issues | Where-Object { $_ }); if ($any.Count) { foreach ($i in $any) { & $add "  $($i.id)" } } else { & $add '  none' }
  & $add ''; & $add 'LAST RUNS (newest first, UTC)'
  foreach ($e in @(Read-Activity $Store 80)) { & $add ('  ' + ([datetime]$e['at']).ToUniversalTime().ToString('MM-dd HH:mm:ss') + "  $(([string]$e['kind']).PadRight(9))$($e['status'])" + $(foreach ($k in 'run', 'ms', 'in', 'out', 'todo', 'failed', 'failKind', 'attempt', 'repaired') { if ($e.ContainsKey($k)) { "  $k=$($e[$k])" } }) + $(if ($e['error'] -and $e['kind'] -notin 'contacts', 'restore') { "  $(Hide-Private $e['error'])" })) }
  & $add ''; & $add 'FILES'; foreach ($f in @([IO.DirectoryInfo]::new($Store.Root).GetFiles() | Sort-Object Name)) { & $add "  $($f.Name.PadRight(28)) $($f.Length) bytes, $($f.LastWriteTimeUtc.ToString('yyyy-MM-dd HH:mm'))" }
  ($L -join "`r`n") + "`r`n"
}

# A small file that cannot be read any more (power cut, full disk) is put aside, so one bad file does not stop every sync from now on. Call it only when nobody
# else is writing. What each file means when it is gone: state = rebuilt from my own shared file; decisions = asked again; control = back to "ask first".
function Repair-JsonFile($Store, [string]$Name) {
  $p = Join-Path $Store.Root $Name; if (-not [IO.File]::Exists($p)) { return $false }
  for ($n = 0; $n -lt 3; $n++) {
    try { $t = [IO.File]::ReadAllText($p) } catch { return $false }                    # in use or not allowed is not the same as damaged
    try { if ($t.Trim()) { $o = $t | ConvertFrom-Json; if ($o -is [pscustomobject]) { return $false } } } catch {}; Start-Sleep -Milliseconds 150
  }
  $to = "$p.damaged-$((Get-Date).ToString('yyyyMMdd-HHmmss'))"; if ([IO.File]::Exists($to)) { [IO.File]::Delete($to) }; [IO.File]::Move($p, $to); $true
}
Export-ModuleMember -Function Add-CappedLine, Get-FailureKind, Format-Failure, Write-Activity, Read-Activity, Get-Health, Get-Issues, Get-Notice, Format-Activity, Get-ProgramCode, New-SupportReport, Repair-JsonFile
