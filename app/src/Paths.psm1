# Where my settings and private data live: %LOCALAPPDATA%\ContactSync. Replacing or moving the program folder then loses nothing, and OneDrive does not upload them.
# Before 1.3 they were in the program folder (before that: next to it). They are used there until the window has moved them.
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')

function Get-DataHome { if ($env:CONTACTSYNC_HOME) { return $env:CONTACTSYNC_HOME }; Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'ContactSync' }      # (the variable is for the tests)
function Get-OldPlaces([string]$App) { [IO.Path]::GetFullPath($App); [IO.Path]::GetFullPath((Join-Path $App '..')) }
# A folder called "data" is only ours when something of ours is in it: the one next to the program could be anybody's
function Test-OurData([string]$Dir) { foreach ($n in 'state.json', 'control.json', 'auth.cache', 'contacts.cache', 'contacts-view.cache') { if ([IO.File]::Exists((Join-Path $Dir $n))) { return $true } }; $false }
function Get-OldData([string]$App) { foreach ($p in Get-OldPlaces $App) { $d = Join-Path $p 'data'; if (Test-OurData $d) { return $d } }; '' }

# One program at a time looks for the folder or moves it
function Invoke-WithMoveLock([scriptblock]$Do) {
  $m = New-Object Threading.Mutex $false, 'Local\ContactSync.Move'; $mine = $false
  try {
    try { $mine = $m.WaitOne(300000) } catch [Threading.AbandonedMutexException] { $mine = $true }
    if (-not $mine) { throw 'Contact Sync is still moving its data. Try again in a few minutes.' }
    & $Do
  } finally { if ($mine) { $m.ReleaseMutex() }; $m.Dispose() }
}
# The PC went off in the middle of copying: nothing was given up yet, so the old folder simply gets its name back
function Undo-HalfMove([string]$App) {
  foreach ($p in Get-OldPlaces $App) {
    $half = Join-Path $p 'data.moving'; $d = Join-Path $p 'data'
    if ((Test-OurData $half) -and -not [IO.Directory]::Exists($d)) { try { [IO.Directory]::Move($half, $d) } catch { throw "Your Contact Sync data is in $half and could not be put back: $($_.Exception.Message) Restart the PC and try again." } }
  }
}
# While a program uses the old folder it keeps a file open in it: Windows then refuses to move the folder. Let go when the process ends, however it ends.
function Use-OldFolder([string]$Dir) {
  if ([AppDomain]::CurrentDomain.GetData('ContactSync.InUse')) { return }
  try { [AppDomain]::CurrentDomain.SetData('ContactSync.InUse', [IO.File]::Open((Join-Path $Dir 'in-use'), 'OpenOrCreate', 'ReadWrite', 'ReadWrite')) } catch {}
}

function Find-Settings([string]$App) { foreach ($p in @(Get-OldPlaces $App) + @(Get-DataHome)) { $f = Join-Path $p 'config.json'; if ([IO.File]::Exists($f)) { return $f } }; Join-Path (Get-DataHome) 'config.json' }
# $Given: from the settings or the command line, always wins. Except the old folder after it was moved: a program started just before that still asks for it.
function Find-DataFolder([string]$App, [string]$Given) {
  $old = @(Get-OldPlaces $App | ForEach-Object { Join-Path $_ 'data' }); if ($Given) { $Given = [IO.Path]::GetFullPath($Given).TrimEnd('\') }
  if ($Given -and $old -notcontains $Given) { return $Given }
  Invoke-WithMoveLock {
    Undo-HalfMove $App; $d = if ($Given -and [IO.Directory]::Exists($Given)) { $Given } else { Get-OldData $App }
    if ($d) { Use-OldFolder $d; return $d }; Join-Path (Get-DataHome) 'data'
  }
}

function Copy-Checked([string]$From, [string]$To) {
  [void][IO.Directory]::CreateDirectory($To)
  foreach ($f in [IO.Directory]::GetFiles($From)) {
    $t = Join-Path $To ([IO.Path]::GetFileName($f)); [IO.File]::Copy($f, $t)
    if ((Get-FileHash -LiteralPath $f).Hash -ne (Get-FileHash -LiteralPath $t).Hash) { throw "The copy of $([IO.Path]::GetFileName($f)) is not the same." }
  }
  foreach ($d in [IO.Directory]::GetDirectories($From)) { Copy-Checked $d (Join-Path $To ([IO.Path]::GetFileName($d))) }
}
# A program that is just ending, or a virus scanner, lets go after a moment
function Rename-Folder([string]$From, [string]$To) { for ($n = 1; ; $n++) { try { [IO.Directory]::Move($From, $To); return } catch { if ($n -ge 8) { throw }; Start-Sleep -Milliseconds 400 } } }
# To another disk, or out of a OneDrive folder. The old folder goes only when every file has arrived.
function Move-ByCopy([string]$Old, [string]$New) {
  $half = "$Old.moving"; $part = "$New.partial"
  if ([IO.Directory]::Exists($part)) { [IO.Directory]::Delete($part, $true) }
  Rename-Folder $Old $half                                                           # refused while anything in it is open
  try { Copy-Checked $half $part; [IO.Directory]::Move($part, $New) }
  catch { $why = $_; try { if ([IO.Directory]::Exists($part)) { [IO.Directory]::Delete($part, $true) } } catch {}; Rename-Folder $half $Old; throw $why }
  try { [IO.Directory]::Move($half, "$Old.moved") } catch {}                         # from here on it is only a leftover
}

# Only the window calls this, when it starts. Gives @{ Moved; Why }: moved or not, and what went wrong. When it does not work everything stays where it was, and the next start tries again.
# Two sets of data are never mixed: with something in the new place already, the old one stays and goes on being used.
function Move-ToDataHome([string]$App) {
  $r = @{ Moved = $false; Why = '' }
  try {
    Invoke-WithMoveLock {
      Undo-HalfMove $App; $root = Get-DataHome; $new = Join-Path $root 'data'
      foreach ($p in Get-OldPlaces $App) { $left = Join-Path $p 'data.moved'; if ((Test-OurData $new) -and (Test-OurData $left)) { try { [IO.Directory]::Delete($left, $true) } catch {} } }
      $set = Find-Settings $App; $cfg = $null; if ([IO.File]::Exists($set)) { try { $cfg = ConvertTo-Hashtable ([IO.File]::ReadAllText($set) | ConvertFrom-Json) } catch {} }
      $own = $cfg -and $cfg['dataDir']; $old = if ($own) { '' } else { Get-OldData $App }
      if ($old -and [IO.Directory]::Exists($new)) { try { [IO.Directory]::Delete($new) } catch {} }      # only when it is empty
      if ($old -and -not [IO.Directory]::Exists($new)) {
        [void][IO.Directory]::CreateDirectory($root); $s = New-FileStore $old
        if (-not (& $s.Lock 'run.lock' 30)) { throw 'A sync is running.' }
        try {
          $same = [IO.Path]::GetPathRoot($old) -eq [IO.Path]::GetPathRoot([IO.Path]::GetFullPath($new))
          try { if (-not $same) { throw 'another disk' }; Rename-Folder $old $new } catch { Move-ByCopy $old $new }
        } finally { foreach ($d in $old, $new) { $l = Join-Path $d 'run.lock'; if ([IO.File]::Exists($l) -and ([IO.File]::ReadAllText($l)).Trim() -eq "$PID") { [IO.File]::Delete($l) } } }
        $r.Moved = $true; $left = "$old.moved"; if ([IO.Directory]::Exists($left)) { try { [IO.Directory]::Delete($left, $true) } catch {} }
      }
      # the settings follow their data, never without it
      $to = Join-Path $root 'config.json'
      if ($cfg -and $cfg['me'] -and $set -ne $to -and -not [IO.File]::Exists($to) -and -not ($(if (-not $own) { Get-OldData $App }))) {
        [void][IO.Directory]::CreateDirectory($root); [IO.File]::Move($set, $to); $r.Moved = $true
        if ([IO.File]::Exists("$set.last-good")) { try { [IO.File]::Delete("$to.last-good"); [IO.File]::Move("$set.last-good", "$to.last-good") } catch {} }
      }
    }
  } catch { $r.Why = [string]$_.Exception.Message }
  $r
}
Export-ModuleMember -Function Get-DataHome, Find-Settings, Find-DataFolder, Move-ToDataHome
