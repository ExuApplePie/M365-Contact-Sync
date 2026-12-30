# A small Windows notification for the automatic sync. The same message is shown at most once a day (or as long as the caller says), so it does not nag.
Set-StrictMode -Version 2.0
function Read-Notified([string]$DataDir) { $h = @{}; $f = Join-Path $DataDir 'notified.json'; if ([IO.File]::Exists($f)) { try { foreach ($p in ([IO.File]::ReadAllText($f) | ConvertFrom-Json).PSObject.Properties) { $h[$p.Name] = [string]$p.Value } } catch {} }; $h }
function Save-Notified([string]$DataDir, $H) { [IO.File]::WriteAllText((Join-Path $DataDir 'notified.json'), ($H | ConvertTo-Json)) }
function Test-NoticeDue([string]$DataDir, [string]$Key, [int]$Hours = 24) {
  $h = Read-Notified $DataDir; $now = (Get-Date).ToUniversalTime(); $t = [datetime]::MinValue
  if ($h.ContainsKey($Key) -and [datetime]::TryParse($h[$Key], [ref]$t) -and ($now - $t.ToUniversalTime()).TotalHours -lt $Hours) { return $false }
  $h[$Key] = $now.ToString('o'); Save-Notified $DataDir $h; $true
}
# Everything is fine again: the next problem is news. How long the colleague has been silent has nothing to do with my own runs, so that is remembered.
function Clear-SyncNotice([string]$DataDir) { $h = Read-Notified $DataDir; $n = $h.Count; foreach ($k in @($h.Keys)) { if ($k -ne 'peer-silent') { $h.Remove($k) } }; if ($h.Count -ne $n) { Save-Notified $DataDir $h } }
function Show-SyncNotice([string]$DataDir, [string]$Title, [string]$Text, [string]$Key, [int]$Hours = 24) {
  if (-not (Test-NoticeDue $DataDir $Key $Hours)) { return }
  if ($env:CONTACTSYNC_TEST) { return }      # a test run puts nothing on the screen of the PC it runs on
  Add-Type -AssemblyName System.Windows.Forms, System.Drawing
  $n = New-Object System.Windows.Forms.NotifyIcon; $n.Icon = [Drawing.SystemIcons]::Information; $n.Text = 'Contact Sync'; $n.Visible = $true
  $global:NoticeClicked = $false; $n.add_BalloonTipClicked({ $global:NoticeClicked = $true }); $n.add_Click({ $global:NoticeClicked = $true })
  $n.ShowBalloonTip(15000, $Title, $Text, [Windows.Forms.ToolTipIcon]::Info)
  $until = (Get-Date).AddSeconds(20); while ((Get-Date) -lt $until -and -not $global:NoticeClicked) { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 100 }
  $n.Dispose()
  if ($global:NoticeClicked) { Start-Process (Join-Path $PSScriptRoot '..\..\Contact-Sync.cmd') -WindowStyle Hidden }
}
Export-ModuleMember -Function Show-SyncNotice, Clear-SyncNotice, Test-NoticeDue
