param([string]$Config, [string]$DataDir, [string]$Backup, [switch]$List, [string]$ApplyFile)
if ($List) { [IO.File]::WriteAllText((Join-Path $DataDir 'reports\restore.json'), '{"backup":"b1","backups":[{"name":"b1","when":"Mon 21 Dec 2026, 09:12"},{"name":"b0","when":"Fri 18 Dec 2026, 16:40"}],"items":[{"key":"k1","kind":"missing","name":"Bob Ray","fields":[]},{"key":"k2","kind":"changed","name":"Cara Stone","fields":["jobTitle","mobilePhone"]}]}'); exit 0 }
Write-Host "RESTORED: $(@([IO.File]::ReadAllLines($ApplyFile)).Count) of 1. Changes to shared contacts are sent at your next sync."
