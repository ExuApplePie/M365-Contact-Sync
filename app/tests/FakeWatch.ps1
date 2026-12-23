# Stand-in for Watch-Changes.ps1 in the window tests: the test writes watch.json itself. Ends with the window, or at once when the test says so.
param([string]$Config, [string]$DataDir, [int]$ParentId)
[IO.File]::AppendAllText((Join-Path $DataDir 'watch-starts.txt'), 'x'); $p = Get-Process -Id $ParentId; while (-not $p.HasExited) { if (Test-Path (Join-Path $DataDir 'watch-die.txt')) { Remove-Item (Join-Path $DataDir 'watch-die.txt'); exit 1 }; Start-Sleep -Milliseconds 200 }
