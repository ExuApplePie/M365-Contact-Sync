<#  Everything CI runs, on this PC, several files at once. Needs no Microsoft 365 account and costs nothing.
    .\app\tests\Run-All.ps1            as for a pull request
    .\app\tests\Run-All.ps1 -Long      the long random histories
    .\app\tests\Run-All.ps1 -Only Chaos,Send
    Every *.Tests.ps1 in this folder is found by itself. The secret scan is the one CI step not run here.  #>
param([switch]$Long, [string[]]$Only, [int]$Jobs = 4, [string]$Logs = (Join-Path ([IO.Path]::GetTempPath()) 'contact-sync-tests'))
$ErrorActionPreference = 'Stop'
[void](New-Item -ItemType Directory -Force $Logs)
$random = @{ Properties = 10, 60; Regression = 12, 25; Group = 12, 25; Chaos = 8, 40; Messy = 6, 25 }      # iterations: pull request, long
$names = @('Run-Tests') + @(Get-ChildItem $PSScriptRoot -Filter '*.Tests.ps1' | ForEach-Object { $_.BaseName })
if ($Only) { $names = @($names | Where-Object { $Only -contains ($_ -replace '\.Tests$', '') }) }
$todo = New-Object Collections.Queue
foreach ($n in $names) {
  $short = $n -replace '\.Tests$', ''
  if ($random.ContainsKey($short)) { foreach ($seed in 1..4) { $todo.Enqueue(@{ name = "$n seed $seed"; file = $n; more = "-Iterations $($random[$short][[int][bool]$Long]) -Seed $seed" }) } }
  else { $todo.Enqueue(@{ name = $n; file = $n; more = $(if ($n -eq 'Peer.Tests' -and -not $Long) { '-Iterations 50' } else { '' }) }) }
}
# A test that CI does not list never runs there: say so
$ci = Join-Path $PSScriptRoot '..\..\.github\workflows\ci.yml'; $missing = @()
if (Test-Path $ci) { $yml = [IO.File]::ReadAllText($ci); $missing = @($names | Where-Object { $short = $_ -replace '\.Tests$', ''; $yml -notmatch "(?<![\w-])$([regex]::Escape($_))(?![\w-])" -and $yml -notmatch "suite: \[[^\]]*\b$short\b" }) }

$running = @(); $bad = @(); $all = [Diagnostics.Stopwatch]::StartNew(); $total = $todo.Count; $done = 0
while ($todo.Count -or $running.Count) {
  while ($todo.Count -and $running.Count -lt $Jobs) {
    $t = $todo.Dequeue(); $t.log = Join-Path $Logs "$($t.name).log"; $t.clock = [Diagnostics.Stopwatch]::StartNew()
    $i = New-Object Diagnostics.ProcessStartInfo 'cmd.exe'; $i.UseShellExecute = $false; $i.CreateNoWindow = $true; $i.WorkingDirectory = [IO.Path]::GetTempPath()
    $script = (Join-Path $PSScriptRoot "$($t.file).ps1") -replace "'", "''"      # started the way GitHub starts them (-Command, not -File): errors inside modules behave differently
    $i.Arguments = "/d /s /c `"powershell.exe -NoProfile -ExecutionPolicy Bypass -Command `"`$global:LASTEXITCODE = 0; & '$script' $($t.more); exit `$LASTEXITCODE`" > `"$($t.log)`" 2>&1`""
    $t.proc = [Diagnostics.Process]::Start($i); $running += $t
  }
  Start-Sleep -Milliseconds 300
  foreach ($t in @($running)) {
    if (-not $t.proc.HasExited) { if ($t.clock.Elapsed.TotalMinutes -gt 45) { & taskkill.exe /T /F /PID $t.proc.Id | Out-Null } ; continue }
    $running = @($running | Where-Object { $_.name -ne $t.name }); $done++; $text = [IO.File]::ReadAllText($t.log)
    # a file that died half way must not count as passed: it has to say how many checks passed, and end with 0
    $ok = $t.proc.ExitCode -eq 0 -and $text -match '(\d+) passed, 0 failed' -and [int]$Matches[1] -gt 0
    $last = @($text -split '\r?\n' | Where-Object { $_ -match 'passed, \d+ failed' })[-1]
    Write-Host ("[{0}/{1}] {2} {3}  {4}  ({5} s)" -f $done, $total, $(if ($ok) { 'ok    ' } else { 'FAILED' }), $t.name, $last, [int]$t.clock.Elapsed.TotalSeconds) -ForegroundColor $(if ($ok) { 'Gray' } else { 'Red' })
    if (-not $ok) { $bad += $t }
  }
}
foreach ($t in $bad) { Write-Host "`n== $($t.name): $($t.log)" -ForegroundColor Red; Get-Content $t.log -Tail 20 }
if ($missing.Count) { Write-Host "`nNOT LISTED IN ci.yml: $($missing -join ', ')" -ForegroundColor Red }
Write-Host "`n$($total - $bad.Count) of $total passed in $([int]$all.Elapsed.TotalMinutes) min. Logs: $Logs"
if ($bad.Count -or $missing.Count) { exit 1 }
