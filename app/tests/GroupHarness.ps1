# On top of PeerHarness.ps1: a group of 2 to 5 people, each with their own mailbox and data folder, and one shared exchange folder.
function New-GroupWorld([int]$N) {
  $g = @{ dir = Join-Path ([IO.Path]::GetTempPath()) ("group-" + [guid]::NewGuid().ToString('n')); keys = @('a', 'b', 'c', 'd', 'e')[0..($N - 1)]; c = @{}; s = @{} }
  foreach ($k in $g.keys) { $g.c[$k] = New-Person $k; $g.s[$k] = New-FileStore (Join-Path $g.dir "data$k"); Set-StoreJson $g.s[$k] 'control.json' @{ enabled = $true; dryRun = $false } }
  $g.ex = New-FileStore (Join-Path $g.dir 'exchange'); $g
}
function Sync($g, [string]$k, $x = @{}) { $o = @($g.keys | Where-Object { $_ -ne $k } | ForEach-Object { "$_@f.com" }); $p = @{ Live = $true; TakeDeletes = $true; Peer = $o }; foreach ($a_ in $x.Keys) { $p[$a_] = $x[$a_] }; @(Invoke-PeerSync -Client $g.c[$k] -Store $g.s[$k] -Exchange $g.ex -Me "$k@f.com" @p 6>$null)[-1] }
function GRound($g, [int]$Times = 1, $x = @{}) { for ($t_ = 0; $t_ -lt $Times; $t_++) { foreach ($k in $g.keys) { [void](Sync $g $k $x) } } }
function GView($g, $k) { Get-StoreJson $g.s[$k] 'reports/preview.json' }
function GConf($g, $k) { @((Get-StoreJson $g.s[$k] 'conflicts/open.json').conflicts | Where-Object { $_ }) }
function Job($g, $name = 'Ann Lee') { (@($g.keys | ForEach-Object { $x = Find-By $_ $name; if ($x) { [string]$x['jobTitle'] } else { '-' } }) -join ',') }
function Writes($g) { (@($g.keys | ForEach-Object { $global:M[$_].writes }) -join ',') }
