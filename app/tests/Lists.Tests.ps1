<#  Three people: who a contact came from, and lists of colleagues that do not match.   .\tests\Lists.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); . (Join-Path $PSScriptRoot 'GroupHarness.ps1')
Import-Module (Join-Path $PSScriptRoot '..\src\Health.psm1') -Force
function C($n) { @{ displayName = $n; emailAddresses = @("$($n.ToLower())@x.com"); categories = @('Shared') } }
function Rnd($g, $lists, $order = @('a', 'b', 'c'), $n = 4) { foreach ($i in 1..$n) { foreach ($k in $order) { [void](Sync $g $k @{ Peer = $lists[$k]; TakeDeletes = $false }) } } }
function Src($k, $n) { [string](Find-By $k $n)['_from'] }
function Warn($g, $k) { @(Get-Issues (Get-Health $g.s[$k]) 'your group' '' $null | Where-Object { $_.id -eq 'lists' } | ForEach-Object { $_.text }) -join '' }
$full = @{ a = @('b@f.com', 'c@f.com'); b = @('a@f.com', 'c@f.com'); c = @('a@f.com', 'b@f.com') }
$star = @{ a = @('b@f.com', 'c@f.com'); b = @('a@f.com'); c = @('a@f.com') }

# only A lists everybody: A passes things on, and the name stays that of the one who made it
$g = New-GroupWorld 3
[void](H-Add 'a' (C 'Ann')); [void](H-Add 'b' (C 'Ben')); [void](H-Add 'c' (C 'Cat')); Rnd $g $star
Check ((Src 'c' 'Ben') -eq 'b@f.com' -and (Src 'b' 'Cat') -eq 'c@f.com') 'a contact passed on keeps the name of who made it' "$(Src 'c' 'Ben') / $(Src 'b' 'Cat')"
Check ((Src 'b' 'Ann') -eq 'a@f.com' -and (Src 'a' 'Ben') -eq 'b@f.com' -and (Src 'b' 'Ben') -eq 'me') 'direct ones are named as before'
$a = Warn $g 'a'; $b = Warn $g 'b'
Check ($a -match 'b@f\.com does not list c@f\.com\.' -and $a -match 'c@f\.com does not list b@f\.com\.' -and $a -notmatch 'also lists') 'the one who lists everybody is told who does not' $a
Check ($b -match 'a@f\.com also lists c@f\.com, who is not on your list') 'the others are told that there is somebody more' $b
Rnd $g $full
Check (-not (Warn $g 'a') -and -not (Warn $g 'b') -and -not (Warn $g 'c')) 'once the lists match the warning goes' "$(Warn $g 'a') $(Warn $g 'b')"

# C passes B's contact to A before A has seen B's own file
$g = New-GroupWorld 3
[void](H-Add 'b' (C 'Ben')); Rnd $g $full @('b', 'c', 'a')
Check ((Src 'a' 'Ben') -eq 'b@f.com' -and (Src 'c' 'Ben') -eq 'b@f.com') 'two hand it over, one made it: one name' "$(Src 'a' 'Ben') / $(Src 'c' 'Ben')"
Check (-not (Warn $g 'a')) 'matching lists give no warning'

# a colleague whose version says neither who made what nor whom they list
$g = New-GroupWorld 3
[void](H-Add 'b' (C 'Ben')); [void](Sync $g 'b')
$f = Join-Path $g.ex.Root 'snapshot-b@f.com.json'; $o = [IO.File]::ReadAllText($f) | ConvertFrom-Json; $p = $o.payload | ConvertFrom-Json; $p.PSObject.Properties.Remove('origins'); $p.PSObject.Properties.Remove('lists'); $o.payload = $p | ConvertTo-Json -Depth 20 -Compress
$sha = [Security.Cryptography.SHA256]::Create(); $o.sha256 = -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([string]$o.payload)) | ForEach-Object { $_.ToString('x2') }); [IO.File]::WriteAllText($f, ($o | ConvertTo-Json -Depth 5))
[void](Sync $g 'a'); Check ((Src 'a' 'Ben') -eq 'b@f.com' -and -not (Warn $g 'a')) 'an older file is still read: the sender is named, nothing is warned' "$(Src 'a' 'Ben') $(Warn $g 'a')"

# a file that says something odd is not believed
[void](H-Add 'b' (C 'Dan')); [void](Sync $g 'b')
$o = [IO.File]::ReadAllText($f) | ConvertFrom-Json; $p = $o.payload | ConvertFrom-Json; $p | Add-Member -Force origins 'nonsense'; $p | Add-Member -Force lists @('Click <here> now', 'a@f.com', ('x' * 300 + '@f.com'), 'c@f.com'); $o.payload = $p | ConvertTo-Json -Depth 20 -Compress
$o.sha256 = -join ($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes([string]$o.payload)) | ForEach-Object { $_.ToString('x2') }); [IO.File]::WriteAllText($f, ($o | ConvertTo-Json -Depth 5))
[void](Sync $g 'a'); Check ((Src 'a' 'Dan') -eq 'b@f.com' -and -not (Warn $g 'a')) 'odd content is left out, the contact still arrives' "$(Src 'a' 'Dan') $(Warn $g 'a')"

"$pass passed, $fail failed"; if ($fail) { exit 1 }
