<#  The local copy of my contacts: only changes are downloaded, and it never shows anything that is not in Outlook.   .\tests\Cache.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
foreach ($mod in 'Cache', 'GraphClient', 'Contacts') { Import-Module (Join-Path $PSScriptRoot "..\src\$mod.psm1") -Force }
$dir = Join-Path ([IO.Path]::GetTempPath()) "cache-$([guid]::NewGuid().ToString('n'))"; [void](New-Item -ItemType Directory $dir); $file = Join-Path $dir 'contacts.cache'

# a pretend Graph: answers the way the service does, as parsed JSON, and counts the requests
$global:Box = [ordered]@{}; $global:Asked = @(); $global:Tags = $true
function global:Put($Id, $Ver, $Name) { $global:Box[$Id] = @{ '@odata.etag' = "W/`"$Ver`""; id = $Id; displayName = $Name; birthday = '1980-02-03T11:59:00Z'; mobilePhone = $null; emailAddresses = @(@{ name = 'N'; address = "$Id@x.com" }); categories = @('Shared'); businessAddress = @{ city = "K$([char]0xF8)benhavn" }
    singleValueExtendedProperties = @(@{ id = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'; value = "sid-$Id" }) } }
1..250 | ForEach-Object { Put "c$_" 1 "Person $_" }
function Open-Client([string]$Me = 'a@x.com') {
  Import-Module (Join-Path $PSScriptRoot '..\src\GraphClient.psm1') -Force; $gm = Get-Module GraphClient
  & $gm { function script:Get-DefaultFolderId { 'F1' }
    function script:Invoke-GraphRest { param($m, $u, $t) $global:Asked += $u
      $j = if ($u -match '/contacts/(\w+)\?') { if (-not $global:Box.Contains($Matches[1])) { throw 'The remote server returned an error: (404) Not Found.' }; $global:Box[$Matches[1]] }
      else { $top = [int][regex]::Match($u, 'top=(\d+)').Groups[1].Value; $skip = if ($u -match 'skip=(\d+)') { [int]$Matches[1] } else { 0 }; $l = @($global:Box.Values | Select-Object -Skip $skip -First $top)
        if ($u -match 'select=id(&|$)') { $l = @($l | ForEach-Object { $h = @{ id = $_.id }; if ($global:Tags) { $h['@odata.etag'] = $_.'@odata.etag' }; $h }) }
        $a = @{ value = $l }; if ($skip + $top -lt $global:Box.Count) { $a['@odata.nextLink'] = ($u -replace '&skip=\d+', '') + "&skip=$($skip + $top)" }; $a }
      $j | ConvertTo-Json -Depth 8 | ConvertFrom-Json } }
  & $gm { param($f, $me) New-GraphClient -Token { 't' } -MailboxA $me -CachePath $f } $file $Me
}
function Show($C) { $h = [ordered]@{}; foreach ($k in $C.Keys | Sort-Object) { if ($k -ne '_raw') { $h[$k] = $C[$k] } }; $h['raw'] = @(foreach ($p in $C['_raw'].PSObject.Properties | Sort-Object Name) { "$($p.Name)=$($p.Value | ConvertTo-Json -Depth 5 -Compress)" }); $h | ConvertTo-Json -Depth 6 -Compress }
function List([string]$Me = 'a@x.com') { $cl = Open-Client $Me; $global:Asked = @(); $l = & $cl.ListAll 'A'; $r = @{}; foreach ($c in @($l)) { $r[$c['_id']] = $c }; $r }
function Same($R) { $keep = $global:Asked; [IO.File]::Move($file, "$file.keep"); $f = List; [IO.File]::Delete($file); [IO.File]::Move("$file.keep", $file); $global:Asked = $keep; if ($f.Count -ne $R.Count) { return $false }; foreach ($k in $f.Keys) { if (-not $R.ContainsKey($k) -or (Show $f[$k]) -cne (Show $R[$k])) { return $false } }; $true }

$r = List; Check ($r.Count -eq 250 -and $global:Asked.Count -eq 3 -and (Test-Path $file)) 'the first time everything is read' $global:Asked.Count
$r = List; Check ($r.Count -eq 250 -and $global:Asked.Count -eq 1) 'nothing changed: one small request' $global:Asked.Count; Check (Same $r) 'and the contacts are exactly those of a full read'
Put 'c7' 2 'Renamed'; $global:Box.Remove('c9'); Put 'n1' 1 'New One'; $r = List
Check ($global:Asked.Count -eq 3 -and $r['c7']['displayName'] -eq 'Renamed' -and -not $r.ContainsKey('c9') -and $r['n1']['displayName'] -eq 'New One') 'an edit, a delete and a new contact are all noticed, and only those are fetched' $global:Asked.Count; Check (Same $r) '... exactly like a full read'
$r = List; Check ($global:Asked.Count -eq 1) 'and they are remembered'
1..100 | ForEach-Object { Put "c$_" 3 "Again $_" }; $r = List; Check ($r['c50']['displayName'] -eq 'Again 50' -and @($global:Asked | Where-Object { $_ -match '/contacts/c' }).Count -eq 0) 'many changes: everything is read again instead of one by one'
$t = [Text.Encoding]::UTF8.GetString([IO.File]::ReadAllBytes($file)); Check ($t -notmatch 'Person|x\.com' -and -not (Test-Path "$file.tmp")) 'the file is encrypted'
[void](List 'other@x.com'); Check ($global:Asked.Count -eq 3) 'the copy of one mailbox is never used for another'
[IO.File]::WriteAllText($file, 'damaged'); $r = List; Check ($r.Count -eq 251 -and $global:Asked.Count -eq 3) 'a damaged copy is read again'
$global:Tags = $false; $r = List; Check ($r.Count -eq 251 -and @($global:Asked | Where-Object { $_ -match 'top=100&' }).Count -eq 3) 'no versions from the service: everything is read'; $global:Tags = $true
$cached = & (Get-Module GraphClient) { param($f) Read-Cache $f "1|a@x.com|F1|$script:Select|$script:ExpandQ" } $file; $cached.full = (Get-Date).AddDays(-8).ToString('o'); [void](Write-Cache $file ("1|a@x.com|F1|" + (& (Get-Module GraphClient) { "$script:Select|$script:ExpandQ" })) $cached)
[void](List); Check (@($global:Asked | Where-Object { $_ -match 'top=100&' }).Count -eq 3) 'once a week everything is read again'
$x = [IO.File]::Open("$file.tmp", 'Create', 'Write', 'None'); Put 'c7' 9 'Busy'; $r = List; $x.Dispose(); Check ($r['c7']['displayName'] -eq 'Busy') 'a copy that cannot be written does not stop anything'

# the list as the window shows it
$w = New-World; $w.cA.Create.Invoke('A', (Ann), $null) *> $null; $view = Join-Path $w.sA.Root 'contacts-view.cache'
Invoke-ContactsRun -Client $w.cA -Store $w.sA -List -Me 'a@f.com'; $one = & $w.sA.GetStamp 'contacts-view.cache'; Start-Sleep -Milliseconds 50
Invoke-ContactsRun -Client $w.cA -Store $w.sA -List -Me 'a@f.com'; Check ($one -and (& $w.sA.GetStamp 'contacts-view.cache') -eq $one) 'the saved list is left alone when nothing changed'
$l = Read-ContactView $w.sA.Root 'a@f.com'; Check (@($l).Count -eq 1 -and $l[0].name -eq 'Ann Lee' -and $null -eq (Read-ContactView $w.sA.Root 'z@f.com')) 'the saved list belongs to one mailbox'
$f = Join-Path $w.dirA 'c.json'; [IO.File]::WriteAllText($f, (@{ op = 'save'; id = $l[0].id; fields = @{ jobTitle = 'Boss' }; before = @{ jobTitle = 'CFO' } } | ConvertTo-Json)); Invoke-ContactsRun -Client $w.cA -Store $w.sA -ChangeFile $f -Me 'a@f.com'
Check (@(Read-ContactView $w.sA.Root 'a@f.com')[0].fields.jobTitle -eq 'Boss') 'a save is in the saved list at once'
[IO.File]::WriteAllText($f, (@{ op = 'delete'; id = $l[0].id; both = $false } | ConvertTo-Json)); Invoke-ContactsRun -Client $w.cA -Store $w.sA -ChangeFile $f -Me 'a@f.com'; $e = Read-ContactView $w.sA.Root 'a@f.com'; Check ($null -ne $e -and @($e).Count -eq 0) 'and so is a delete'
Clear-ContactCache $w.sA.Root; Check (-not (Test-Path $view)) 'signing out removes it'
Remove-Item -Recurse -Force $dir
"$pass passed, $fail failed"; if ($fail) { exit 1 }
