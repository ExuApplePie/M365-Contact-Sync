<#  Managing contacts from the window, against a fake mailbox, followed by real syncs.   .\tests\Contacts.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1')
foreach ($mod in 'GraphClient', 'Restore', 'Contacts') { Import-Module (Join-Path $PSScriptRoot "..\src\$mod.psm1") -Force }
. (Join-Path $PSScriptRoot '..\tools\Restore-Core.ps1')
$w = New-World; $f = Join-Path $w.dirA 'change.json'
$global:InnerGet = $w.cA.Get; $w.cA.Get = { param($s, $id) $c = & $global:InnerGet $s $id; if ($c) { $b = ConvertTo-GraphBody $c; $b['id'] = $c['_id']; if ($c['_syncId']) { $b['singleValueExtendedProperties'] = @(@{ id = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'; value = $c['_syncId'] }) }; $c['_raw'] = $b }; $c }
$global:InnerPatch = $w.cA.Patch; $w.cA.Patch = { param($s, $id, $c, $fl, $et, $d) $r = & $global:InnerPatch $s $id $c $fl $et $d; $r['_syncId'] = ''; $r['_private'] = $false; $r }      # as the real service may answer
function Do-It($ch) { [IO.File]::WriteAllText($f, ($ch | ConvertTo-Json -Depth 6)); try { Invoke-ContactsRun -Client $w.cA -Store $w.sA -ChangeFile $f; $r = Get-StoreJson $w.sA 'reports/contacts-result.json'; $r['error'] = ''; $r } catch { @{ error = $_.Exception.Message; rows = @(); removed = @(); failed = @() } } }
function Rows { Invoke-ContactsRun -Client $w.cA -Store $w.sA -List; $r = @{}; foreach ($x in (Read-ContactView $w.sA.Root '')) { $r[$x.name] = ConvertTo-Hashtable $x }; $r }
function Save($name, $fields, $share = $null) { $x = (Rows)[$name]; $b = @{}; foreach ($k in $fields.Keys) { $b[$k] = $x.fields[$k] }; Do-It @{ op = 'save'; id = $x.id; fields = $fields; before = $b; share = $share } }

Check ((Rows).Count -eq 0) 'an empty mailbox gives an empty list'
$r = Do-It @{ op = 'create'; share = $true; fields = @{ displayName = ' Ann Lee '; givenName = 'Ann'; surname = 'Lee'; companyName = "Caf$([char]0xE9) & Co"; emailAddresses = @('ann@x.com', ' '); mobilePhone = '07700 900123'; personalNotes = "one`r`ntwo"; businessAddress = @{ street = '1 High St'; city = 'Leeds' } } }
$ann = Find-By 'a' 'Ann Lee'; Check (-not $r.error -and $ann -and @($ann['emailAddresses']).Count -eq 1 -and (Test-Shared $ann) -and $ann['businessAddress'] -match 'High St' -and -not (Test-Path $f)) 'a new contact is made, and the request file with personal data is gone' $r.error
Round $w *> $null; $peer = Find-By 'b' 'Ann Lee'; Check ($peer -and $peer['companyName'] -eq "Caf$([char]0xE9) & Co" -and $peer['businessAddress'] -eq $ann['businessAddress']) 'the colleague gets it at the next sync'
H-Edit 'a' $ann['_id'] @{ categories = @('Shared', 'Golf'); fileAs = 'Lee, Ann'; birthday = '1980-02-03' }
$r = Save 'Ann Lee' @{ jobTitle = 'CFO'; surname = 'Leeds'; displayName = 'Ann Leeds' }; $c = Find-By 'a' 'Ann Leeds'
Check (-not $r.error -and $c['jobTitle'] -eq 'CFO' -and $c['fileAs'] -eq 'Leeds, Ann' -and $c['birthday'] -eq '1980-02-03' -and $c['mobilePhone'] -eq '07700 900123' -and (@($c['categories']) -join ',') -eq 'Shared,Golf') 'an edit changes only what was edited; sorting name follows' $r.error
Round $w *> $null; Check ((Find-By 'b' 'Ann Leeds')['jobTitle'] -eq 'CFO') 'the edit reaches the colleague'
$x = (Rows)['Ann Leeds']; H-Edit 'a' $x.id @{ jobTitle = 'Chair' }; $r = Do-It @{ op = 'save'; id = $x.id; fields = @{ jobTitle = 'CEO' }; before = @{ jobTitle = $x.fields.jobTitle } }
Check ($r.error -match 'while you were editing' -and (Find-By 'a' 'Ann Leeds')['jobTitle'] -eq 'Chair') 'a field changed in Outlook meanwhile is not overwritten'
$r = Do-It @{ op = 'save'; id = $x.id; fields = @{ companyName = 'Acme' }; before = @{ companyName = $x.fields.companyName } }; $c = Find-By 'a' 'Ann Leeds'; Check (-not $r.error -and $c['companyName'] -eq 'Acme' -and $c['jobTitle'] -eq 'Chair') '... but another field can be saved' $r.error
$r = Save 'Ann Leeds' @{ department = 'Tax' }; Check ($r.rows[0].linked -and $r.rows[0].shared) 'after a save the app still knows that the contact is linked'
$n = $global:M['a'].writes; $r = Save 'Ann Leeds' @{ companyName = 'Acme' }; Check (-not $r.error -and $global:M['a'].writes -eq $n) 'nothing changed: nothing written'
$r = Save 'Ann Leeds' @{ companyName = 'ACME' }; Check ((Find-By 'a' 'Ann Leeds')['companyName'] -ceq 'ACME') 'a change of capitals only is saved in my own Outlook'
$id = $x.id; $global:M['a'].beforePatch = { H-Edit 'a' $id @{ department = 'X' } }; $r = Save 'Ann Leeds' @{ jobTitle = 'CEO' }; Check ($r.error -match 'same moment' -and (Find-By 'a' 'Ann Leeds')['jobTitle'] -eq 'Chair') 'a change in the very same second is not overwritten'
# every field Outlook has is shown and can be saved
$all = @{ title = 'Dr'; middleName = 'Q'; generation = 'Jr'; nickName = 'Annie'; officeLocation = 'Room 4'; profession = 'Law'; manager = 'Sam'; assistantName = 'Kim'; spouseName = 'Jo'; fileAs = 'Leeds (Dr)'; birthday = '1981-03-04'; imAddresses = @('ann@im.example'); personalNotes = 'Knows the judge'; homeAddress = @{ street = '2 Elm'; city = 'York'; state = ''; postalCode = ''; countryOrRegion = '' }; otherAddress = @{ street = ''; city = 'Hull'; state = ''; postalCode = ''; countryOrRegion = '' } }
$r = Save 'Ann Leeds' $all; $c = Find-By 'a' 'Ann Leeds'; $row = (Rows)['Ann Leeds']
Check (-not $r.error -and $c['spouseName'] -eq 'Jo' -and $c['fileAs'] -eq 'Leeds (Dr)' -and $c['homeAddress'] -match 'Elm' -and $c['otherAddress'] -match 'Hull' -and @($c['imAddresses']).Count -eq 1 -and $row.fields.personalNotes -eq 'Knows the judge' -and $row.fields.homeAddress.city -eq 'York') 'notes, home address and the other fields are saved and shown again' "$($r.error)"
# what the boxes cannot hold as Outlook has it (two-line streets, stray spaces) is not taken for a change made meanwhile
$aid = (Find-By 'a' 'Ann Leeds')['_id']; H-Edit 'a' $aid @{ homeAddress = '{"street":"1 Main St\r\nFlat 2","city":"York","state":"","postalCode":"","countryOrRegion":""}'; imAddresses = @('one ', 'two') }
$row = (Rows)['Ann Leeds']; $h = $row.fields.homeAddress; $typed = @{ street = "1 Main St`nFlat 2"; city = 'York'; state = ''; postalCode = ''; countryOrRegion = '' }; $new = $typed.Clone(); $new.city = 'Hull'
$r = Do-It @{ op = 'save'; id = $row.id; fields = @{ homeAddress = $new; imAddresses = @('one', 'two', 'three') }; before = @{ homeAddress = $typed; imAddresses = @('one', 'two') } }
Check (-not $r.error -and (Find-By 'a' 'Ann Leeds')['homeAddress'] -match 'Hull' -and @((Find-By 'a' 'Ann Leeds')['imAddresses']).Count -eq 3) 'a two-line street and a stray space do not block saving' "$($r.error)"
$r = Do-It @{ op = 'save'; id = 'gone'; fields = @{}; before = @{} }; Check ($r.error -match 'no longer in your Outlook') 'a contact that is gone is explained'
$bo = H-Add 'a' (Ann @{ displayName = 'Bob Ray'; emailAddresses = @('bob@x.com'); mobilePhone = '1234567'; categories = @('Golf') }); $pr = H-Add 'a' (Ann @{ displayName = 'Priv'; emailAddresses = @('p@x.com'); mobilePhone = '7654321'; categories = @(); _private = $true }); $global:M['a'].items[$pr]['_private'] = $true
$r = Do-It @{ op = 'share'; items = @(@{ id = $bo; name = 'Bob Ray'; on = $true }, @{ id = $pr; name = 'Priv'; on = $true }, @{ id = 'gone'; name = 'Zed'; on = $true }) }
Check ((@((Find-By 'a' 'Bob Ray')['categories']) -join ',') -eq 'Golf,Shared' -and @($r.failed).Count -eq 2 -and -not (Test-Shared (Find-By 'a' 'Priv')) -and @((Find-By 'a' 'Priv')['categories']).Count -eq 0) 'sharing several: other categories stay, Private is refused, one failure does not stop the rest'
Round $w *> $null; Check ((Count 'b') -eq 2 -and (Rows)['Bob Ray'].linked) 'the newly shared contact reaches the colleague'
# delete for both, change of mind, then really
$b = (Rows)['Bob Ray']; $r = Do-It @{ op = 'delete'; id = $b.id; both = $true }; Check ($r.rows[0].going -and $r.rows[0].badge -and (Find-By 'a' 'Bob Ray')) 'delete for both: marked until the next sync'
$r = Do-It @{ op = 'keep'; id = $b.id }; Round $w *> $null; Check (-not $r.rows[0].going -and (Count 'b') -eq 2) 'the mark can be taken back'
[void](Do-It @{ op = 'delete'; id = $b.id; both = $true }); Round $w *> $null; Check (-not (Find-By 'a' 'Bob Ray') -and -not (Find-By 'b' 'Bob Ray')) 'delete for both: gone on both sides after the sync'
# delete only mine: colleague keeps theirs, nobody is asked; restore brings it back
$r = Do-It @{ op = 'delete'; id = $id; both = $false }; Check (@($r.removed)[0] -eq $id -and -not (Find-By 'a' 'Ann Leeds')) 'delete only mine: gone at once'
$files = @(Get-ChildItem (Join-Path $w.sA.Root 'backups') -Filter '*-deleted.json'); Check ($files.Count -eq 1) 'a deleted contact is saved first'
Round $w *> $null; $c = Find-By 'b' 'Ann Leeds'; Check ($c -and -not (Test-Shared $c) -and @((Get-StoreJson $w.sA 'reports/preview.json').attention.missing).Count -eq 0) 'the colleague keeps their copy and I am not asked about it'
$k = Join-Path $w.dirA 'keys.txt'; [IO.File]::WriteAllText($k, $id); Invoke-RestoreRun -Client $w.cA -Store $w.sA -File $files[0] -Files $files -ApplyFile $k *> $null; Check ((Find-By 'a' 'Ann Leeds') -and -not (Test-Shared (Find-By 'a' 'Ann Leeds'))) 'and Restore brings it back'
# restored before the next sync: still shared, and the old answer is forgotten
$r = Do-It @{ op = 'create'; share = $true; fields = @{ displayName = 'Cy Fox'; emailAddresses = @('cy@x.com') } }; Round $w *> $null; $cy = (Rows)['Cy Fox'].id; [void](Do-It @{ op = 'delete'; id = $cy; both = $false })
$cf = @(Get-ChildItem (Join-Path $w.sA.Root 'backups') -Filter '*-deleted.json' | Sort-Object Name)[-1]; [IO.File]::WriteAllText($k, $cy); Invoke-RestoreRun -Client $w.cA -Store $w.sA -File $cf -Files @($cf) -ApplyFile $k *> $null; Round $w *> $null
Check ((Test-Shared (Find-By 'a' 'Cy Fox')) -and (Test-Shared (Find-By 'b' 'Cy Fox')) -and -not (& $w.sA.GetText 'decisions.json' | Select-String 'missing:')) 'deleted and restored before the sync: still shared'
[void](& $w.sA.Lock 'run.lock' 30); $r = Do-It @{ op = 'keep'; id = $cy }; Check ($r.error -match 'sync is running') 'no changes while a sync runs'; & $w.sA.Unlock 'run.lock'
$dr = ConvertTo-PersonRow @{ _id = '1'; displayName = 'D'; _created = '2024-03-03T12:00:00Z'; _modified = '2025-12-12T12:00:00Z' }
Check ($dr.dates -eq 'Added by you 3 Mar 2024  |  changed 12 Dec 2025') 'a row says when the contact was added and changed' $dr.dates
Check ((ConvertTo-PersonRow @{ _id = '2'; displayName = 'E'; _created = '2024-03-03T12:00:00Z'; _modified = '2024-03-03T12:00:05Z' }).dates -eq 'Added by you 3 Mar 2024' -and (ConvertTo-PersonRow @{ _id = '3'; displayName = 'F' }).dates -eq '') 'an unchanged or undated contact does not say more than it knows'
$rx = { param($from, $sid) (ConvertTo-PersonRow @{ _id = '4'; displayName = 'G'; _created = '2024-03-03T12:00:00Z'; _from = $from; _syncId = $sid }).dates }
Check ((& $rx 'pat@f.com' 's') -eq 'From pat@f.com, arrived 3 Mar 2024' -and (& $rx 'me' 's') -eq 'Added by you 3 Mar 2024' -and (& $rx '' 's') -eq 'Added 3 Mar 2024') 'a row says who it came from only when that is known'
# a long batch: what is owed is noted while it runs, and a dead connection ends it
$u = Join-Path $w.sA.Root 'unsent.txt'; if (Test-Path $u) { Remove-Item $u }
$many = @(1..8 | ForEach-Object { H-Add 'a' (Ann @{ displayName = "Bulk $_"; emailAddresses = @("bulk$_@x.com"); mobilePhone = ''; categories = @() }) }); $items = @($many | ForEach-Object { @{ id = $_; name = "n$_"; on = $true } })
$works = $w.cA.Patch; $w.cA.Patch = { throw 'No connection to Microsoft 365.' }
$r = Do-It @{ op = 'share'; items = $items }
Check (@($r.failed).Count -eq 8 -and @($r.failed | Where-Object { $_ -match 'not tried' }).Count -eq 3) 'saving stops after five failures in a row' "$(@($r.failed) -join '; ')"
Check (-not (Test-Path $u)) 'nothing was changed, so nothing is owed'
$w.cA.Patch = $works; $r = Do-It @{ op = 'share'; items = $items }
Check (@($r.rows).Count -eq 8 -and (Test-Path $u)) 'once something is saved, sending it is noted as owed'
# the way Graph hands a contact over: an emptied link, and the notes the app keeps
$g = { param($ext) (ConvertTo-PersonRow (ConvertFrom-GraphContact ([pscustomobject]@{ id = '9'; displayName = 'H'; createdDateTime = '2024-03-03T12:00:00Z'; singleValueExtendedProperties = $ext }))).dates }
$sidProp = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncId'; $fromProp = 'String {b6c1f1a2-7d34-4a58-9e0f-3c2d8a5e1f90} Name ContactSyncFrom'
Check ((& $g @()) -eq 'Added by you 3 Mar 2024' -and (& $g @([pscustomobject]@{ id = $sidProp; value = '' })) -eq 'Added 3 Mar 2024') 'a contact that was linked once is not claimed as mine'
Check ((& $g @([pscustomobject]@{ id = $fromProp; value = 'unknown' })) -eq 'Added 3 Mar 2024' -and (& $g @([pscustomobject]@{ id = $fromProp; value = 'pat@f.com' })) -eq 'From pat@f.com, arrived 3 Mar 2024') 'the note about who it came from is read'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
