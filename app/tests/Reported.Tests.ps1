<#  Problems met with real users: a delete that stayed on one PC, a contact reported as received that was not there, and a second window.   .\tests\Reported.Tests.ps1  #>
$Seed = 1; . (Join-Path $PSScriptRoot 'PeerHarness.ps1'); Import-Module (Join-Path $PSScriptRoot '..\src\Contacts.psm1') -Force
function P($n, $x = @{}) { $c = @{ displayName = $n; emailAddresses = @("$($n.Replace(' ', '.'))@h.example"); companyName = 'Harbour Legal'; jobTitle = 'Partner'; mobilePhone = ''; categories = @('Shared') }; foreach ($k in $x.Keys) { $c[$k] = $x[$k] }; $c }

# ---- a contact that could not be written is not reported as received
$w = New-World; [void](H-Add 'a' (P 'Ann Lee')); Round $w *> $null; [void](H-Add 'a' (P 'New Person')); [void](RunA $w -Live *> $null)
$create = $w.cB.Create; $w.cB.Create = { throw 'Outlook refused this contact.' }
$r = @(RunB $w -Live 6>$null)[-1]; $v = Get-StoreJson $w.sB 'reports/preview.json'
Check ($r.Status -eq 'errors' -and -not (Find-By 'b' 'New Person') -and @($v.failed).Count -eq 1) 'the failed contact is listed as failed' "$($r.Status)"
Check ($r.In -eq 0 -and -not @($v.changes | Where-Object { $_.name -eq 'New Person' }).Count) 'and not as added' "in=$($r.In)"
$w.cB.Create = $create; $r = @(RunB $w -Live 6>$null)[-1]; $v = Get-StoreJson $w.sB 'reports/preview.json'
Check ((Find-By 'b' 'New Person') -and $r.In -eq 1 -and @($v.changes | Where-Object { $_.name -eq 'New Person' }).Count -eq 1) 'the next sync adds it and says so'

# ---- "delete" of a contact that the window did not know had been sent: ask again, do not quietly delete only this copy
$w = New-World; $id = H-Add 'a' (P 'Just Shared'); Round $w *> $null
$r = Invoke-ContactChange $w.cA $w.sA @{ op = 'delete'; id = $id; both = $false; asked = $false }
Check ((Find-By 'a' 'Just Shared') -and $r['ask'] -and -not @($r.removed).Count -and @($r.rows)[0].linked) 'nothing is deleted until the person has had the choice for both'
$r = Invoke-ContactChange $w.cA $w.sA @{ op = 'delete'; id = $id; both = $false; asked = $true }
Check (-not (Find-By 'a' 'Just Shared') -and @($r.removed).Count -eq 1) 'choosing "only my copy" still works'

# ---- a delete reaches the other person's Deletes page, however it was made; their copy stays until they decide
function Asked($w) { @((Get-StoreJson $w.sB 'reports/preview.json').attention.deletes | ForEach-Object { $_.name }) }
$w = New-World; $id = H-Add 'a' (P 'From App'); $id2 = H-Add 'a' (P 'From Outlook'); Round $w *> $null
[void](Invoke-ContactChange $w.cA $w.sA @{ op = 'delete'; id = $id; both = $true; asked = $true }); [void](RunA $w -Live -SendOnly 6>$null); [void](RunB $w -Live -Hold 6>$null)
Check (-not (Find-By 'a' 'From App') -and (Asked $w) -contains 'From App' -and (Find-By 'b' 'From App')) 'deleted in the app: sent at once'
H-Vanish 'a' $id2; [void](RunA $w -Live -SendOnly 6>$null); [void](RunB $w -Live -Hold 6>$null)
Check ((Asked $w) -notcontains 'From Outlook') 'a mere save does not announce what vanished'
[void](RunA $w -Live 6>$null); [void](RunB $w -Live -Hold 6>$null)
Check ((Asked $w) -contains 'From Outlook' -and (Find-By 'b' 'From Outlook')) 'deleted in Outlook: announced at the next sync'

$v = Get-StoreJson $w.sA 'reports/preview.json'; [void](RunA $w -Live 6>$null); $v = Get-StoreJson $w.sA 'reports/preview.json'
Check (@($v.attention.missing | Where-Object { $_.name -eq 'From Outlook' }).Count -eq 1) 'and I can still take it back'
Set-PeerDecision $w.sA "missing:$(@($v.attention.missing)[0].sid)" 'restore'; [void](RunA $w -Live 6>$null); [void](RunB $w -Live -Hold 6>$null)
Check ((Find-By 'a' 'From Outlook') -and (Asked $w) -notcontains 'From Outlook') 'put back: the question on the other side goes away'

# ---- an empty field never turns into "System.Collections.Hashtable"
$w = New-World; $id = H-Add 'a' (P 'Empty Lists' @{ businessPhones = @(); homePhones = @(); imAddresses = @() }); Round $w *> $null
H-Edit 'a' $id @{ jobTitle = 'Judge' }; Round $w *> $null; H-Edit 'b' (Find-By 'b' 'Empty Lists')['_id'] @{ department = 'Tax' }; Round $w *> $null
$saved = @($w.sA, $w.sB | ForEach-Object { [string](& $_.GetText 'state.json') }) + @([string](& $w.ex.GetText 'snapshot-a@f.com.json'), [string](& $w.ex.GetText 'snapshot-b@f.com.json'))
Check (-not @($saved | Where-Object { $_ -match '(Phones|imAddresses|emailAddresses)\\?"\s*:\s*\{\}' }).Count) 'empty lists are saved as empty lists'
$c = Copy-Contact @{ imAddresses = @{}; homePhones = @(@{}); jobTitle = @{}; businessPhones = @() }
Check (@($c.imAddresses).Count -eq 0 -and @($c.homePhones).Count -eq 0 -and $c.jobTitle -eq '' -and $c.businessPhones -is [array]) 'what an earlier version saved is cleaned when read'
Import-Module (Join-Path $PSScriptRoot '..\src\GraphClient.psm1') -Force
$g = ConvertFrom-GraphContact ('{"id":"X","jobTitle":"System.Collections.Hashtable","businessPhones":["System.Collections.Hashtable","1"]}' | ConvertFrom-Json)
Check ($g.jobTitle -eq '' -and @($g.businessPhones).Count -eq 1) 'and what it wrote into Outlook is ignored'

# ---- the open window
$app = $null; $ui_ = Join-Path $PSScriptRoot '..\ui\Contact-Sync.ps1'
function Start-Window([string]$Hook, [string]$Err) {
  $more = "-Engine `"$(Join-Path $PSScriptRoot 'FakeSync.ps1')`" -RestoreEngine `"$(Join-Path $PSScriptRoot 'FakeRestore.ps1')`" -PeopleEngine `"$(Join-Path $PSScriptRoot 'FakePeople.ps1')`" -WatchEngine `"$(Join-Path $PSScriptRoot 'FakeWatch.ps1')`""
  Start-Process powershell.exe -PassThru -WindowStyle Hidden -RedirectStandardError $Err -ArgumentList "-STA -NoProfile -ExecutionPolicy Bypass -File `"$ui_`" -AppDir `"$app`" $more -TestHook `"$Hook`""
}
$common = @'
$win.WindowStartupLocation = 'Manual'; $win.Left = -6000; $win.ShowInTaskbar = $false; $win.ShowActivated = $false
function Say([string]$t) { [IO.File]::AppendAllText('@OUT@', "$t`r`n") }
'@
$w = New-World; [void](H-Add 'a' (P 'Ann Lee')); [void](H-Add 'a' (P 'Bob Ray')); Round $w *> $null; [void](H-Add 'a' (P 'New Person')); [void](RunA $w -Live *> $null)
$app = Join-Path $w.dirA 'app'; [void](New-Item -ItemType Directory $app); $data = $w.sB.Root; $box = Join-Path $data 'mailbox.json'
[IO.File]::WriteAllText($box, ($global:M['b'].items | ConvertTo-Json -Depth 8)); [IO.File]::WriteAllText((Join-Path $app 'config.json'), (@{ me = 'b@f.com'; peer = 'pat.lee@f.com'; exchangeDir = 'x'; dataDir = $data } | ConvertTo-Json))
[IO.File]::WriteAllText((Join-Path $data 'refuse.txt'), '')
$hook = Join-Path $w.dirA 'hook.ps1'; $out = Join-Path $w.dirA 'result.txt'
[IO.File]::WriteAllText($hook, ($common + @'

$live.Interval = [TimeSpan]::FromMilliseconds(200); $global:auto = $true; function Get-AutoSync { $global:auto }; function Show-Alert($a, $b) {}
function Press($b) { $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
function Toasts { (@($ui.Toasts.Children | ForEach-Object { $_.Children[1].Children[2].Text }) -join ' / ') -replace '\s+', ' ' }
function Signal([int]$n) { [IO.File]::WriteAllText((Join-Path $S.Store.Root 'watch.json'), "{`"peer`":`"$n`",`"mine`":0}") }
$global:asked = @(); function Confirm-Box([string]$Text, [string]$Title, [string]$Yes = 'Yes', [string]$No = 'Cancel', [string]$Alt = '') { $global:asked += $Yes; if ($global:asked.Count -eq 1) { $true } else { $false } }
$steps = @(
  { Update-Header; Signal 1; $global:until = { (Toasts) -match 'could not' } },
  { Say "refused=$(Toasts)"; $ui.Toasts.Children.Clear(); [IO.File]::Delete((Join-Path $S.Store.Root 'refuse.txt')); $S.NotBefore = [datetime]::MinValue; Signal 2; $global:until = { (Toasts) -match 'from Pat' } },
  { Say "later=$(Toasts)"; $ui.Toasts.Children.Clear(); $f_ = Join-Path $S.Store.Root 'mailbox.json'; $h_ = ConvertTo-Hashtable ([IO.File]::ReadAllText($f_) | ConvertFrom-Json); foreach ($k_ in @($h_.Keys)) { if ($h_[$k_].displayName -eq 'Bob Ray') { $h_.Remove($k_) } }; [IO.File]::WriteAllText($f_, ($h_ | ConvertTo-Json -Depth 8))
    $global:auto = $false; Update-Header; [IO.File]::WriteAllText((Join-Path $S.Store.Root 'refusepatch.txt'), ''); Press $ui.PeopleBtn; $global:until = { $S.People -and -not $S.Fresh } },
  { Show-Edit $null; $ui.FFirst.Text = 'Hana'; $ui.FShare.IsChecked = $true; Press $ui.PrimaryBtn; $global:until = { (Toasts) -match 'could not be sent' } },
  { Say "send=$(Toasts) again=$($S.Send)"; [IO.File]::Delete((Join-Path $S.Store.Root 'refusepatch.txt')); $ui.Toasts.Children.Clear(); Press $ui.PeopleBtn; $global:until = { $S.People -and -not $S.Fresh } },
  { $p_ = @($S.People.Values | Where-Object { $_.name -eq 'Ann Lee' })[0]; $p_.linked = $false; Show-Edit $p_; Press $ui.DeleteBtn; $global:until = { $global:asked.Count -ge 2 } },
  { Say "asked=$($global:asked -join ',')"; $win.Close() })
$script:step = 0; $global:until = $null; $script:t0 = Get-Date
$drv = New-Object Windows.Threading.DispatcherTimer; $drv.Interval = [TimeSpan]::FromMilliseconds(150)
$drv.add_Tick({ try {
  if (((Get-Date) - $script:t0).TotalSeconds -gt 45) { Say "TIMEOUT step $script:step page $($S.Page) $(Toasts)"; $drv.Stop(); $win.Close(); return }
  if ($S.Page -eq 'BusyPage') { return }; if ($global:until -and -not (& $global:until)) { return }; $global:until = $null
  $i = $script:step; $script:step++; . $steps[$i]; if ($script:step -ge $steps.Count) { $drv.Stop() } } catch { Say "HOOK ERROR step $script:step $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"; $drv.Stop(); $win.Close() } })
$drv.Start()
'@).Replace('@OUT@', $out))
$err = Join-Path $w.dirA 'err.txt'; $p = Start-Window $hook $err; if (-not $p.WaitForExit(90000)) { $p.Kill() }
$t = if (Test-Path $out) { [IO.File]::ReadAllText($out) } else { '' }; $j = ConvertTo-Hashtable ([IO.File]::ReadAllText($box) | ConvertFrom-Json)
$n0 = $fail
Check ($t -match 'refused=.*1 contact from Pat could not be saved.*New Person.*Outlook refused' -and $t -notmatch 'refused=.*(added|updated) from') 'window: a failed write is reported as failed, with the reason'
Check ($t -match 'later=.*1 contact added from Pat') 'window: a new contact is called added, once it is really there'
Check ($t -match 'send=.*could not be sent to Pat.*Outlook refused.* again=True' -and $t -cnotmatch 'send=.*Sent to the shared folder') 'window: a send that failed is not called sent, and is tried again'
Check ($t -match 'asked=Delete,For both of us' -and @($j.Values | Where-Object { $_['displayName'] -eq 'Ann Lee' }).Count -eq 1) 'window: a stale list still leads to the choice for both'
if ($fail -ne $n0) { Write-Host $t; Write-Host ([IO.File]::ReadAllText($err)) }

# ---- a second start brings the open window forward instead of opening another
[IO.File]::Delete((Join-Path $data 'unsent.txt'))      # nothing left to send, or closing would ask first
$o1 = Join-Path $w.dirA 'first.txt'; $o2 = Join-Path $w.dirA 'second.txt'; $h1 = Join-Path $w.dirA 'first.ps1'; $h2 = Join-Path $w.dirA 'second.ps1'
[IO.File]::WriteAllText($h1, ($common + @'

$live.Stop(); function Show-Existing { Say 'raised'; $win.Close() }
$win.add_ContentRendered({ Say 'open' })
$k = New-Object Windows.Threading.DispatcherTimer; $k.Interval = [TimeSpan]::FromSeconds(40); $k.add_Tick({ $this.Stop(); $win.Close() }); $k.Start()
'@).Replace('@OUT@', $o1))
[IO.File]::WriteAllText($h2, ($common + @'

$live.Stop(); $win.add_ContentRendered({ Say 'open'; $win.Close() })
'@).Replace('@OUT@', $o2))
$first = Start-Window $h1 (Join-Path $w.dirA 'e1.txt'); $t0 = Get-Date; while (-not (Test-Path $o1) -and ((Get-Date) - $t0).TotalSeconds -lt 30) { Start-Sleep -Milliseconds 100 }
$second = Start-Window $h2 (Join-Path $w.dirA 'e2.txt'); $done = $second.WaitForExit(30000); $raised = $first.WaitForExit(10000)
foreach ($x in $first, $second) { if (-not $x.HasExited) { $x.Kill() } }
Check ($done -and -not (Test-Path $o2)) 'no second window'
Check ($raised -and (Test-Path $o1) -and [IO.File]::ReadAllText($o1) -match 'raised') 'the open window is brought forward'
$third = Start-Window $h2 (Join-Path $w.dirA 'e3.txt'); [void]$third.WaitForExit(30000); if (-not $third.HasExited) { $third.Kill() }
Check (Test-Path $o2) 'after closing, it opens again'
"$pass passed, $fail failed"; if ($fail) { exit 1 }
