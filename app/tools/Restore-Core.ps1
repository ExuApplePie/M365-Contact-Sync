# The part of Restore-Contacts.ps1 after sign-in (separate so the tests can run it against a fake mailbox).
function Invoke-RestoreRun($Client, $Store, $File, $Files, [switch]$List, [string]$ApplyFile) {
  Write-Host 'Comparing the backup with your contacts...'
  $json = [IO.File]::ReadAllText($File.FullName) | ConvertFrom-Json
  $back = @(@($json) | ForEach-Object { $_ } | Where-Object { $_ } | ForEach-Object { ConvertFrom-GraphContact $_ })
  $listed = & $Client.ListAll 'A'; $now = @($listed); $plan = Get-RestorePlan $back $now
  $view = @($plan | ForEach-Object { @{ key = $_.Key; kind = $_.Kind; name = $_.Name; fields = @($_.Fields); email = [string]@($_.Backup['emailAddresses'])[0]; company = [string]$_.Backup['companyName'] } })
  if ($List) {
    Set-StoreJson $Store 'reports/restore.json' @{ backup = $File.Name; items = $view; backups = @($Files | Select-Object -First 60 | ForEach-Object { @{ name = $_.Name; when = "$($_.LastWriteTime.ToString('ddd d MMM yyyy, HH:mm'))$(if ($_.Name -like '*-deleted.json') { ' (one contact you deleted)' })" } }) }; return
  }
  if ($ApplyFile) { $keys = @([IO.File]::ReadAllLines($ApplyFile) | Where-Object { $_ }) }
  else {
    if (-not $plan.Count) { Write-Host 'Nothing to put back: your contacts are the same as in this backup.' -ForegroundColor Green; return }
    for ($i = 0; $i -lt $plan.Count; $i++) { Write-Host ("   {0,3}. {1}  ({2})" -f ($i + 1), $plan[$i].Name, $(if ($plan[$i].Kind -eq 'missing') { 'no longer in your contacts' } else { 'different now: ' + ($plan[$i].Fields -join ', ') })) }
    $a = Read-Host 'Which ones to put back (numbers separated by commas, or ALL)'; if (-not $a) { Write-Host 'Nothing done.'; return }
    $keys = if ($a -eq 'ALL') { @($plan | ForEach-Object { $_.Key }) } else { @($a -split '[,\s]+' | Where-Object { $_ -match '^\d+$' -and [int]$_ -ge 1 -and [int]$_ -le $plan.Count } | ForEach-Object { $plan[[int]$_ - 1].Key }) }
  }
  $todo = @($plan | Where-Object { $keys -contains $_.Key }); if (-not $todo.Count) { Write-Host 'Nothing done.'; return }
  # today's situation is backed up first, so a restore can itself be undone
  Set-StoreJson $Store "backups/$((Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss'))-restore.json" @($now | ForEach-Object { $_['_raw'] })
  $state = Get-StoreJson $Store 'state.json'; $bad = 0
  $done = 0
  foreach ($t in $todo) { if ($todo.Count -gt 1) { try { & $Store.PutText 'progress.txt' "0 $done $($todo.Count)" } catch {} }; $done++; try { Write-Host "   $($t.Name): $(Invoke-RestoreItem $Client $t $state)" -ForegroundColor Green; $sid = [string]$t.Backup['_syncId']; if ($t.Kind -eq 'missing' -and $sid) { Set-PeerDecision $Store "missing:$sid" '' } } catch { $bad++; Write-Host "   $($t.Name): FAILED ($($_.Exception.Message))" -ForegroundColor Red } }
  Write-Host "RESTORED: $($todo.Count - $bad) of $($todo.Count). Changes to shared contacts are sent at your next sync."
}
