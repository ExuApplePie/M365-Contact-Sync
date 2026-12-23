# Cheap checks for "did anything change?", so a real sync only runs when there is a reason. Reads only; the window decides what to do with the answer.
Set-StrictMode -Version 2.0
# $State: @{ peer = stamps of the others' files; mine = counter; link = where to continue in my own mailbox }. Returns $true when something is new.
function Update-WatchState($Client, $Exchange, [string[]]$Peer, $State, [switch]$Mine) {
  $new = $false; $s = @(foreach ($p in $Peer) { [string](& $Exchange.GetStamp "snapshot-$p.json") }) -join '|'
  if ($s -cne [string]$State['peer']) { $State['peer'] = $s; $new = $true }
  if ($Mine) {
    $first = -not $State['link']; $d = & $Client.Delta 'A' $State['link']; $State['link'] = $d.Link      # the first answer lists everybody: only the starting point
    if (-not $first -and (@($d.Changed).Count + @($d.Removed).Count)) { $State['mine'] = 1 + [int]$State['mine']; $new = $true }
  }
  $new
}
Export-ModuleMember -Function Update-WatchState
