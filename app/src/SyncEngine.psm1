# Shared plan/op helpers used by PeerEngine (New-Plan builds the actions for one contact pair; Invoke-Op applies one write with the untagged-contact guard).
Set-StrictMode -Version 2.0
Import-Module (Join-Path $PSScriptRoot 'ContactMerge.psm1')
Import-Module (Join-Path $PSScriptRoot 'Store.psm1')

function Remove-Meta($Contact) { if (-not $Contact) { return $null }; $c = @{}; foreach ($k in $Contact.Keys) { if ($k -notlike '_*') { $c[$k] = $Contact[$k] } }; $c }

function New-Op([hashtable]$Props) {
  $op = @{ Kind = ''; Side = ''; Id = ''; Etag = ''; Contact = $null; Fields = @(); Desired = $null; Sid = ''; Stamp = $false; Linked = $false; Shared = $false; OtherCategories = @() }
  foreach ($k in $Props.Keys) { $op[$k] = $Props[$k] }; $op
}

function New-Plan($Sid, $Base, $Cur, [bool]$Tomb) {
  $r = Invoke-SyncPair $Base $Cur['A'] $Cur['B'] $Tomb
  $ops = @()
  $desired = if ($r.Unlinked) { '' } else { $Sid }
  foreach ($side in 'A', 'B') {
    $c = $Cur[$side]; $n = $r[$side]
    if (-not $c -and -not $n) { continue }
    if ($c -and -not $n) { $ops += New-Op @{ Kind = 'delete'; Side = $side; Id = $c['_id']; Sid = $Sid; Linked = ($c['_syncId'] -eq $Sid); Shared = (Test-Shared $c) }; continue }
    if (-not $c -and $n) { $ops += New-Op @{ Kind = 'create'; Side = $side; Contact = $n; Sid = $desired }; continue }
    $fields = @(Get-ChangedFields $c $n)
    $stamp = ($c['_syncId'] -ne $desired)
    if ($fields.Count -or $stamp) {
      $ops += New-Op @{ Kind = 'patch'; Side = $side; Id = $c['_id']; Etag = $c['_etag']; Contact = $n; Fields = $fields; Desired = $desired; Sid = $Sid
                 Stamp = $stamp; Linked = ($c['_syncId'] -eq $Sid); Shared = (Test-Shared $c); OtherCategories = @($(if ($c.ContainsKey('_otherCats')) { $c['_otherCats'] })) }
    }
  }
  @{ Sid = $Sid; Base = $Base; Cur = $Cur; Tomb = $Tomb; Result = $r; Ops = $ops }
}

function Invoke-Op($Client, $Op) {
  # Hard guard: never write to a contact that is neither linked nor Shared-tagged (untagged contacts stay untouched).
  if ($Op.Kind -in 'patch', 'delete' -and -not ($Op.Linked -or $Op.Shared)) { throw "REFUSED: $($Op.Kind) on an untagged, unlinked contact ($($Op.Sid))" }
  if ($Op.Kind -eq 'patch' -and $Op.Fields -contains 'categories') {
    # Only the "Shared" category is synced. The person's own other categories are not in the plan, so add them back or the write would erase them.
    $c = @{}; foreach ($k in $Op.Contact.Keys) { $c[$k] = $Op.Contact[$k] }
    $c['categories'] = @(@($c['categories']) + @($Op.OtherCategories) | Where-Object { $_ }); $Op.Contact = $c
  }
  switch ($Op.Kind) {
    'create' { & $Client.Create $Op.Side $Op.Contact $Op.Sid }
    'patch'  { & $Client.Patch $Op.Side $Op.Id $Op.Contact $Op.Fields $Op.Etag $Op.Desired }
    'delete' { & $Client.Delete $Op.Side $Op.Id; $null }
  }
}

Export-ModuleMember -Function New-Plan, Invoke-Op, Remove-Meta, New-Op
