# Shared by the tools that work on your own mailbox: find the settings and data folder, then sign in.
function Open-OwnStore([string]$App, [string]$Config, [string]$DataDir) {
  if (-not $Config) { $Config = Join-Path $App 'config.json'; $old = Join-Path $App '..\config.json'; if (-not (Test-Path $Config) -and (Test-Path $old)) { $Config = $old } }
  $cfg = ConvertTo-Hashtable (Get-Content -LiteralPath $Config -Raw | ConvertFrom-Json)
  if (-not $DataDir) { $DataDir = if ($cfg['dataDir']) { $cfg['dataDir'] } else { Join-Path $App 'data' }; $oldData = Join-Path $App '..\data'; if (-not (Test-Path $DataDir) -and (Test-Path $oldData)) { $DataDir = $oldData } }
  @{ Cfg = $cfg; Store = (New-FileStore ([IO.Path]::GetFullPath($DataDir))) }
}
function Connect-OwnMailbox($Cfg, $Store, [switch]$NoPrompt) {
  $id = if ($Cfg['clientId']) { $Cfg['clientId'] } else { '14d82eec-204b-4c2f-b7e8-296a70dab67e' }; $ten = if ($Cfg['tenant']) { $Cfg['tenant'] } else { 'organizations' }
  $site = if (-not $Cfg['sharePointSite']) { '' } elseif ($Cfg['sitesSelected']) { 'https://graph.microsoft.com/Sites.Selected ' } else { 'https://graph.microsoft.com/Files.ReadWrite.All ' }
  $who = Connect-Delegated -Tenant $ten -ClientId $id -Scope "https://graph.microsoft.com/Contacts.ReadWrite ${site}offline_access" -CachePath (Join-Path $Store.Root 'auth.cache') -NoPrompt:$NoPrompt
  if ($who.Upn -ne $Cfg['me'] -and $who.Mail -ne $Cfg['me']) { throw "You signed in as $($who.Upn), but this PC is set up for $($Cfg['me'])." }
  New-GraphClient -Token { Get-DelegatedAccessToken } -MailboxA $Cfg['me'] -CachePath (Join-Path $Store.Root 'contacts.cache')
}
