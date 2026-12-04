# Step 0 (export and analyse your data) and SUPERSEDED Azure notes

> **Only step 0 below is current.** Everything from step 1 on describes the earlier central design (one service writing to both mailboxes), which you rejected. It is kept for reference and no longer matches the tool. To run the sync, use [LOCAL.md](LOCAL.md).

Needs: a Microsoft 365 Business Premium admin (Global Admin or Exchange Administrator + Azure subscription owner) and a browser. Use **Azure Cloud Shell** (portal.azure.com, the `>_` icon) for the command-line steps; nothing to install.

> Status: Steps 1-8 have not yet been executed against your tenant. Treat exact portal wording and the RBAC behaviour (step 4) as things to confirm as you go; Microsoft's own page is the reference: [Role Based Access Control for Applications in Exchange Online](https://learn.microsoft.com/exchange/permissions-exo/application-rbac).

## 0. Look at your data first (15 minutes, no Azure needed)

On each person's PC, in Windows PowerShell, from this folder:

```powershell
.\tools\Export-Contacts.ps1 -Mailbox you@firm.com -Label alice
.\tools\Export-Contacts.ps1 -Mailbox partner@firm.com -Label bob
```

Each run shows a code and a web address; sign in as that person. It only reads (permission: Contacts.Read). If your tenant blocks the default app, ask an admin to approve "Microsoft Graph Command Line Tools" once, or register your own public-client app with delegated `Contacts.Read` and pass `-ClientId`.

Copy both `exports\alice` and `exports\bob` folders to one PC, then:

```powershell
.\tools\Analyze-Contacts.ps1 -Labels alice,bob
```

Read `exports\summary.md`: duplicates inside each mailbox, contacts present in both, same-field conflicts, and which fields you actually use. Tidy obvious duplicates in Outlook **before** go-live. The exports contain personal data; delete them when done.

## 1. Storage

Portal, Storage accounts, Create: Standard, LRS, "Allow Blob anonymous access" **disabled**, minimum TLS 1.2. Create a **private** container named `contactsync`. Add a lifecycle rule to delete blobs under `backups/` and `audit/` after 90 days. The container holds contact data (state and backups): restrict who has access to it.

## 2. Automation account and managed identity

Portal, Automation Accounts, Create. Under Identity, turn on **System assigned**. Note its **Object (principal) ID**.

Give that identity **Storage Blob Data Contributor** on the storage account (Storage account, Access control (IAM), Add role assignment, Managed identity).

## 3. Mailbox access: Exchange RBAC for Applications

In Cloud Shell (PowerShell), as an Exchange admin:

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser   # first time only; Cloud Shell allows this
Connect-ExchangeOnline

$objectId = '<Automation account principal ID from step 2>'
$appId    = (Get-AzADServicePrincipal -ObjectId $objectId).AppId     # or: Enterprise applications, the identity's Application ID

New-ServicePrincipal -AppId $appId -ObjectId $objectId -DisplayName 'contact-sync'
New-ManagementScope -Name 'contact-sync-mailboxes' -RecipientRestrictionFilter "PrimarySmtpAddress -eq 'you@firm.com' -or PrimarySmtpAddress -eq 'partner@firm.com'"
New-ManagementRoleAssignment -App $objectId -Role 'Application Contacts.ReadWrite' -CustomResourceScope 'contact-sync-mailboxes'

Test-ServicePrincipalAuthorization -Identity $objectId -Resource you@firm.com
Test-ServicePrincipalAuthorization -Identity $objectId -Resource someone-else@firm.com   # must NOT be authorised
```

Rules that matter:
- **Do not** grant this identity any Microsoft Graph application permission (Contacts, Mail, Directory) in Entra. An org-wide grant would bypass the two-mailbox scope. Microsoft: RBAC grants act *in addition to* Entra grants.
- Changes can take 30 minutes to 2 hours to apply; `Test-ServicePrincipalAuthorization` bypasses that cache.
- Optional, only if you will use `-EmailConflicts`: also `New-ManagementRoleAssignment -App $objectId -Role 'Application Mail.Send' -CustomResourceScope 'contact-sync-mailboxes'`. Leave it out otherwise.
- To switch the service off at the permission level at any time: remove the role assignment (`Remove-ManagementRoleAssignment`).

## 4. Build and import the runbooks

On any PC with this folder (Windows PowerShell):

```powershell
.\tools\Build-Runbook.ps1
```

This creates `dist\Run-ContactSync.ps1`, `dist\Get-ReconciliationReport.ps1` and `dist\E2E-ZZTest.ps1` (each is self-contained). In the Automation account: Runbooks, Create a runbook, **PowerShell**, runtime **7.4**, paste the contents of each file, Save, **Publish** (one runbook per file).

## 5. Control file (dry-run on)

Upload this as `control.json` to the root of the `contactsync` container (Storage browser, Upload):

```json
{ "enabled": true, "dryRun": true }
```

## 6. End-to-end test with throwaway ZZ-Test contacts

Import `dist\E2E-ZZTest.ps1` as a third runbook (PowerShell 7.4, publish). Start it with `MailboxA`, `MailboxB` and, ideally, `OutOfScopeMailbox` (any other mailbox in the tenant, to prove the identity is refused there). It takes a few minutes and prints PASS/FAIL per check.

What it does, safely: creates contacts named `ZZ-Test ...` in your real mailboxes; runs the real engine **scoped to that name prefix only** with its own temporary state (production state is not touched); checks dry-run, creation and field round-trip, sync-ID storage, echo suppression with real etags, edits, merge, conflicts, unshare, delete, the Private flag and untagged contacts; then deletes every `ZZ-Test*` contact. If it fails it ends with an error: **do not go live**. Afterwards purge the `ZZ-Test` items from each mailbox's Deleted Items by hand. It refuses to start if leftover `ZZ-Test` contacts exist.

Re-run it after every code change and before go-live. Its first run is also where the assumptions listed in the README get confirmed or broken: expect to fix things.

## 7. Run in dry-run

Runbook, Start, parameters: `MailboxA` (one of you), `MailboxB` (the other), `StorageAccount` (name). Leave `Live` off. Output is a JSON summary. Then look in the container for:

- `reports/dry-run-latest.json`: what it **would** write, and which conflicts it would raise
- `audit/…jsonl`: the decisions
- `backups/…`: raw copies of both mailboxes

Schedule: Runbook, Schedules, Link: **hourly** (Automation's minimum is one hour). The run lock prevents overlaps.

## 8. Go live (only after the week of dry-run and both sign-offs)

1. Edit `control.json` to `{ "enabled": true, "dryRun": false }`.
2. Change the schedule's runbook parameter to **Live = true**.
3. Run once manually, then run `Get-ReconciliationReport` and check `pass: true`.

Both switches are required; if either is missing the engine stays in dry-run and says so in the audit log.

## Cost

Automation: first 500 job-minutes per month are free; hourly short runs stay inside that. Storage: pennies. Expect about £0 to a few pounds per month. Check current Azure pricing for your region.

## Uninstall

Disable the schedule, delete the Automation account, remove the Exchange role assignment and service principal (`Remove-ManagementRoleAssignment`, `Remove-ServicePrincipal`), delete the storage account. The contacts in both mailboxes stay as they are.
