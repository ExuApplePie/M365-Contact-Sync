# Operations

> Written for the peer-to-peer model: replace "storage container" by your own `data\` folder (state, backups, audit, conflicts, reports, control.json) and note that the only shared thing is the exchange folder with `snapshot-<person>.json`. Sections about Azure, Automation schedules, RBAC and `Get-ReconciliationReport` runbooks are superseded; use `Sync-Contacts.ps1 -Reconcile`.

## What lives in the storage container

| Blob | Meaning |
|---|---|
| `control.json` | `{"enabled":true,"dryRun":true}`: the off switch and the live arming |
| `state.json` | The link table and the last agreed ("base") version of every shared contact. Contains contact data |
| `run.lock` | Present only while a run is in progress (stale after 30 minutes) |
| `backups/<time>-<run>/A.json, B.json` | Raw copies of both default Contacts folders before changes. `backups/last.json` records the last one |
| `audit/<time>-<run>.jsonl` | One line per decision: action, link id, side, field names. No names, emails or numbers |
| `conflicts/open.json`, `.md` | Open conflicts (live runs) |
| `reports/dry-run-latest.json` | What the latest dry-run would write or conflict on |
| `reports/reconciliation.json` | Output of the reconciliation runbook |

`A` is the runbook parameter `MailboxA`; `B` is `MailboxB`.

## Off switch

Any of these, fastest first:

1. Edit `control.json` to `{"enabled":false}`. The next run exits before any Graph call.
2. Disable the Automation schedule.
3. Remove the Exchange role assignment (`Remove-ManagementRoleAssignment`): the identity loses mailbox access entirely.

To pause real writes but keep watching: `{"enabled":true,"dryRun":true}`.

## The week of dry-run

Each day look at `reports/dry-run-latest.json` and the newest `audit/` files:

- `wouldWrite` should look sensible (creates for newly tagged contacts; few or no patches or deletes you can't explain).
- `wouldConflict` lists contact name and field. Review the same contacts in Outlook and decide who is right.
- `needsReview` > 0 means a tagged contact has an untagged or ambiguous lookalike on the other side. Resolve by tagging both or deleting one.
- An `ABORT:write-cap-exceeded` line means more than `MaxWrites` (default 50) were planned: expected on the very first live run if you tag many contacts; raise `-MaxWrites` deliberately or tag in batches.

Note that a dry-run never saves state, so every run re-plans the same creates until you go live. That is expected.

**Sign-off** (write the date and initials):

| Check | Person 1 | Person 2 |
|---|---|---|
| ZZ-Test end-to-end runbook passes with 0 failed | | |
| Seven days of dry-run with no unexplained write, delete or ERROR line | | |
| Every conflict reviewed and understood | | |
| No `possible-duplicate` left unresolved | | |
| Private contacts confirmed absent from the plan | | |
| Backups present in `backups/` | | |

## Going live and reconciliation

See [SETUP, step 8](SETUP.md). After the first live run and any time you doubt things, run the `Get-ReconciliationReport` runbook. It is read-only and fails if:

- a linked pair has differing fields (other than open conflicts),
- a counterpart is missing, a deleted contact is still present, or
- a Shared contact has no link.

"Untagged contacts untouched" is enforced inside the engine (it throws `REFUSED` on a write to an untagged, unlinked contact) and covered by tests. It is not independently re-verified by the report.

## Restoring from a backup

There is no restore script yet. The backup files are the raw Graph JSON of every contact in both default folders. Practical options today:

- A deleted contact: recover it from **Deleted Items** in the mailbox (Deleted Items or Recoverable Items), then re-tag it.
- A bad bulk change: turn the off switch on first, then use the backup JSON to re-create or fix contacts by hand or with a one-off script. Ask for a restore script if you want one built.

## Troubleshooting

| Symptom | Likely cause |
|---|---|
| Runbook status `locked` | Another run is active, or a stale lock younger than 30 minutes. Wait, or delete `run.lock` if you are sure |
| `ERROR:…403` / access denied in audit | RBAC assignment missing, still propagating (up to 2 hours), or the mailbox is outside the scope. Re-run `Test-ServicePrincipalAuthorization` |
| `ERROR:PRECONDITION` repeatedly | Something else is editing the same contact continuously (for example an old Power Automate flow). Turn the old flow off |
| Status `aborted-write-cap` | See above |
| Contact not appearing | Tag spelled differently, Private flag set, or it is waiting for the hourly run |
| Old Power Automate flows still on | **Turn them off** before go-live, or they will fight this system |

## Maintenance

- Re-run both test files after any change and keep them at `0 failed`. CI does the same on every push.
- Rebuild the runbooks with `tools\Build-Runbook.ps1` and re-paste after code changes.
- Review the storage lifecycle rule (90 days) and who can read the container.
