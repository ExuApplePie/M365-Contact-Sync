# contact-sync

**Start here: [docs/GETTING-STARTED.md](app/docs/GETTING-STARTED.md)** (every step in order, with the commands).

Keeps shared client contacts identical in two Exchange Online mailboxes, so they appear in new Outlook, classic Outlook, OWA, Outlook mobile and the phone's native contacts and caller ID. Each person can keep other contacts private.

It works because every shared contact is a real copy in **each person's own default Contacts folder**. That is the only location every client supports (see [why other approaches fail](app/docs/WHY.md)).

## How it works, in one minute

- Put the Outlook category **Shared** on a contact. When you next run the sync it is published to a shared folder; when your colleague next runs it, it is copied into **their own** default Contacts folder, and from then on the two copies are kept in step.
- **Nobody ever edits the other person's mailbox.** Each of you runs the tool for your own mailbox only; the two of you exchange data through one file each in a SharePoint document library (the tool reads and writes it directly via Graph).
- Contacts without the category are never read as shared, changed or deleted. Contacts with Outlook's **Private** flag are never shared, even if they carry the category.
- Each copy carries a hidden sync ID (an extended property). A stored "base" version of every pair allows a three-way, field-by-field merge: an edit on either side flows to the other; edits to different fields both survive; edits to the **same** field differently are reported as a conflict and left alone until a person fixes one copy.
- Deleting a shared contact on one side deletes the other copy (it goes to Deleted Items) and stays deleted. Removing the "Shared" category **unshares**: both copies are kept, unlinked, and the tag is removed from the other copy.
- **Run it by hand** from your PC with one PowerShell command ([docs/LOCAL.md](app/docs/LOCAL.md)): no server, no Azure, nothing to install, no permissions on anyone else's mailbox.

## Status: be honest about what is proven

| Piece | State |
|---|---|
| Merge and decision logic ([src/ContactMerge.psm1](app/src/ContactMerge.psm1)) | Built. 38,507 randomised and replay checks pass on Windows PowerShell 5.1 |
| **Peer-to-peer engine** ([src/PeerEngine.psm1](app/src/PeerEngine.psm1)): publish and import, own mailbox only | Built. Tested against fakes of two private mailboxes plus a shared folder, including randomised edit/delete/unshare sequences with random run order ([tests/Peer.Tests.ps1](tests/Peer.Tests.ps1)) |
| Graph client ([src/GraphClient.psm1](app/src/GraphClient.psm1)), sign-in ([src/DeviceAuth.psm1](app/src/DeviceAuth.psm1)) | Built, **never run against a real tenant** |
| Runner ([Sync-Contacts.ps1](app/Sync-Contacts.ps1)) and SharePoint store ([src/SharePointStore.psm1](app/src/SharePointStore.psm1)) | Built. SharePoint logic tested against a fake ([tests/SharePoint.Tests.ps1](tests/SharePoint.Tests.ps1)); **never run against real SharePoint or Graph** |
| Export and analysis tools ([tools/](app/tools)) | Built; analysis tested on synthetic data, export **not run** against Graph |
| End-to-end test against real mailboxes | **Needs rewriting** for the peer model |
| Restore-from-backup script | **Not written**; backups are raw Graph JSON, restoring is manual |

Assumptions to confirm on the first live contact with Graph: default-folder lookup, writing the sync ID with PATCH, what DELETE does to a contact (expected: moves to Deleted Items), and that the Microsoft public sign-in app can be consented to in your tenant.

## Safety design

- **Dry-run by default, publishes nothing.** Real writes need `-Live` **and** `{"enabled":true,"dryRun":false}` in your `data\control.json`.
- **Off switch:** `"enabled":false` in your `control.json`. The run then makes no Graph calls.
- **Backup** of both mailboxes before every live run that has changes (dry-runs: at most every 12 hours).
- **Plan first, then write.** If the planned writes exceed `MaxWrites` (default 50) the run aborts before writing anything.
- **Write guard:** the engine refuses to modify any contact that is neither tagged Shared nor already linked.
- **ETag-guarded writes** with re-merge on conflict; **echo suppression** so its own writes never loop.
- **Audit log** per run (no names, emails or phone numbers in it) and a **run lock** against overlapping runs.
- **Least privilege:** you sign in as yourself with permission for your own contacts only. No admin roles, no tenant-wide consent, no permission on the other mailbox.
- **Checksummed snapshots:** a partial or altered peer file is rejected; a missing or invalid file never deletes anything. If a run would remove more than `MaxWrites` of your shared contacts it refuses to publish.

## Layout

| Path | Purpose |
|---|---|
| `src/` | Modules: merge logic, storage, Graph client, engine |
| `app/Sync-Contacts.ps1` | Run the sync by hand from your PC (publish + import, own mailbox only). Settings come from `config.json` (copy `config.example.json`; git-ignored) |
| `Test-Sync.cmd` and `Sync-Now.cmd` (the only two you need day to day, in the main folder), and `app/Turn-On-Live.cmd`, `app/Turn-Off-Live.cmd`, `app/Sign-Out.cmd`, `app/Test-Scenarios.cmd` (makes ZZ-Test contacts and walks you through testing conflicts, duplicates and deletes) | Double-click launchers for non-technical users: test run, allow real changes once, daily sync, switch real changes off (see the easy-mode appendix in GETTING-STARTED) |
| `app/tools/` | `Export-Contacts.ps1`, `Analyze-Contacts.ps1` (first look at your data), `Grant-SiteAccess.ps1` (admin: give the app one site; list-only unless `-Grant`), `Build-Runbook.ps1` (bundles for Azure) |
| `app/tests/` | `Run-Tests.ps1` (merge properties and Power Automate replays), `Peer.Tests.ps1` (the real engine, scenario by scenario), `Exhaustive.Tests.ps1` (every input of a finite domain for the per-contact decision; see [docs/PROOFS.md](app/docs/PROOFS.md)), `Properties.Tests.ps1` (random histories checked against rules R1-R10: isolation, dry-run purity, privacy, convergence, deletes, edit-beats-delete, damaged files; CI runs six seeds), `SharePoint.Tests.ps1`, `Engine.Tests.ps1` (superseded engine) |
| `history-<address>.txt` (on SharePoint, one per person) | Append-only record of the edits and deletions that person's syncs made (see the Appendix in the getting-started guide) |
| `app/docs/` | [LOCAL](app/docs/LOCAL.md) (run by hand, start here), [USER-GUIDE](app/docs/USER-GUIDE.md) (for both of you), [WHY](app/docs/WHY.md), [SPEC](app/SPEC.md) |

## Run the tests (no installs)

Open Windows PowerShell in this folder:

```powershell
.\app\tests\Run-Tests.ps1
.\app\tests\Peer.Tests.ps1
.\app\tests\SharePoint.Tests.ps1
```

Both must end with `0 failed`. If scripts are blocked: `powershell -ExecutionPolicy Bypass -File .\app\tests\Run-Tests.ps1`.

## Next steps, in order

Full commands are in [docs/GETTING-STARTED.md](app/docs/GETTING-STARTED.md).

1. **Admin, once:** register the Entra app and grant it one SharePoint site (Parts 2 and 3).
2. **Each PC:** get the code, copy `app/config.example.json` to `app/config.json` and fill it in (your address, your colleague's, the site, client id, tenant id).
3. **Optional:** read-only export and analysis of your contacts (Part 4).
4. **Each PC:** double-click `Test-Sync.cmd` for a dry-run (Part 5). It changes nothing.
5. Tag a throwaway `ZZ-Test` contact `Shared` and try a live run (Part 6).
6. One week of dry-run, both of you sign off, then go live and complete the client checklist (Parts 7 to 9).

Still to do: an end-to-end `ZZ-Test` script for the peer model, and a restore-from-backup script.

Out of scope for now: exports to other systems. Fields are kept structured (separate first/last name, company, one phone per field, structured addresses) so a later one-way export is trivial.
