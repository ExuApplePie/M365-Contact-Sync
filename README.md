# contact-sync

**Using it:** double-click `Contact-Sync.cmd`. **Setting it up:** [docs/GETTING-STARTED.md](app/docs/GETTING-STARTED.md) (every step in order).

> **Both PCs must be updated together.** Shared files are now version 2. An older copy of the tool refuses them (it says the file is damaged) and changes nothing until it is updated.

Keeps shared client contacts identical in two Exchange Online mailboxes, so they appear in new Outlook, classic Outlook, OWA, Outlook mobile and the phone's native contacts and caller ID. Each person can keep other contacts private.

It works because every shared contact is a real copy in **each person's own default Contacts folder**. That is the only location every client supports (see [why other approaches fail](app/docs/WHY.md)).

## How it works, in one minute

- Put the Outlook category **Shared** on a contact. When you next run the sync it is published to a shared folder; when your colleague next runs it, it is copied into **their own** default Contacts folder, and from then on the two copies are kept in step.
- **Nobody ever edits the other person's mailbox.** Each of you runs the tool for your own mailbox only; the two of you exchange data through one file each in a SharePoint document library (the tool reads and writes it directly via Graph).
- Contacts without the category are never read as shared, changed or deleted. Contacts with Outlook's **Private** flag are never shared, even if they carry the category.
- Each copy carries a hidden sync ID (an extended property). A stored "base" version of every pair allows a three-way, field-by-field merge: an edit on either side flows to the other; edits to different fields both survive; edits to the **same** field differently are reported as a conflict and left alone until a person fixes one copy.
- **Only a deliberate delete travels:** give the contact the categories **Shared** and **Deleted**, and the next sync removes your copy and asks your colleague: delete theirs too, or keep it as a private contact. A contact that merely disappears (deleted in Outlook, moved to another folder, an accident) never deletes the other copy: Contact Sync asks what you meant. Removing the "Shared" category **unshares**: both copies are kept, unlinked, and the tag is removed from the other copy.
- **Run it from a window** (`Contact-Sync.cmd`), let it run by itself for small everyday changes (about once a minute while the window is open, every 3 hours when it is closed), or use one PowerShell command ([docs/LOCAL.md](app/docs/LOCAL.md)): no server, no Azure, nothing to install, no permissions on anyone else's mailbox.

## Status: be honest about what is proven

| Piece | State |
|---|---|
| Merge and decision logic ([src/ContactMerge.psm1](app/src/ContactMerge.psm1)) | Built. Tens of thousands of randomised and replay checks pass on Windows PowerShell 5.1 |
| **Peer-to-peer engine** ([src/PeerEngine.psm1](app/src/PeerEngine.psm1)): publish and import, own mailbox only | Built. Tested against fakes of two private mailboxes plus a shared folder, including random edits, deletes, accidents, cut-off runs and lost state ([Peer.Tests.ps1](app/tests/Peer.Tests.ps1), [Regression.Tests.ps1](app/tests/Regression.Tests.ps1)) |
| Graph client ([src/GraphClient.psm1](app/src/GraphClient.psm1)), sign-in ([src/DeviceAuth.psm1](app/src/DeviceAuth.psm1)) | Built, no automated test against a real tenant |
| Runner ([Sync-Contacts.ps1](app/Sync-Contacts.ps1)) and SharePoint store ([src/SharePointStore.psm1](app/src/SharePointStore.psm1)) | Built. SharePoint logic tested against a fake ([SharePoint.Tests.ps1](app/tests/SharePoint.Tests.ps1)); no automated test against real SharePoint |
| Window ([ui/Contact-Sync.ps1](app/ui/Contact-Sync.ps1)) | Built. Driven end to end with the real engine and a pretend Outlook ([Window.Tests.ps1](app/tests/Window.Tests.ps1)); not yet used with a real mailbox |
| Managing contacts in the window ([Contacts.psm1](app/src/Contacts.psm1), [Manage-Contacts.ps1](app/tools/Manage-Contacts.ps1)): search, add, edit, share, delete | Built. Tested against a fake mailbox ([Contacts.Tests.ps1](app/tests/Contacts.Tests.ps1)); not yet used with a real one |
| Sending on save and the once-a-minute check ([Watch-Changes.ps1](app/tools/Watch-Changes.ps1), [Watch.psm1](app/src/Watch.psm1)) | Built. Tested with the real window and a pretend Outlook and SharePoint ([Send.Tests.ps1](app/tests/Send.Tests.ps1), [Live.Tests.ps1](app/tests/Live.Tests.ps1)); not yet used with a real tenant |
| Deletes page (approve, or keep privately) | Built. Tested in the engine and the real window ([Deletes.Tests.ps1](app/tests/Deletes.Tests.ps1), [Window.Tests.ps1](app/tests/Window.Tests.ps1)) |
| Activity page, logs, notifications, retries, repair of damaged files ([Health.psm1](app/src/Health.psm1)) | Built. Tested with simulated failures ([Health.Tests.ps1](app/tests/Health.Tests.ps1), [Entry.Tests.ps1](app/tests/Entry.Tests.ps1)); Windows notifications have not been checked by eye |
| Automatic sync (Windows scheduled task) | Built. Its rules are tested; the task itself has not been registered and run on a real PC |
| Export and analysis tools ([tools/](app/tools)) | Built; analysis tested on synthetic data, export **not run** against Graph |
| End-to-end test against real mailboxes | **Needs rewriting** for the peer model |
| Restore from a backup ([Restore-Contacts.ps1](app/tools/Restore-Contacts.ps1), also in the window) | Built. Tested against a fake mailbox |

Assumptions to confirm on the first live contact with Graph: default-folder lookup, writing the sync ID with PATCH, what DELETE does to a contact (expected: moves to Deleted Items), and that the Microsoft public sign-in app can be consented to in your tenant.

## Safety design

- **You see every change before it is made.** The window and `Sync-Now.cmd` list the changes and wait for your OK. If anything changed in the meantime, nothing is done and you get the new list.
- **Missing is not deleted.** A contact that is absent, on either side, never causes a delete. Deletes need an explicit marker.
- **Cut-off runs are finished correctly:** what a run is about to do is written down first.
- **Dry-run by default, publishes nothing.** Real writes need `-Live` **and** `{"enabled":true,"dryRun":false}` in your `data\control.json`.
- **Off switch:** `"enabled":false` in your `control.json`. The run then makes no Graph calls.
- **Backup** of your own mailbox before every live run that has changes (dry-runs: at most every 12 hours). Backups, logs and history older than 90 days are removed (`retentionDays`); the five newest always stay.
- **The automatic sync has strict limits:** at most 20 changes.
- **No delete without your OK:** a delete made by your colleague waits on the Deletes page, however you sync. An approval counts only for that one delete, and only if the contact has not changed since.
- **Failures are noticed:** every run leaves a line in the activity log. Lost connections are tried again; what needs a person is reported at once, the rest after a day without success. Network calls and background syncs that hang are stopped. Damaged data files are put aside and rebuilt.
- **Write guard:** the engine refuses to modify any contact that is neither tagged Shared nor already linked.
- **ETag-guarded writes** with re-merge on conflict; **echo suppression** so its own writes never loop.
- **Audit log** per run (no names, emails or phone numbers in it) and a **run lock** against overlapping runs.
- **Least privilege:** you sign in as yourself with permission for your own contacts only. No admin roles, no tenant-wide consent, no permission on the other mailbox.
- **Checked files:** a half-uploaded or damaged file is rejected, and so is one older than the last you received. A missing or invalid file never deletes anything.
- **What the check does NOT do:** it detects damage, not tampering. Anyone who can edit the SharePoint folder can change what you receive, for example a phone number. Give only the two of you access.
- **Personal categories stay personal:** only `Shared` is synced.

## Layout

| Path | Purpose |
|---|---|
| `src/` | Modules: merge logic, storage, Graph client, engine |
| `app/Sync-Contacts.ps1` | Run the sync by hand from your PC (publish + import, own mailbox only). Settings come from `config.json` (copy `config.example.json`; git-ignored) |
| `Contact-Sync.cmd` (the window; all you need day to day). `Test-Sync.cmd` and `Sync-Now.cmd` do the same as text, and `app/Turn-On-Live.cmd`, `app/Turn-Off-Live.cmd`, `app/Sign-Out.cmd`, `app/Test-Scenarios.cmd` (makes ZZ-Test contacts and walks you through testing conflicts, duplicates and deletes) | Double-click launchers for non-technical users: test run, allow real changes once, daily sync, switch real changes off (see the easy-mode appendix in GETTING-STARTED) |
| `app/tools/` | `Export-Contacts.ps1`, `Analyze-Contacts.ps1` (first look at your data), `Grant-SiteAccess.ps1` (admin: give the app one site; list-only unless `-Grant`), `Restore-Contacts.ps1`, `Manage-Contacts.ps1` and `Watch-Changes.ps1` (used by the window), `Test-Scenarios.ps1` |
| `app/tests/` | `Run-Tests.ps1` (merge properties and Power Automate replays), `Peer.Tests.ps1` (the real engine, scenario by scenario), `Exhaustive.Tests.ps1` (every input of a finite domain for the per-contact decision; see [docs/PROOFS.md](app/docs/PROOFS.md)), `Properties.Tests.ps1` (random histories checked against rules R1-R10: isolation, dry-run purity, privacy, convergence, deletes, edit-beats-delete, damaged files; CI runs six seeds), `Regression.Tests.ps1` (one test per bug that lost or mixed up contacts, plus random accidents), `Restore.Tests.ps1`, `Entry.Tests.ps1` (the real script as a process), `Window.Tests.ps1`, `SharePoint.Tests.ps1` |
| `history-<address>.txt` (on SharePoint, one per person) | Record of the edits and deletions that person's syncs made in the last 90 days (see the Appendix in the getting-started guide) |
| `app/docs/` | [LOCAL](app/docs/LOCAL.md) (run by hand, start here), [USER-GUIDE](app/docs/USER-GUIDE.md) (for both of you), [WHY](app/docs/WHY.md), [SPEC](app/SPEC.md) |

## Run the tests (no installs)

Open Windows PowerShell in this folder:

```powershell
.\app\tests\Run-Tests.ps1
.\app\tests\Peer.Tests.ps1
.\app\tests\SharePoint.Tests.ps1
```

Each must end with `0 failed`. The others in `app\tests` run the same way. If scripts are blocked: `powershell -ExecutionPolicy Bypass -File .\app\tests\Run-Tests.ps1`.

## Next steps, in order

Full commands are in [docs/GETTING-STARTED.md](app/docs/GETTING-STARTED.md).

1. **Admin, once:** register the Entra app and grant it one SharePoint site (Parts 2 and 3).
2. **Each PC:** get the code, copy `app/config.example.json` to `app/config.json` and fill it in (your address, your colleague's, the site, client id, tenant id).
3. **Optional:** read-only export and analysis of your contacts (Part 4).
4. **Each PC:** double-click `Test-Sync.cmd` for a dry-run (Part 5). It changes nothing.
5. Tag a throwaway `ZZ-Test` contact `Shared` and try a live run (Part 6).
6. One week of dry-run, both of you sign off, then go live and complete the client checklist (Parts 7 to 9).

Still to do: an automated end-to-end test against real mailboxes (`app/Test-Scenarios.cmd` guides you through it by hand).

Out of scope for now: exports to other systems. Fields are kept structured (separate first/last name, company, one phone per field, structured addresses) so a later one-way export is trivial.
