# Contact sync: design spec (v0.1, awaiting export results)

> **Historical.** This was the first design (one central engine in Azure). The tool is now peer to peer; [LOCAL.md](docs/LOCAL.md) describes it and the comments above `Resolve-Contact` in [PeerEngine.psm1](src/PeerEngine.psm1) state the current rules.
> Rules that replaced the ones below: a delete needs the categories `Shared` + `Deleted` or an explicit choice (a missing contact never deletes anything by itself; the others are asked); linking needs a matching name, not only a phone number or email address; only the `Shared` category is synced.

Goal: every contact tagged "Shared" exists in each person's DEFAULT Contacts folder and stays consistent.
Untagged contacts are never read-modified, written or deleted.

## Runtime / no-install constraint
- Engine = PowerShell 7.4 runbook in Azure Automation (or Functions), system-assigned managed identity.
  Nothing is installed on either person's PC. Humans only use Outlook, plus the stock Windows PowerShell 5.1 for the one-off export.
- Graph via raw Invoke-RestMethod (no modules to version-pin). Token from the managed identity endpoint.
- Auth scope: Exchange RBAC for Applications. Roles `Application Contacts.ReadWrite` (only; no mail-send permission). Management scope = the two mailboxes. No Entra-level Graph consent granted (else RBAC is bypassed).

## Identity & state
- Tag: category "Shared" (exact, case-insensitive). Contacts with Outlook Private flag (PidLidPrivate) are NEVER synced, even if tagged;
  the run logs a warning.
- Link: extended property `String {GUID-we-generate} Name SyncId` = UUID, same on both copies.
- State store: Azure Storage table or blob (JSON) holding per SyncId: base snapshot (merged field set), both ETags (changeKey),
  both item ids, last-seen times; plus the Graph delta tokens per mailbox. Losing state => run falls back to dry-run + rebuild by SyncId.

## Algorithm per run
0. Kill switch: blob/Automation variable `SyncEnabled=false` => exit before any Graph call. `-DryRun` (default ON until sign-off) logs intended writes only.
1. Backup: full JSON export of both default folders to blob (timestamped, retained 90 days) BEFORE any write.
2. Delta query on default Contacts folder of each mailbox (contacts delta); falls back to full scan if token expired (410).
3. Classify each changed item: tagged / untagged / was-tagged (known SyncId, now untagged) / deleted.
4. Echo suppression: if an item's changeKey equals the changeKey we recorded when WE last wrote it, skip it (it is our own write).
5. Pair by SyncId. For tagged items lacking SyncId: new share => create the counterpart in the other mailbox, stamp SyncId on both.
6. Three-way merge per field vs base:  only A changed -> take A; only B -> take B; both same -> take; both different -> CONFLICT.
   Multi-valued fields (emails, phones, categories-other) merge as sets (add/remove vs base). Never overwrite a field with empty
   unless that side explicitly cleared it vs base.
7. Conflicts (DECIDED: no email, no Mail.Send permission): field left unchanged on both sides; written to `conflicts/open.json` and `conflicts/open.md`
   in the store (field, both values, both modified times, first-seen). Open conflicts persist in state; a person resolves by editing either copy
   so the two match (or one side is edited again) and the entry disappears on the next run.
8. Writes: PATCH with If-Match: <changeKey>. 412 => re-read, re-merge, retry up to 3, else skip + log. After write, store new changeKey (echo suppression) and new base.
9. Audit log: one JSON line per decision (run id, SyncId, action, fields, before/after hashes, not full PII) to blob + Automation output.

## Lifecycle rules (explicit)
- Delete (either side deletes a tagged contact): counterpart is moved to Deleted Items (recoverable), not hard-deleted. State marks SyncId `tombstoned`; 
  a tombstoned SyncId is never re-created even if it reappears (until a human re-tags with a fresh SyncId).
- Untag / Private ("Shared" removed, or Private flag set, on either copy): UNSHARE. Decided: the other person's copy is KEPT (never deleted).
  Both copies lose the SyncId link; the other copy also loses the "Shared" tag so it is not re-adopted; both are listed in the run's audit log. Re-sharing later = fresh SyncId.
- Delete vs edit: if one side deleted and the other edited since base, the edit wins (counterpart recreated, logged). Delete vs unchanged: delete propagates.
- Duplicates: a SyncId on >1 item in a mailbox => keep the oldest, flag the rest in the report, do not delete. Untagged lookalikes are never merged.
  Initial adoption of existing duplicates (same email on both sides, both tagged) => match by normalised email, then phone; ambiguous => report, do not write.
- Missing counterpart for a known SyncId (hard-deleted/purged): recreate if other side live and not tombstoned.
- Rate limits: honour Retry-After; max N writes per run (default 50) as a safety brake, tripping it aborts and emails.

## Data hygiene for a possible later one-way export
- Keep structured: givenName/surname/companyName separate, phones E.164-ish, one address block per type.

## Tests (proportionate)
- Pure merge function in its own module; Pester tests incl. seeded random-generation properties: convergence, idempotence, no lost edits, deletes stay deleted.
- Replay of Power Automate failure cases: echo loop, duplicate-on-create race, simultaneous edit, delete-then-recreate, stale overwrite.
- End-to-end script creating "ZZ-Test" contacts in the real mailboxes, then removing only items with that prefix.
- GitHub Actions: secret scan (gitleaks), Pester, PSScriptAnalyzer, OIDC deploy to Azure (no stored secrets).

## Implementation notes (v0.2)
- Delta is used to find WHICH contacts changed (ids only); each changed contact is then fetched in full with its extended properties
  (delta does not reliably return $expand data). Full list is read only when something changed (needed for backup and match checks).
- Two-key arming: real writes happen only if the runbook is started with -Live AND `control.json` has {"enabled":true,"dryRun":false}. Anything else is a dry run.
- Write plan is computed for every pair first; if planned writes exceed MaxWrites (default 50) the run aborts before writing anything.
- Engine refuses to write to any contact that is neither Shared-tagged nor already linked ("untagged untouched" is enforced, and audited).
- Verified against a live tenant by the two-PC live test (23 December 2026): default-folder id lookup, writing the extended property on contacts, DELETE removing a contact from the folder. Checked by hand in Outlook: the deleted contacts are in Deleted Items.
- Optional `-EmailConflicts` switch (default OFF): emails each mailbox owner a copy of the open-conflict report FROM and TO their own mailbox, only when the
  set of open conflicts has changed since the last email, never in dry-run. Requires the extra RBAC role `Application Mail.Send` scoped to the same two
  mailboxes; leave it ungranted if the switch is never used. The file log remains the system of record.
