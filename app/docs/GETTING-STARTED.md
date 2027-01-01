# Getting started: everything in order

> **The short way:** an administrator does Parts 2 and 3 once. Then each of you double-clicks `Contact-Sync.cmd`, fills in the settings page (the others can load the first person's settings file) and presses **Check for changes**. The other parts explain the details and the command-line way.
>
> **Updating from an earlier version: update every PC before anyone syncs again.** A copy with group support (up to five people) and one without it do not read each other's files. Until both are updated they import nothing from each other, and nothing is lost.
>
> **More than two people:** this guide describes two people, A and B. For a group of up to five, C, D and E do the same as B. Everybody lists all the others in `peers`, and all of them, and nobody else, get access to the SharePoint site. See [Changing who takes part](USER-GUIDE.md#changing-who-takes-part).

> **Folder layout:** the main folder holds `Contact-Sync.cmd` (the window), and `Test-Sync.cmd` and `Sync-Now.cmd` (the same as text). Everything else lives in the `app` folder. Every PowerShell command in this guide is run **from inside the `app` folder** (`cd app`), and `config.json` can be put in `app`: the window moves it to `%LOCALAPPDATA%\ContactSync`, where your settings and data are kept.

Do the parts in order. Parts marked **[admin]** need a Global Administrator (or the named role); everything else you each do for yourselves on your own PC.

**What this is:** each of you runs one PowerShell command on your own PC. It publishes your `Shared` contacts to a file in a SharePoint document library, and imports your colleague's file into your own Contacts folder. Nobody's run ever touches the other person's mailbox. No Azure, no server, no installs.

**Honest status:** the logic is tested against fakes, and the [live test](../../README.md#live-test) passed against two real mailboxes on 23 December 2026. Your tenant may be set up differently, so still start with `ZZ-Test` contacts. Every snag has a "send me" note below.

Names used below: **you** = `you@yourfirm.com` (call this person A), **colleague** = `partner@yourfirm.com` (B). Replace with the real addresses everywhere.

---

## Part 0: put the folder on every PC

Copy the whole `contact-sync` folder to each PC (for example `C:\Users\<you>\contact-sync`).

Open **Windows PowerShell** (the blue one in the Start menu) and move into the folder:

```powershell
cd C:\Users\<you>\contact-sync
```

If PowerShell says "running scripts is disabled", prefix every script command in this guide with `powershell -ExecutionPolicy Bypass -File `, for example:

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\Run-Tests.ps1
```

## Part 1: check the code works on your PC (2 minutes)

```powershell
.\tests\Run-Tests.ps1
.\tests\Peer.Tests.ps1
.\tests\SharePoint.Tests.ps1
```

Each must end with `0 failed`. (`Peer.Tests.ps1` takes a minute or two.) If one fails, stop and send me the output.

## Part 2 [admin]: register the app (about 10 minutes)

This is a small app registration that lets the tool sign in as each of you, with the narrowest permissions. Do it at **entra.microsoft.com** as a Global Administrator or Application Administrator.

1. **Identity → Applications → App registrations → New registration.**
   - Name: `contact-sync`
   - Supported account types: **Accounts in this organizational directory only**
   - Redirect URI: leave blank → **Register**.
2. On the overview page copy the **Application (client) ID**. Called `<client id>` below. Keep it somewhere handy.
3. **Authentication → Advanced settings → Allow public client flows = Yes → Save.**
4. **API permissions → Add a permission → Microsoft Graph → Delegated permissions.** Tick:
   - `Contacts.ReadWrite`
   - `Contacts.Read`
   - `Sites.Selected`
   - `offline_access`

   Click **Add permissions**, then **Grant admin consent for <your organisation>** and confirm. All four rows must show a green tick.

There is no secret or certificate to create: this kind of app has none, and nothing here needs one.

*If you would rather not register an app:* skip Parts 2 and 3, add `-ClientId` nowhere, and use the broader default in Part 5 (Microsoft's public sign-in app with the `Files.ReadWrite.All` permission, which applies to every file the signed-in person can open). Narrow access is recommended.

## Part 3 [admin]: choose the SharePoint site and give the app only that site

1. Pick or create a SharePoint site that **only the participants** are members of, with edit access. It will hold your clients' contact data. Note its address, for example `https://yourfirm.sharepoint.com/sites/Firm`.
2. From the `contact-sync` folder, as the admin:

   ```powershell
   .\tools\Grant-SiteAccess.ps1 -SiteUrl https://yourfirm.sharepoint.com/sites/Firm -AppId <client id> -AppName contact-sync -Grant
   ```

   It shows a code and a web address. Open the address, enter the code, sign in as the admin, and approve the `Sites.FullControl.All` prompt. The sign-in itself is not saved, **but the consent normally stays in Entra**. Remove it afterwards: Entra admin centre, Enterprise applications, *Microsoft Graph Command Line Tools*, Permissions.
3. Check it:

   ```powershell
   .\tools\Grant-SiteAccess.ps1 -SiteUrl https://yourfirm.sharepoint.com/sites/Firm -List
   ```

   One line should show role `write` and `contact-sync` with your client id.

To withdraw access any time: `.\tools\Grant-SiteAccess.ps1 -SiteUrl ... -AppId <client id> -Revoke`.

**If this fails:** send me the exact error text. This is the first real use of that call.

## Part 4: look at your data first, read-only (15 minutes, each PC)

This does not change anything. It tells us how many contacts there are, which duplicates exist, and which fields you use.

**Person A**, on A's PC:

```powershell
.\tools\Export-Contacts.ps1 -Mailbox you@yourfirm.com -Label alice -ClientId <client id>
```

**Person B**, on B's PC:

```powershell
.\tools\Export-Contacts.ps1 -Mailbox partner@yourfirm.com -Label bob -ClientId <client id>
```

Each shows a code and web address: open it and sign in **as yourself**. When it finishes you have a folder `exports\alice` (or `exports\bob`).

Copy both folders onto one PC (put them under that PC's `exports\`), then run:

```powershell
.\tools\Analyze-Contacts.ps1 -Labels alice,bob
```

Open `exports\summary.md`. It lists, per mailbox: contacts per folder, fields in use, categories, contacts that also exist in the other mailbox, same-field conflicts, and duplicates. Use it to:

- **Tidy duplicates** inside each mailbox in Outlook before going live.
- Decide which clients you actually want shared.
- Spot contacts with an Outlook **Private** flag (these will never be shared).

The export files contain client data: delete the `exports` folder when finished. Send me `summary.md` (or just its counts and field names) if you want me to review it.

## Part 5: first dry-run (each PC, nothing is changed)

Dry-run is the default: it shows what **would** happen to **your own** mailbox, changes nothing, and publishes nothing.

Tag one or two harmless test contacts first (see Part 6 below for how), or just run it on your real data to see the plan:

First fill in your `config.json` (copy `config.example.json`, see the Appendix at the end): your address, your colleagues' in `peers`, the site, client id and tenant id. Then **double-click `Test-Sync.cmd`** (or run `.\Sync-Contacts.ps1` in PowerShell). That is the whole of Part 5. Colleague: the same file with their own address in `me`, and everybody else's in `peers`.

Sign in as yourself when prompted. The first run creates a `data` folder next to the script with `control.json` set to dry-run.

Read `data\reports\dry-run-latest.json`: `wouldWriteToMyMailbox` lists what it would create, patch or delete in **your** mailbox; `wouldConflict` lists conflicts; `needsReview` counts contacts needing a human decision.

*Without a config file* you can pass everything on the command line instead: `.\Sync-Contacts.ps1 -Me you@yourfirm.com -Peer partner@yourfirm.com -SharePointSite <site url> -SitesSelected -ClientId <client id> -Tenant <tenant id>`.

*Using the broader default instead of your own app:* leave out `sitesSelected` and `clientId` (or `-SitesSelected -ClientId`).

**If the run errors:** the message will say what failed (sign-in, mailbox, SharePoint site or library). Send me the exact text.

## Part 6: tag contacts, and a safe manual test with throwaway contacts

To share a contact, give it the Outlook category **Shared**:

- **Classic Outlook / OWA:** open the contact → **Categorize** → **Shared** (create the category once, exactly `Shared`).
- **New Outlook:** the same. Microsoft's documentation lists contact categories in new Outlook as "Revised": if you cannot set a category there, tag in OWA or classic Outlook.
- Phone: tag in an Outlook client, not the phone's contacts app.

To keep a contact private: do not tag it. A contact with Outlook's **Private** flag is never shared even if tagged.

**Throwaway test (do this before real data):** each of you creates a contact named `ZZ-Test <your name>` with a fake email like `zz-test-a@example.invalid`, and tags it `Shared`. Then go through Parts 7 and 8 with only these. Delete the ZZ-Test contacts at the end (on both sides).

## Part 7: dry-run for a week

Run the Part 5 command once or twice a day (each of you). Read `data\reports\dry-run-latest.json` and the newest file in `data\audit\` each time. Dry-run publishes nothing, so your colleague sees nothing yet; that is expected.

**Sign off** before going live (date and initials):

| Check | You | Colleague |
|---|---|---|
| Seven days of dry-runs with nothing unexplained (no surprising creates, deletes or `ERROR` lines) | | |
| Every conflict in `wouldConflict` reviewed | | |
| `needsReview` is 0, or each one understood | | |
| Private contacts do not appear in the plan | | |
| Duplicates from Part 4 are tidied | | |
| Old Power Automate flows are **switched off** | | |

## Part 8: go live (one at a time)

1. **Person A** edits `data\control.json` to:

   ```json
   { "enabled": true, "dryRun": false }
   ```

   then runs the same thing as Part 5 with **`-Live`** added (double-click `Test-Sync.cmd` is not enough; run it from PowerShell, or from a Command Prompt as `Test-Sync.cmd -Live`):

   ```powershell
   .\Sync-Contacts.ps1 -Live
   ```

   It backs up your mailbox (`data\backups\`), applies any changes to **your** mailbox, and publishes your shared contacts to the SharePoint folder `ContactSync` (the tool creates it).
2. **Person B** arms their own `data\control.json` the same way and runs with `-Live`. B's mailbox now receives A's shared contacts, and B publishes theirs.
3. **A** runs `-Live` again to receive anything B published.

Both switches are required (`-Live` **and** `"dryRun": false`). If either is missing it stays a dry-run and says so.

## Part 9: check it worked

Read-only check that your shared contacts match what your colleague last published:

```powershell
.\Sync-Contacts.ps1 -Me you@yourfirm.com -Peer partner@yourfirm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm -SitesSelected -ClientId <client id> -Reconcile
```

`RECONCILIATION PASSED` means they match. Differences straight after you changed something are normal until your colleague has run.

Then tick the client checklist for the `ZZ-Test` contact on **each** of you:

| Check | You | Colleague |
|---|---|---|
| Appears in **new Outlook** | ☐ | ☐ |
| Appears in **classic Outlook** | ☐ | ☐ |
| Appears in **OWA** | ☐ | ☐ |
| Appears in **Outlook mobile** | ☐ | ☐ |
| Phone **native Contacts** shows it | ☐ | ☐ |
| Phone **caller ID** shows the name when the number rings | ☐ | ☐ |
| Edit in one place, it arrives in the other (after both have run) | ☐ | ☐ |
| Untag it: both copies stay, link gone | ☐ | ☐ |
| Delete the ZZ-Test contacts afterwards | ☐ | ☐ |

Phone note: Outlook mobile only copies contacts to the phone's contacts (and so caller ID) if **Sync contacts** is switched on for the account (Outlook mobile → Settings → your account → Sync contacts). Check it on both phones.

## Day to day

- Share a contact: add the category **Shared**. It travels when you run, and again when your colleague runs.
- Run the command (Part 5 with `-Live`) whenever you have changed shared contacts, and now and then to collect theirs. Daily is plenty.
- A change takes **two runs** to make a round trip (yours, then theirs).
- Delete a shared contact **for both of you**: add the category **Deleted** next to `Shared`, then sync. Your colleague decides on their **Deletes** page whether to delete their copy or keep it privately. If your colleague changed it and you had not seen that, it is kept.
- Deleting it in Outlook (or moving it) does the same: your colleague is asked about their copy, and you can still put yours back from your **Deletes** page. If more disappear at once than the delete limit (10), only you are asked.
- Remove the `Shared` category: **unshare**. All copies stay. If you are two, the tag is removed from the other copy as well; in a group, the others go on sharing.
- Conflicts (you both changed the same field differently): neither is overwritten. They are listed in `data\conflicts\open.md`. Choose a value in the window, or edit either copy so both match.

## Safety switches

| To do this | Do this |
|---|---|
| Stop your runs making any change | Set `"enabled": false` in `data\control.json` |
| Stop publishing to your colleague | The same. (Deleting `snapshot-<you>.json` is not enough: your next sync writes it again) |
| Stop the automatic sync | Switch off **Sync automatically** in the window |
| Cut the app's SharePoint access | `.\tools\Grant-SiteAccess.ps1 -SiteUrl ... -AppId <client id> -Revoke` |
| Recover a deleted contact | **Restore contacts** in the window (or `app\Restore-Contacts.cmd`), or Deleted Items in Outlook |

Built-in brakes: when you sync yourself, you see the list and decide. The automatic sync stops at 20 changes and asks you. A delete made by your colleague is never carried out without your OK. Contacts that vanish are never deleted on the other side without that person's OK.

## Troubleshooting

| What you see | What it means |
|---|---|
| `You signed in as X but -Me is Y` | You signed in as the wrong person. Run again and sign in as yourself |
| Sign-in blocked / "need admin approval" | Part 2 step 4: grant admin consent. For the broader default, an admin approves "Microsoft Graph Command Line Tools" once |
| `SharePoint site not found or no access` | Wrong site address, or the person cannot open the site, or Part 3 was not done |
| `Document library '…' not found` | Pass `-Library "<its exact name>"` |
| Status `peer-snapshot-invalid` | Your colleague's file looked incomplete or damaged (maybe still uploading). Nothing was deleted. Try again in a few minutes |
| Status `needs-approval` | More changes than the automatic sync may make. Open Contact Sync and look at the list |
| Status `peer-snapshot-old` | Your colleague's file is older than the last one you received. Ask them to sync once |
| Status `peer-snapshot-newer` | Your colleague has a newer version of the tool: update this PC |
| Status `peer-snapshot-outdated` | Your colleague still has an older version of the tool: update that PC |
| Status `locked` | A sync is running right now. Try again in a minute |
| A contact is missing on the other side | Tagged exactly `Shared`? Not Private? Have both of you run since? |
| `needsReview` > 0 | A tagged contact has an untagged look-alike in the other mailbox. Tag both, or delete one |

When asking for help, send: the exact error text, the newest file in `data\audit\` (it holds no names, emails or phone numbers), and `data\reports\dry-run-latest.json` (field names and contact names only).

## Things not done yet

The [live test](../../README.md#live-test) covers signing in, reading and writing the SharePoint folder, writing the hidden sync ID to a contact and deleting a contact, which lands in Deleted Items (checked in Outlook). It was run with the narrow `Sites.Selected` access from Parts 2 and 3. Still to be checked on a real tenant: withdrawing that access with `tools\Grant-SiteAccess.ps1 -Revoke`.

Other documents: [README](../../README.md) (overview and status), [LOCAL.md](LOCAL.md) (the design and options in more depth), [USER-GUIDE.md](USER-GUIDE.md) (day to day), [WHY.md](WHY.md) (why this design).

---

## Appendix: save your settings in config.json

Instead of typing the long command each time, copy `config.example.json` to `config.json` (same folder as `Sync-Contacts.ps1`, or `%LOCALAPPDATA%\ContactSync`, where the window keeps it), fill in your values, then run `.\Sync-Contacts.ps1` with no parameters, or double-click `Test-Sync.cmd` (add `-Live` when going live). Anything you type on the command line overrides the file. Allowed settings: `me`, `peers` (or `peer` for one colleague), `sharePointSite`, `library`, `folder`, `exchangeDir`, `dataDir`, `tenant`, `clientId`, `maxWrites`, `maxDeletes`, `retentionDays`, `sitesSelected`.

`config.json` is git-ignored, so the addresses, client ID and tenant ID never go to the public repo. None of them is a password (this tool has no secret), but do not commit them anyway. Share the filled-in file with your colleague over Teams (after you have opened the window it is in `%LOCALAPPDATA%\ContactSync`), changing `me` and `peers` for their copy (**Settings**, **Choose file** does this for you).

`tools\Export-Contacts.ps1` and `tools\Grant-SiteAccess.ps1` read the same `config.json`: `me` (the mailbox to export), `sharePointSite`, `clientId` (the app to grant) and `tenant`. With the file filled in, `.\tools\Export-Contacts.ps1` and `.\tools\Grant-SiteAccess.ps1` need no parameters. Granting needs the explicit `-Grant` switch; by default `Grant-SiteAccess.ps1` only lists who has access.

---

## Appendix: easy mode for non-technical users (double-click files)

All three work even when PowerShell scripts are blocked on the PC, because they start PowerShell with the policy bypassed for that one run:

| Double-click | What it does |
|---|---|
| `Test-Sync.cmd` (main folder) | **Test run.** Shows what would happen. Changes nothing. |
| `app\Turn-On-Live.cmd` | **Once per PC**, after a test run looked right. Asks you to type `YES`. Allows real changes. |
| `Sync-Now.cmd` (main folder) | **The daily one.** Syncs for real (if Turn-On-Live was done; otherwise it is only a test run). |
| `app\Turn-Off-Live.cmd` | Switches real changes off again. |

When sign-in is needed, the window shows a box with the code, copies the code to the clipboard and opens the Microsoft page for you: the user pastes the code, signs in, and goes back to the window. Progress bars show while it reads and updates contacts, and a plain-English summary prints at the end. Technical details go to `data\last-run.json`.

## Appendix: how to test conflicts, duplicates and deletes (use ZZ-Test contacts only)

**Shortcut: `Test-Scenarios.cmd`** (in the app folder, double-click on each PC). It creates the `ZZ-Test One` contact in your own mailbox, changes or deletes it for you, and has eight guides (G1 to G8) that say, step by step, which PC does what, when a human has to decide, and what you should see. It only touches contacts named `ZZ-Test...`. The manual steps below are the same tests, done by hand.

Start with one `ZZ-Test One` contact (with an email address and a company) tagged `Shared` on PC A. Run the sync on A, then on B, then once more on each, so both have it and both have recorded it as "in sync".

**Merge with no conflict (should just work).** On A change the **Company**. On B change the **Job title** (a different field). Do not sync in between. Sync A, then B, then A again. Both should end up with both changes, and no conflict is reported.

**A real conflict.** On A set **Job title** to `Alpha`. On B set **Job title** to `Beta`. Do not sync in between. Sync A, then B, then A. The tool never overwrites: each person keeps their own value, and `data\conflicts\open.md` on both PCs lists the contact, the field and both values. Resolve it by editing one side so both match; the entry disappears on the next sync.

**Edit beats delete.** On A add the category `Deleted` to `ZZ-Test One`. On B edit it (any field). Sync A, then B, then A. The edited version should win and come back to A.

**A delete for both.** On A add the category `Deleted` to `ZZ-Test One` (next to `Shared`), sync A, then B. On B open **Deletes** in the window and choose **Delete my copy too**. It is gone on both and in Deleted Items. Repeat with **Keep it just for me**: B keeps it without the `Shared` category.

**An accident.** Delete `ZZ-Test One` in Outlook on A without tagging it. After syncing A then B, B still has it and is asked about it on the **Deletes** page; A's page offers to put it back.

**A duplicate that is already tagged.** Before the first sync, on B create `ZZ-Test One` yourself with the **same email** and tag it `Shared`. Sync A, then B. The two are recognised as the same person and **linked, not duplicated**.

**A duplicate that is not tagged.** On B create a contact with the same email but **without** the `Shared` tag. After syncing it is **not merged and not touched**: it is counted as "possible duplicate" in the summary and listed in the newest file in `data\audit\`. Either merge such contacts by hand in Outlook, or add the `Shared` category to your existing copy, and the next sync links it with your colleague's copy. The names are in `data\logs\latest.txt`.

**Stop sharing one contact.** Add the Outlook **Private** flag to `ZZ-Test One` on A (or remove the `Shared` tag). After syncing, B keeps its copy but it is no longer linked or tagged.

## Appendix: saved sign-in (sign in once per PC)

After the first sign-in, `Sync-Contacts.ps1` saves the sign-in in `data\auth.cache`, encrypted with Windows' own per-user encryption (DPAPI): only the same Windows user on the same PC can read it, and copying the file to another PC or user is useless. Next runs print "Signed in automatically" and need no code. If the saved sign-in no longer works, it asks for a code again by itself.

- **How long it lasts:** per Microsoft's documentation, this kind of sign-in token stays valid while it is used at least once every 90 days, and each use renews it. So a PC that syncs regularly stays signed in indefinitely. It stops working earlier if the person changes their password, an admin revokes their sessions, or your organisation has a Conditional Access policy that forces re-sign-in (a "sign-in frequency" rule).
- **Sign out on a PC:** double-click `Sign-Out.cmd` (or delete `data\auth.cache`). Do this if a PC is lost, handed on or retired. An admin can also revoke a person's sessions in Entra.
- **Safety:** anyone who can use that Windows account can run the sync as that person. Lock the PC when away. The file is in `data\`, which is git-ignored.

**Saved contacts.** So that they need not be downloaded every time, your contacts are kept in `data\contacts.cache` and `data\contacts-view.cache`, encrypted the same way. Only contacts that changed in Outlook are downloaded again. Signing out removes both files, and it is always safe to delete them.

## Appendix: the readable log, conflicts and deletes

**Log of every run.** Each sync (test runs too) writes a plain-text log to `data\logs\<date>_<time>_LIVE.txt` (or `_TEST.txt`), and a copy of the newest to `data\logs\latest.txt`. It says in plain sentences what happened, for example `CREATED the contact "Ann Lee" in your Contacts`, `EDITED the contact ...: Job title: was "CFO", now "Director"` and `DELETED the contact ... from your Contacts`. One section lists the changes made to **your** contacts (coming from your colleague); another lists the changes that were sent to your colleague (your new shares, edits, deletes and unshares). It also lists conflicts still open and possible duplicates. Test runs say `WOULD CREATE`, `WOULD EDIT`, `WOULD DELETE`. It contains contact names and values, so keep it private (the `data` folder is git-ignored). Each log starts with the run number, what started it and how long it took. The `data\audit\*.jsonl` files stay as the technical record and carry the same run number.

**Activity log.** `data\logs\activity.jsonl` has one line per run, successful or not: when, what started it, result, counts, kind of failure. No contact details. The Activity page, the warnings and the notifications are all worked out from it. `data\errors.log` has the technical error texts. Both have a maximum size.

**Repair.** If a power cut damages one of the small files in `data`, the next sync puts it aside (`state.json.damaged-<date>`) and rebuilds it from your shared file. If `control.json` is damaged, syncing goes back to asking first.

**Conflicts stay open.** A conflict is listed in `data\conflicts\open.md` (and in the log) on every sync, with the date it was first seen, until the two copies actually agree on that field. Dry-runs, an unrelated edit, or a missing or damaged file from your colleague never clear it.

**Deletes.** A contact tagged `Shared` and `Deleted`, deleted with "For both of us" in the window, or removed in Outlook is announced to your colleague. A tagged one leaves your mailbox at your next sync (at once from the window); your colleague's copy waits on their Deletes page until they approve it or keep it privately, unless your colleague edited it after receiving your last version (then their edit wins). It should land in Deleted Items; check that once with a ZZ-Test contact.

**Troubleshooting: "The underlying connection was closed: An unexpected error occurred on a send".** Older Windows PowerShell uses outdated TLS settings by default, and Microsoft's servers sometimes refuse them. The scripts now switch to TLS 1.2 themselves and retry a few times on a dropped connection (you will see "connection hiccup, trying again"). If it still fails after the retries, check the PC's internet, VPN or proxy and run it again.

**If a delete does not reach your colleague's PC.** First look at the Deletes page there: it waits for a decision. If it is not listed, open `data\logs\latest.txt` on the PC where the contact stayed. A line starting `KEPT the contact ...` says the colleague deleted it but this copy differs from the version you last agreed on, and lists each field that differs ("last agreed ... now ..."). Send that line to the person maintaining the tool: it shows exactly which field Outlook or Exchange changed. (The tool already ignores "File as", which Exchange fills in by itself.) Also check that both sides ran a LIVE run (the log's `Mode:` line), because a test run never publishes.

## Appendix: the edit and deletion history
Every LIVE sync adds what happened to a file called `history-<your address>.txt` in the same SharePoint folder as the shared contact files (and to a copy in `%LOCALAPPDATA%\ContactSync\data\logs\history.txt`). There is one file per person, and only that person's sync ever writes it. Each sync adds one block: the changes made to your own contacts (created, edited, deleted, with the old and new value of each field) and the changes you made and shared (new, edited, deleted, stopped sharing). Test runs write nothing. Blocks older than 90 days are removed (`retentionDays` in `config.json`). SharePoint's own version history keeps earlier copies of these files according to your site's settings; shorten it there if you must be able to erase a client's data completely.

It contains contact names and field values, so anyone who can open that SharePoint folder can read it, just as they can read the shared contact files. If a history line fails to save, the sync itself still completes and prints a warning.
