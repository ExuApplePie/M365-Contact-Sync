# How to run it (no Azure, no server, no one touches anyone else's mailbox)

This page describes two people. For a group of up to five, see [Groups](#groups).

Each of you runs one command on your own PC when you want contacts synced. A run does two things, **both to your own mailbox only**:

1. **Publishes** your `Shared` contacts to a file in a shared folder: `snapshot-<you>.json`. You are the only person who ever writes that file.
2. **Imports** your colleague's `snapshot-<them>.json` into **your** default Contacts folder.

Your colleague's mailbox is never reached by your run, and the tool has no permission on it. The shared folder is the only thing you have in common.

```
   your mailbox  <-->  your run  --writes-->  snapshot-you.json   --read by-->  colleague's run  <-->  colleague's mailbox
   your mailbox  <-->  your run  <--reads--   snapshot-them.json  <--written by--  colleague's run
```

Because it takes one run from each of you to carry a change across and back, **a change made by you reaches your colleague after *their* next run**, and anything they change in response reaches you on *your* next run.

## Groups

Two to five people can take part. Everybody publishes one file and imports the files of all the others. List them with `-Peer ann@firm.com,bob@firm.com`, or with `"peers": ["ann@firm.com", "bob@firm.com"]` in `config.json`. Where this page says "the two of you", read "all participants": only they should be able to open the SharePoint site.

If one file is missing, damaged or from another version, the run still imports the others and says whose file it was.

## What you need

- Windows PowerShell 5.1 (already on Windows) and a copy of this folder on each PC.
- A **SharePoint document library** that only the two of you can open. It will hold your clients' contact data, so do not share it wider.
- Nothing else: no Azure subscription, no admin roles, no permissions on each other's mailboxes.

## One-off: the SharePoint folder

1. In SharePoint (or a Teams channel) pick or create a site that only the two of you are members of, with edit access. Note its address, for example `https://yourfirm.sharepoint.com/sites/Firm`.
2. That's it. The tool creates a folder called `ContactSync` in the site's `Documents` library on first publish. Use `-Library` and `-Folder` if you want a different library or folder name.

The tool reads and writes that library **directly through Microsoft Graph**: nothing needs to be synced, and each run only touches the `ContactSync` folder: two files, `snapshot-<you>.json` (written only by you) and `snapshot-<them>.json` (only read by you).

**Permission note (be aware of it):** to write to SharePoint the sign-in asks for Microsoft's delegated `Files.ReadWrite.All` permission. That is what Graph requires for file access by a signed-in user; it applies only to files **you** can already open, and the tool only uses the one folder, but the consent screen will name it. If your tenant blocks users from consenting, an admin approves it once. For narrower access see **Narrow access** below.

Fallbacks if you do not want SharePoint access at all: use `-ExchangeDir <folder>` with a OneDrive-synced copy of the library, or email each other the `snapshot-<you>.json` file after a run and save the one you receive into your own `-ExchangeDir` folder.

## Narrow access: only the one SharePoint site (`Sites.Selected`)

Instead of `Files.ReadWrite.All`, the app can be limited to exactly one site. A signed-in person can then touch the site only if **the app was granted it and they can open it**. It costs one admin visit:

1. **Register an app** (Entra admin centre, App registrations, New registration, this tenant only). Authentication: **Allow public client flows = Yes**. API permissions, Microsoft Graph, **Delegated**: `Contacts.ReadWrite`, `Sites.Selected`, `offline_access`, then **Grant admin consent**. Copy the Application (client) ID.
2. **Grant it the site** (a SharePoint/Global admin, once):
   ```powershell
   .\tools\Grant-SiteAccess.ps1 -SiteUrl https://yourfirm.sharepoint.com/sites/Firm -AppId <client id> -AppName contact-sync -Grant
   .\tools\Grant-SiteAccess.ps1 -SiteUrl https://yourfirm.sharepoint.com/sites/Firm -List      # check
   ```
   The admin sign-in for this call asks for `Sites.FullControl.All`. The sign-in is not saved, but the consent normally stays in Entra until an admin removes it (Enterprise applications, Microsoft Graph Command Line Tools).
3. **Run with your app:**
   ```powershell
   .\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm -SitesSelected -ClientId <client id>
   ```
   To withdraw access later: `.\tools\Grant-SiteAccess.ps1 -SiteUrl ... -AppId <client id> -Revoke`.

The [live test](../../README.md#live-test) passed with this access on 23 December 2026 (`-Revoke` has not been tried). If site lookup or folder creation is refused, the error will say so; the fallback is the broader `Files.ReadWrite.All` default.

## Run

```powershell
cd path\to\contact-sync
.\Sync-Contacts.ps1 -Me me@firm.com -Peer partner@firm.com -SharePointSite https://yourfirm.sharepoint.com/sites/Firm
```

It shows a code and a web address; open it and sign in as **yourself** (it checks). The first time, Microsoft may ask you to approve "Microsoft Graph Command Line Tools"; if your tenant blocks that, an admin approves it once, or register your own app and pass `-ClientId`.

Your private data (state, backups, audit log, conflict report, `control.json`) lives in `%LOCALAPPDATA%\ContactSync\data` (override with `-DataDir`). It contains contact data: keep it on your PC, not in the shared library.

## The safe order

1. **Look at your data first** (Part 4 of [GETTING-STARTED](GETTING-STARTED.md) exports and analyses your mailboxes read-only) and tidy duplicates.
2. **Dry-run for a week:** run without `-Live` once or twice a day, each of you. Read `data\reports\dry-run-latest.json`. It lists what would be written to **your** mailbox. Nothing is published in dry-run, so your colleague sees nothing yet. Sign off using the table in Part 7 of [GETTING-STARTED](GETTING-STARTED.md).
3. **Go live, one of you first:** edit `data\control.json` to `{ "enabled": true, "dryRun": false }` and run with `-Live`. It backs up your mailbox first and publishes. Then your colleague arms theirs and runs. Then each of you runs again.
4. **Check:** `.\Sync-Contacts.ps1 -Me ... -Peer ... -SharePointSite ... -Reconcile` compares your shared contacts with what your colleague last published. Differences right after you changed something are normal until they have run.
5. **Afterwards:** run it whenever you have tagged or changed shared contacts, and now and then to receive your colleague's. Daily is plenty.

## Safety you get from this design

- **Never edits anyone else's data:** the program is given a client for one mailbox, yours. There is no code path to the other mailbox, and you hold no permission on it.
- **Dry-run is the default and publishes nothing.** Real changes need `-Live` **and** `dryRun:false`.
- **Backup** of your mailbox before any live run that changes it.
- **Snapshots are checked:** a half-synced or damaged file, or one older than the last you received, is rejected, and an absent or invalid file never causes deletions. This does not protect against someone who deliberately edits the file: keep the site to the two of you.
- **You approve the list.** `-Live` shows every change and asks Y/N. Unattended runs (`-Auto`) stop at 20 changes or `-MaxDeletes` (10) deletes, and deletes by your colleague wait for a decision on the Deletes page of the window, also with `-Live`. When the connection fails, `-Auto` tries again after 2 and 8 minutes.
- **Missing is not deleted:** contacts that vanish from your folder never delete your colleague's copies by themselves; your colleague is asked.
- **Off switch:** `"enabled": false` in your `control.json`. Remove your colleague's access to the site to stop your colleague receiving anything new (their run then ignores a missing file and deletes nothing).

## If a run is interrupted

Safe to run again. Everything is idempotent. A lock left behind by a closed window is ignored.
