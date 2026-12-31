# Contact Sync

[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Contact Sync keeps shared contacts identical in the Microsoft 365 mailboxes of two to five people. Each person has a real copy in their own Contacts folder, so shared contacts appear in every version of Outlook and in the phone's contacts and caller ID. All other contacts stay private.

It is a Windows desktop app written in PowerShell. It needs no server, no Azure subscription and no installation.

- [Features](#features)
- [How it works](#how-it-works)
- [Requirements](#requirements)
- [Getting started](#getting-started)
- [Usage](#usage)
- [Configuration](#configuration)
- [Safety and privacy](#safety-and-privacy)
- [Development](#development)
- [Project status](#project-status)
- [Documentation](#documentation)

## Features

- **Sync for two to five people.** Edits to different fields of the same contact are merged, whoever made them. Different edits to the same field are reported as a conflict. One person settles it for everybody.
- **Selective sharing.** Only contacts with the Outlook category `Shared` are synced.
- **Preview before every change.** A manual sync lists what will change and waits for your approval.
- **Automatic sync.** Optional. Runs about once a minute while the app is open and every 3 hours while it is closed.
- **Contact management.** Search, add, edit, share and delete contacts in the app.
- **Backup and restore.** Your mailbox is backed up before a sync changes it, and single contacts can be restored.

## How it works

```
 Your mailbox  <-->  Your PC  <-->  SharePoint folder  <-->  Each colleague's PC  <-->  Their own mailbox
```

Each person runs the app for their own mailbox. A sync publishes your shared contacts to a file in a private SharePoint folder, then imports your colleagues' files into your Contacts folder. Nobody has access to anybody else's mailbox.

[Why this design](app/docs/WHY.md) covers the alternatives that were considered.

## Requirements

- Windows 10 or 11 with Windows PowerShell 5.1 (included with Windows)
- Two to five Microsoft 365 accounts with Exchange Online mailboxes
- A SharePoint site that only those people can open
- A Microsoft 365 administrator for the one-time app registration

## Getting started

1. **Register the app.** An administrator registers it in Microsoft Entra and gives it access to the SharePoint site. See [Part 2 and Part 3](app/docs/GETTING-STARTED.md#part-2-admin-register-the-app-about-10-minutes) of the setup guide.
2. **Copy this folder to everybody's PC.**
3. **Open the app.** Double-click `Contact-Sync.cmd`, enter your settings and sign in. Everybody lists all the others as colleagues.
4. **Test first.** Give a throwaway contact the category `Shared` and sync it on every PC.

The [setup guide](app/docs/GETTING-STARTED.md) has every step in detail, including a recommended trial period before going live.

### Updating

The version is shown at the bottom left of the window. When the app starts, and once a day while it is open, it asks GitHub for the latest release and says so there if a newer one exists. Nothing about you or your contacts is sent.

To update a PC: close the window, click the version line, download **Source code (zip)**, unpack it and copy its contents over your Contact Sync folder. Your settings stay.

To publish a new version: change `app/version.txt`, merge, and create a release with the matching tag (`v1.1.0` for `1.1.0`).

> [!IMPORTANT]
> Update every PC at the same time. Versions with and without group support do not read each other's files: they import nothing from each other until both are updated. Nothing is lost in the meantime.

## Usage

Double-click `Contact-Sync.cmd`. To put an icon on your desktop, use the button on the **Settings** page.

| To do this | Do this |
|---|---|
| Share a contact | Switch on **Shared** on the **Contacts** page, or add the category `Shared` in Outlook |
| Stop sharing a contact | Switch **Shared** off. Everybody keeps their copy, and the others go on sharing it with each other |
| Delete a contact for everybody | Open it, press **Delete contact** and choose **For everybody** (**For both of us** if you are two). Each colleague decides about their own copy |
| Add or remove a colleague | Change the list on everybody's **Settings** page. See [Changing who takes part](app/docs/USER-GUIDE.md#changing-who-takes-part) |
| Sync now | Press **Check for changes**, review the list and approve it |
| Sync automatically | Switch on **Sync automatically** at the bottom left |
| Bring back a contact | Press **Restore contacts** and choose a backup |

The [user guide](app/docs/USER-GUIDE.md) explains conflicts, duplicates and deletes.

### Command line

| File | Purpose |
|---|---|
| `Test-Sync.cmd` | Show what a sync would do, without changing anything |
| `Sync-Now.cmd` | Sync in a console window, with a yes/no prompt |
| `app\Turn-On-Live.cmd`, `app\Turn-Off-Live.cmd` | Allow or block real changes on this PC |
| `app\Restore-Contacts.cmd` | Restore contacts from a backup |
| `app\Sign-Out.cmd` | Remove the saved sign-in and the cached contacts |

[Running from PowerShell](app/docs/LOCAL.md) covers `Sync-Contacts.ps1`.

## Configuration

The **Settings** page writes `%LOCALAPPDATA%\ContactSync\config.json` (type `%LOCALAPPDATA%\ContactSync` in the address bar of File Explorer to get there). You can also copy [`config.example.json`](app/config.example.json) there as `config.json` and edit it. A `config.json` in the `app` folder is used first, and the window moves it to the new place if there is none there yet. The last settings that worked are kept in `config.json.last-good`; the window goes back to them if `config.json` is damaged.

| Setting | Description |
|---|---|
| `me` | Your email address |
| `peers` | Your colleagues' email addresses, one to four, for example `["ann@yourfirm.com", "bob@yourfirm.com"]`. With one colleague you can also use `"peer": "ann@yourfirm.com"` |
| `sharePointSite` | Address of the SharePoint site |
| `clientId`, `tenant` | Application ID and tenant ID from the app registration |
| `sitesSelected` | `true` limits the app to that one SharePoint site |
| `library`, `folder` | Where to store the files on the site. Default: `Documents`, `ContactSync` |
| `exchangeDir` | A shared folder to use instead of SharePoint |
| `dataDir` | Where to keep local data. Default: `%LOCALAPPDATA%\ContactSync\data` |
| `maxWrites`, `maxDeletes` | Limits for unattended runs. Default: 50 and 10. Automatic sync never makes more than 20 changes |
| `retentionDays` | How long to keep backups and logs. Default: 90 |

To pause syncing on a PC, set `"enabled": false` in `%LOCALAPPDATA%\ContactSync\data\control.json`.

## Safety and privacy

- **Your mailbox only.** You sign in as yourself, and the app can change only your own contacts.
- **Private contacts are left alone.** Syncing never changes contacts without the `Shared` category, and never shares contacts marked Private in Outlook.
- **Deletes need a decision.** No copy is removed without its owner's approval: a delete, in the app or in Outlook, appears on each colleague's Deletes page and waits there.
- **Concurrent edits are not overwritten.** Every write checks that the contact has not changed in Outlook in the meantime.
- **Interrupted syncs recover.** The next sync finishes the work. Damaged or outdated files are rejected.

Local data is stored in `%LOCALAPPDATA%\ContactSync\data`, outside the program folder, so you can replace or move the program without losing anything. Up to version 1.2 it was in `app\data`: the window moves it once, when it starts and no sync is running. If that is not possible, the old folder stays in use and the next start tries again. If both places already hold data, nothing is moved or mixed and the old folder stays in use. Version 1.2 and older do not find the data in the new place. The saved sign-in and the contact cache are encrypted for your Windows account. Backups, logs and conflict reports are **not** encrypted and contain contact details, so keep the folder on your PC. Deleting the program does not delete this data: to remove everything, switch off **Sync automatically**, close the window and delete `%LOCALAPPDATA%\ContactSync` too.

Anyone who can edit the SharePoint folder can change what you receive. Give only the participants access.

## Development

| Path | Contents |
|---|---|
| `app/src/` | Modules: merge logic, sync engine, Microsoft Graph client, storage, cache |
| `app/ui/` | The desktop window (WPF) |
| `app/tools/` | Scripts used by the window, and tools for export, analysis and administration |
| `app/tests/` | Tests |
| `app/docs/` | Documentation |

The tests need no extra software and no Microsoft 365 account. Run any file in `app\tests` whose name ends in `Tests.ps1`:

```powershell
powershell -ExecutionPolicy Bypass -File .\app\tests\Run-Tests.ps1
```

A run passes when it ends with `0 failed`. To run everything CI runs, on your own PC and several files at once:

```powershell
powershell -ExecutionPolicy Bypass -File .\app\tests\Run-All.ps1

Restoring against a real mailbox (your own, only test contacts named `ZZ-Auto`): `app\tools\Test-LiveRestore.ps1`, with `-Personal` for an Outlook.com account.
```

Add `-Long` for the long random histories. CI runs all of them on Windows PowerShell 5.1 for every pull request, with shorter random histories. Start the workflow by hand (**Actions**, **ci**, **Run workflow**) for the long ones.

## Project status

The sync engine, the window and the tools are complete. The automated tests above use simulated mailboxes and a simulated SharePoint, and no real account.

The [live test](#live-test) was run against two real Microsoft 365 mailboxes on two PCs on 23 December 2026: all 39 checks passed. Checks added since then (deleting and sharing through the app's own code, sending right after a save, and empty fields) have not yet been run against real mailboxes. It does not cover the window itself, automatic sync, restore, groups of three or more, or how contacts appear on phones. `app\Test-Scenarios.cmd` guides you through a check by hand.

### Live test

It runs on two PCs at once, each with its own mailbox and the sign-in Contact Sync already saved. Nobody signs in as anybody else.

1. On both PCs, switch **Sync automatically** off, and do not sync until the test has finished.
2. On one PC, double-click `app\Test-Live.cmd`.
3. On the other PC, run this from the `app` folder:

   ```powershell
   .\Test-Live.cmd -Helper
   ```

Start them in either order, within 15 minutes of each other. A full run takes about 45 minutes. The first PC runs the scenarios and shows the results. The other does what it is asked, in its own mailbox.

It tests sharing, merging, conflicts, deletes, disappeared contacts, unsharing and duplicates with contacts named `ZZ-Auto ...`. No other contact is seen or changed. The two PCs talk through the SharePoint folder `ContactSync-LiveTest`, which you can delete afterwards. The test contacts are removed at the end (they stay in Deleted Items). The result is saved in `%LOCALAPPDATA%\ContactSync\data\livetest`. In a group, the other person is the first colleague in your settings; choose another with `-With name@yourfirm.com` on both PCs.

[What is proven](app/docs/PROOFS.md) describes what the tests do and do not cover.

## Documentation

| Document | For |
|---|---|
| [Setup guide](app/docs/GETTING-STARTED.md) | Administrators and first-time setup |
| [User guide](app/docs/USER-GUIDE.md) | Everyday use |
| [Running from PowerShell](app/docs/LOCAL.md) | Command-line use |
| [Why this design](app/docs/WHY.md) | Background and alternatives |
| [What is proven](app/docs/PROOFS.md) | Test coverage and its limits |

## License

[MIT](LICENSE)
