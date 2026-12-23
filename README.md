# Contact Sync

[![ci](https://github.com/ExuApplePie/M365-Contact-Sync/actions/workflows/ci.yml/badge.svg)](https://github.com/ExuApplePie/M365-Contact-Sync/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

Contact Sync keeps shared contacts identical in two people's Microsoft 365 mailboxes. Each person has a real copy in their own Contacts folder, so shared contacts appear in every version of Outlook and in the phone's contacts and caller ID. All other contacts stay private.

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

- **Two-way sync.** Edits to different fields of the same contact are merged. Edits to the same field are reported as a conflict for you to settle.
- **Selective sharing.** Only contacts with the Outlook category `Shared` are synced.
- **Preview before every change.** A manual sync lists what will change and waits for your approval.
- **Automatic sync.** Optional. Runs about once a minute while the app is open and every 3 hours while it is closed.
- **Contact management.** Search, add, edit, share and delete contacts in the app.
- **Backup and restore.** Your mailbox is backed up before a sync changes it, and single contacts can be restored.

## How it works

```
 Your mailbox  <-->  Your PC  <-->  SharePoint folder  <-->  Colleague's PC  <-->  Colleague's mailbox
```

Each person runs the app for their own mailbox. A sync publishes your shared contacts to a file in a private SharePoint folder, then imports your colleague's file into your Contacts folder. Neither person has access to the other's mailbox.

[Why this design](app/docs/WHY.md) covers the alternatives that were considered.

## Requirements

- Windows 10 or 11 with Windows PowerShell 5.1 (included with Windows)
- Two Microsoft 365 accounts with Exchange Online mailboxes
- A SharePoint site that only those two people can open
- A Microsoft 365 administrator for the one-time app registration

## Getting started

1. **Register the app.** An administrator registers it in Microsoft Entra and gives it access to the SharePoint site. See [Part 2 and Part 3](app/docs/GETTING-STARTED.md#part-2-admin-register-the-app-about-10-minutes) of the setup guide.
2. **Copy this folder to both PCs.**
3. **Open the app.** Double-click `Contact-Sync.cmd`, enter your settings and sign in.
4. **Test first.** Give a throwaway contact the category `Shared` and sync it on both PCs.

The [setup guide](app/docs/GETTING-STARTED.md) has every step in detail, including a recommended trial period before going live.

> [!IMPORTANT]
> Update both PCs at the same time. An older version rejects files written by a newer one and imports nothing until it is updated.

## Usage

Double-click `Contact-Sync.cmd`. To put an icon on your desktop, use the button on the **Settings** page.

| To do this | Do this |
|---|---|
| Share a contact | Switch on **Shared** on the **Contacts** page, or add the category `Shared` in Outlook |
| Stop sharing a contact | Switch **Shared** off. Both people keep their copy |
| Delete a contact for both people | Open it, press **Delete contact** and choose **For both of us**. Your colleague decides about their copy |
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

The **Settings** page writes `app\config.json`. You can also copy [`config.example.json`](app/config.example.json) and edit it.

| Setting | Description |
|---|---|
| `me` | Your email address |
| `peer` | Your colleague's email address |
| `sharePointSite` | Address of the SharePoint site |
| `clientId`, `tenant` | Application ID and tenant ID from the app registration |
| `sitesSelected` | `true` limits the app to that one SharePoint site |
| `library`, `folder` | Where to store the files on the site. Default: `Documents`, `ContactSync` |
| `exchangeDir` | A shared folder to use instead of SharePoint |
| `dataDir` | Where to keep local data. Default: `app\data` |
| `maxWrites`, `maxDeletes` | Limits for unattended runs. Default: 50 and 10. Automatic sync never makes more than 20 changes |
| `retentionDays` | How long to keep backups and logs. Default: 90 |

To pause syncing on a PC, set `"enabled": false` in `app\data\control.json`.

## Safety and privacy

- **Your mailbox only.** You sign in as yourself, and the app can change only your own contacts.
- **Private contacts are left alone.** Syncing never changes contacts without the `Shared` category, and never shares contacts marked Private in Outlook.
- **Deletes need a decision.** A missing contact never deletes the other copy, and a colleague's delete waits for your approval.
- **Concurrent edits are not overwritten.** Every write checks that the contact has not changed in Outlook in the meantime.
- **Interrupted syncs recover.** The next sync finishes the work. Damaged or outdated files are rejected.

Local data is stored in `app\data`. The saved sign-in and the contact cache are encrypted for your Windows account. Backups, logs and conflict reports are **not** encrypted and contain contact details, so keep the folder on your PC.

Anyone who can edit the SharePoint folder can change what you receive. Give only the two participants access.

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

A run passes when it ends with `0 failed`. CI runs all of them on Windows PowerShell 5.1.

## Project status

The sync engine, the window and the tools are complete and tested against simulated mailboxes and a simulated SharePoint. There is no automated test against a real Microsoft 365 tenant yet, so follow the trial steps in the setup guide before relying on it. `app\Test-Scenarios.cmd` guides you through a manual end-to-end test.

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
