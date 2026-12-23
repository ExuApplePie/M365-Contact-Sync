# Why this design

Sources are Microsoft's own pages as of December 2026; where Microsoft is silent this is stated.

## What the clients can and cannot show

- New Outlook: Microsoft's [shared mailbox article](https://support.microsoft.com/en-us/outlook/sharing/open-and-use-a-shared-mailbox-in-outlook) says contacts for shared mailboxes and other users' mailboxes are "currently unavailable in new Outlook". The [feature comparison](https://support.microsoft.com/en-us/outlook/getstarted/feature-comparison-between-new-outlook-and-classic-outlook) lists "Share Contacts folder" as "Investigating" for new Outlook.
- OWA: [share a contacts folder](https://support.microsoft.com/en-us/outlook/share-a-contacts-folder-with-others) says viewing a shared contacts folder is not supported in OWA.
- Outlook mobile: the [FAQ](https://learn.microsoft.com/exchange/clients-and-mobile-in-exchange-online/outlook-for-ios-and-android/outlook-for-ios-and-android-faq) describes syncing "Outlook contacts" with the phone's contacts app, and does not say which folders. Community reports say only the user's own default folder syncs. Microsoft is silent on whether GAL/org contacts reach phone contacts or caller ID.

Conclusion: the only location every client supports is a contact in **your own mailbox's default Contacts folder**.

## Why the earlier attempts failed

- **Shared mailbox contacts folder:** works only where the client implements shared contact folders (classic Outlook). New Outlook and OWA don't, and the phone doesn't treat it as its own contacts.
- **SharePoint list + Power Automate:** a list is not a place any contact client reads, so everything depended on flows writing into mailboxes. Flows have no stable link between the two copies, no ETag-guarded writes and no memory of the last agreed version, so each write retriggers the other flow (loops), concurrent creates produce duplicates, and simultaneous edits overwrite each other. (This describes the typical failure modes; your actual flows were not inspected.)

## Options considered

| Option | Verdict |
|---|---|
| Org contacts in the GAL | Does not satisfy "a copy in each default Contacts folder"; not editable per person; not documented to reach phone caller ID |
| Hosted mailbox-to-mailbox sync service | Would meet the rule, but rejected: no vendor dependency wanted; pricing and two-mailbox same-tenant support could not be verified |
| Scheduled Graph sync (this project) | Chosen |

## Design choices worth knowing

- **A version for every field.** With three or more people, the same value can arrive through several files, some of them old. Comparing with "what I last saw" is then not enough: an old copy would look like a new edit. Each field therefore records whose edits it already contains, so a file that is only behind is never mistaken for a change, and a real conflict is one where neither side knew of the other's edit.
- **Five people at most.** That is the size it was built and tested for. Nothing in the file format depends on it.
- **Delta queries** find *which* contacts changed; each is then read in full (delta results are not relied on for extended properties).
- **Three-way merge** against a stored base finds what *you* changed since the last sync. Together with the field versions it stops silent overwrites.
- **Outlook Private flag overrides the tag** so a contact marked private can never leak.
- **Dry-run and two-key arming** because mistakes in a sync tool are unrecoverable at scale: the first week should change nothing.
- **PowerShell, no installs:** Windows PowerShell 5.1 is already on every PC, and Azure Automation runs PowerShell.
