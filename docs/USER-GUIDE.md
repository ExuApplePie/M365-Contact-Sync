# How to use shared contacts (both of you)

## The one rule

**To share a contact, give it the category "Shared". To keep it private, don't.**

The next time you run the sync it is published; the next time your colleague runs it, the contact appears in **their own** Contacts folder, in every Outlook and on their phone. (Nobody's run ever touches the other person's mailbox.)

### Add the category

- **Classic Outlook / OWA:** open the contact, Categorize, **Shared** (create the category once, exact name `Shared`).
- **New Outlook:** open the contact, Categorize, **Shared**. *(To be confirmed on your machines: Microsoft's feature table lists contact categories as "Revised" in new Outlook. If you cannot tag a contact there, use OWA or classic Outlook to tag and keep using new Outlook for everything else.)*
- **Phone:** the tag has to be set in Outlook (any desktop client or OWA), not in the phone's own contacts app.

## What you can do afterwards

| You do | What happens |
|---|---|
| Edit a shared contact | You run the sync (publishes); your colleague runs it (imports). Their copy then matches |
| You and your colleague edit **different** fields | Both edits are kept |
| You both edit the **same** field differently | Neither is overwritten. It is listed as a conflict (see below) until one copy is fixed |
| Delete a shared contact | At their next run the other copy is deleted from **their own** mailbox (it goes to their Deleted Items, so it can be recovered). It will not come back. If they edited it meanwhile, the edit wins and it is restored to you |
| Remove the "Shared" category | **Unshare.** Both copies stay; they are no longer linked and the other copy loses the tag |
| Mark a contact **Private** in Outlook | Never shared, even if it has the category |
| Contacts without the category | Never touched |

Tips:
- Check a contact before tagging it. Everything on it (phones, addresses, notes) is copied.
- If the other person already has the same client, **both** tag it: the system links the two and merges, it does not create a duplicate. If only one of you tags it and the other has an untagged lookalike, it is **not** merged automatically: it is flagged for a person to decide (tag the other copy too, or delete it).
- Changes only travel when someone runs the sync: your edit reaches your colleague after **their** next run, and their answer reaches you after **your** next one. There is no instant sync. Run it when you have changed shared contacts, and now and then to collect theirs.

## What is copied

Names, company, job title, department, phones (business, home, mobile), email addresses, instant-message addresses, the three postal addresses, birthday, web page, notes, categories. **Not copied:** photos, attachments, anything custom, contact folders other than the default Contacts folder.

## Conflicts

Conflicts are written to a file on **your own PC**, `data\conflicts\open.md`, each time you run the sync (your colleague gets their own copy of the same conflict on theirs). Each line names the contact, the field and both values. To resolve one, edit **either** copy so both match; the line disappears on the next run.

## If something looks wrong

- A contact is missing on the other side: is it tagged exactly `Shared`, and not marked Private? Has it been published by you, then imported by them (each needs a run)?
- A contact vanished: check Deleted Items in your own mailbox (deletes by your colleague are applied to **your** mailbox on your run), and look in your `data\audit\` folder for the decision.
- Anything strange: set `"enabled": false` in your `data\control.json` (see [OPERATIONS](OPERATIONS.md)). Your runs then make no changes.

## Go-live checklist (do it together, after go-live)

Create a test contact `ZZ-Test Checklist` (tag it Shared) and tick each line on **each** of you:

| Check | You | Colleague |
|---|---|---|
| Appears in **new Outlook** | ☐ | ☐ |
| Appears in **classic Outlook** | ☐ | ☐ |
| Appears in **OWA** | ☐ | ☐ |
| Appears in **Outlook mobile** | ☐ | ☐ |
| Phone **native Contacts** shows it (Outlook mobile contact sync on) | ☐ | ☐ |
| Phone **caller ID** shows the name when the number rings | ☐ | ☐ |
| Edit in one place, see it in the other | ☐ | ☐ |
| Untag it: both copies stay, link gone | ☐ | ☐ |
| Delete the test contacts afterwards | ☐ | ☐ |

Phone note: Outlook mobile syncs to the phone's contacts only if contact sync is switched on for the account (Outlook mobile, Settings, your account, **Sync contacts**). Check it on both phones.
