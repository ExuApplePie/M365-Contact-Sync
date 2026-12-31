# How to use shared contacts

Two to five people can share contacts. This guide says "your colleague"; in a group, that means each of your colleagues. [In a group of three or more](#in-a-group-of-three-or-more) lists what is different.

## Day to day

Double-click **Contact-Sync** (Settings has a button that puts an icon on your desktop).

1. It looks for changes and lists them. Nothing has been changed yet.
2. If there are questions, answer them and press **Continue**. You then see the updated list. Your answers change nothing until you also approve that list.
3. Press the blue button to make the changes. Done.

### What happens by itself

| | Contact Sync is open (or minimised) | Contact Sync is closed |
|---|---|---|
| **Sync automatically** is on | What you save is sent straight away. About once a minute it looks for changes from your colleague, and every 5 minutes for changes you made in Outlook or on your phone | Windows starts a sync every 3 hours while you are logged on, even if the app is closed. If the PC was off or asleep, it runs soon after |
| **Sync automatically** is off | What you save in the app is sent straight away. For everything else you see **new** next to Sync, and nothing changes until you press the button | Nothing |

By itself it only adds and updates, at most 20 contacts at a time, and removes contacts you marked for deletion yourself. Deletes made by your colleague always wait on the **Deletes** page. Questions and anything unusual wait too, and you get a message. When a save is sent, your other edits to shared contacts go with it. The switch is at the bottom left.

### Has it arrived?

Syncing is not instant. A change travels in two steps: your PC sends it to SharePoint, and your colleague's PC fetches it at its next sync.

- **The bar above the buttons** appears after you save. It is only full, and green, once SharePoint has accepted the upload. Until then your colleague cannot see the change.
- **A yellow bar** means it has not been sent: there is no connection (press **Try now**), you need to sign in again (**Sign in**), or a contact waits for your answer (**Show me**).
- **Under your names, top left,** the app says whether your colleague has what you last sent, judged from their own shared file. A contact they are still being asked about counts as not received, and a delete they have not decided about is named as such. In a group it cannot tell whether the others noticed that you stopped sharing a contact.
- If you close the app while something is unsent, it asks first.

## Manage your contacts

The **Contacts** page shows everyone in your main Outlook Contacts folder. You can search by name, company, email address or phone number. The list opens at once from a saved copy; changes made in Outlook appear a few seconds later. The very first time it has to be read from Outlook, which takes longer.

- **Share:** switch on **Shared** next to a name, as many as you like, then press **Save**. This is the same as giving the contact the category `Shared` in Outlook.
- **Who and when:** each name says **Added by you** and the date, or **From** a colleague and the day it arrived, then when it last changed (sharing it counts). Sort by **Newest added** or **Recently changed** next to the search. Contacts shared before this was noted show only **Added**. The dates are those of your own copy, so a contact you restored or put back shows the day it came back.
- **Share many at once:** search or filter first if you only want some, then press **Share all ... shown** (or **Stop sharing all ... shown**) and **Save**. Shift+click a switch to set everyone between it and the last one you clicked. From 10 changes on you are asked once before saving. If more than 20 changes are waiting for a colleague, their PC shows them the list to approve first, and nothing else comes in by itself until they have.
- **Edit or add:** click a name, or press **New contact**. It is saved in your Outlook straight away, and changes to shared contacts are sent at once. Your colleague usually gets them within a few minutes if their app is open with automatic sync on, otherwise at their next sync.
- **Delete:** open the contact and press **Delete contact**. For a shared contact you choose: **For both of us**, or **For everybody** in a group (it leaves your Outlook at once, and your colleague is asked about their copy) or **Only my copy**.

Photos, birthdays, home addresses and your other categories are not shown there. They stay as they are; edit them in Outlook. If someone changed the same field in Outlook while you were typing, nothing is overwritten: the app tells you.

## Deletes wait for you

When your colleague deletes a contact you share, **your copy stays** until you decide on the **Deletes** page. The number next to **Deletes** shows how many are waiting.

- **Delete my copy too:** it is removed from your Outlook. A backup is made first.
- **Keep it just for me:** it stays in your Outlook as a private contact. It is no longer shared, and later changes to it stay with you.

With several waiting, one button chooses delete or keep for all of them. With more than five there is also a search box, and the buttons then act on what was found. Nothing happens until you press the blue button at the bottom, and there is no deadline. If you have changed the contact since you last both had the same version, it is not offered for deletion: your version is kept and shared again.

The same page lists contacts that disappeared from your own Outlook. Your colleague is asked about their copies; you can still put yours back, confirm you meant it, or let only your colleague keep it (if more disappear at once than the delete limit, 10 by default, nobody is asked until you say so) and your own deletes that your colleague has not decided about yet.

## In a group of three or more

- **Everybody can edit everything that is shared.** An edit reaches each person at their own next sync. Nobody has to wait for somebody else's PC.
- **Conflicts:** the question shows every value and whose it is. One person answers, and the answer goes to everybody. If two people answer differently at the same moment, one of the answers wins and everybody ends up with the same value.
- **Deletes:** each person is asked about their own copy. One can delete it and another can keep it privately. The **Deletes** page shows who deleted it, and who has not decided about yours yet.
- **Stop sharing:** if you remove `Shared`, only you leave. You keep your copy and the others go on sharing theirs. Add `Shared` again to rejoin.
- **A problem with one person's file** does not hold up the others. The app names the person.

### Changing who takes part

- **Add somebody** (five people at most): give them access to the SharePoint site, add their address to everybody's **Settings**, and set up their PC. They receive **every** contact the group shares, including notes.
- **Remove somebody:** take their address out of everybody's **Settings** and take away their access to the SharePoint site. They keep the contacts already in their Outlook. Their `snapshot-<address>.json` and `history-<address>.txt` stay in the SharePoint folder until you delete them.

Everybody should list all the others. If somebody is missing from a list, their changes still arrive through the others, but later, and everything you share can still reach them. The app warns you (on the **Activity** page) when the lists do not match, once everybody has this version and has synced.

### When a colleague's copy of someone differs from yours
If the app asks whether you already have a person and you answer **Same person**, the two are linked. Emails and phone numbers are kept from both unless you choose **Replace mine with theirs**. Outlook keeps three email addresses per contact: one that does not fit waits, and arrives once you remove one. A contact marked **Private** in Outlook is never shared: answering Same person keeps yours as it is and adds nothing.

## Is everything working?

The **Activity** page says so at the top, shows when the last sync worked, when your colleague's shared file was last updated, whether they have your latest changes and when the next automatic sync runs, and lists what happened. It shows which contacts were added, updated, linked, deleted or no longer shared, for the last 90 days, followed by the sync runs. **Open the full log** has every detail of the last run.

If something fails:

- Nothing is lost. A cut-off sync is finished by the next one, and a save that could not be sent goes out as soon as the connection is back.
- A lost connection is tried again by itself. You are only told after a day without a successful sync, or in the open window after three failed tries.
- You are told at once when only you can fix it: signing in again, no access, wrong settings, or contacts that could not be updated.
- You are told once a week if nothing new has come from your colleague for 7 days.

## The one rule

**To share a contact, give it the category "Shared" (or switch it on in the Contacts page). To keep it private, don't.**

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
| **Delete it for both of you:** give it the category **Deleted** as well (so `Shared` **and** `Deleted`) | Your next sync deletes your copy, and your colleague is asked whether to delete theirs or keep it privately. If they changed it and you had not seen that yet, it is kept and the Deleted tag is taken off; tag it again if you still want it gone |
| Just delete it in Outlook, or move it to another folder | **Your colleague keeps their copy.** After the next sync it is on your colleague's Deletes page, where they decide. Your own Deletes page lets you put it back |
| Copy a shared contact and change the copy | The copy is a new contact of its own; the original is not touched |
| Remove the "Shared" category | **Unshare.** All copies stay. If you are two, the other copy loses the tag as well. In a group, the others go on sharing |
| Mark a contact **Private** in Outlook | Never shared, even if it has the category |
| Contacts without the category | Never touched |

Tips:
- Check a contact before tagging it. Everything on it (phones, addresses, notes) is copied.
- If the other person already has the same client, **both** tag it: if the name and an email address or phone number agree, the two are linked and no duplicate is created. If the names differ, or only one of you tagged it, Contact Sync asks whether it is the same person. Sharing only an office phone number does not make two people the same.
- Changes only travel when someone runs the sync: your edit reaches your colleague after **their** next run, and their answer reaches you after **your** next one. With both apps open and automatic sync on, that takes a minute or two. Run it when you have changed shared contacts, and now and then to collect theirs.

## What is copied

Names, company, job title, department, phones (business, home, mobile), email addresses, instant-message addresses, the three postal addresses, birthday, web page, notes. **Not copied:** your other categories (they stay private), photos, attachments, anything custom, contact folders other than the default Contacts folder.

## Conflicts

Conflicts are written to a file on **your own PC**, `data\conflicts\open.md`, each time you run the sync (your colleague gets their own copy of the same conflict on theirs). Each line names the contact, the field and both values. To settle one, choose a value in the Contact Sync window (one person is enough), or edit either copy in Outlook so both match.

## If something looks wrong

- A contact is missing on the other side: is it tagged exactly `Shared`, and not marked Private? Has it been published by you, then imported by them (each needs a run)?
- Something is wrong or gone: press **Restore contacts** in the window, pick a date and switch on what you want back (**Switch on all** takes everything listed).
- A contact vanished: check Deleted Items in your own mailbox (a delete by your colleague only reaches your mailbox after you approved it), and look at the **Activity** page and the full log.
- Anything strange: set `"enabled": false` in your `data\control.json`. Your runs then make no changes.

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
| Tag it Shared + Deleted: gone on your side after your sync; the other side asks, and after **Delete my copy too** it is in Deleted Items there | ☐ | ☐ |
| Untag it: both copies stay, link gone | ☐ | ☐ |
| Delete the test contacts afterwards | ☐ | ☐ |

Phone note: Outlook mobile syncs to the phone's contacts only if contact sync is switched on for the account (Outlook mobile, Settings, your account, **Sync contacts**). Check it on both phones.

## Updates

The version is at the bottom left of the window. When a newer one exists it says **Update available**: click it to open the download page, and ask everybody to update at the same time.
