# What is proven, and how far that goes

`tests\Exhaustive.Tests.ps1` checks the **real** per-contact decision code (`Invoke-SyncPair`, `Merge-ContactFields`) on **every** input of a finite domain, not on random samples. For that domain, "all invariants held" is a proof by exhaustion.

## Why a finite domain is enough (small-model argument)
The decision code only ever (a) asks whether two field values are *canonically equal* (case, spacing, phone formatting ignored), (b) asks whether a value is empty, (c) asks whether a contact is Shared / untagged / Private, and (d) treats each field independently. It never looks at what a value *means*. So its behaviour depends only on the equality pattern of (base, A, B) per field. Four symbols cover every pattern: empty, `x`, `y z`, and ` Y   Z ` (a non-edit variant of `y z`). Fields do not interact, so one field stands for any number of them. Set fields (emails and so on) are merged per element, so two elements and their subsets cover them.

Domain: base, A, B each absent or one of 12 contacts (4 values x 3 tag states), with and without a tombstone: 4,394 combinations, plus 125 set-field combinations.

## Invariants (all hold for every input in the domain)
| ID | Statement |
|---|---|
| P1 | The decision never throws. |
| P2 | Stable: running the decision again on its own result writes nothing. |
| P3/P4 | With no conflict, both copies end equal, with the changed side's value. No one-sided edit is ever lost. |
| P5 | If both sides changed a field differently, neither copy is overwritten and the conflict is reported. |
| P6 | A real edit on one side beats a delete on the other, on both sides. |
| P7 | (Decision function only; the engine calls it for a delete only after an explicit marker, never because a contact is missing.) A delete propagates when the other copy is unchanged, ignoring case, spacing and blank-vs-missing. |
| P8 | Symmetry: swapping the two mailboxes mirrors the result. |
| P9 | Equal copies cause no writes. |
| P10 | An untagged or Private contact with no link is never updated, deleted or merged. |
| P11 | Unsharing keeps every copy and drops the link. |
| P12 | A tombstoned contact is never written. |
| P13 | Case and spacing variants of a value are not edits. |
| S1-S3 | Set fields: per-element three-way rule, never a conflict, symmetric, idempotent. |

A non-vacuity check fails the run if a rule was evaluated on too few inputs, so a broken precondition cannot make everything pass trivially. Deliberately breaking the code (delete always wins, conflicts overwrite, no whitespace normalisation) makes these tests fail.

## Groups of three to five
The proof above covers two copies of one contact. Groups are **tested, not proven**: `Group.Tests.ps1` checks fixed scenarios (old copies going round, three-way conflicts, separate decisions about deletes, people joining and leaving, one bad file, the update from the version for two) and random histories of three to five people with edits, deletes, accidents and runs that are cut off. After each history everybody must have the same shared contacts, once, and nothing more may be written. Breaking the version comparison or the rule for newcomers on purpose makes these tests fail. `GroupWindow.Tests.ps1` runs the window with three colleagues.

## What is NOT proven
* **Only the pure decision**, not the engine around it (snapshots, stale bases, ordering of runs, the Graph and SharePoint I/O, the PowerShell runtime). That layer is covered by random testing (`Properties.Tests.ps1`, rules R1-R10) and scenarios (`Peer.Tests.ps1`, `Group.Tests.ps1`), which can find counterexamples but cannot prove absence.
* **Not machine-checked in a theorem prover.** The argument is exhaustive checking of the real code plus the small-model argument above; the small-model argument is reasoning, not a mechanised proof.
* **Not the real mailboxes.** Outlook or Exchange can change values on its own; the engine ignores known cases (`AutoFields`, junk set items), and unknown ones need a real log to find. The separate [live test](../../README.md#live-test) passed all 39 checks on two real mailboxes on 23 December 2026. That is one run of fixed scenarios, not a proof.
