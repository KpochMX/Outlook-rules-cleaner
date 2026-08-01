# Outlook Rules Cleaner

Prune duplicated and obsolete Outlook rules from a comfortable table in your
browser, instead of fighting the cramped *Manage Rules & Alerts* dialog.

*[Léeme en español](README.es.md)*

---

## The problem

Mailboxes that have accumulated rules for years end up with dozens of near
identical entries: the same condition created four times over, rules for people
who left, older versions shadowed by newer ones. Outlook's rules window offers
no sorting, no filtering and no way to compare, which makes it unworkable past
about twenty rules.

A real case: **108 rules down to 48**, without losing a single filter.

## What it does not do

It does not edit the `.rwz` file. That format is undocumented proprietary
binary; if you hand-edit it and it ends up malformed, Outlook rejects the whole
thing. This kit works against your **live** rules over COM, which is the path
that can be verified and undone. Keep the `.rwz` purely as a backup.

## Requirements

- Windows
- **Classic desktop Outlook**, installed and with a configured profile
  Note: the *new Outlook* app and Outlook on the web do **not** expose this interface.
- PowerShell 5.1 or later (ships with Windows)
- A browser

Nothing to install, no external dependencies, no network access.

---

## Usage

### 0. Back up (do not skip)

In Outlook: `Home` → `Rules` → `Manage Rules & Alerts` → `Options…` →
`Export Rules`. Keep that file. It is your only way back.

### 1. Export

```powershell
powershell -ExecutionPolicy Bypass -File ".\1-export.ps1"
```

Read-only. Produces `current-rules.csv` (for Excel) and `rules-editor.html`.

### 2. Review

Open `rules-editor.html` by double-clicking it. For every rule you pick
**Keep / Disable / Delete**, and you can **rename** it by typing over its name.

- **Mark exact duplicates** — keeps the first copy of each identical group and
  marks the rest for deletion
- **Duplicates only** — hides rules that have no twin
- The **Dup** column colours each group; `·1st` marks the copy that survives
- Search box filters by name, sender or folder
- **Renaming**: the rule name is an editable box. Type a new one and the row is
  tinted blue, with the old name struck through underneath. Renaming is
  independent of the action, so a rule can be renamed *and* kept, or renamed
  *and* disabled. Choosing **Delete** greys the box out — renaming something on
  its way out is pointless. Blank names and unchanged names are ignored.

Hit **Download cleanup plan**. Move the `.json` next to the scripts, or leave it
in Downloads — step 3 looks in both, script folder first.

### 3. Apply

```powershell
powershell -ExecutionPolicy Bypass -File ".\2-apply.ps1"
```

That is a **dry run**: it prints what it would do, line by line, and changes
nothing. Once the output convinces you:

```powershell
powershell -ExecutionPolicy Bypass -File ".\2-apply.ps1" -Apply
```

### 4. Repeat

Go back to step 1 to refresh. **This is mandatory before another round:** the
browser tab you left open still holds the old list in memory, and its plan would
reference rules that no longer exist.

#### Reusing the editor

There is nothing to clean up by hand:

- `rules-editor.html` and `current-rules.csv` are **overwritten** on every
  `1-export.ps1` run.
- **Reload the browser tab** (<kbd>Ctrl</kbd>+<kbd>F5</kbd>) or reopen the file.
  The file on disk changed, but an open tab keeps serving the old copy — this is
  the single easiest way to get a plan full of rules you already deleted.
- **Delete old plans once applied.** Browsers never overwrite a download: a
  second `cleanup-plan.json` is saved as `cleanup-plan(1).json`. `2-apply.ps1`
  picks the most recent one and lists every plan it found, and it warns when the
  plan is older than your last export — but the tidiest habit is deleting each
  plan as soon as you have applied it.

#### Where the plan is looked up

`2-apply.ps1` searches `cleanup-plan*.json` in two places and takes the most
recent one, printing the full list when there is more than one:

1. **The folder holding the scripts** — so the tool stays portable: copy the
   folder to a USB stick or another machine, drop the plan inside, and it runs.
2. **Your Downloads folder**, resolved per machine from the Windows known folder
   (never a hard-coded path), because that is where browsers save by default.

`-Plan <path>` overrides both.

---

## Try it without Outlook

To see the editor without installing or touching anything:

```powershell
powershell -ExecutionPolicy Bypass -File ".\demo\generate-demo.ps1"
```

Produces `demo/demo-editor.html` with 17 invented rules across 4 duplicate groups.

---

## Safeguards

Deleting rules has no undo, so the script assumes the worst:

| Safeguard | What it does |
|---|---|
| **Dry run by default** | Without `-Apply` it never writes |
| **Never the last copy** | If you mark every copy of a rule, the group is skipped with a warning. Removing it entirely requires `-DeleteWholeGroup` |
| **Revalidates before deleting** | Re-reads the name at that index immediately before removal; if it does not match, that rule is aborted |
| **Descending order** | Deletes from highest index down, so removing one does not shift the remaining targets |

### How rules are matched

Position is not used: indexes shift on deletion and Outlook reorders rules when
it syncs with Exchange. Matching uses a **fingerprint**:

```
fingerprint = Name || Conditions || Actions
```

If the plan marks `k` copies of a fingerprint and Outlook holds `n`:

- `k < n` → deletes `k`, leaves `n-k`
- `k = n` → **blocked** (unless `-DeleteWholeGroup`)
- `k > n` → group skipped with a warning (your export is stale)

Because duplicate copies are identical, *which* one gets deleted does not
matter — only how many. That is what makes matching survive reordering.

### Renaming

Renames are applied **before** deletions, because renaming leaves indexes
untouched while deleting shifts them. The dry run shows each one as
`'old name' -> 'new name'`.

Unlike deleting, renaming is trivially reversible: run the tool again and rename
it back. It changes only the label — conditions, actions and execution order are
untouched, so nothing about your filtering changes.

Two details worth knowing:

- Outlook allows **duplicate rule names**, so nothing stops you renaming two
  rules to the same thing. The tool matches on the full fingerprint, not the
  name alone, so it still works — but you lose the ability to tell them apart at
  a glance.
- Renaming changes the fingerprint. Any plan you generated before the rename is
  stale afterwards; re-export before the next round (which you should do anyway).

### Removing a rule entirely

Once the duplicates are gone every rule exists exactly once. Marking that single
copy is no longer "prune a duplicate", it is "delete the rule" — so the run stops
and tells you:

```
! 'Weekly newsletter': this would delete all 1 copies, leaving none. SKIPPED.
  (to remove the rule entirely use -DeleteWholeGroup)
```

Nothing was applied. Re-run with the flag when that is genuinely what you want:

```powershell
powershell -ExecutionPolicy Bypass -File ".\2-apply.ps1" -Apply -DeleteWholeGroup
```

**The flag applies to the whole plan, not to a single rule.** If one plan mixes
both intentions, split it into two passes so the safety net still covers the
duplicates. Say the editor shows this:

| Rule | Live copies | What you want |
|---|---|---|
| `Weekly newsletter` | 4 | keep 1, drop the 3 duplicates |
| `Delivery alerts` | 1 | gone for good, the courier changed |

Doing it in one run with `-DeleteWholeGroup` would work, but it also disarms the
guard for `Weekly newsletter`: if you slipped and marked all 4, the rule would
vanish without a word. Two passes instead:

1. Mark only the 3 redundant `Weekly newsletter` copies → run **without** the flag
2. Re-export, mark `Delivery alerts` → run **with** `-DeleteWholeGroup`

Before deleting a rule outright, check that no other rule covers its senders or
subjects. The tool does not work that out for you: it will happily remove the
only rule filtering a given address, and that mail then lands in your Inbox.

---

## Limitations

- **It deletes, disables and renames.** It does not create rules or edit their
  conditions and actions. If two rules partially overlap and you want them
  merged, that has to be done by hand in Outlook.
- **"Duplicate" means identical** in name, conditions and actions. Rules that
  are merely similar are not auto-marked — that is what the table is for.
- It cannot detect obsolete rules on its own. Whether a rule points at someone
  who no longer works with you is not something a script can know.
- It reads the common condition types (sender, subject, body, recipient,
  account, attachments…). A rule using very exotic conditions will export with
  an incomplete fingerprint; in that case matching warns instead of guessing.

---

## Implementation notes

Things that were painful to track down, in case you touch the code:

- **Never obtain the COM collection through the pipeline.** Wrapping
  `$Store.GetRules()` in a function makes PowerShell unroll it into an array,
  and then `.Item(n)` becomes the array indexer (0-based) rather than the COM
  one (1-based). Everything shifts by one and the last index throws
  *"Index was outside the bounds of the array"*. Assign directly.
- **Recipient addresses sometimes come back empty**, which split a single
  duplicate group into several. `Join-Norm` trims, lowercases, sorts and dedupes
  before the fingerprint is built.
- **`ExecutionOrder` is not unique**: distinct rules can share the same value, so
  it cannot be used as an identifier.
- **The COM collection fails intermittently** after many consecutive reads;
  `Read-Rules` retries by re-acquiring it.
- **`overflow-x:auto` breaks a sticky `thead`**: it turns the container into a
  scroll container, so the head sticks to *it* rather than the viewport and ends
  up floating over the rows. The table uses `table-layout:fixed` with explicit
  column widths instead.
- **Do not assign `tr.className` wholesale** when painting a row: it wipes the
  filter class and hidden rows reappear.

## Files

| File | What it is |
|---|---|
| `1-export.ps1` | Reads the rules, writes CSV + editor. Read-only. |
| `2-apply.ps1` | Applies the plan (delete / disable / rename). Dry run by default. |
| `_common.ps1` | Shared logic (fingerprint, COM reading). Not run directly. |
| `template.html` | Editor template. Do not delete. |
| `demo/generate-demo.ps1` | Sample editor built from invented data. |

## Licence

MIT. See [LICENSE](LICENSE).

## Disclaimer

This tool modifies your Outlook configuration. Take the step 0 backup and always
use the dry run before applying. Provided as is, without warranty.
