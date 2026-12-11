# Multi-level undo (#5) - plan only, not built

## How undo works today

- One snapshot. `BeginMacroWithUndo` (46 call sites) copies the target's
  formats to the same address on the add-in's hidden `_Undo` sheet and keeps
  every cell's formula or value in an array. Up to 5,000 cells.
- `RegisterUndo` points Excel's Ctrl+Z at `UndoLastAction` with
  `Application.OnUndo`.
- Any VBA change to a sheet **wipes Excel's own undo list**. After an ILLXL
  command, Ctrl+Z can only ever reach ILLXL's snapshot, and Excel holds only
  one `OnUndo` entry.

## Design for the last 10 ILLXL actions

**Where snapshots live**
- A ring of 10 slots.
- Formats go on 10 scratch sheets in the add-in, `_Undo1`..`_Undo10`, reused oldest-first. A format
  copy has to land at the same address, so slots can't share one sheet.
- Contents stay in memory, one array per slot, as today.

**Caps**
- 5,000 cells per action (unchanged) and 20,000 across all slots. The oldest
  slots drop out first.
- Over the cap, the action is not snapshotted, and every older slot is
  **dropped**. An older slot can't be undone safely if a newer action that has
  no snapshot touched the same cells.

**How Ctrl+Z walks back**
- After each ILLXL undo, `OnUndo` is registered again for the next older slot. Pressing
  Ctrl+Z repeatedly then steps back through consecutive ILLXL actions.
- Once you edit something yourself, Excel's own undo takes over Ctrl+Z, which is
  correct for your typing. The older ILLXL slots are then reachable only through a
  new "ILLXL Undo History" command (a list with "undo back to here").

**Refuse rather than restore the wrong cells.** Each slot also stores:

| Check | Catches | How |
|---|---|---|
| Sheet object still alive | sheet deleted, workbook closed | the stored `Worksheet` reference errors (as today) |
| Sheet object, not the name | rename | already keyed by object; a rename is harmless |
| Target address still where it was | rows or columns inserted or deleted above or left of it | **hidden workbook-level Name** pointing at the target. Excel moves names with structural edits, so if the Name's address differs from the stored one, refuse (or re-map, if the shape is unchanged). If the Name shows #REF!, refuse. |
| Cells unchanged since the action | your typing over the same cells afterwards | a hash of the target's values, formulas and number formats taken **right after** the action. If it differs at undo time, refuse: "these cells changed since". |

The hidden Name brushes against the house rule "keep named ranges to a minimum".
The names are hidden, prefixed `_ILLXL_U`, deleted when their slot drops out or
is undone, and swept on `Auto_Close` and when a workbook is closed. The
fallback with no Name is to compare the sheet's `UsedRange` address and refuse
on any change. That is cruder: it refuses more often, but it never touches the workbook.

## Tests

- **Round trip.** Start from the matrix fixture and take a full snapshot (values, formulas,
  number formats, fonts, fills, borders, alignment, merges), read back with
  openpyxl from a saved copy. Run 10 random commands on random selections with a
  fixed seed, undo 10 times, save again and diff with `tests/compare-books.py`.
  The two must be identical. Run 20 seeds.
- **Refusals.** Insert a row between two actions: the undo either refuses or
  restores at the moved address, and is never off by a row. Type over a target cell, then the undo
  refuses. Delete the sheet, then it refuses. A 6,000-cell action drops the older slots.
- **No leftovers.** After the tests, no `_ILLXL_U*` names remain in any workbook.

## Size and risks

- **Size:** about 300-400 lines of VBA, mostly in modUndo (was modCore), with no changes to the 46 call
  sites. About 2-3 days including the tests above.
- **Format fidelity:** `Range.Copy` brings back conditional formatting, data
  validation and notes. Copying conditional formatting back and forth fragments
  the rules, though: Excel splits them into many copies. Today that happens once
  per undo; with 10 levels it can happen up to 10 times.
- **Speed:** copying formats costs about 50-100 ms per 5,000 cells. That's fine per
  action, but cycles pressed quickly snapshot each time. The cell cap protects this.
- **Hidden names left behind** if Excel crashes mid-session. The sweep on
  open/close covers most cases.
- **Excel holds one `OnUndo` label.** The Edit > Undo menu only ever shows the
  latest ILLXL step.

**Recommendation:** wait for 1-2 weeks of `usage.csv`. If the "undone" column
shows you rarely undo more than one step back, today's single undo is enough.
