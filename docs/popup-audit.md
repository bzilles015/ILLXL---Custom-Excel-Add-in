# Popup audit (#4)

> Line numbers below predate the module split: modCore undo and Performance Mode code is now in modUndo and modPerf; modSettings preset-file and import/export code is in modPresets.

**Status: section C applied 2026-11-30** (Bruce OK'd). The 12 notifications now go through
`UiNote` (modUi): status bar, plus a beep when the command did nothing. Sections A and B stay dialogs.

Every `UiMsg` / `UiInput` / `UiPick` / file dialog in `src/`, plus the Settings
window's own `Ask` prompts. How often each fires: **unknown** until
`usage.csv` has data. The log records each command's dialog count and the
first dialog's text, so `python -I tools/usage-report.py` will give frequencies.

## A. Needs a decision or input - keep as a dialog (18)

| Where | What it asks |
|---|---|
| modCore 669 | Clean Up Styles: delete N unused styles? (OK/Cancel) |
| modUi 319 | ConfirmBig: write to more than 50,000 cells? |
| modFormulas 45 / 47 / 50 | CAGR: begin cell, end cell, periods |
| modFormulas 140 | Growth Rate: rate or rate cell |
| modFormulas 185 | Quick SUM / AVERAGE: range |
| modStyles 386 | Insert Headers: the header list |
| modSettings 191 / 410 | Import / Export preset file dialogs |
| modSettings 201 / 206 | Import: replace an existing preset? which one? |
| modTools 384 | Update available - open the download page? |
| frmSettings 577 / 634 / 647 / 658 / 678 / 1199 | Save first? copy name, rename, delete, reset, key already used |

## B. Real errors - keep as a dialog (5)

| Where | Text |
|---|---|
| modUi 164 | "'X' couldn't finish." + plain-English reason |
| modSettings 130 | Preset has settings that couldn't be used (only at load, not in quiet mode) |
| modFormulas 54 | "Periods must be greater than 0." (right after you typed it) |
| modCore 664 | Clean Up Styles can't run while these sheets are protected (lists them) |
| modTools 382 | Couldn't reach GitHub (you asked for the check) |

## C. Notification only - proposed status-bar text (12)

The status bar uses the existing `FlashStatus`, which clears itself after a few seconds. A beep goes with
the "nothing happened" cases so they aren't missed.

| # | Where | Today (popup) | Proposed (status bar) | Beep |
|---|---|---|---|---|
| 1 | modTools 466 | "N formula(s) contain a typed-in number ... They're selected - press Enter or Tab to step through them." | `ILLXL  Hardcodes: 12 found - selected, Enter / Tab steps through` | |
| 2 | modTools 466 | "N formula(s) break the pattern ..." | `ILLXL  Inconsistent formulas: 3 found - selected, Enter / Tab steps through` | |
| 3 | modTools 463 | "All clear - nothing found." | `ILLXL  Hardcodes: all clear` (or `Inconsistent formulas: all clear`) | |
| 4 | modTools 41 | "No formulas to check here." | `ILLXL  No formulas in the selection to check` | yes |
| 5 | modTools 156 | "No links to other files in 'Book.xlsx'." | `ILLXL  External links: none in Book.xlsx` | |
| 6 | modFormulas 38 | "Select a single cell where you want the CAGR formula." | `ILLXL  CAGR: select one cell first` | yes |
| 7 | modFormulas 179 | "Select a single cell where you want the SUM formula." | `ILLXL  Quick SUM: select one cell first` | yes |
| 8 | modCore 283 | "Nothing to undo - the sheet from the last ILLXL action is no longer open." | `ILLXL  Nothing to undo - that sheet is closed` | yes |
| 9 | modCore 697 | "Removed N unused custom styles." | `ILLXL  Clean Up Styles: removed 214 unused styles` | |
| 10 | modTools 389 | "You're up to date - ILLXL vX." | `ILLXL  Up to date (v2.1.0)` | |
| 11 | modStyles 135 / 650 | "Font 'X' is not installed on this PC ..." | `ILLXL  Font 'X' isn't installed - used Calibri` | yes |
| 12 | modCore 346 | "N formula(s) are longer than Excel can convert (255 characters) and were left as they were." | `ILLXL  Refs converted - 2 formulas over 255 characters left as they were` | yes |

Notes:
- #1-#2 probably fire most: every audit that finds something stops you with an OK click
  even though the cells are already selected. Moving them to the status bar removes a click
  each time.
- #11 may never fire: Excel accepts any font name without an error, so the check may be
  dead code. The usage log will show it.
- #12 is a partial failure. A status line is enough only because the count is in it. It could
  stay a popup if you'd rather not miss it.
- Tests: the test mode records status-bar text the same way it records `Shown`, so each
  change gets a check that the message moved and that no dialog fired.
