<p align="center"><img src="assets/logo-256.png" width="128" alt="ILLXL logo"></p>

# ILLXL
### The Illest Excel Add-In for Finance Pros

**50+ keyboard shortcuts. Zero cost. All ILL.**

Tired of paying $125–360/year for WST Macros or Macabacus? ILLXL is a free, open-source Excel add-in built specifically for finance professionals, inspired by Wall Street Prep's Boost add-in (now discontinued). It covers the formatting and modeling shortcuts the paid tools are known for, plus features they don't have.

---

## What's Inside

| Module | What It Does |
|---|---|
| **modCore** | Navigate to blanks/errors, absolute/relative refs, clean up styles, usage-log notes |
| **modUndo** | Undo engine - snapshots before a command, restores on Ctrl+Z, rolls back a failed one |
| **modRewrite** | Writing over existing formulas, and reporting what Excel refused |
| **modBridge** | Build Bridge |
| **modPerf** | Performance mode |
| **modCycle** | The shared "press again for the next step" engine behind every Cycle command |
| **modUi** | Command Search, safe command runner, prompts, status bar |
| **modUsage** | Usage log (stays on your PC) |
| **modSettings** | The loaded settings - every list, color and key from the active preset |
| **modPresets** | Preset files - reading and writing the shareable `.ini` files, import/export |
| **modNumFmt** | Number-format text work (adjust decimals) |
| **modTestHooks** | Entry points only the tests use |
| **modFormatCycles** | Cycle number, date, currency, percent formats. Adjust decimals. Scale. Toggle sign. |
| **modFormulas** | CAGR, % change, equals-left, growth rate, quick SUM/AVERAGE |
| **modStyles** | Auto-color, font/fill/color cycles, input styles, header styles, indent, zero-check CF |
| **modBorders** | Cycle individual borders, apply outline + inside, sum bars |
| **modUnitTags** | Cycle FAST-standard unit tags ([mln $], [%], [x], [bps], etc.) |
| **modNames** | Clean Up Names - find unused, broken (#REF!) and external range names, list them, delete them |
| **modReview** | Distinct Formulas report, Prepare to Share |
| **modTrace** | Trace Precedents / Dependents - a list of a cell's inputs or users with values and formulas; the window is frmTrace |
| **modSheets** | Unhide All, gridlines on all sheets, copy a cell's full address |

### What's New in v2.7

- **Reorganized ribbon** - seven groups: ILLXL, Format, Structure, Model, Audit, Workbook and Deliver. Less-used commands moved into menus.
- **New ribbon icons.**
- **Build Bridge** (Model group) - select a Forecast cell, then an Actual cell, and get a variance bridge with ten driver rows, an "Other" line that balances it, and up / down arrows. Ctrl+Z removes it.
- **Settings window** - dark mode, drag to reorder cycles, shortcut search with a "Conflicts only" filter, and sample financial rows in the color preview.
- **Sturdier undo** - a command that fails partway puts your cells back. Ctrl+Z now works on whole-column scale, sign, decimals and indent when the data is small, and removes the rules Zero-Check added.
- **Formulas Excel won't change are reported** (part of an array formula, for example) instead of being skipped silently.
- **Company brand presets** - 24 of them, a guide that turns any brand's guidelines into a preset, and a checker.

### What's New in v2.6

A maintenance release: commands and shortcuts work as they did in v2.5.

- **One command list** - the ribbon, Settings, Command Search and default shortcuts now all come from the same list in the code.
- **Shorter preset files** - a preset only needs a `[Keys]` section for the shortcuts it changes. Presets you already have work as before.
- **Removed** six input-style macros that weren't on the ribbon or in Command Search. If you added one to the Quick Access Toolbar, use the Input Style gallery instead.

### What's New in v2.5

- **Up to 10 presets** (was 3), and **Import Folder** (Settings > Presets) adds every `.ini` in a folder in one click.
- **[Preset library](presets/library/)** - Euro, UK Pound, Japan Yen, India (lakh/crore), Billions, Thousands, Private Equity, Colorblind Safe and Grayscale.
- **Generic preset names** - Classic (was Bruce Home), Investment Banking (was Banker) and Corporate FP&A.

### What's New in v2.4

- **Trace Precedents / Dependents** (`Ctrl+Alt+[` / `Ctrl+Alt+]`, or Model Tools on the ribbon) - a list of every cell that feeds the active cell (or uses it), with each one's value and formula. No arrows across the sheet. Up / Down moves through the list and the sheet jumps to each cell so you see it in place; **Enter** stays there (F5 + Enter goes back), **Esc** puts everything back as it was, **Right** traces into the selected cell, **Left** backs out one level, **Tab** flips precedents / dependents, and typing filters the list. It follows named ranges, tables (including this-row references), other sheets and other open workbooks, and reads values from closed ones. On a very large workbook it stops searching other sheets for dependents after a few seconds and tells you the list may be incomplete.
- **New ribbon icons** - one consistent set of slate line icons with an ILLXL-blue accent, plus an icon for each group so groups Excel shrinks on a narrow screen still show a proper icon. They read on both light and dark ribbons.

### What's New in v2.3

All on the ribbon and in Command Search (`Ctrl+Alt+Shift+Q`). None has a default key; assign one in Settings if you want it.

- **Clean Up Names** - finds every range name the workbook doesn't use (it checks formulas, conditional formats, data validation, charts, shapes, pivots and VBA), plus broken `#REF!` and external-link names. You get a report sheet first, then choose: delete all unused, only broken / external, or nothing. Workbooks with tens of thousands of junk names are too slow for Excel to clean, so above 5,000 it writes the list out and `python tools/strip-names.py "<workbook>"` removes them from the file in under a second.
- **Distinct Formulas** - one sheet listing each formula *pattern* per sheet (a formula copied across a row counts once), with its count, where it's used, a link to the first cell, and flags for one-off formulas and typed-in numbers. 20,000 formulas become a few hundred to review.
- **Prepare to Share** - lists what it will change (gridlines off on every sheet, comments and notes removed, personal info removed on save, every sheet back to A1) and what you should check yourself (hidden sheets, links to other files, error cells, leftover report sheets). Optionally saves a values-only copy (`<book> - values.xlsx`) next to the file.
- **Unhide All** - every hidden sheet (very hidden too), row and column in the workbook; filters are cleared. Protected sheets are skipped and named.
- **Gridlines on all sheets** - one press turns them off everywhere (again to turn them back on).
- **Copy Cell Address** - copies `[Book.xlsx]Sheet1!B12` for review notes.

### What's New in v2.2

- **Find / Fix Merged Cells** (`Ctrl+Alt+M` / `Ctrl+Alt+U`, or Model Tools on the ribbon) - highlight and select every merged area (the status bar counts the other sheets too), then unmerge them in one go. Values stay put, centered one-row headers become Center Across Selection so they look the same, and Ctrl+Z puts the merges back.
- **Smarter % Change** - next to a variance column it compares that column's two cells (Forecast vs Budget, or the earlier year as the base); otherwise it uses the nearest data columns and skips hidden and empty spacer / label columns. Built from 2,482 real % formulas - it picks the same cells as the author in 2,480. Growth Rate skips spacer columns too.
- **Fewer popups** - messages that only report something (audit results, "select one cell", "up to date"...) now show in the status bar instead of a box you have to click.
- **Usage log** - each command adds a line to `%APPDATA%\ILLXL\usage.csv` (no cell values or file names; stays on your PC; `UsageLog=0` under `[General]` in settings.ini turns it off). `python tools/usage-report.py` summarizes it.

### What's New in v2.1

- **Command Search** (`Ctrl+Alt+Shift+Q`, or **Commands** on the ribbon) - type part of a command's name and press Enter to run it. Every command is listed with its shortcut, so you learn the keys as you go; the ones you ran last come first.

![Command Search](assets/command-search.png)

- **Cycles show where they landed** - every cycle key (formats, fills, fonts, colors, styles, borders, unit tags) flashes its step in the status bar, e.g. `Number Format  2/5   1,234.6   #,##0.0`. No more counting presses.
- **Performance Mode, safer** - Ctrl+S / F12 save with your normal calc setting, so a model never goes out stuck in manual calc; a save made any other way (ribbon button, AutoSave) is flagged in the status bar. Ctrl+Z still works while it's on, it turns itself off if you close the model, the ribbon button stays lit while it's on, and the status bar shows how long it's been on after 20 minutes.

### What's New in v2.0

A ground-up rebuild of the March 2026 release:

![The ILLXL ribbon tab](assets/ribbon.png)

- **ILLXL ribbon tab** - every command one click away. Dropdowns list the actual steps of each cycle (formats shown as live samples, styles and colors as swatches), and every tooltip shows the shortcut from your active preset.
- **Model Tools** - find hardcoded numbers inside formulas and formulas that break their row's pattern, list every external link, wrap / unwrap IFERROR (`Ctrl+Alt+Shift+F`) and ROUND, build a hyperlinked sheet index, and **Ready to Send** (`Ctrl+Alt+Shift+Home`): every sheet back to its first cell under the freeze panes before you email a model.
- **Update notice** - a quiet once-a-day check for a newer release on GitHub (only the version is requested; switch off in settings.ini).
- **Settings window** (`Ctrl+Alt+Shift+S`) - edit presets, format cycles, colors, fonts, tags and shortcut keys without touching a file. Formats are checked as you type; shortcut conflicts are caught before they happen.

![The Settings window](assets/settings.png)

- **Presets** - every format cycle, color convention, input/header style and shortcut key lives in a plain-text `.ini` file. Switch your whole setup in one click from the **Preset** dropdown on the ILLXL ribbon, share a preset with a colleague, or edit it in Notepad. Ships with **Classic** (the original ILLXL style), **Investment Banking** (standard IB / WSP conventions) and **Corporate FP&A** (soft-blue hardcodes and dark navy headers; works as-is, or swap in your company's colors). Keep up to **10** presets at once - perfect if you move between clients or firms: in Settings > Presets, **Import** adds one file and **Import Folder** adds a whole folder of them. A ready-made **[preset library](presets/library/)** (Euro, UK Pound, Japan Yen, India lakh/crore, Billions, Thousands, Private Equity, Colorblind Safe, Grayscale) is on GitHub: download the folder and point Import Folder at it. It also has 24 **[company brand presets](presets/library/brands/)** (Google, Microsoft, Visa, IBM, Tesla and more) and a **[guide](presets/library/BRAND-TO-PRESET.md)** that turns any brand's guidelines into your own.
- **Undo restores formatting** - Ctrl+Z now brings back fills, fonts, borders, number formats and conditional formatting, and always lands on the right sheet.
- **Safer macros** - scale / sign / x100 leave blank cells blank, Text Case never overwrites formulas, Auto-Color no longer treats table references as external links, and every shortcut is handed back to Excel when the add-in unloads.
- **Break External Links retired** - Data > Edit Links > Break Link does it safely.

---

## Why ILLXL?

- **Free. Forever.** No subscription, no trial, no upsell.
- **Custom undo engine** — every shortcut supports Ctrl+Z across up to 5,000 cells simultaneously (values, formulas, and number formats).
- **Performance mode** — disables calc, screen updates, events, and CF for blazing-fast bulk formatting. One keystroke on, one keystroke off.
- **FAST-standard unit tags** — cycle through [mln $], [thd $], [bn $], [%], [x], [pp], [bps] and more in two keystrokes. No more typing tags manually.
- **Zero-Check CF** — green if zero (balanced), red if not. Two keystrokes vs a full dialog workflow. Built for balance sheet checks.
- **Auto-Color** — instantly color-code an entire model: blue=hardcode, black=formula, green=sheet ref, red=external link.
- **Center Across Selection** — one keystroke. No more Merge & Center.

---

## Installation

1. Download `ILLXL.xlam` from the [latest release](https://github.com/bzilles015/ILLXL---Custom-Excel-Add-in/releases/latest)
2. Open Excel → **File → Options → Add-ins**
3. At the bottom, set **Manage: Excel Add-ins** → click **Go...**
4. Click **Browse**, navigate to `ILLXL.xlam`, click OK
5. Make sure the ILLXL checkbox is checked → **OK**

Shortcuts load automatically every time Excel opens.

---

## Add Your Own Branding

Make ILLXL look like any company's brand in about a minute, with the AI chat you already use (Claude, ChatGPT, Gemini):

1. Take [`BRAND-TO-PRESET.md`](presets/library/BRAND-TO-PRESET.md) and the company's brand guidelines (a PDF, pasted text, or just a list of hex codes).
2. Give both to your favorite AI and say: *"Follow BRAND-TO-PRESET.md and make an ILLXL preset for this brand."*
3. Save the answer as `<Brand Name>.ini`, then in Excel open **Settings** (`Ctrl+Alt+Shift+S`) > **Presets** > **Import**.

Your brand now shows in the **Preset** dropdown on the ILLXL ribbon: brand-colored headers, input cells and fonts, with the same finance color coding underneath. `check-preset.py` (same folder) checks the file before you import it.

Not feeling like it? [24 ready-made brand presets](presets/library/brands/) (Google, Microsoft, Visa, IBM, Tesla and more) are in the same folder, and the [Presets Guide PDF](presets/library/ILLXL_Presets_Guide.pdf) walks through loading them and making your own.

---

## Keyboard Shortcuts

Default keys (every key can be changed in **Settings > Shortcuts**). Everything is also on the **ILLXL** ribbon tab.

📄 **[Download the full shortcut reference PDF](ILLXL_Shortcut_Reference.pdf)**

### Core
*Settings, command search, performance mode, navigation and formula references.*

| Shortcut | Command | What it does |
|---|---|---|
| `Ctrl+Alt+Shift+S` | **ILLXL Settings / Presets** | Open the Settings window: presets, cycles, colors, fonts, tags and shortcut keys. |
| `Ctrl+Alt+Shift+Q` | **Command Search** | Type part of a command's name and press Enter to run it. Every command is listed with its shortcut. |
| `Ctrl+Alt+Shift+M` | **Toggle Performance Mode** | Manual calc, events and conditional formatting off for heavy formatting. Press again to switch back. Ctrl+S saves with your normal calc setting; turns itself off if the model is closed. |
| `Ctrl+Alt+Shift+A` | **Make References Absolute** | Turn A1 into $A$1 in every formula in the selection. |
| `Ctrl+Alt+Shift+R` | **Make References Relative** | Turn $A$1 into A1 in every formula in the selection. |
| `Ctrl+Alt+Shift+N` | **Go To Next Blank Cell** | Jump to the next empty cell in the selection. |
| `Ctrl+Alt+Shift+E` | **Go To Next Error Cell** | Jump to the next #REF!, #N/A, #DIV/0! ... in the selection. |
| `Ctrl+Alt+Shift+K` | **Toggle Error Checking** | Hide or show Excel's green error triangles - for presentation-ready sheets. |
| - | **Remove Unused Cell Styles** | Delete custom cell styles that no cell uses (asks first). |
| - | **Check for Updates** | See whether a newer ILLXL is out on GitHub. |

### Number Formats
*Cycle formats - press again for the next step. Restarts when the selection changes.*

| Shortcut | Command | What it does |
|---|---|---|
| `Ctrl+Shift+1` | **Cycle Number Format** | Step through the number formats in your preset (e.g. 1,234 -> 1K -> 1.2M). |
| `Ctrl+Shift+3` | **Cycle Date Format** | Step through the date formats in your preset. |
| `Ctrl+Shift+4` | **Cycle Currency Format** | Step through the currency formats in your preset. |
| `Ctrl+Shift+5` | **Cycle Percent Format** | Step through the percent formats in your preset. |
| `Ctrl+Shift+8` | **Cycle Other Formats (A/B/F/Q/x)** | Year tags (2026A / B / F / E), quarters and multiples (12.5x). |
| `Ctrl+Shift+.` | **Increase Decimals** | One more decimal place - works on custom formats too. |
| `Ctrl+Shift+,` | **Decrease Decimals** | One less decimal place - works on custom formats too. |
| `Alt+Shift+<` | **Divide by 1,000** | Divide numbers by 1,000; formulas become =(...)/1000. |
| `Alt+Shift+>` | **Multiply by 1,000** | Multiply numbers by 1,000; formulas become =(...)*1000. |
| `Ctrl+Alt+Shift+\` | **Toggle Sign** | Flip positive <-> negative; formulas are wrapped as =-(...) and unwrapped again. |
| `Ctrl+Alt+2` | **Divide by 100** | Divide by 100 (5 -> 0.05) for entering percentages. |
| `Ctrl+Alt+Shift+2` | **Multiply by 100** | Multiply by 100 (0.05 -> 5). |

### Formulas
*Financial formulas in one keystroke. Picked cells can be on any sheet.*

| Shortcut | Command | What it does |
|---|---|---|
| - | **Build Bridge** | Select Forecast then Actual, then choose a blank top-left cell. Enter signed drivers. Other reconciles the difference. |
| `Ctrl+Alt+Shift+C` | **Insert CAGR** | =(End/Begin)^(1/n)-1. Pick the two cells; n = end year minus start year. |
| `Ctrl+Alt+Shift+V` | **Insert % Change** | =(Current-Prior)/ABS(Prior). Next to a variance column it compares that column's two cells (Forecast vs Budget, or the earlier year as base); otherwise the two nearest data columns, skipping hidden and empty spacer columns. |
| `Ctrl+Alt+L` | **Equals Left** | Link each selected cell to the cell on its left. |
| `Ctrl+Alt+Shift+G` | **Apply Growth Rate** | =Left*(1+rate) across the selection (skips hidden and empty spacer columns). Type a rate or click the cell that holds it. |
| `Ctrl+Alt+=` | **Quick SUM** | Pick a range (any sheet) and SUM it into the selected cell. |
| `Ctrl+Alt+Shift+=` | **Quick AVERAGE** | Pick a range (any sheet) and AVERAGE it into the selected cell. |

### Styles & Layout
*Colors, fonts, input and header styles, indent, headers and checks.*

| Shortcut | Command | What it does |
|---|---|---|
| `Ctrl+Alt+A` | **Auto-Color (inputs / formulas / links)** | Color cells by what they hold: hardcodes, formulas, same-sheet, other-sheet and other-file links (colors from your preset). |
| `Ctrl+'` | **Cycle Font** | Step through the fonts in your preset. |
| `Ctrl+Shift+K` | **Cycle Fill** | Step through the fill colors in your preset. |
| `Ctrl+Alt+Shift+I` | **Cycle Text Case** | Title Case -> lower case -> UPPER CASE (typed text only, never formulas). |
| `Ctrl+Shift+C` | **Cycle Font Color** | Step through the font colors in your preset. |
| `Ctrl+Shift+F` | **Increase Font Size** | Font one point bigger (mixed sizes each step from their own size). |
| `Ctrl+Shift+G` | **Decrease Font Size** | Font one point smaller. |
| `Ctrl+Alt+.` | **Indent In** | Indent one level (left-aligns so the indent shows). |
| `Ctrl+Alt+,` | **Indent Out** | Remove one indent level. |
| `Ctrl+Alt+E` | **Center Across Selection** | Center across the selected cells without merging them. |
| `Ctrl+Shift+N` | **Insert Timestamp** | Stamp the current date and time as a value; press again for the next format. |
| `Ctrl+Alt+Shift+U` | **Cycle Input Style** | Step through the input styles in your preset (fill, font color, dotted border). |
| `Ctrl+Alt+Shift+H` | **Cycle Header Style** | Step through the header styles in your preset (fill, font color, bold). |
| `Ctrl+Alt+Shift+Y` | **Insert Headers** | Type headers like 2024A,2025B,2026E and they fill across, styled. |
| `Ctrl+Alt+Shift+D` | **Insert Variance Headers** | Insert the variance header labels from your preset, styled. |
| `Ctrl+Alt+Shift+Z` | **Apply Zero-Check** | Green when the cell is 0, red when it isn't - for balance checks. |
| `Ctrl+Alt+Shift+X` | **Clear Zero-Check** | Remove ILLXL's zero-check formatting from the selection. |
| `Ctrl+Alt+Shift+W` | **Cycle Tab Color** | Step the sheet tab through the tab colors in your preset. |

### Borders
*Edge cycles restart at step 1 when the selection changes.*

| Shortcut | Command | What it does |
|---|---|---|
| `Ctrl+Alt+Shift+Up` | **Cycle Top Border** | Step the top edge through your border cycle (e.g. thin -> none -> medium -> hairline). |
| `Ctrl+Alt+Shift+Down` | **Cycle Bottom Border** | Step the bottom edge through your border cycle. |
| `Ctrl+Alt+Shift+Left` | **Cycle Left Border** | Step the left edge through your border cycle. |
| `Ctrl+Alt+Shift+Right` | **Cycle Right Border** | Step the right edge through your border cycle. |
| `Ctrl+Alt+Shift+B` | **Outline + Inside Borders** | Medium outline with thin inside lines. |
| `Ctrl+Alt+-` | **Sum Bar** | Thin line above the totals row. |
| `Ctrl+Alt+_` | **Double Sum Bar** | Thin line above and double line below - for grand totals. |

### Unit Tags
*FAST-standard tags. Typed text only - formulas are never touched.*

| Shortcut | Command | What it does |
|---|---|---|
| `Ctrl+Alt+Shift+T` | **Cycle Value Tag** | Add or cycle a value tag: [#] [%] [$] [mln $] ... (FAST standard). |
| `Ctrl+Alt+Shift+O` | **Cycle Duration Tag** | Add or cycle a duration tag: [d] [m] [q] [y]. |
| `Ctrl+Alt+Shift+P` | **Cycle Rate Tag** | Add or cycle a rate tag: [%/y] [$/unit] [$/FTE] [$/yr]. |
| `Ctrl+Alt+Shift+Backspace` | **Remove Unit Tag** | Remove the last [...] tag from each selected cell. |

### Model Tools
*Audit a model, wrap formulas, build an index, and get a model ready to send.*

| Shortcut | Command | What it does |
|---|---|---|
| `Ctrl+Alt+[` | **Trace Precedents** | List every input to the active cell with its value and formula. Up / Down jump the sheet there, Enter stays, Esc goes back, Right traces further back, Tab shows dependents. |
| `Ctrl+Alt+]` | **Trace Dependents** | List every cell that uses the active cell, on any sheet, with its value and formula. Same keys as Trace Precedents. |
| - | **Find Hardcodes in Formulas** | Select every formula with a typed-in number (=A1*1.05). Works on the selection, or the whole sheet when one cell is selected. |
| - | **Find Inconsistent Formulas** | Select formulas that break the pattern of the formulas beside them in their row. |
| - | **External Link Report** | List every cell and name that links to another file, each with a link to jump to it. |
| `Ctrl+Alt+M` | **Find Merged Cells** | Highlight and select every merged area on the sheet (the status bar also counts the other sheets). Press again to put the fills back. |
| `Ctrl+Alt+U` | **Fix Merged Cells** | Unmerge the highlighted (or selected) merged cells, keep the value, and use Center Across Selection so one-row headers look the same. Ctrl+Z puts them back. |
| - | **Clean Up Names** | Check every range name for use (formulas, other names, formats, validation, charts, macros), list them all on a sheet, then delete the unused, broken or external ones. Handles workbooks with tens of thousands of names. |
| - | **Unhide All** | Show every hidden sheet (very hidden too), row and column in the workbook, and clear filters. Protected sheets are skipped. |
| - | **Gridlines On / Off (All Sheets)** | Turn gridlines off on every sheet - or back on when this sheet's are already off. |
| - | **Copy Cell Address** | Copy the selection's full address ('[Book.xlsx]Sheet'!A1) to the clipboard, for review notes. |
| - | **Distinct Formulas Report** | List each sheet's formulas grouped by pattern (a formula copied across counts once), with how many cells use it and where. Patterns used once and typed-in numbers are flagged. |
| - | **Prepare to Share** | Before sending: gridlines off, comments / notes deleted, personal info removed, every sheet to A1 - after listing hidden sheets, links and error cells to check. Optionally saves a values-only copy. |
| `Ctrl+Alt+Shift+Home` | **Ready to Send** | Every sheet back to its first cell below the freeze panes (or A1), first sheet shown - before you send a model. |
| `Ctrl+Alt+Shift+F` | **Wrap / Unwrap IFERROR** | Wrap the selected formulas in IFERROR(...,0); press again to take it off. The fallback value is in your preset. |
| - | **Wrap / Unwrap ROUND** | Wrap the selected formulas in ROUND(...,0); press again to take it off. Digits are in your preset. |
| - | **Sheet Index** | Add (or refresh) a hyperlinked table of contents at the front of the workbook. |

---

## Build From Source

Requires Windows, Excel, Python 3, and Excel's *Trust access to the VBA project object model* option (File > Options > Trust Center > Trust Center Settings > Macro Settings).

```powershell
pwsh -File tools\ship.ps1 -Install                   # build + test + install in one step (close Excel first)
git config core.hooksPath tools/hooks                # once per clone: every push builds and tests first
```

Or step by step:

```powershell
pwsh -File build.ps1                       # -> build\ILLXL.xlam (Classic preset by default)
pwsh -File install.ps1                     # close Excel first; installs to %APPDATA%\Microsoft\AddIns
pwsh -File tests\run-tests.ps1            # regression tests (hidden Excel)
pwsh -File tests\run-matrix.ps1           # every command x 10 kinds of selection + behavior checks
pwsh -File tests\keys-live.ps1            # presses every shortcut for real (visible Excel, ~1 min)
python -I tools\make-pdf.py "Classic" docs\ILLXL_Shortcut_Reference.pdf
python -I tools\make-readme.py            # README shortcut tables from the same sources
```

The shortcut PDF is generated from the same command list and preset files the add-in uses, so it can't drift: [docs/ILLXL_Shortcut_Reference.pdf](docs/ILLXL_Shortcut_Reference.pdf).

| Folder | Contents |
|---|---|
| `src/` | VBA modules (UTF-8; the build converts them for the VBA editor) |
| `presets/` | Shipped presets - copied to `%APPDATA%\ILLXL\presets\` on first run, edit those copies |
| `tests/` | Regression tests |

---

## Compared to Paid Alternatives

| Feature | ILLXL | WST Macros | Macabacus |
|---|---|---|---|
| Price | **Free** | $125/yr per PC | ~$200–360/yr per seat |
| Number / currency / % / date format cycles | ✅ | ✅ | ✅ |
| Font, fill and border cycles | ✅ | ✅ | ✅ |
| Auto-color hardcodes, formulas and links | ✅ | ✅ | ✅ |
| IFERROR wrap, CAGR, % change, growth | ✅ | ✅ | ✅ |
| Gridlines off on all sheets | ✅ | ✅ | ✅ |
| Get a model ready to send (comments, hidden sheets, A1) | ✅ | ◐ | ✅ |
| Command Search (run any command by name) | ✅ | ❌ | ❌ |
| Performance Mode | ✅ | ❌ | ❌ |
| FAST unit tags | ✅ | ❌ | ❌ |
| Trace precedents / dependents with values | ✅ | ✅ | ✅ |
| Works offline, no license check | ✅ | ❌ | ❌ |
| Open source | ✅ | ❌ | ❌ |

✅ has it · ◐ partly · ❌ no. ILLXL started as a free take on Wall Street Prep's **Boost** add-in, which WSP has discontinued (it now points users to Macabacus). Prices and features are from the vendors' own pages, December 2026.

---

## Built By

**Bruce Zachary Illes**
[LinkedIn](https://linkedin.com/in/brucezacharyilles) · [GitHub](https://github.com/bzilles015)

---

*ILLXL — because mediocre tools cost too much.*
