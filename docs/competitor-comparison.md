# ILLXL vs. Macabacus, Boost, WST Macros, OAK and other modeling add-ins (2026-11-30)

## Consolidated review list (2026-12-01)

All four products merged into one list, with duplicates combined. Old item numbers are in [brackets]. Tick the ones to build.

**A. Auditing and review**

| # | Item | What it does | Size |
|---|---|---|---|
| 1 | **Pro Precedents / Dependents** [2] | A list of every input to the active cell, with its value. Arrows move through it, Enter jumps there, Esc comes back. Macabacus, WST and OAK all have one; it's ILLXL's biggest gap. | 2-3 days |
| 2 | **Model Check report** [5, 21] | One button runs every check: hardcodes, inconsistent formulas, external links, merged cells, error cells, constant formulas (=100*1.05), formulas pointing at blanks, broken names. Output is one clickable sheet plus a formula/constant/error count. | 2-3 days |
| 3 | **Distinct Formulas report** [18] | Lists each unique formula pattern with its count, so 20,000 formulas become a few hundred to review. | 1 day |
| 4 | **Map View** [19] | Temporarily colors the sheet by label / number / formula, and flags any formula that differs from the one on its left. Press again to clear. | 1 day |
| 5 | **Names cleanup** [20] | Reports and deletes unused, #REF!, hidden and external range names. | 1 day |
| 6 | **Compare two versions** [23] | Cell-by-cell difference report between two sheets or files. | 2-3 days |
| 7 | **Subset Sum Finder** [13] | Select numbers and a target; it finds which ones add up to it. For recs and tie-outs. | 1 day |

**B. Before sending**

| # | Item | What it does | Size |
|---|---|---|---|
| 8 | **Prepare to Share** [3, 16] | Extends Ready to Send: hide gridlines, remove comments, list hidden sheets and metadata (report first, then change), and optionally save a values-only copy. | 1-2 days |
| 9 | **Save Next Version** [4] | "Model v3.xlsx" → "Model v4.xlsx" (also bumps dates like 11-30). | ½ day |

**C. Formulas and formatting**

| # | Item | What it does | Size |
|---|---|---|---|
| 10 | **Anchor cycle on a selection** [6] | `$A$1 → A$1 → $A1 → A1` across many cells at once (Excel's F4 only does one formula while editing). | Small |
| 11 | **Copy exact formula** [12] | Copy formulas right / down without the references shifting. Excel has no native key for this. | Small |
| 12 | **Auto-Color the whole workbook** [14] | Today's Auto-Color, run on every sheet, with a report of what changed. | Small |
| 13 | **Add current format to a cycle** [7] | One key adds the active cell's number format to the matching cycle in your preset. | Small |
| 14 | **Format paintbrush** [9] | Capture a cell's look once, apply it later anywhere, including other workbooks. Note: overlaps Format Painter, so check it against rule "skip what Excel already covers". | Small |
| 15 | **Footnote cycle** [11] | Superscript markers ¹ ² ³ or (a) (b). Niche. | Small |

**D. Sheet helpers** [15, 22] (small each, pick any)

| # | Item |
|---|---|
| 16 | Unhide every row, column and sheet |
| 17 | Remove fill and font colors (then re-run Auto-Color) |
| 18 | Toggle gridlines on all sheets |
| 19 | Sort sheets by name |
| 20 | Remove unused number formats |
| 21 | Copy the cell's full address ('[Book]Sheet'!A1) for review notes |

**Already decided: skip** (from earlier sessions)

- **Fast Fill Right / Down**: tried and dropped before. Excel's Ctrl+R / Ctrl+D already cover it (your rule: skip what Excel already does). I had wrongly put it first on the list on 11-30.
- **F4 repeat, smart cycle start, reverse cycle keys**: decided against 11-30 (over-engineered).
- **Smart CAGR / SUM prefill**: skipped 11-30.
- **Header style changes**: decided against.
- **Centering with accounting format**: settled; don't reopen.

**Recommend skip** (new, for you to confirm)

- **Paste and insert** [8]: Excel already has Ctrl+Shift+= after a copy (Insert Copied Cells).
- **Auto Fill to the data edge, first / last sheet**: Ctrl+R / Ctrl+D and Ctrl+PgUp / PgDn cover these.
- **Key clash warning on first press** [10]: hard, and you've already checked the clashes.
- **Formula utilities and fill blanks with zeros** [17]: low value.
- **OAK's formula optimizer, full reconstruction tree, regex Smart Replace, review issues log**: big builds, little daily use.
- **PowerPoint links, charts, market data**: separate products.

My suggested first batch: **1, 2, 3, 4, 5** (about a week), then 8-9.

**Bruce's picks (2026-12-01):**
- Yes: 1, 3, 5, 8, 16, 18, 21  (20 dropped: Excel already removes unused formats on save; 17 dropped 12-01)
- Maybe: 2, 12
- No: 4, 6 (AI does it), 7, 9, 10, 11, 13, 14, 15 (overkill), 19 (keep sheet order manual)

---

**How sure each claim is:**
- **[site]**: the vendor's own page or guide, read today.
- **[review]**: user reviews (G2, Capterra) or third-party write-ups.
- **[memory]**: what I know of the product from before, not re-checked today. Verify before relying on it.

## The field

| Add-in | Status | Price | Notes |
|---|---|---|---|
| **Macabacus** | Active, the market leader | ~$200-360/yr per seat [review]; the shortcut/formatting pack is on Enterprise plans only [site] | 100+ shortcuts, 50+ model checks, Excel-to-PowerPoint links [site]. Reviewers say it's slow to load in big workbooks and the ribbon sometimes disappears [review]. |
| **Wall Street Prep Boost** | **Discontinued.** WSP now sends users to Macabacus [site] | was bundled with WSP courses | ILLXL was originally modeled on it. |
| **WST Macros** (Wall Street Training) | Free, old (2011-era .xla, menu-bar UI) [site] | free | Its feature list is a separate file I couldn't read today. |
| **Arixcel, Spreadsheet Professional, OAK, Spreadsheet Detective** | Auditing-only tools | paid | Their pages didn't load today. Arixcel's strength is precedent and dependent exploring [memory]. |
| **FAST Standard / Modano** | A modeling standard and a model-sharing platform | — | Not shortcut add-ins; out of scope. |

## Feature by feature

✅ = has it   ◐ = partly   — = no

| Area | Feature | ILLXL | Macabacus | Boost (old) |
|---|---|---|---|---|
| **Formats** | Number / currency / % / date / multiple cycles | ✅ (presets, editable) | ✅ [site] | ✅ [memory] |
| | Build a custom cycle from a cell's *current* format | — | ✅ [site] | — |
| | Font color / fill / border cycles | ✅ | ✅ [review] | ✅ [memory] |
| | Font-size and decimal up / down | ✅ | ✅ [memory] | ✅ [memory] |
| | Footnote cycle | — | ✅ [review] | — |
| | Alignment / indent cycle | ◐ (indent in/out, center across) | ✅ [memory] | ◐ [memory] |
| | Capture a format, paste it later ("paintbrush style") | — | ◐ [memory] | ✅ (Ctrl+Alt+V) [review] |
| | Auto-color (hardcode / formula / link) | ✅ | ✅ [site] | ✅ [memory] |
| | Unit tags, header and input styles, sum bars, zero-check | ✅ | ◐ [memory] | ◐ [memory] |
| **Formulas** | Fill formulas right across projection years ("Fast Fill Right") | — | ✅ (a favorite in reviews) [review] | ✅ [memory] |
| | Wrap in IFERROR / ROUND | ✅ | ✅ (error wrap) [site] | ✅ [memory] |
| | Simplify long formulas | — | ✅ [site] | — |
| | Anchor cycle ($A$1 → A$1 → $A1 → A1) | ◐ (absolute / relative only) | ✅ [memory] | ✅ [memory] |
| | CAGR, % change, growth, quick SUM / AVERAGE | ✅ (% change built from real models) | ◐ [memory] | ◐ [memory] |
| | Paste without overwriting / insert copied rows | — | ✅ [site] | — |
| **Auditing** | Trace precedents / dependents dialog with values, jump there and back | — | ✅ "Pro Precedents", F2 edits in the dialog [site] | ✅ [memory] |
| | Auto-trace a whole logic chain | — | ✅ [site] | — |
| | Hardcodes in formulas / inconsistent formulas | ✅ | ✅ (inside Model Check) [site] | ◐ [memory] |
| | One "model check" report (50+ checks) | ◐ (4 separate audits) | ✅ [site] | — |
| | Visual map of formula inconsistencies ("Formula Flow") | — | ✅ [site] | — |
| | External links report | ✅ | ✅ [site] | — |
| | Find / fix merged cells | ✅ | ? | — |
| **Before sending** | Every sheet to A1 / first sheet | ✅ Ready to Send | ✅ [site] | — |
| | Strip comments, hidden sheets, metadata ("Prepare to Share") | — | ✅ [site] | — |
| | Hide gridlines on all sheets | — | ✅ [site] | — |
| | Save the next version (v3 → v4 in the file name) | — | ✅ [site] | — |
| | Sheet index / table of contents | ✅ | — | — |
| **Setup** | Remap every shortcut | ✅ Settings | ✅ Shortcut Manager [site] | — |
| | Warn on a key clash with another add-in, on first press | ◐ (written report only) | ✅ [site] | — |
| | Firm-wide default settings | ✅ (presets, export / import) | ✅ admin defaults [site] | — |
| | Search commands by name | ✅ Command Search | — | — |
| | Performance Mode | ✅ | — | — |
| | Undo for every command | ✅ (1 step) | ✅ [memory] | ◐ [memory] |
| **Out of scope** | Excel → PowerPoint / Word links, charts, deck tools | — | ✅ [site] | — |
| | Market data / SEC filings | — | — | ✅ =BOOST(), 10-K wizard [review] |
| **Cost** | | **free** | paid | gone |

## WST Macros & Shortcuts (Wall Street Training), v7.3

Source: https://wallst.training/macros/ and its features PDF (read today). **$125/yr for one PC, $225 for two**, free with a $600+ WST course. Windows only, needs .NET 4.8 and an internet license check, and warns that OneDrive or network folders can break it. "100+ shortcuts".
Several ILLXL commands share its names (CAGR, % Change, Equals Left, Growth Rate, F1 off, Ctrl+Alt+H/K style scaling), so it looks like part of ILLXL's lineage.

| WST has | ILLXL today |
|---|---|
| Dollar / number / % / multiple / bps / sq ft formats; "Year/Month/Q" labels | ✅ cycles (bps and sq ft not in the default presets, but can be added in Settings) |
| Fills (yellow, white, red, orange, green), font colors | ✅ fill / font color cycles |
| Bottom / top / left / right / inside / double outside / gray borders, accounting underlines | ✅ border cycles, sum bar, double sum bar |
| Center no merge, align left / right | ✅ Center Across Selection |
| IFERROR wrap, CAGR, % change, equals left, growth, divide / multiply ×100 / ×1000 | ✅ (plus ROUND wrap) |
| Insert AVERAGE / PRODUCT / divide / subtract formula | ◐ SUM and AVERAGE only |
| **Toggle anchoring** ($ cycle) | ◐ absolute / relative only |
| Toggle negative, text case | ✅ |
| **Wrap ( ) around formula; add / remove "="; multiply a formula by zero, then remove it** | — |
| **Copy exact formula right / down / left / up** (references don't shift) | — |
| **Auto Fill right / down / left / up** (to the edge of the data) | — |
| **Copy-paste formula one-to-many / block many-to-many** | — |
| **Select hardcodes / formulas / other-sheet references** | ◐ hardcodes-in-formulas audit (a different thing) |
| **WST Trace Precedents / Dependents + formula auditing tool** | — |
| Auto blue / black (/ green) on the sheet or **all worksheets** | ◐ Auto-Color works on the selection |
| White / blue-black / red-green conditional formats | ◐ zero-check |
| **Toggle gridlines**, zoom +15% / 400%, AutoFit width / height | — |
| **Go to first / last / middle sheet, select all sheets**, outline levels | — |
| Worksheet index, sort sheets by name, reverse sheet order | ◐ Sheet Index only |
| **Remove unused number formats**, reset used ranges | ◐ Clean Up Styles (styles, not number formats) |
| "Vanity reset" (all sheets to A1) / **save a values-only copy** | ◐ Ready to Send (no values-only copy) |
| Text: trim, formula as a comment, comment tools, move the negative sign to the front | — |
| Plus-one counter, increment down, **fill blanks with zeros** | — |
| **Subset Sum Finder** (which cells add up to X) and copy the selection's sum | — |
| Chart: nudge, XY scatter labels, center the plot area | — (out of scope) |
| F1 off, auto "--" → en dash | ✅ F1 off; — no dash autocorrect |

## OAK (Operis Analysis Kit) 5.8

Source: https://www.operisanalysiskit.com (feature, pricing and support pages, read today). It is **a model-*review* tool, not a shortcut pack**: "30+ tools" for auditors. **£311.66/yr** subscription, 30-day trial, Windows click-to-run Excel only, online license check (3-day offline grace). Shortcuts are user-assigned, and none are preset.

| OAK tool | What it does | Could ILLXL do it (VBA)? |
|---|---|---|
| **Distinct formulas summary** | Lists every *unique* formula (by R1C1 shape) with how often it occurs and its complexity | **Yes, easily.** R1C1 grouping is cheap. High value: a 20,000-formula model is maybe 300 distinct ones to review. |
| **Map / Map View** | Color-codes the sheet: label, number, formula, *formula different from the one on its left* | **Yes.** A temporary colored overlay (like Find Merged's highlight and restore), or a map sheet. Shows breaks in a row at a glance. |
| **Model summary** | Counts formulas, constants, errors, very hidden sheets | **Yes, easily.** It belongs in the "One Model Check report". |
| **Summary of referred constants** | Constant cells that formulas use (the real inputs) | **Yes.** Pairs with Auto-Color. |
| **Search** | Error cells, constant formulas (=100*1.05), formulas that refer to blank cells, unreferenced cells, merged cells, array or spilled formulas, hardcodes in formulas | **Mostly yes.** Hardcodes and merged cells already exist. Blank references and constant formulas are easy. Unreferenced cells is medium (needs dependents across sheets). |
| **Risk analysis** | Scores formulas by error risk (length, nesting, mixed references...) | ◐ A simple version (long, nested, hardcoded or blank-referencing formulas) is possible. |
| **Formula Explorer / Reconstruct** | Step through every precedent branch; break functions into arguments; preview pruning | ◐ A precedents list with values and jumps (backlog #2) yes. The full tree and reconstruction are big. |
| **Fan Out Precedents** | Compare the precedents of two formulas to see why they differ | ◐ Possible after #2. |
| **Optimize formula** | 50 rules to simplify formulas | — Too big; low value. |
| **Circularities** | Find and explain circular references | ◐ List the circular chain with Excel's CircularReference walk. Medium. |
| **Compare workbooks / sheets** | Cell-by-cell differences between two versions, ignoring moved rows | ◐ **A version-to-version diff report is very doable** (the cross-build test already does this in Python). "Ignore moved rows" is the hard part; a first version can match on row labels. |
| **Review issues log** | Keep review comments as issues inside the workbook; export / import | ◐ Doable (a hidden issues table plus a report), but threaded comments may be enough. |
| **Worksheet manager** | Group sheets by criteria; set protection, calculation and visibility in one go; rename sheets by find / replace | **Yes.** Fits "Sheet tools". |
| **Unhide everything** | Every hidden row, column and sheet on the sheet or workbook | **Yes, easily.** |
| **Remove color formatting** | Strip fills and font colors from a sheet or workbook | **Yes, easily.** (Then re-apply Auto-Color.) |
| **Copy literal** | Copy formulas without references shifting | **Yes.** Same as "copy exact formula" (#12). |
| **Copy address** | Copy the full path of a cell ('[Book]Sheet'!A1) for review notes | **Yes, trivial.** |
| **Transpose keeping references** | Rotate a block and keep formulas pointing at the right cells | ◐ Medium. |
| **Range-name tools** | Names report, apply / un-apply names, rename across formulas, localize, **remove #REF! names** | **Yes** for the report and cleanup (unused, #REF!, hidden and external names). This fits your "keep named ranges to a minimum" rule. |
| **Insert / delete rows keeping consistency** | Insert inside a table without breaking left-to-right formulas | ◐ Medium. |
| **Smart Replace** | Replace a formula *pattern* (regex) across the workbook | ◐ Medium; risky without preview. |
| **Delete unused styles, F1 off, color shortcuts** | — | ✅ Already in ILLXL |

**Best ideas to take from OAK** (added to the list below as 18-23):

18. **Distinct Formulas report**: one sheet listing each unique formula pattern, its count, and links to examples. *~1 day.*
19. **Map View**: color the sheet by type, plus "formula breaks from the left"; press again to clear. *~1 day; reuses the Find Merged highlight-and-restore code.*
20. **Names cleanup**: report and delete unused, #REF!, hidden and external names. *~1 day.*
21. **Search pack**: error cells, constant formulas, formulas that refer to blank cells. Selects them like Find Hardcodes does. *~½ day each; they slot into the Model Check report (#9).*
22. **Unhide all, remove color formatting, copy address**: quick review helpers. *small.*
23. **Compare two versions**: a cell-by-cell difference report between two sheets or files. *2-3 days for a good version.*

## What ILLXL could add (to review)

Ranked by my guess at value for your day-to-day work, with rough size.

1. **Fast Fill Right**: fill a formula across to the last projection column (stopping at the data edge) in one key. Reviewers call it Macabacus's most-used feature. *Small; 1 day.*
2. **Pro Precedents / Dependents**: a list of every input with its value; arrow keys move between them, Enter jumps there, and Esc returns. Optionally the whole chain. This is the biggest gap against Macabacus and Arixcel. *Medium; 2-3 days.*
3. **Prepare to Share**: build onto Ready to Send. Hide gridlines, remove comments / notes, list hidden sheets and personal metadata, and report before changing anything. *Small to medium; 1-2 days.*
4. **Save Next Version**: "Model v3.xlsx" → "Model v4.xlsx" (also handles dates like "11-30"). *Small; half a day.*
5. **One Model Check report**: run the hardcode, inconsistent, external link, merged cell, error and unused-name checks in one go, and output a clickable sheet like the External Links report. *Medium; 1-2 days.*
6. **Anchor cycle** (`$A$1 → A$1 → $A1 → A1`) on a selection, the multi-cell version of F4. *Small.*
7. **Add the current cell's format to a cycle**: one key adds it to the preset from the active cell. *Small; it fits the Settings work already done.*
8. **Paste and insert**: insert copied rows without overwriting what's there. *Small.*
9. **Format paintbrush**: capture a cell's look once and apply it anywhere later, across sheets and workbooks. *Small.*
10. **Key clash warning on first press**: ILLXL can't detect other add-ins' keys at run time; Macabacus does it inside its own process. *Hard, low value*, given you checked the clashes today.
11. **Footnote cycle**: superscript markers (¹ ² ³ or (a) (b)). *Small, niche.*

**Added after reading WST Macros:**

12. **Copy exact formula right / down**: copy without references shifting (Macabacus and WST both have it). *Small.*
13. **Subset Sum Finder**: select numbers and a target, and it finds which ones add up to it. Great for recs and tie-outs. *Medium; 1 day (with a size cap).*
14. **Auto-Color the whole workbook**, not just the selection, with a report of what changed. *Small.*
15. **Sheet tools**: first / last sheet, toggle gridlines on all sheets, sort sheets, remove unused number formats. *Small each.*
16. **Save a values-only copy** for sending ("vanity save as values"). It pairs with Prepare to Share (#3). *Small.*
17. **Fill blanks with zeros / formula utilities** (wrap in ( ), add or remove "=", ×0 toggle). *Small; low priority.*

**Skip:** PowerPoint linking, charts and market data. Those are separate products.

**Where ILLXL is already ahead:** it's free, every key and cycle is editable in presets, and it adds Command Search, Performance Mode, unit tags, merged cell fixing, the evidence-based % change, the sheet index and a local usage log. It also loads fast, which is the most common complaint about Macabacus.

## Sources

- Macabacus Excel docs and formatting page: https://macabacus.com/docs/excel , https://macabacus.com/docs/excel/formatting
- Macabacus tracing / model check / formula flow: https://macabacus.com/features/tracing-tools , https://macabacus.com/features/model-check , https://macabacus.com/features/formula-flow
- Macabacus Quick Start Guide (LSEG): https://lseg.com/content/dam/marketing/en_us/documents/learning-centre/macabacus-start-guide.pdf
- Boost discontinued: https://help.wallstreetprep.com/en/articles/9712983-how-do-i-get-access-to-the-boost-add-in-or-macabacus-plugin
- WST Macros install guide: https://www.adventuresincre.com/wp-content/uploads/2016/03/Excel-Add-In-Instructions.pdf
- WST Macros page + v7.3 features PDF: https://wallst.training/macros/ , https://wallst.training/resources/WST%20Macros%20Add-In%20Features.pdf
- OAK (Operis): https://www.operisanalysiskit.com/spreadsheet-software/ , https://www.operisanalysiskit.com/oak-price/ , https://www.operisanalysiskit.com/oak-support-3/
- Reviews: https://g2.com/products/corporate-finance-institute-macabacus/reviews , https://www.capterra.com/p/10011368/Macabacus/reviews/ , https://deckary.com/blog/macabacus-review
