# ILLXL vs. Macabacus, Boost and other modeling add-ins (2026-11-30)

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
- Reviews: https://g2.com/products/corporate-finance-institute-macabacus/reviews , https://www.capterra.com/p/10011368/Macabacus/reviews/ , https://deckary.com/blog/macabacus-review
