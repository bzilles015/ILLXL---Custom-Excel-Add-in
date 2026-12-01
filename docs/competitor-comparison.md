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

**Skip:** PowerPoint linking, charts and market data. Those are separate products.

**Where ILLXL is already ahead:** it's free, every key and cycle is editable in presets, and it adds Command Search, Performance Mode, unit tags, merged cell fixing, the evidence-based % change, the sheet index and a local usage log. It also loads fast, which is the most common complaint about Macabacus.

## Sources

- Macabacus Excel docs and formatting page: https://macabacus.com/docs/excel , https://macabacus.com/docs/excel/formatting
- Macabacus tracing / model check / formula flow: https://macabacus.com/features/tracing-tools , https://macabacus.com/features/model-check , https://macabacus.com/features/formula-flow
- Macabacus Quick Start Guide (LSEG): https://lseg.com/content/dam/marketing/en_us/documents/learning-centre/macabacus-start-guide.pdf
- Boost discontinued: https://help.wallstreetprep.com/en/articles/9712983-how-do-i-get-access-to-the-boost-add-in-or-macabacus-plugin
- WST Macros install guide: https://www.adventuresincre.com/wp-content/uploads/2016/03/Excel-Add-In-Instructions.pdf
- Reviews: https://g2.com/products/corporate-finance-institute-macabacus/reviews , https://www.capterra.com/p/10011368/Macabacus/reviews/ , https://deckary.com/blog/macabacus-review
