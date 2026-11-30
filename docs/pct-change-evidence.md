# % Change / Growth Rate: rule taken from real models (2026-11-30)

**Question:** which two columns should Insert % Change compare?
**Material:** copies of Bruce's workbooks from C:\Claude and Downloads, read with openpyxl only.

1. `tools/evidence/prefilter.py`: 619 unique workbooks; 291 contain hand-written
   % change or growth formulas.
2. Nine different kinds of model were scanned in detail (`scan_fast.py`): budget packs, the
   consolidated Office-IT pack, the AOP deck, a revenue model, a bonus model and a bridge.
   That gave 2,482 % change formulas in 4 of them.

| Layout found | Formulas | Example |
|---|---|---|
| Variance block, same year: `Forecast | Budget | Δ | %` | 1,880 | `=F6/G6-1` next to `=F6-G6` (revenue) or `=G10-F10` (costs) |
| Variance block, different years: `2024 | 2025 | Δ | %` | 91 | base = 2024 |
| Adjacent: `Prior | Current | %` | 511 | `=(H5-G5)/G5` |

**Rules tried** (measured against the authors' own formulas):

| Rule | Same two columns as the author |
|---|---|
| Old: current = 1 left, prior = 2 left | 511 / 2,482 |
| Skip blank or text *cells* in the row | breaks 293 of the 481 adjacent formulas in one model, so rejected |
| Skip columns with no numbers within 20 rows | breaks 273 / 511, so rejected |
| **New:** a Δ column on the left means compare its two columns (base = earlier year if the header years differ, else the column nearest the Δ); otherwise the two nearest data columns, skipping hidden columns and columns with no numbers or formulas at all | **2,480 / 2,482** |

The last row was measured on the **VBA itself** running in hidden Excel. It ran on
structure-only skeletons of the models (`skeleton.py` + `skel-pct.ps1`: numbers replaced by 1,
labels by "x", only year headers and Δ formulas kept), so no real model was opened in Excel.
The 2 misses are one-off cells next to a SUM column.

Growth Rate: the only hand-written growth formulas (1,465, in the bonus model) are a lookup
table, not period growth, so there is no evidence to change. It gets the same
hidden/spacer-column skip for its base cell, and a selected run still chains left to right.
