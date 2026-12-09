# ILLXL preset library

Extra presets you can load in one step. Each is a plain-text `.ini` file (edit in Notepad if you like).

**Load them:** download this folder, open ILLXL **Settings** (`Ctrl+Alt+Shift+S`) > **Presets** > **Import Folder...**, and pick it. ILLXL keeps up to 10 presets, so import the ones you will use. Switch any time from the **Preset** dropdown on the ILLXL ribbon.

| Preset | What it changes |
|---|---|
| **Euro (EUR)** | Euro amounts, day-first dates (31/12/2026), K / M, `[mln €]` unit tags |
| **UK Pound (GBP)** | Pound amounts, day-first dates, K / M |
| **Japan Yen (JPY)** | Yen, mn / bn, year-first dates (2026/12/31) |
| **India (Lakh and Crore)** | Indian grouping (12,34,567) with the rupee sign; for positive numbers |
| **Billions (Large Cap)** | Everything in billions or millions with one or two decimals |
| **Thousands ($K)** | Whole dollars first, then $ thousands |
| **Private Equity** | Charcoal and gold headers, multiples (x) and basis points |
| **Colorblind Safe** | Okabe-Ito colors instead of red and green (blue / orange / pink links) |
| **Grayscale (Print)** | No color: gray inputs, gray headers, still readable on a black-and-white printout |

All of them start from the **Investment Banking** conventions (blue hardcodes, black formulas, green sheet links, red file links) and change only what is listed. Your shortcut keys are the same in every preset.

**Make your own for a client or firm:** switch to the closest preset, change what you need in Settings, then **Export** it. Send the `.ini` to a colleague, or keep one per client and use **Import Folder** when you start a new engagement.

**Not sure where to start?** [ILLXL_Presets_Guide.pdf](ILLXL_Presets_Guide.pdf) is a two-page walkthrough: loading presets, the brand list, and making your own.

**Brand presets:** the [brands](brands/) folder has 24 company looks (Google, Microsoft, Amazon, Visa, IBM, Tesla and more): brand-colored headers and inputs, same finance color coding. Colors are approximations, not official.

**Match any other company's brand in minutes:** give your favorite AI chat [BRAND-TO-PRESET.md](BRAND-TO-PRESET.md) plus the company's brand guidelines. It writes a preset `.ini` with the brand's header colors, input colors and fonts (formulas and links keep the standard finance colors). Check it with `python check-preset.py "My Brand.ini"`, then **Import** it in Settings > Presets.

Regenerate this folder with `python tools/make-library.py`. Regenerate the guide PDF with `python tools/make-presets-pdf.py`.
