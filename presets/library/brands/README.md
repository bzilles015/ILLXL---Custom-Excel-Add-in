# Brand presets

Ready-made ILLXL presets that put a company's header colors, input colors and fonts on the ribbon dropdowns.
Formulas, links and checks keep the standard finance colors in every one (black formulas, green and purple
links, red file links), so the color coding still reads the same.

**Load one:** download the file, open ILLXL **Settings** (`Ctrl+Alt+Shift+S`) > **Presets** > **Import**, and pick it.
To load several at once, download this folder and use **Import Folder**. ILLXL keeps up to 10 presets, so
import the ones you will use. Switch any time from the **Preset** dropdown on the ILLXL ribbon.

**These are approximations, not official brand packages.** The colors come from public palettes, which
sometimes disagree with each other, and the presets are not made, endorsed or approved by the companies.
Fonts are the closest ones that ship with Windows and Office. For exact brand colors, use the company's own
guidelines. Not on the list? Make your own in a minute with [BRAND-TO-PRESET.md](../BRAND-TO-PRESET.md).

| Preset | Colors | Font | Adjusted |
|---|---|---|---|
| **Google** | `#202124` `#4285F4` `#EA4335` `#34A853` | Arial (brand: Google Sans) | dark text on #4285F4; dark text on #EA4335; dark text on #34A853 |
| **Microsoft** | `#0078D4` `#737373` `#F25022` `#7FBA00` | Segoe UI | dark text on #F25022; dark text on #7FBA00 |
| **Amazon** | `#232F3E` `#FF9900` `#131921` | Arial (brand: Amazon Ember) | dark text on #FF9900 |
| **Meta** | `#0866FF` `#1C1E21` `#65676B` | Segoe UI (brand: Optimistic) |  |
| **Netflix** | `#141414` `#E50914` `#221F1F` | Arial (brand: Netflix Sans) |  |
| **Coca-Cola** | `#1E1E1E` `#F40009` | Arial (brand: Coca-Cola script) | dark text on #F40009 |
| **FedEx** | `#4D148C` `#FF6600` `#333333` | Arial (brand: Univers) | dark text on #FF6600 |
| **UPS** | `#351C15` `#FFB500` | Arial (brand: UPS Sans) | dark text on #FFB500 |
| **Walmart** | `#0071CE` `#041E42` `#FFC220` | Arial (brand: Everyday Sans) | dark text on #FFC220 |
| **Target** | `#CC0000` `#333333` | Arial (brand: Helvetica Neue) |  |
| **McDonald's** | `#27251F` `#DA291C` `#FFC72C` | Arial (brand: Speedee) | dark text on #FFC72C |
| **Salesforce** | `#032D60` `#0176D3` `#00A1E0` | Segoe UI (brand: Salesforce Sans) | dark text on #00A1E0 |
| **Slack** | `#4A154B` `#36C5F0` `#2EB67D` `#E01E5A` | Segoe UI (brand: Slack Lato) | dark text on #36C5F0; dark text on #2EB67D |
| **Adobe** | `#2C2C2C` `#EB1000` | Arial (brand: Adobe Clean) |  |
| **Oracle** | `#312D2A` `#C74634` | Arial (brand: Oracle Sans) |  |
| **SAP** | `#0070F2` `#354A5F` `#5B738B` | Arial (brand: 72) |  |
| **Visa** | `#1A1F71` `#F7B600` | Arial (brand: Visa Dialect) | dark text on #F7B600 |
| **Mastercard** | `#231F20` `#EB001B` `#FF5F00` `#F79E1B` | Arial (brand: Mark) | dark text on #FF5F00; dark text on #F79E1B |
| **American Express** | `#006FCF` `#53565A` | Arial (brand: Amex Sans) |  |
| **PayPal** | `#003087` `#0070E0` `#009CDE` | Arial (brand: PayPal Sans) | dark text on #009CDE |
| **IBM** | `#0F62FE` `#002D9C` `#161616` | Arial (brand: IBM Plex Sans) |  |
| **Starbucks** | `#006241` `#1E3932` `#00754A` | Segoe UI (brand: Sodo Sans) |  |
| **Spotify** | `#191414` `#1ED760` `#1DB954` | Arial (brand: Spotify Mix) | dark text on #1ED760; dark text on #1DB954 |
| **Tesla** | `#000000` `#E82127` `#5C5D61` | Arial (brand: Gotham / Universal Sans) | dark text on #E82127 |

*Adjusted* means the brand color was too light to read behind white header text: the header uses dark text
instead, or (only when neither white nor black passed) a slightly darker shade of the color.

Regenerate this folder with `python tools/make-brands.py`.
