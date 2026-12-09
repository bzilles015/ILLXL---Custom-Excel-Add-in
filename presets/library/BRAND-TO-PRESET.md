# Brand to ILLXL preset

Turn any company's brand guidelines into an ILLXL preset: one `.ini` file that puts the brand's header
colors, input colors and fonts on the ribbon dropdowns.

## How to use it (30 seconds)

1. Open your favorite AI chat (Claude, ChatGPT, Gemini, anything that takes a file or long paste).
2. Attach or paste **this file** and the **brand guidelines** (PDF, style-guide text, or just a list of hex codes).
3. Say: *"Follow BRAND-TO-PRESET.md and make an ILLXL preset for this brand."*
4. Save the answer as `<Brand Name>.ini` (Notepad is fine; save as UTF-8).
5. *(Optional)* run `python check-preset.py "<Brand Name>.ini"` (the checker sits next to this file).
6. In Excel: ILLXL **Settings** (`Ctrl+Alt+Shift+S`) > **Presets** > **Import**, pick the file. It now shows in
   the **Preset** dropdown on the ILLXL ribbon.

---

## Instructions for the AI

You are making an ILLXL preset from a brand's guidelines. Return **one `.ini` file** and nothing else except
a short note (see "Output"). Follow these rules exactly.

### What a preset is

A plain-text file in INI format. Any section you leave out falls back to ILLXL's defaults, so a brand preset
is **short**: only the sections below. Do **not** include number formats, date formats, shortcut keys, or the
color-coding for formulas and links. Those are finance conventions, not branding, and stay the same for every
brand.

### Sections you may write

Colors are always `#RRGGBB` (six hex digits, uppercase). Lines starting with `;` are comments. A list section
(`1=`, `2=`, ...) **replaces the whole default list**, so write the full list you want, numbered from 1 with no gaps.

```ini
[Info]
Name=<Brand name, no slashes or colons>
Description=<one line: what this is, e.g. "Acme brand - teal headers, warm inputs">

[HeaderStyles]       ; Name | fill | font color   (headers are always bold)
1=<Brand Primary> | #RRGGBB | #FFFFFF
2=<Brand Secondary> | #RRGGBB | #FFFFFF
3=<Light tint> | #RRGGBB | #RRGGBB
4=Black | #000000 | #FFFFFF
5=Gray | #D9D9D9 | #000000

[Headers]            ; the fill and font used by "insert header" and "insert date header"
InsertFill=#RRGGBB
InsertFont=#FFFFFF

[InputStyles]        ; Name | fill | font color | border color   (cells where people type numbers)
1=<Brand> Input | #RRGGBB | #0000FF | #000000
2=Gray | #D9D9D9 | #0000FF | #000000

[TabColors]          ; Name | #color or none
1=No Color | none
2=<Brand Primary> - Output | #RRGGBB
3=Yellow - Inputs | #FFFF99
4=Green - Calcs | #00B050
5=Purple - Pivots/PQ | #7030A0
6=Red - Review | #FF0000
7=Gray - Archive | #A6A6A6

[Fonts]              ; the font cycle, first one is the brand's
1=<Brand font>
2=Arial
3=Calibri
```

You may also add `[Fills]` (`Name | #color`, or `none`, or `stripe`) and `[FontColors]` (`Name | #color`) if the
brand has colors people would want in those cycles. Start `[Fills]` with `1=No Fill | none`.

### How to pick the colors

- **Header fill:** the brand's darkest primary color. Put it first in `[HeaderStyles]` and use it for
  `InsertFill`. If the brand has two strong colors, the second goes in slot 2.
- **Header text:** white (`#FFFFFF`) or black (`#000000`), whichever has the higher contrast with the fill.
  The ratio must be **4.5 or better**. Bright brand colors (a light green, yellow or orange) usually pass with
  black text, so switch the text to dark before you touch the brand color. Only if the color fails with both
  white and black, darken the fill until it passes and say so in your note.
- **Light header (the "Cream" style):** a very light tint of the primary color with the dark primary as text.
- **Input style:** a light tint of the brand's warm or accent color as fill, **blue text (`#0000FF`)**.
  Blue text on a tinted fill is how finance people spot a typed number. Keep the font blue even when the brand
  has no blue, and keep the fill light (a pastel) so blue stays readable on it.
- **Tab colors:** keep the Yellow, Green, Purple, Red and Gray finance meanings. Replace only the "Blue - Output"
  slot with the brand primary.
- **Never** recolor formulas, links or checks. Black formulas and green/purple/red links are a convention
  readers rely on.

### Fonts

Prefer fonts that ship with Windows or Office (Arial, Calibri, Aptos, Segoe UI, Georgia, Times New Roman,
Verdana, Tahoma, Trebuchet MS, Cambria, Consolas). A font that isn't installed on someone's PC falls back to
a default, so if the brand's font is licensed or custom, use the closest system font in slot 1 and name the
brand font in your note.

### Output

1. The `.ini` in one code block, then a suggested filename (`<Name>.ini`).
2. **At most three lines of notes**: any color you had to guess or adjust (for example a color you could only
   read from an image), any font you replaced, any contrast fix.
3. If the guidelines give no exact hex codes and you cannot read them reliably, **ask for the codes** instead
   of guessing. If you are working from the web instead of the brand's own guidelines and sources disagree
   (palette sites often list different hex codes for the same brand), use the most commonly cited code, apply
   the contrast rule to it, and name the conflict in your note.
4. Do not invent brand colors. Only use colors from the guidelines, plus the fixed neutrals above (white,
   black, grays, and the finance tab colors).

### Worked example

Guidelines say: *Acme Corp. Primary Deep Teal #0B3C49, secondary Coral #F26B5B, light Sand #F5EFE6, font
Segoe UI.*

```ini
[Info]
Name=Acme Corp
Description=Acme brand - deep teal headers, sand and coral accents, Segoe UI

[HeaderStyles]
1=Deep Teal | #0B3C49 | #FFFFFF
2=Coral | #CC4533 | #FFFFFF
3=Sand | #F5EFE6 | #0B3C49
4=Black | #000000 | #FFFFFF
5=Gray | #D9D9D9 | #000000

[Headers]
InsertFill=#0B3C49
InsertFont=#FFFFFF

[InputStyles]
1=Acme Input | #F5EFE6 | #0000FF | #000000
2=Gray | #D9D9D9 | #0000FF | #000000

[TabColors]
1=No Color | none
2=Deep Teal - Output | #0B3C49
3=Yellow - Inputs | #FFFF99
4=Green - Calcs | #00B050
5=Purple - Pivots/PQ | #7030A0
6=Red - Review | #FF0000
7=Gray - Archive | #A6A6A6

[Fonts]
1=Segoe UI
2=Arial
3=Calibri
```

Notes: the guideline coral `#F26B5B` fails contrast with white text (3.0), so slot 2 uses a darker coral
`#CC4533` (4.7).
