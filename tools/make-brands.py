"""Builds presets/library/brands/*.ini and its README - one preset per company, following the rules in
presets/library/BRAND-TO-PRESET.md:  python tools/make-brands.py

Colors are approximations from public palettes, not official brand guidelines (see the README it writes).
Each brand: name, up to four (label, hex) colors - the first is the header anchor - which color the light
input tint comes from, the closest system font, and a note when the brand font isn't a system font.
"""
import importlib.util, os, re

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'presets', 'library', 'brands')
spec = importlib.util.spec_from_file_location('chk', os.path.join(ROOT, 'presets', 'library', 'check-preset.py'))
chk = importlib.util.module_from_spec(spec); spec.loader.exec_module(chk)

# name: (colors, tint source index, font, brand font note)
BRANDS = {
    'Google': ([('Google Dark', '#202124'), ('Google Blue', '#4285F4'), ('Google Red', '#EA4335'), ('Google Green', '#34A853')], 1, 'Arial', 'Google Sans'),
    'Microsoft': ([('Microsoft Blue', '#0078D4'), ('Microsoft Gray', '#737373'), ('Microsoft Orange', '#F25022'), ('Microsoft Green', '#7FBA00')], 0, 'Segoe UI', ''),
    'Amazon': ([('Squid Ink', '#232F3E'), ('Amazon Orange', '#FF9900'), ('Amazon Dark', '#131921')], 1, 'Arial', 'Amazon Ember'),
    'Meta': ([('Meta Blue', '#0866FF'), ('Meta Charcoal', '#1C1E21'), ('Meta Gray', '#65676B')], 0, 'Segoe UI', 'Optimistic'),
    'Netflix': ([('Netflix Black', '#141414'), ('Netflix Red', '#E50914'), ('Netflix Gray', '#221F1F')], 1, 'Arial', 'Netflix Sans'),
    'Coca-Cola': ([('Coke Black', '#1E1E1E'), ('Coke Red', '#F40009')], 1, 'Arial', 'Coca-Cola script'),
    'FedEx': ([('FedEx Purple', '#4D148C'), ('FedEx Orange', '#FF6600'), ('FedEx Gray', '#333333')], 0, 'Arial', 'Univers'),
    'UPS': ([('UPS Brown', '#351C15'), ('UPS Gold', '#FFB500')], 1, 'Arial', 'UPS Sans'),
    'Walmart': ([('Walmart Blue', '#0071CE'), ('Walmart Navy', '#041E42'), ('Spark Yellow', '#FFC220')], 0, 'Arial', 'Everyday Sans'),
    'Target': ([('Target Red', '#CC0000'), ('Target Gray', '#333333')], 0, 'Arial', 'Helvetica Neue'),
    "McDonald's": ([('Arches Dark', '#27251F'), ('Arches Red', '#DA291C'), ('Arches Yellow', '#FFC72C')], 2, 'Arial', 'Speedee'),
    'Salesforce': ([('Salesforce Navy', '#032D60'), ('Salesforce Blue', '#0176D3'), ('Cloud Blue', '#00A1E0')], 1, 'Segoe UI', 'Salesforce Sans'),
    'Slack': ([('Aubergine', '#4A154B'), ('Slack Blue', '#36C5F0'), ('Slack Green', '#2EB67D'), ('Slack Red', '#E01E5A')], 0, 'Segoe UI', 'Slack Lato'),
    'Adobe': ([('Adobe Charcoal', '#2C2C2C'), ('Adobe Red', '#EB1000')], 1, 'Arial', 'Adobe Clean'),
    'Oracle': ([('Oracle Charcoal', '#312D2A'), ('Oracle Red', '#C74634')], 1, 'Arial', 'Oracle Sans'),
    'SAP': ([('SAP Blue', '#0070F2'), ('SAP Slate', '#354A5F'), ('SAP Gray', '#5B738B')], 0, 'Arial', '72'),
    'Visa': ([('Visa Navy', '#1A1F71'), ('Visa Gold', '#F7B600')], 1, 'Arial', 'Visa Dialect'),
    'Mastercard': ([('Mastercard Charcoal', '#231F20'), ('Mastercard Red', '#EB001B'), ('Mastercard Orange', '#FF5F00'), ('Mastercard Yellow', '#F79E1B')], 1, 'Arial', 'Mark'),
    'American Express': ([('Amex Blue', '#006FCF'), ('Amex Gray', '#53565A')], 0, 'Arial', 'Amex Sans'),
    'PayPal': ([('PayPal Navy', '#003087'), ('PayPal Blue', '#0070E0'), ('PayPal Sky', '#009CDE')], 1, 'Arial', 'PayPal Sans'),
    # the four built by hand earlier, now through the same rules
    'IBM': ([('Blue 60', '#0F62FE'), ('Blue 80', '#002D9C'), ('Gray 100', '#161616')], 0, 'Arial', 'IBM Plex Sans'),
    'Starbucks': ([('Starbucks Green', '#006241'), ('House Green', '#1E3932'), ('Accent Green', '#00754A')], 0, 'Segoe UI', 'Sodo Sans'),
    'Spotify': ([('Spotify Black', '#191414'), ('Spotify Green', '#1ED760'), ('Legacy Green', '#1DB954')], 1, 'Arial', 'Spotify Mix'),
    'Tesla': ([('Tesla Black', '#000000'), ('Tesla Red', '#E82127'), ('Graphite', '#5C5D61')], 1, 'Arial', 'Gotham / Universal Sans'),
}


def mix(h, t):                       # t = share of white
    c = [int(h[i:i + 2], 16) for i in (1, 3, 5)]
    return '#%02X%02X%02X' % tuple(round(x + (255 - x) * t) for x in c)


def darken(h, f):
    c = [int(h[i:i + 2], 16) for i in (1, 3, 5)]
    return '#%02X%02X%02X' % tuple(round(x * f) for x in c)


def text_for(fill):
    """White if it reads, else black, else darken the fill until white does. Returns (fill, text, note)."""
    if chk.contrast(fill, '#FFFFFF') >= 4.5: return fill, '#FFFFFF', ''
    if chk.contrast(fill, '#000000') >= 4.5: return fill, '#000000', f'dark text on {fill}'
    f = fill
    for k in range(1, 30):
        f = darken(fill, 1 - 0.03 * k)
        if chk.contrast(f, '#FFFFFF') >= 4.5: return f, '#FFFFFF', f'{fill} darkened to {f}'
    raise SystemExit('cannot fix ' + fill)


def build(name, colors, tint_i, font, brand_font):
    notes, hdr = [], []
    for label, hexv in colors:
        fill, txt, note = text_for(hexv)
        hdr.append((label, fill, txt)); notes += [note] if note else []
    tint = mix(colors[tint_i][1], 0.88)
    ink = hdr[0][1] if chk.contrast(hdr[0][1], tint) >= 4.5 else '#000000'
    hdr.append(('Light Tint', tint, ink))
    head_fill, head_txt = hdr[0][1], hdr[0][2]
    desc = f"{name} look - {colors[0][0]} and {colors[1][0] if len(colors) > 1 else 'light tint'} headers, light tinted inputs, {font} (colors approximate, not official)"
    lines = ['[Info]', f'Name={name}', f'Description={desc}', '', '[HeaderStyles]']
    lines += [f'{i}={l} | {f} | {t}' for i, (l, f, t) in enumerate(hdr, 1)]
    lines += ['', '[Headers]', f'InsertFill={head_fill}', f'InsertFont={head_txt}', '', '[InputStyles]',
              f'1={name} Input | {tint} | #0000FF | #000000', '2=Gray | #D9D9D9 | #0000FF | #000000', '',
              '[TabColors]', '1=No Color | none', f'2={colors[0][0]} - Output | {head_fill}',
              '3=Yellow - Inputs | #FFFF99', '4=Green - Calcs | #00B050', '5=Purple - Pivots/PQ | #7030A0',
              '6=Red - Review | #FF0000', '7=Gray - Archive | #A6A6A6', '', '[Fonts]', f'1={font}']
    lines += [f'{i}={f}' for i, f in enumerate([x for x in ('Arial', 'Calibri', 'Segoe UI') if x != font], 2)]
    return '\n'.join(lines) + '\n', notes


os.makedirs(OUT, exist_ok=True)
rows = []
for name, (colors, ti, font, bfont) in BRANDS.items():
    text, notes = build(name, colors, ti, font, bfont)
    open(os.path.join(OUT, name + '.ini'), 'w', encoding='utf-8', newline='\n').write(text)
    errs, _ = chk.check(os.path.join(OUT, name + '.ini'))
    assert not errs, (name, errs)
    sw = ' '.join(f'`{h}`' for _, h in colors)
    adj = '; '.join(notes)
    rows.append(f"| **{name}** | {sw} | {font}{' (brand: ' + bfont + ')' if bfont else ''} | {adj} |")
    print('wrote', name, ('- ' + adj) if adj else '')

readme = """# Brand presets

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
""" + '\n'.join(rows) + """

*Adjusted* means the brand color was too light to read behind white header text: the header uses dark text
instead, or (only when neither white nor black passed) a slightly darker shade of the color.

Regenerate this folder with `python tools/make-brands.py`.
"""
open(os.path.join(OUT, 'README.md'), 'w', encoding='utf-8', newline='\n').write(readme)
