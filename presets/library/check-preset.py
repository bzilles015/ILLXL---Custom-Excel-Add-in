"""Check an ILLXL preset (.ini) before importing it - catches the typos AI-written files tend to have.

    python check-preset.py "Acme Corp.ini"          (one or more files)

Looks at: Name, known section names, #RRGGBB colors, the number of fields on each style line,
numbering with no gaps, text contrast on header fills (4.5 or better), and fonts. Exit code 0 = no errors
(warnings are fine), 1 = errors. Plain Python 3, no installs.
"""
import re, sys

# section -> (fields per line, which field positions are colors)
LISTS = {
    'HeaderStyles': (3, (1, 2)),
    'InputStyles': (4, (1, 2, 3)),
    'TabColors': (2, (1,)),
    'Fills': (2, (1,)),
    'FontColors': (2, (1,)),
}
KEYED = {'Info': {'Name', 'Description'}, 'Headers': {'InsertFill', 'InsertFont', 'PromptDefault', 'VarianceLabels'}}
KNOWN = set(LISTS) | set(KEYED) | {'Fonts'}
# Not branding: a brand preset should leave these to ILLXL's defaults
FINANCE = {'NumberFormats', 'CurrencyFormats', 'PercentFormats', 'DateFormats', 'OtherFormats', 'TimestampFormats',
           'AutoColor', 'ZeroCheck', 'MergedCells', 'Keys', 'General', 'Borders', 'Formulas', 'UnitTags'}
SYSTEM_FONTS = {'arial', 'calibri', 'aptos', 'aptos narrow', 'aptos display', 'segoe ui', 'georgia', 'times new roman',
                'verdana', 'tahoma', 'trebuchet ms', 'cambria', 'consolas', 'courier new', 'calibri light',
                'century gothic', 'garamond', 'franklin gothic medium', 'candara', 'corbel', 'constantia'}
HEX = re.compile(r'^#[0-9A-Fa-f]{6}$')


def lum(h):
    c = [int(h[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]


def contrast(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def check(path):
    errs, warns = [], []
    try:
        text = open(path, encoding='utf-8-sig').read()
    except (OSError, UnicodeDecodeError) as e:
        return [f"can't read the file as UTF-8 text: {e}"], []
    ini, sec = {}, None
    for n, raw in enumerate(text.splitlines(), 1):
        t = raw.strip()
        if not t or t.startswith(';'):
            continue
        m = re.match(r'^\[([^\]]+)\]', t)
        if m:
            sec = m.group(1).strip(); ini.setdefault(sec, []); continue
        if sec is None:
            errs.append(f"line {n}: text before the first [section]"); continue
        if '=' not in t:
            errs.append(f"line {n}: not a key=value line: {t[:50]}"); continue
        k, v = t.split('=', 1)
        v = re.sub(r'\s;.*$', '', v).strip() if sec in KEYED else v.strip()
        ini[sec].append((n, k.strip(), v))

    info = {k: v for _, k, v in ini.get('Info', [])}
    name = info.get('Name', '')
    if not name:
        errs.append("[Info] needs Name=")
    elif re.search(r'[\\/:*?"<>|]', name):
        errs.append(f"[Info] Name has a character a file name can't have: {name}")
    if not info.get('Description'):
        warns.append("[Info] has no Description (it shows in the preset list)")

    fin = [s for s in ini if s in FINANCE]
    if fin:
        warns.append("has finance-convention sections (" + ", ".join(fin) + ") - a brand preset should leave "
                     "these out so ILLXL's defaults apply (fine for a full preset)")
    for s in ini:
        if s not in KNOWN and s not in FINANCE:
            errs.append(f"[{s}] is not a section ILLXL knows")

    def need_hex(where, v):
        if not HEX.match(v):
            errs.append(f"{where}: '{v}' is not a #RRGGBB color"); return False
        return True

    for s, (nf, cols) in LISTS.items():
        rows = ini.get(s, [])
        if not rows:
            continue
        for i, (n, k, v) in enumerate(rows, 1):
            if k != str(i):
                errs.append(f"[{s}] line {n}: expected {i}=, found {k}= (number from 1, no gaps)")
            f = [x.strip() for x in v.split('|')]
            if len(f) != nf:
                errs.append(f"[{s}] {k}: needs {nf} fields separated by |, found {len(f)}"); continue
            for c in cols:
                if s in ('TabColors', 'Fills') and f[c].lower() in ('none', 'stripe'):
                    continue
                need_hex(f"[{s}] {k}", f[c])
            if s == 'HeaderStyles' and all(HEX.match(f[c]) for c in (1, 2)):
                r = contrast(f[1], f[2])
                if r < 4.5:
                    errs.append(f"[{s}] {k} ({f[0]}): text {f[2]} on fill {f[1]} has contrast {r:.1f} (needs 4.5)")
            if s == 'InputStyles' and all(HEX.match(f[c]) for c in (1, 2)):
                r = contrast(f[1], f[2])
                if r < 3.0:
                    warns.append(f"[{s}] {k} ({f[0]}): font {f[2]} on fill {f[1]} is hard to read (contrast {r:.1f})")
    if ini.get('Fills') and ini['Fills'][0][2].split('|')[-1].strip().lower() != 'none':
        warns.append("[Fills] slot 1 is normally 'No Fill | none' so the cycle can clear a fill")

    for n, k, v in ini.get('Headers', []):
        if k not in KEYED['Headers']:
            errs.append(f"[Headers] line {n}: unknown key {k}")
        elif k in ('InsertFill', 'InsertFont'):
            need_hex(f"[Headers] {k}", v)
    hdr = {k: v for _, k, v in ini.get('Headers', [])}
    if all(HEX.match(hdr.get(k, '')) for k in ('InsertFill', 'InsertFont')):
        r = contrast(hdr['InsertFill'], hdr['InsertFont'])
        if r < 4.5:
            errs.append(f"[Headers] InsertFont on InsertFill has contrast {r:.1f} (needs 4.5)")

    fonts = ini.get('Fonts', [])
    for i, (n, k, v) in enumerate(fonts, 1):
        if k != str(i):
            errs.append(f"[Fonts] line {n}: expected {i}=, found {k}=")
        if v.lower() not in SYSTEM_FONTS:
            warns.append(f"[Fonts] {v}: not a font that ships with Windows/Office - fine if everyone has it installed")
    if not ini.get('HeaderStyles') and not ini.get('InputStyles'):
        warns.append("no [HeaderStyles] or [InputStyles] - this preset won't change how anything looks")
    return errs, warns


def main(paths):
    if not paths:
        print(__doc__); return 1
    bad = 0
    for p in paths:
        errs, warns = check(p)
        print(f"\n{p}")
        for e in errs:
            print(f"  ERROR   {e}")
        for w in warns:
            print(f"  warning {w}")
        if not errs:
            print("  OK - ready to import" + (" (see warnings)" if warns else ""))
        bad += bool(errs)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
