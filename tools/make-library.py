"""Builds presets/library/*.ini - extra ILLXL presets people can drop into the Import Folder button.
Each starts from 'Investment Banking' (blue hardcodes, black formulas, green links, red file links) and
overrides only what that convention changes.   python tools/make-library.py"""
import re, os
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
base = open(os.path.join(ROOT, 'presets', 'Investment Banking.ini'), encoding='utf-8').read().replace('\r\n', '\n')

def setsec(text, sec, lines):
    """Replace the key=value lines of [sec]; add the section if the preset does not have it."""
    out, i, L, done = [], 0, text.split('\n'), False
    while i < len(L):
        out.append(L[i])
        if re.match(r'^\[' + sec + r'\]', L[i]):
            i += 1
            while i < len(L) and L[i].strip() and not L[i].startswith(('[', ';')): i += 1
            out += lines; done = True; continue
        i += 1
    if not done: out += ['', f'[{sec}]'] + lines
    return '\n'.join(out)

def numlist(items): return [f'{i+1}={v}' for i, v in enumerate(items)]
def make(name, desc, edits):
    t = base
    t = re.sub(r'(?m)^Name=.*$', 'Name=' + name, t, 1)
    t = re.sub(r'(?m)^Description=.*$', 'Description=' + desc, t, 1)
    for sec, lines in edits.items(): t = setsec(t, sec, lines)
    path = os.path.join(ROOT, 'presets', 'library', name + '.ini')
    open(path, 'w', encoding='utf-8', newline='\n').write(t)
    print('wrote', name)

def money(sym, up=''):             # currency cycle: whole, 1 dp, 2 dp, thousands, millions
    f = lambda body: f'{body}_);({body});"–"_);@_)'
    return numlist([f(f'{sym}#,##0'), f(f'{sym}#,##0.0'), f(f'{sym}#,##0.00'), f(f'{sym}#,##0,"K"'), f(f'{sym}#,##0.0,,"M"')])
def tags(sym, mln, thd, bn): return {'UnitTags': [f'Value=[#],[%],[{sym}],[{mln}],[{thd}],[{bn}],[x],[pp],[bps]', 'Duration=[d],[m],[q],[y]', f'Rate=[%/y],[{sym}/unit],[{sym}/FTE],[{sym}/yr]']}
def dates(*fm): return numlist(fm)

make('Euro (EUR)', 'Euro reporting - EUR amounts, day-first dates (31/12/2026), thousands and millions.',
     {'CurrencyFormats': money('€'), 'DateFormats': dates('dd/mm/yyyy', 'dd-mmm-yy', 'mmm-yy', 'yyyy'),
      'TimestampFormats': numlist(['dd/mm/yyyy hh:mm', 'dd/mm/yyyy']), **tags('€', 'mln €', 'thd €', 'bn €')})
make('UK Pound (GBP)', 'UK / IFRS style - GBP amounts, day-first dates, thousands and millions.',
     {'CurrencyFormats': money('£'), 'DateFormats': dates('dd/mm/yyyy', 'dd-mmm-yy', 'mmm-yy', 'yyyy'),
      'TimestampFormats': numlist(['dd/mm/yyyy hh:mm', 'dd/mm/yyyy']), **tags('£', 'mln £', 'thd £', 'bn £')})
make('Japan Yen (JPY)', 'Yen reporting - whole yen, millions (mn) and billions (bn), year-first dates (2026/12/31).',
     {'CurrencyFormats': numlist(['¥#,##0_);(¥#,##0);"–"_);@_)', '¥#,##0.0,,"mn"_);(¥#,##0.0,,"mn");"–"_);@_)', '¥#,##0,,"mn"_);(¥#,##0,,"mn");"–"_);@_)', '¥#,##0.0,,,"bn"_);(¥#,##0.0,,,"bn");"–"_);@_)']),
      'DateFormats': dates('yyyy/mm/dd', 'yyyy-mm-dd', 'yyyy/mm', 'yyyy'), **tags('¥', 'mn ¥', 'thd ¥', 'bn ¥')})
make('Billions (Large Cap)', 'Large-company reporting - everything in billions or millions, one or two decimals.',
     {'NumberFormats': numlist(['#,##0.0,,,_);(#,##0.0,,,);"–"_);@_)', '#,##0.00,,,_);(#,##0.00,,,);"–"_);@_)', '#,##0,,_);(#,##0,,);"–"_);@_)', '#,##0.0,,_);(#,##0.0,,);"–"_);@_)']),
      'CurrencyFormats': numlist(['$#,##0.0,,,"B"_);($#,##0.0,,,"B");"–"_);@_)', '$#,##0.00,,,"B"_);($#,##0.00,,,"B");"–"_);@_)', '$#,##0,,"M"_);($#,##0,,"M");"–"_);@_)', '$#,##0.0,,"M"_);($#,##0.0,,"M");"–"_);@_)'])})
make('Thousands ($K)', 'Mid-market reporting - whole dollars first, then $ thousands (K) with and without decimals.',
     {'NumberFormats': numlist(['#,##0_);(#,##0);"–"_);@_)', '#,##0,_);(#,##0,);"–"_);@_)', '#,##0.0,_);(#,##0.0,);"–"_);@_)']),
      'CurrencyFormats': numlist(['$#,##0,"K"_);($#,##0,"K");"–"_);@_)', '$#,##0.0,"K"_);($#,##0.0,"K");"–"_);@_)', '$#,##0_);($#,##0);"–"_);@_)'])})
make('India (Lakh and Crore)', 'Indian number grouping (12,34,567) with the rupee sign. Lakh/crore grouping needs positive numbers; negatives show in the normal bracket style.',
     {'NumberFormats': numlist(['[>=10000000]##\\,##\\,##\\,##0;[>=100000]##\\,##\\,##0;##,##0', '#,##0.0_);(#,##0.0);"–"_);@_)']),
      'CurrencyFormats': numlist(['[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"##,##0', '"₹"#,##0.00_);("₹"#,##0.00);"–"_);@_)']),
      'DateFormats': dates('dd-mm-yyyy', 'dd-mmm-yy', 'mmm-yy', 'yyyy'), **tags('₹', 'mn ₹', 'thd ₹', 'cr ₹')})
make('Private Equity', 'PE / deal-team look - blue hardcodes, charcoal and gold headers, multiples (x) and basis points everywhere.',
     {'OtherFormats': numlist(['0.0"x"_)', '0.00"x"_)', '0" bps"', '0.0%_)']),
      'HeaderStyles': ['1=Charcoal | #262626 | #FFFFFF', '2=Gold | #C9A227 | #000000', '3=Navy | #1F3864 | #FFFFFF', '4=Light Gray | #D9D9D9 | #000000'],
      'Headers': ['InsertFill=#262626', 'InsertFont=#FFFFFF', 'PromptDefault=2024A,2025E,2026E,2027E', 'VarianceLabels=Var $,Var %']})
make('Colorblind Safe', 'Okabe-Ito colors instead of red and green - blue hardcodes, black formulas, orange sheet links, pink file links. Readable with any color vision.',
     {'AutoColor': ['Hardcode=#0072B2', 'Formula=#000000', 'SameSheetLink=#000000', 'CrossSheetLink=#E69F00', 'ExternalLink=#CC79A7'],
      'ZeroCheck': ['Zero=#D5E8F4', 'NonZero=#FCE4B6'],
      'FontColors': ['1=Blue | #0072B2', '2=Black | #000000', '3=Orange | #E69F00', '4=Pink | #CC79A7', '5=Gray | #808080', '6=White | #FFFFFF'],
      'InputStyles': ['1=Input | #FFFFCC | #0072B2 | #000000', '2=Gray | #D9D9D9 | #0072B2 | #000000']})
make('Grayscale (Print)', 'Black and white printing - inputs bold-gray filled, no color anywhere, so a printout still shows what is a hardcode.',
     {'AutoColor': ['Hardcode=#000000', 'Formula=#404040', 'SameSheetLink=#404040', 'CrossSheetLink=#7F7F7F', 'ExternalLink=#A6A6A6'],
      'ZeroCheck': ['Zero=#F2F2F2', 'NonZero=#BFBFBF'],
      'Fills': ['1=No Fill | none', '2=Light Gray | #F2F2F2', '3=Gray | #D9D9D9', '4=Mid Gray | #BFBFBF', '5=Diagonal Stripe | stripe'],
      'FontColors': ['1=Black | #000000', '2=Dark Gray | #404040', '3=Gray | #808080', '4=White | #FFFFFF'],
      'InputStyles': ['1=Gray Input | #D9D9D9 | #000000 | #000000', '2=Light Gray Input | #F2F2F2 | #000000 | #000000'],
      'HeaderStyles': ['1=Black | #000000 | #FFFFFF', '2=Dark Gray | #595959 | #FFFFFF', '3=Light Gray | #D9D9D9 | #000000'],
      'Headers': ['InsertFill=#000000', 'InsertFont=#FFFFFF', 'PromptDefault=2024A,2025A,2026E', 'VarianceLabels=Var $,Var %'],
      'TabColors': ['1=No Color | none', '2=Dark Gray | #595959', '3=Mid Gray | #A6A6A6', '4=Black | #000000']})
