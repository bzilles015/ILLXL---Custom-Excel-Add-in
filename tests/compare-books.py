"""Compare two saved workbooks cell by cell, independently of Excel and ILLXL.

    python -I tests/compare-books.py a.xlsx b.xlsx

Compares, for every cell either sheet uses: value or formula, number format,
font (bold, italic, color, name, size), fill, the four borders and horizontal
alignment / indent. Prints a one-line verdict, then up to 50 differences.
Exit code 0 = identical, 1 = differences.
"""
import re
import sys

import openpyxl


def color(c):
    if c is None:
        return None
    return (c.type, c.rgb if c.type == "rgb" else c.theme if c.type == "theme" else c.indexed, c.tint)


# Reports stamp the time they were built ("built by ILLXL 12/7/2026 9:02"); the two
# builds run minutes apart, so the time is masked - everything else must match.
STAMP = re.compile(r"built by ILLXL \d{1,2}/\d{1,2}/\d{4} \d{1,2}:\d{2}")


def value(c):
    return STAMP.sub("built by ILLXL <time>", c.value) if isinstance(c.value, str) else c.value


def cell_key(c):
    f, b, a = c.font, c.border, c.alignment
    return {
        "value": value(c),
        "format": c.number_format,
        "font": (f.b, f.i, color(f.color), f.name, f.sz),
        "fill": (c.fill.fill_type, color(c.fill.fgColor)),
        "border": tuple((s.style, color(s.color)) for s in (b.left, b.right, b.top, b.bottom)),
        "align": (a.horizontal, a.indent),
    }


def compare(pa, pb):
    wa, wb = openpyxl.load_workbook(pa), openpyxl.load_workbook(pb)
    diffs, cells = [], 0
    if wa.sheetnames != wb.sheetnames:
        diffs.append(f"sheet lists differ: {wa.sheetnames} vs {wb.sheetnames}")
    for name in wa.sheetnames:
        if name not in wb.sheetnames:
            continue
        sa, sb = wa[name], wb[name]
        label = sa["J1"].value or name
        if sa.sheet_properties.tabColor != sb.sheet_properties.tabColor:
            diffs.append(f"{label}: tab color {sa.sheet_properties.tabColor} vs {sb.sheet_properties.tabColor}")
        rows = max(sa.max_row, sb.max_row)
        cols = max(sa.max_column, sb.max_column)
        for r in range(1, rows + 1):
            for col in range(1, cols + 1):
                ka, kb = cell_key(sa.cell(r, col)), cell_key(sb.cell(r, col))
                cells += 1
                for k in ka:
                    if ka[k] != kb[k]:
                        diffs.append(f"{label} {sa.cell(r, col).coordinate} {k}: {ka[k]!r} vs {kb[k]!r}")
    return cells, diffs


def main(a, b):
    cells, diffs = compare(a, b)
    print(f"{cells} cells compared, {len(diffs)} differences")
    for d in diffs[:50]:
        print(d)
    return 1 if diffs else 0


if __name__ == "__main__":
    sys.exit(main(*sys.argv[1:3]))
