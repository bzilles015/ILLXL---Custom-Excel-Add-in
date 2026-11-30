"""Find hand-written % change / growth formulas in real models (read-only copies)
and record which columns they reference and what lies between.

    python -I scan_pct.py <copies dir> > report.txt
"""
import collections
import json
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

REF = r"\$?([A-Z]{1,3})\$?(\d+)"
# (X-Y)/Y   (X-Y)/ABS(Y)   X/Y-1   (X/Y)-1    optionally inside IFERROR( ... , ...)
PCT = [
    re.compile(rf"^\(?{REF}-{REF}\)?/(?:ABS\()?{REF}\)?(?:-0)?$"),
    re.compile(rf"^\(?{REF}/{REF}\)?-1$"),
]
GROWTH = re.compile(rf"^{REF}\*\(1\+([^)]+)\)$")


def strip_wrappers(f):
    f = f.lstrip("=").replace(" ", "").upper()
    for fn in ("IFERROR(", "IFNA("):
        if f.startswith(fn) and f.endswith(")"):
            inner = f[len(fn):-1]
            depth = 0
            for i, ch in enumerate(inner):      # split off the fallback argument
                depth += ch == "("
                depth -= ch == ")"
                if ch == "," and depth == 0:
                    f = inner[:i]
                    break
    return f


def classify_between(ws, row, lo, hi, hidden):
    kinds = []
    for col in range(lo + 1, hi):
        cell = ws.cell(row, col)
        v = cell.value
        L = get_column_letter(col)
        if L in hidden:
            kinds.append("hidden")
        elif v is None:
            kinds.append("blank")
        elif isinstance(v, str) and v.startswith("="):
            kinds.append("subtotal" if re.match(r"^=SUM\(", v.upper()) else "formula")
        elif isinstance(v, str):
            kinds.append("text")
        else:
            kinds.append("number")
    return kinds


def header_above(ws, row, col):
    for r in range(row - 1, max(0, row - 40), -1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and not v.startswith("=") and v.strip():
            return v.strip()[:20]
        if isinstance(v, (int, float)) and 1990 <= v <= 2100:
            return str(int(v))
    return ""


def scan(path, out, limit=4000):
    try:
        wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    except Exception as e:                                  # noqa: BLE001
        print(f"  skip {path.name}: {e}", file=sys.stderr)
        return
    found = 0
    for ws in wb.worksheets:
        hidden = {k for k, d in ws.column_dimensions.items() if d.hidden}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                f = strip_wrappers(v)
                rec = None
                for rx in PCT:
                    m = rx.match(f)
                    if m:
                        g = m.groups()
                        cur, prior = g[0:2], g[2:4]
                        if cur[1] == prior[1] == str(c.row):
                            rec = ("pct", column_index_from_string(cur[0]), column_index_from_string(prior[0]))
                        break
                if not rec:
                    m = GROWTH.match(f)
                    if m and m.group(2) == str(c.row):
                        b = column_index_from_string(m.group(1))
                        rec = ("growth", b, b)
                if not rec:
                    continue
                kind, cur, prior = rec
                here = c.column
                left = [classify_between(ws, c.row, cur, here, hidden),
                        classify_between(ws, c.row, prior, cur, hidden)] if kind == "pct" else \
                       [classify_between(ws, c.row, cur, here, hidden), []]
                out.append({
                    "file": path.name, "sheet": ws.title, "cell": c.coordinate, "kind": kind,
                    "cur_offset": here - cur, "prior_offset": cur - prior,
                    "gap_cur": left[0], "gap_prior": left[1],
                    "hdr_here": header_above(ws, c.row, here), "hdr_cur": header_above(ws, c.row, cur),
                    "hdr_prior": header_above(ws, c.row, prior),
                })
                found += 1
                if found >= limit:
                    return


def main(folder):
    out = []
    for p in sorted(Path(folder).glob("*.xls*")):
        print(f"scanning {p.name}", file=sys.stderr)
        scan(p, out)
    Path(folder, "pct_hits.json").write_text(json.dumps(out, indent=1))
    by_file = collections.Counter(r["file"] for r in out)
    print("hits per file:", dict(by_file))
    for kind in ("pct", "growth"):
        rs = [r for r in out if r["kind"] == kind]
        print(f"\n== {kind}: {len(rs)} formulas")
        print("  (current offset, prior offset):", collections.Counter((r["cur_offset"], r["prior_offset"]) for r in rs).most_common(12))
        gaps = collections.Counter(tuple(r["gap_cur"]) + ("|",) + tuple(r["gap_prior"]) for r in rs)
        print("  what's skipped (cur gap | prior gap):")
        for g, n in gaps.most_common(15):
            print(f"    {n:5}  {' '.join(g)}")


if __name__ == "__main__":
    main(sys.argv[1])
