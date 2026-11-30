"""Build a structure-only skeleton of each model that has % change hits.

Same sheets / cells / hidden columns, but: numbers -> 1, labels -> "x" unless
they carry a year (kept, so year headers still work), same-row "=A-B" delta
formulas kept, other formulas -> =1, and every hand-written % cell is emptied.
No real numbers or names survive. Writes <folder>/skel/<file> and skel/targets.json.

    python -I skeleton.py <folder>
"""
import collections
import json
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).parent))
from scan_fast import hidden_cols  # noqa: E402

DELTA = re.compile(r"^=\(?\$?[A-Z]{1,3}\$?(\d+)-\$?[A-Z]{1,3}\$?(\d+)\)?$")
YEAR = re.compile(r"(?:FY|CY|')\s?\d{2}\b|\b(19|20)\d\d\b")


def main(folder):
    folder = Path(folder)
    out = folder / "skel"
    out.mkdir(exist_ok=True)
    hits = [h for h in json.loads((folder / "hits.json").read_text()) if h["kind"] == "pct"]
    targets = []
    by = collections.defaultdict(list)
    for h in hits:
        by[h["file"]].append(h)
    for fname, hs in by.items():
        src = openpyxl.load_workbook(folder / fname, read_only=True)
        hid = hidden_cols(folder / fname)
        dst = openpyxl.Workbook()
        dst.remove(dst.active)
        blank = {(h["sheet"], h["row"], h["col"]) for h in hs}
        for sheet in sorted({h["sheet"] for h in hs}):
            ws, nw = src[sheet], dst.create_sheet(sheet[:31])
            for r in ws.iter_rows():
                for c in r:
                    if getattr(c, "column", None) is None or c.value is None:
                        continue
                    if (sheet, c.row, c.column) in blank:
                        continue
                    v = c.value
                    if isinstance(v, str) and v.startswith("="):
                        s = v.replace(" ", "").replace("$", "")
                        m = DELTA.match(s)
                        nv = s if (m and m.group(1) == m.group(2) == str(c.row)) else "=1"
                    elif isinstance(v, str):
                        nv = v if YEAR.search(v) else "x"
                    elif isinstance(v, bool):
                        nv = 1
                    elif isinstance(v, (int, float)):
                        nv = v if (isinstance(v, int) or float(v).is_integer()) and 1990 <= v <= 2100 else 1
                    else:
                        nv = 1
                    nw.cell(c.row, c.column, nv)
            for col in hid.get(sheet, ()):
                nw.column_dimensions[get_column_letter(col)].hidden = True
        dst.save(out / fname)
        for h in hs:
            cur = h["col"] - h["cur_off"]
            targets.append({"file": fname, "sheet": h["sheet"][:31], "row": h["row"], "col": h["col"],
                            "cur": cur, "base": cur - h["prior_off"]})
        print("skeleton", fname, len(hs), "targets")
    (out / "targets.json").write_text(json.dumps(targets))


if __name__ == "__main__":
    main(sys.argv[1])
