"""Pass 2, streaming: for each % change / growth formula, which columns does it
use, and what sits in the columns it skips? Also: did the default ILLXL rule
(current = 1 left, prior = 2 left) match, and does the proposed rule match?

    python -I scan_fast.py <folder>
"""
import collections
import json
import re
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string

sys.path.insert(0, str(Path(__file__).parent))
from scan_pct import GROWTH, PCT, strip_wrappers  # noqa: E402

COLS = re.compile(rb'<col [^>]*min="(\d+)"[^>]*max="(\d+)"[^>]*hidden="1"')
YEAR = re.compile(r"(?:FY)?'?(20\d\d|\d\d)\b")


def hidden_cols(path):
    """sheet xml name -> set of hidden column numbers"""
    out = {}
    with zipfile.ZipFile(path) as z:
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        book = z.read("xl/workbook.xml").decode()
        rid_target = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels))
        rid_target.update({a: b for b, a in re.findall(r'Target="([^"]+)"[^>]*Id="(rId\d+)"', rels)})
        for name, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', book):
            target = rid_target.get(rid, "")
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            try:
                xml = z.read(target)
            except KeyError:
                continue
            s = set()
            for a, b in COLS.findall(xml):
                s.update(range(int(a), int(b) + 1))
            out[name] = s
    return out


def kind_of(v, col, hidden):
    if col in hidden:
        return "hidden"
    if v is None or (isinstance(v, str) and not v.strip()):
        return "blank"
    if isinstance(v, str) and v.startswith("="):
        u = v.upper()
        if u.startswith("=SUM("):
            return "sum"
        return "formula"
    if isinstance(v, str):
        return "text"
    return "number"


def numberish(k):
    return k in ("number", "formula", "sum")


def proposed(row, here, hidden):
    """nearest number-ish column left of 'here', skipping blank/text/hidden; then the next one"""
    picks = []
    col = here - 1
    while col >= 1 and len(picks) < 2:
        v = row.get(col)
        if numberish(kind_of(v, col, hidden)):
            picks.append(col)
        col -= 1
    return picks


def proposed_cols(here, hidden, data_col, min_n=3):
    picks, col = [], here - 1
    while col >= 1 and len(picks) < 2:
        if col not in hidden and data_col[col] >= min_n:
            picks.append(col)
        col -= 1
    return picks


def scan(path, hits):
    try:
        hid = hidden_cols(path)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    except Exception as e:  # noqa: BLE001
        print("skip", path.name, e, file=sys.stderr)
        return
    for ws in wb.worksheets:
        hidden = hid.get(ws.title, set())
        try:
            sheet = []
            for r in ws.iter_rows():
                cells = [c for c in r if getattr(c, "column", None) is not None]
                if cells:
                    sheet.append((cells[0].row, {c.column: c.value for c in cells if c.value is not None}))
            data_col = collections.Counter()
            for _, row in sheet:
                for c, v in row.items():
                    if numberish(kind_of(v, c, set())):
                        data_col[c] += 1
            for rown_i, row in sheet:
                for col, v in row.items():
                    if not (isinstance(v, str) and v.startswith("=")):
                        continue
                    f = strip_wrappers(v)
                    rec = None
                    for rx in PCT:
                        m = rx.match(f)
                        if m:
                            g = m.groups()
                            rown = str(rown_i)
                            if g[1] == g[3] == rown:
                                rec = ("pct", column_index_from_string(g[0]), column_index_from_string(g[2]))
                            break
                    if not rec:
                        m = GROWTH.match(f)
                        if m and m.group(2) == str(rown_i):
                            b = column_index_from_string(m.group(1))
                            rec = ("growth", b, None)
                    if not rec:
                        continue
                    kind, cur, prior = rec
                    gap = [kind_of(row.get(c), c, hidden) for c in range(cur + 1, col)]
                    gap2 = [kind_of(row.get(c), c, hidden) for c in range(prior + 1, cur)] if prior else []
                    p = proposed(row, col, hidden)
                    pc = proposed_cols(col, hidden, data_col)
                    hits.append({
                        "file": path.name, "sheet": ws.title, "row": rown_i, "col": col, "kind": kind,
                        "cur_off": col - cur, "prior_off": (cur - prior) if prior else None,
                        "gap": gap, "gap2": gap2,
                        "old_rule": (cur == col - 1) and (prior is None or prior == col - 2),
                        "new_rule": (len(p) >= 1 and p[0] == cur) and (prior is None or (len(p) == 2 and p[1] == prior)),
                        "col_rule": (len(pc) >= 1 and pc[0] == cur) and (prior is None or (len(pc) == 2 and pc[1] == prior)),
                    })
        except Exception as e:  # noqa: BLE001
            print("sheet fail", path.name, ws.title, e, file=sys.stderr)


def main(folder):
    hits = []
    for p in sorted(Path(folder).glob("*.xls*")):
        print("scanning", p.name, file=sys.stderr, flush=True)
        scan(p, hits)
    Path(folder, "hits.json").write_text(json.dumps(hits))
    for kind in ("pct", "growth"):
        hs = [h for h in hits if h["kind"] == kind]
        if not hs:
            continue
        print(f"\n===== {kind}: {len(hs)} formulas in {len({h['file'] for h in hs})} files")
        print(f"old rule (1 left / 2 left) matches: {sum(h['old_rule'] for h in hs)}")
        print(f"cell rule (skip blank/text cells in the row) matches: {sum(h['new_rule'] for h in hs)}")
        print(f"column rule (skip hidden + mostly-empty columns) matches: {sum(h['col_rule'] for h in hs)}")
        print("offsets (current, prior):", collections.Counter((h["cur_off"], h["prior_off"]) for h in hs).most_common(10))
        print("skipped between formula and current | between current and prior:")
        for g, n in collections.Counter((tuple(h["gap"]), tuple(h["gap2"])) for h in hs).most_common(14):
            print(f"  {n:6}  {' '.join(g[0]) or '-'}  |  {' '.join(g[1]) or '-'}")
        miss = [h for h in hs if not h["new_rule"]]
        print("new-rule misses by file:", collections.Counter(h["file"][:40] for h in miss).most_common(8))
        print("per file old/new/total:")
        for f in sorted({h["file"] for h in hs}):
            fh = [h for h in hs if h["file"] == f]
            print(f"  {f[:60]:60} old {sum(h['old_rule'] for h in fh):5} cell {sum(h['new_rule'] for h in fh):5} col {sum(h['col_rule'] for h in fh):5} of {len(fh):5}")


if __name__ == "__main__":
    main(sys.argv[1])
