"""Pass 1: count % change / growth formulas per file from the raw sheet XML."""
import html
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from scan_pct import GROWTH, PCT, strip_wrappers  # noqa: E402

F = re.compile(rb"<f(?:\s[^>]*)?>([^<]*)</f>")


def count(path):
    n = 0
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                    for m in F.finditer(z.read(name)):
                        f = strip_wrappers(html.unescape(m.group(1).decode("utf-8", "replace")))
                        if any(rx.match(f) for rx in PCT) or GROWTH.match(f):
                            n += 1
    except Exception:  # noqa: BLE001
        return -1
    return n


if __name__ == "__main__":
    rows = [(count(p), p.name) for p in sorted(Path(sys.argv[1]).glob("*.xls*"))]
    for n, name in sorted(rows, reverse=True):
        if n > 0:
            print(f"{n:6}  {name}")
    print("files with hits:", sum(1 for n, _ in rows if n > 0), "of", len(rows))
