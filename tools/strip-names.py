"""Remove range names from a workbook at the XML level - for workbooks with so
many junk names that Excel takes minutes to delete them.

    python strip-names.py "C:\\path\\Model.xlsx" ["C:\\path\\Model - names to delete.txt"]

The list comes from ILLXL's Clean Up Names (one name per line: sheet <tab>
name, sheet empty for a workbook-level name). By default it is read from
"<book> - names to delete.txt" next to the workbook.

Writes "<book> - names cleaned.xlsx" (same type as the original) next to it.
The original is never changed. Only <definedName> entries on the list are
removed; every other byte of the package is copied as-is. .xlsx / .xlsm /
.xltx / .xltm / .xlam only (not .xlsb or .xls).
"""
import html
import re
import sys
import zipfile
from pathlib import Path

DEFINED = re.compile(rb"<definedName\b([^>]*)>(.*?)</definedName>|<definedName\b([^>]*)/>", re.S)
SHEET = re.compile(rb"<sheet\b[^>]*?\bname=\"([^\"]*)\"")
ATTR = re.compile(rb"\b(name|localSheetId)=\"([^\"]*)\"")


def workbook_part(z):
    rels = z.read("_rels/.rels").decode("utf-8")
    m = re.search(r'Type="[^"]*/officeDocument"[^>]*Target="/?([^"]+)"', rels) or \
        re.search(r'Target="/?([^"]+)"[^>]*Type="[^"]*/officeDocument"', rels)
    return m.group(1) if m else "xl/workbook.xml"


def load_list(path):
    want = set()
    for line in Path(path).read_text(encoding="utf-8-sig").splitlines():
        if not line.strip():
            continue
        sheet, _, name = line.partition("\t") if "\t" in line else ("", "", line)
        want.add((sheet.strip().lower(), name.strip().lower()))
    return want


def strip(xml, want):
    sheets = [html.unescape(s.decode("utf-8")) for s in SHEET.findall(xml)]
    removed = 0

    def keep_or_drop(m):
        nonlocal removed
        attrs = dict((k.decode(), html.unescape(v.decode("utf-8"))) for k, v in ATTR.findall(m.group(1) or m.group(3)))
        scope = ""
        if "localSheetId" in attrs:
            i = int(attrs["localSheetId"])
            scope = sheets[i] if i < len(sheets) else "?"
        if (scope.lower(), attrs.get("name", "").lower()) in want:
            removed += 1
            return b""
        return m.group(0)

    xml = DEFINED.sub(keep_or_drop, xml)
    xml = re.sub(rb"<definedNames>\s*</definedNames>|<definedNames/>", b"", xml)   # empty block isn't valid
    return xml, removed


def main(argv):
    if not argv:
        print(__doc__)
        return 2
    book = Path(argv[0])
    if book.suffix.lower() in (".xlsb", ".xls"):
        print(f"{book.suffix} isn't an XML workbook - save it as .xlsx/.xlsm first")
        return 1
    lst = Path(argv[1]) if len(argv) > 1 else book.with_name(book.stem + " - names to delete.txt")
    out = book.with_name(book.stem + " - names cleaned" + book.suffix)
    want = load_list(lst)

    with zipfile.ZipFile(book) as zin:
        part = workbook_part(zin)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info)
                if info.filename == part:
                    data, removed = strip(data, want)
                zout.writestr(info, data)

    print(f"Removed {removed:,} of {len(want):,} listed names")
    if removed < len(want):
        print(f"  ({len(want) - removed:,} on the list weren't in the file - already gone?)")
    print(f"Cleaned copy: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
