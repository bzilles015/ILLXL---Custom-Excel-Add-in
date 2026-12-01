"""Workbook with tens of thousands of junk range names (the kind the Name
Manager can't handle) for the Clean Up Names speed test.

    python -I tests/make-names-book.py out.xlsx [broken] [plain] [hidden]

Sheet "Data": A1 = 5, B1 = =Keep1*2. Names: Keep1 (in use), then the junk.
"""
import sys

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

out = sys.argv[1]
broken, plain, hidden = (int(a) for a in (sys.argv[2:5] + ["20000", "8000", "2000"][len(sys.argv[2:5]):]))
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Data"
ws["A1"] = 5
ws["B1"] = "=Keep1*2"
dn = wb.defined_names
dn["Keep1"] = DefinedName("Keep1", attr_text="Data!$A$1")
for i in range(broken):
    dn[f"Old_Ref_{i}"] = DefinedName(f"Old_Ref_{i}", attr_text="#REF!")
for i in range(plain):
    dn[f"Spare_{i}"] = DefinedName(f"Spare_{i}", attr_text=f"Data!$C${i + 1}")
for i in range(hidden):
    dn[f"_junk{i}"] = DefinedName(f"_junk{i}", attr_text="Data!$D$1", hidden=True)
wb.save(out)
