"""Build assets/template.xlsx from the CEO-approved workbook.

Keeps every style, width, border, merge, print setting and formula. Clears the
entry values (A7:P31), the header values the export fills in (A2, O1:O3) and
the file's author metadata, so the template holds no personal data.

    python tools/make_template.py "path/to/approved worklog.xlsx"
"""
import sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent.parent
DEST = HERE / "worklog" / "assets" / "template.xlsx"


def main(src: str) -> None:
    wb = openpyxl.load_workbook(src)
    ws = wb.active
    for r in range(7, 32):
        for c in range(1, 17):          # A..P, keep Q/R formulas
            ws.cell(r, c).value = None
        ws.row_dimensions[r].height = None
    for ref in ("A2", "O1", "O2", "O3"):
        ws[ref].value = None
    p = wb.properties
    p.creator = p.lastModifiedBy = p.title = p.subject = p.description = p.keywords = None
    DEST.parent.mkdir(parents=True, exist_ok=True)
    wb.save(DEST)
    print("wrote", DEST)


if __name__ == "__main__":
    main(sys.argv[1])
