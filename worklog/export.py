"""Fill the CEO's template with a month of entries."""
from __future__ import annotations

import copy
import sys
import textwrap
from datetime import datetime, time
from decimal import Decimal
from pathlib import Path

import openpyxl

from . import core

STYLE_ROW = 8  # a filled row in the reference workbook; its look is copied to filled rows


def template_path() -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
    p = base / "worklog" / "assets" / "template.xlsx"
    return p if p.exists() else Path(__file__).resolve().parent / "assets" / "template.xlsx"


def _time(minutes):
    if minutes is None:
        return None
    h, m = divmod(int(minutes), 60)
    return time(h, m)


def _date(iso):
    return datetime.fromisoformat(iso) if iso else None


def row_height(activities: str):
    """Match the reference workbook: column J wraps at ~60 characters."""
    lines = max(1, len(textwrap.wrap(activities or "", 60)))
    if lines == 1:
        return None
    return {2: 30.75, 3: 45.75, 4: 61.5, 5: 76.5}.get(lines, round(lines * 15.3 / 0.75) * 0.75)


def rate_literal(rate) -> str:
    d = Decimal(str(rate)).normalize()
    return format(d, "f")


def build_workbook(entries: list[dict], settings: dict, month: str, emp_id: str | None = None):
    blocking = [w for w in core.month_warnings(entries, settings) if w["level"] == "block"]
    if blocking:
        raise ValueError(blocking[0]["text"])

    emp = core.employee(settings, emp_id)
    calc = core.compute_month(entries, settings, month)
    start, end = core.month_bounds(month)

    wb = openpyxl.load_workbook(template_path())
    ws = wb.active
    ref_styles = [copy.copy(ws.cell(STYLE_ROW, c)._style) for c in range(1, 19)]

    lay = core.layout(calc["row_count"])
    if lay["extra"]:
        _make_room(ws, lay, ref_styles)

    ws["A1"].value = settings["company"]
    ws["A2"].value = f"{emp['first']} {emp['last']} {core.month_title(month)} Worklog"
    ws["O1"].value = datetime(start.year, start.month, start.day)
    ws["O2"].value = datetime(end.year, end.month, end.day)
    ws["O3"].value = calc["days"]
    # Same Miles formula as the reference, with its range covering every data row.
    last = lay["last_data"]
    ws[f"F{lay['totals']}"].value = f"=SUM(H7:H{last})+SUM(P7:P{last})"
    ws[f"F{lay['dollars']}"].value = f"=ROUND(F{lay['totals']}*{rate_literal(settings['rate'])},2)"

    for r in calc["rows"]:
        e, row = r["entry"], r["sheet_row"]
        values = [
            _date(e["date"]), emp["short"], e["school"],
            _time(e["dep_time"]), e["dep_from"] or None, _time(e["arr_time"]), e["arr_where"] or None,
            e["miles_out"], _time(e["begin"]), e["activities"] or None, _time(e["end"]),
            _time(e["ret_dep"]), e["ret_from"] or None, _time(e["ret_arr"]), e["ret_where"] or None,
            e["miles_ret"],
        ]
        for c, v in enumerate(values, start=1):
            cell = ws.cell(row, c)
            cell._style = copy.copy(ref_styles[c - 1])
            cell.value = v
        for c in (17, 18):
            ws.cell(row, c)._style = copy.copy(ref_styles[c - 1])
        ws.cell(row, 17).value = f'=IF(P{row}="N/A","N/A",N{row}-L{row}+F{row}-D{row})'
        ws.cell(row, 18).value = f"=+K{row}-I{row}"
        ws.row_dimensions[row].height = row_height(e["activities"])

    wb.calculation.fullCalcOnLoad = True
    return wb


def _make_room(ws, lay: dict, ref_styles) -> None:
    """Insert rows above the totals block for months with more than 25 rows.

    The totals block (rows 32-36 in the reference) moves down with its styles,
    and its formulas are rewritten for the longer range."""
    n = lay["extra"]
    old_first = core.FIRST_ROW + core.SHEET_ROWS          # 32
    ws.move_range(f"A{old_first}:R{old_first + 4}", rows=n, cols=0)
    for r in range(old_first, old_first + n):
        for c in range(1, 19):
            ws.cell(r, c)._style = copy.copy(ref_styles[c - 1])
    t, g, a, last = lay["totals"], lay["grand"], lay["avg"], lay["last_data"]
    ws[f"Q{t}"].value = f"=SUM(Q7:Q{last})"
    ws[f"R{t}"].value = f"=SUM(R7:R{last})"
    ws[f"R{g}"].value = f"=+R{t}+Q{t}"
    ws[f"R{a}"].value = f"=+R{g}/O3"
    # Dollars (F{t+1}) is written by build_workbook with the current rate.


def export_month(entries, settings, month, folder: str | Path, emp_id=None) -> Path:
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / core.export_filename(settings, month, emp_id)
    wb = build_workbook(entries, settings, month, emp_id)
    try:
        wb.save(path)
    except PermissionError:
        raise ValueError(f"Couldn't save {path.name}. Close it in Excel and try again.") from None
    return path
