"""Read entries from an existing worklog .xlsx (same layout as the template)."""
from __future__ import annotations

from datetime import date, datetime, time

import openpyxl

from . import core


def _minutes(v):
    if isinstance(v, datetime):
        v = v.time()
    if isinstance(v, time):
        return core.round_quarter(v.hour * 60 + v.minute)
    if isinstance(v, (int, float)) and 0 <= v < 1:   # Excel time fraction
        return core.round_quarter(round(v * 1440))
    if isinstance(v, str) and v.strip():
        return core.parse_time(v)
    return None


def _iso(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return ""


def _text(v):
    return "" if v is None else str(v).strip()


def read_workbook(path: str, settings: dict) -> dict:
    """Returns {'month': 'YYYY-MM' or None, 'entries': [...]}."""
    ws = openpyxl.load_workbook(path, data_only=False).active
    start = ws["O1"].value
    month = start.strftime("%Y-%m") if isinstance(start, (datetime, date)) else None
    entries = []
    for r in range(core.FIRST_ROW, ws.max_row + 1):
        if _text(ws.cell(r, 5).value) == "Miles:":   # reached the totals block
            break
        vals = [ws.cell(r, c).value for c in range(1, 17)]
        if not any(v not in (None, "") for v in vals):
            continue
        e = core.blank_entry()
        e.update({
            "date": _iso(vals[0]), "school": _text(vals[2]),
            "dep_time": _minutes(vals[3]), "dep_from": _text(vals[4]),
            "arr_time": _minutes(vals[5]), "arr_where": _text(vals[6]),
            "miles_out": vals[7], "begin": _minutes(vals[8]), "activities": _text(vals[9]),
            "end": _minutes(vals[10]), "ret_dep": _minutes(vals[11]), "ret_from": _text(vals[12]),
            "ret_arr": _minutes(vals[13]), "ret_where": _text(vals[14]), "miles_ret": vals[15],
        })
        entries.append(core.normalize_entry(e, settings))
    return {"month": month, "entries": entries}
