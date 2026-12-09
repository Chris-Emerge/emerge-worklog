"""Read entries from an existing worklog .xlsx, checking every cell.

read_workbook() raises ValueError (with a plain-English message) only when the
file itself can't be used. Problems with individual cells never stop the
import: each becomes an issue naming the row and cell, and the value is left
blank so it can be fixed in the app afterwards.

Issue levels:
  error  a value couldn't be read and was left blank (or a row was skipped)
  warn   imported, but worth checking (unknown school, hours mismatch, ...)
  info   fixed automatically (rounded a time, matched a school's spelling)
"""
from __future__ import annotations

import math
import re
import zipfile
from collections import Counter
from datetime import date, datetime, time, timedelta
from pathlib import Path

import openpyxl
from openpyxl.utils.exceptions import InvalidFileException

from . import core

HEADERS = ["Date", "Personel", "School", "Departed", "From", "Arrived", "Where", "Traveled",
           "Work", "Activities", "Work", "(return)", "From", "(return)", "Where", "Traveled",
           "Travel", "Work"]

# field -> (column, label used in messages)
COLS = {
    "date": ("A", "Date"), "personel": ("B", "Personel"), "school": ("C", "School"),
    "dep_time": ("D", "Time Departed"), "dep_from": ("E", "Departed From"),
    "arr_time": ("F", "Time Arrived"), "arr_where": ("G", "Arrived Where"),
    "miles_out": ("H", "Miles Traveled"), "begin": ("I", "Began Work"),
    "activities": ("J", "Activities"), "end": ("K", "Ended Work"),
    "ret_dep": ("L", "Departed (return)"), "ret_from": ("M", "Departed From (return)"),
    "ret_arr": ("N", "Arrived (return)"), "ret_where": ("O", "Arrived Where (return)"),
    "miles_ret": ("P", "Miles Traveled (return)"),
}
TIME_ORDER = ["dep_time", "arr_time", "begin", "end", "ret_dep", "ret_arr"]
DATE_FORMATS = ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m-%d-%Y", "%m-%d-%y", "%B %d, %Y", "%b %d, %Y")
EXCEL_EPOCH = datetime(1899, 12, 30)


def entry_key(e: dict) -> tuple:
    """Rows with the same date, school and times are treated as the same row."""
    return (e.get("date"), e.get("school"), e.get("dep_time"), e.get("begin"), e.get("end"))


# ----------------------------------------------------------- cell readers --

def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def _norm(v) -> str:
    return "" if v is None else " ".join(str(v).split()).lower()


def _text(v) -> str:
    return "" if v is None else " ".join(str(v).split())


def _show(v) -> str:
    """A cell value as the user would recognise it, shortened for messages."""
    if isinstance(v, datetime):
        s = v.strftime("%m/%d/%Y %I:%M %p")
    elif isinstance(v, (date, time)):
        s = v.isoformat()
    else:
        s = str(v)
    s = " ".join(s.split())
    return s if len(s) <= 40 else s[:37] + "..."


def _to_date(v):
    """-> (iso or '', ok)"""
    if _blank(v):
        return "", True
    if isinstance(v, datetime):
        return v.date().isoformat(), True
    if isinstance(v, date):
        return v.isoformat(), True
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 20000 <= v <= 80000:
        return (EXCEL_EPOCH + timedelta(days=int(v))).date().isoformat(), True
    if isinstance(v, str):
        s = v.strip()
        for f in DATE_FORMATS:
            try:
                return datetime.strptime(s, f).date().isoformat(), True
            except ValueError:
                pass
    return "", False


def _to_minutes(v, prev):
    """-> (minutes or None, raw minutes or None, error message or None)"""
    if _blank(v) or _norm(v) == "n/a":
        return None, None, None
    raw = None
    if isinstance(v, datetime):
        v = v.time()
    if isinstance(v, time):
        raw = v.hour * 60 + v.minute + (1 if v.second >= 30 else 0)
    elif isinstance(v, timedelta):
        raw = round(v.total_seconds() / 60)
    elif isinstance(v, (int, float)) and not isinstance(v, bool):
        if 0 <= v < 1:
            raw = round(v * 1440)
        else:
            return None, None, f"\"{_show(v)}\" isn't a time"
    elif isinstance(v, str):
        try:
            raw = core.parse_time(v, prev, rounded=False)
        except ValueError:
            return None, None, f"\"{_show(v)}\" isn't a time"
    else:
        return None, None, f"\"{_show(v)}\" isn't a time"
    raw %= 24 * 60
    return core.round_quarter(raw), raw, None


def _to_miles(v):
    """-> (value, level, message)"""
    if _blank(v):
        return None, None, None
    if _norm(v) == "n/a":
        return core.NA, None, None
    if isinstance(v, bool):
        return None, "error", f"\"{_show(v)}\" isn't a number of miles. Left blank."
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = re.sub(r"(?i)\s*(miles?|mi)\.?\s*$", "", str(v).strip()).replace(",", "")
        try:
            f = float(s)
        except ValueError:
            return None, "error", f"\"{_show(v)}\" isn't a number of miles. Left blank."
    if math.isnan(f) or math.isinf(f):
        return None, "error", f"\"{_show(v)}\" isn't a number of miles. Left blank."
    if f < 0:
        return None, "error", f"{_show(v)} is negative. Left blank."
    up = core.round_miles_up(f)
    if up != f:
        return up, "info", f"{f:g} rounded up to {up}."
    return up, None, None


def _duration(v):
    """Minutes from a cached Total Hours value, or None if there isn't one."""
    if v is None or isinstance(v, (str, bool)):
        return None
    if isinstance(v, timedelta):
        return round(v.total_seconds() / 60)
    if isinstance(v, datetime):
        return round((v - EXCEL_EPOCH).total_seconds() / 60)
    if isinstance(v, time):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)):
        return round(v * 1440)
    return None


# --------------------------------------------------------------- the file --

def open_workbook(path):
    """Open the file twice: values (cached formula results) and formulas."""
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".xls":
        raise ValueError(f"\"{p.name}\" is an old .xls file. Open it in Excel, choose File > Save As > "
                         "Excel Workbook (.xlsx), then import the new file.")
    if ext == ".csv":
        raise ValueError(f"\"{p.name}\" is a CSV file, which doesn't keep the sheet's layout. Import the "
                         ".xlsx worklog instead (in Excel Online: File > Create a Copy > Download a Copy).")
    if ext not in (".xlsx", ".xlsm"):
        raise ValueError(f"\"{p.name}\" isn't an Excel workbook. Choose the worklog's .xlsx file.")
    if not p.exists():
        raise ValueError(f"Couldn't find \"{p.name}\". It may have been moved or deleted.")
    try:
        return openpyxl.load_workbook(p, data_only=True), openpyxl.load_workbook(p, data_only=False)
    except PermissionError:
        raise ValueError(f"Couldn't open \"{p.name}\". Close it in Excel or any other program that has it "
                         "open, then try again.") from None
    except (zipfile.BadZipFile, InvalidFileException, KeyError, OSError, ValueError):
        raise ValueError(f"\"{p.name}\" couldn't be read. It may be password-protected or damaged. Open it "
                         "in Excel, remove any password, save it as .xlsx and try again.") from None


def _header_score(ws) -> int:
    return sum(_norm(ws.cell(6, c).value) == _norm(h) for c, h in enumerate(HEADERS, 1))


def find_sheet(wb) -> str:
    """The first sheet whose row 6 has the worklog's column headings."""
    best = max(wb.worksheets, key=_header_score)
    if _header_score(best) >= 15:
        return best.title
    ws = wb.worksheets[0]
    found = [_text(ws.cell(6, c).value) for c in range(1, 19) if not _blank(ws.cell(6, c).value)]
    seen = f"Row 6 of \"{ws.title}\" has: {', '.join(found[:6])}." if found else f"Row 6 of \"{ws.title}\" is empty."
    raise ValueError("This doesn't look like a worklog. Row 6 should have the column headings Date, "
                     f"Personel, School, Departed, From, and so on. {seen}")


def read_workbook(path, settings: dict, fallback_month: str | None = None) -> dict:
    vals_wb, forms_wb = open_workbook(path)
    title = find_sheet(vals_wb)
    ws, wf = vals_wb[title], forms_wb[title]
    issues: list[dict] = []

    def add(level, text, row=None, cell=None):
        issues.append({"level": level, "row": row, "cell": cell, "text": text})

    # ---- find the data rows (stop at the totals block)
    raw_rows, found_totals = [], False
    for r in range(core.FIRST_ROW, ws.max_row + 1):
        if _norm(ws[f"E{r}"].value) == "miles:" or _norm(ws[f"P{r}"].value) == "totals:":
            found_totals = True
            break
        cells = {f: ws[f"{col}{r}"].value for f, (col, _) in COLS.items()}
        if not all(_blank(v) for v in cells.values()):
            raw_rows.append((r, cells))
    if not found_totals:
        add("warn", "Couldn't find the totals block (the \"Miles:\" label in column E), so every row to the "
                    "bottom of the sheet was read. Check for stray rows below your entries.")
    if not raw_rows:
        raise ValueError(f"\"{Path(path).name}\" has no filled rows to import. Entries start on row 7.")

    emp = core.employee(settings)
    me = (emp.get("short") or "").strip()
    schools = [s["name"] for s in settings["schools"]]
    school_by_lower = {n.lower(): n for n in schools}

    entries = []
    for r, cells in raw_rows:
        def where(f):
            col, label = COLS[f]
            return f"Row {r}, {label} ({col}{r})"

        def cell(f):
            return f"{COLS[f][0]}{r}"

        for f, (col, _) in COLS.items():
            fv = wf[f"{col}{r}"].value
            if cells[f] is None and isinstance(fv, str) and fv.startswith("="):
                add("error", f"{where(f)} has a formula with no saved result, so it was left blank. Open the "
                             "file in Excel, save it, then import it again.", r, cell(f))

        e = core.blank_entry()

        iso, ok = _to_date(cells["date"])
        if not ok:
            add("error", f"{where('date')}: \"{_show(cells['date'])}\" isn't a date. Left blank, so set it "
                         "after importing.", r, cell("date"))
        elif not iso:
            add("error", f"Row {r} has no date (A{r}). Set it after importing.", r, cell("date"))
        e["date"] = iso

        person = _text(cells["personel"])
        if person and me and person.lower() != me.lower():
            add("warn", f"Row {r} is for \"{person}\" (B{r}), not {me}. It will be imported as yours.", r, cell("personel"))

        school = _text(cells["school"])
        if school and school not in schools:
            if school.lower() in school_by_lower:
                fixed = school_by_lower[school.lower()]
                add("info", f"{where('school')}: \"{school}\" changed to \"{fixed}\" to match your school "
                            "list exactly.", r, cell("school"))
                school = fixed
            else:
                add("warn", f"{where('school')}: \"{school}\" isn't in your school list. Payroll needs the exact "
                            "name, so add it in Settings or fix this row after importing.", r, cell("school"))
        e["school"] = school

        for f in ("dep_from", "arr_where", "ret_from", "ret_where"):
            e[f] = _text(cells[f])
        e["activities"] = "" if cells["activities"] is None else str(cells["activities"]).strip()

        for f in ("miles_out", "miles_ret"):
            v, level, msg = _to_miles(cells[f])
            if msg:
                add(level, f"{where(f)}: {msg}", r, cell(f))
            e[f] = v

        prev = None
        unreadable = set()   # labels already reported as errors, so "Missing:" doesn't repeat them
        for f in TIME_ORDER:
            m, raw, msg = _to_minutes(cells[f], prev)
            if msg:
                unreadable.add(core.FIELD_LABELS[f])
                add("error", f"{where(f)}: {msg}. Left blank, so set it after importing.", r, cell(f))
            elif raw is not None and raw != m:
                add("info", f"{where(f)}: {core.fmt_time(raw)} rounded to {core.fmt_time(m)}.", r, cell(f))
            e[f] = m
            if m is not None:
                prev = m

        try:
            e = core.normalize_entry(e, settings)
        except ValueError as ex:
            add("error", f"Row {r} was skipped: {ex}", r)
            continue

        for col, calc, label in (("Q", core.row_travel(e), "travel"), ("R", core.row_work(e), "work")):
            shown = _duration(ws[f"{col}{r}"].value)
            if shown is not None and calc != core.NA and shown != calc:
                add("warn", f"Row {r}: the sheet showed {core.fmt_hours(shown)} {label} hours ({col}{r}), but the "
                            f"times add up to {core.fmt_hours(calc)}. The app uses the times, so check them.",
                    r, f"{col}{r}")
        e["_row"] = r
        e["_unreadable"] = unreadable
        entries.append(e)

    # ---- which month
    month = None
    o1 = ws["O1"].value
    o1_iso, _ = _to_date(o1)
    if o1_iso:
        month = o1_iso[:7]
    else:
        dated = [e["date"][:7] for e in entries if e["date"]]
        if dated:
            month = Counter(dated).most_common(1)[0][0]
            add("info", f"The Start Date (O1) couldn't be read, so these rows go into "
                        f"{core.month_title(month)}, based on their dates.")
        else:
            month = fallback_month or date.today().strftime("%Y-%m")
            add("warn", f"Neither the Start Date (O1) nor the rows have readable dates, so these rows go into "
                        f"{core.month_title(month)}.")

    # ---- row-level checks the month log would show anyway
    for e in entries:
        for w in core.entry_warnings(e, settings, month, entries):
            if w.startswith("School '") or w == "No date.":
                continue  # already reported above
            if w.startswith("Missing: "):
                left = [x for x in w[len("Missing: "):].rstrip(".").split(", ") if x not in e["_unreadable"]]
                if not left:
                    continue
                w = "Missing: " + ", ".join(left) + "."
            add("warn", f"Row {e['_row']}: {w}", e["_row"])
    for e in entries:
        e.pop("_unreadable", None)

    seen = {}
    for e in entries:
        k = entry_key(e)
        if k in seen:
            add("warn", f"Row {e['_row']} looks the same as row {seen[k]} (same date, school and times).", e["_row"])
        else:
            seen[k] = e["_row"]

    order = {"error": 0, "warn": 1, "info": 2}
    issues.sort(key=lambda i: (order[i["level"]], i["row"] or 0))
    return {"file": Path(path).name, "sheet": title, "month": month, "entries": entries, "issues": issues}
