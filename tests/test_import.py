"""Import safety: bad cells, wrong files, duplicates, replace and undo.

Run from the app folder:  python -m unittest discover -s tests -t . -v
"""
import copy
import shutil
import sys
import tempfile
import unittest
from datetime import datetime, time
from pathlib import Path

import openpyxl

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))

from worklog import core, importer  # noqa: E402
from worklog.api import Api  # noqa: E402
from worklog.storage import Store  # noqa: E402
from tests.fixture import MONTH, CONTINUE_REST, SETTINGS  # noqa: E402
from tests.test_worklog import REFERENCE  # noqa: E402


def month_api(tmp: Path) -> Api:
    store = Store(tmp / "data")
    store.settings = dict(copy.deepcopy(SETTINGS), export_dir=str(tmp / "out"))
    api = Api(store)
    nxt = None
    for item in MONTH:
        raw = dict(nxt, **CONTINUE_REST) if item == "CONTINUE" else item
        res = api.save_entry(raw, "2026-12")
        assert "error" not in res, res
        nxt = res["next"]
    return api


def texts(preview, level=None):
    return [i["text"] for i in preview["issues"] if level is None or i["level"] == level]


class Base(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        cls.api = month_api(cls.tmp)
        cls.clean = Path(cls.api.export("2026-12")["path"])

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def variant(self, name, edit):
        wb = openpyxl.load_workbook(self.clean)
        edit(wb.active)
        p = self.tmp / f"{name}.xlsx"
        wb.save(p)
        return p

    def preview(self, path, api=None):
        res = (api or self.api).preview_import_file(str(path), "2026-12")
        self.assertNotIn("error", res, res.get("error"))
        return res


class RoundTrip(Base):
    def test_clean_export_imports_with_no_problems(self):
        p = self.preview(self.clean)
        self.assertEqual(len(p["rows"]), 7)
        self.assertEqual(texts(p, "error") + texts(p, "warn"), [])
        self.assertEqual(p["month"], "2026-12")
        self.assertEqual(p["duplicates"], 7)        # every row is already in the month
        fields = ("date", "school", "dep_time", "dep_from", "arr_time", "arr_where", "miles_out", "begin",
                  "activities", "end", "ret_dep", "ret_from", "ret_arr", "ret_where", "miles_ret")
        got = self.api._pending_import["entries"]
        want = core.sort_entries(self.api._store.month_entries("2026-12"))
        self.assertEqual([[e[f] for f in fields] for e in got], [[e[f] for f in fields] for e in want])


class BadCells(Base):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()

    def setUp(self):
        def edit(ws):
            ws["D7"] = "8:6O"                      # letter O instead of zero
            ws["P7"] = -5
            ws["C7"] = "SCHOOL2"                   # wrong capitals
            ws["H8"] = "abc"
            ws["C8"] = "Mystery Academy"
            ws["B9"] = "someone_else"
            ws["H10"] = "111.3"                    # text number with decimals
            ws["A11"] = "12/04/2026"               # date typed as text
            ws["H11"] = "=1+1"                     # formula, no saved result
            ws["A12"] = "soon"
            ws["Q12"] = 0.25                       # sheet says 6:00 travel; times say 0:30
            ws["K13"] = time(15, 37)
            for c in range(1, 19):                 # row 14 = copy of row 13
                ws.cell(14, c).value = ws.cell(13, c).value
            ws["Q14"] = ws["R14"] = None
            row15 = [datetime(2026, 11, 23), "employee_name", "school1", time(8, 15), "home_location", time(8, 30),
                     "school1_location", 6, time(9, 0), "activity1", time(14, 0), time(14, 0), "school1_location",
                     time(14, 15), "home_location", 6]
            for c, v in enumerate(row15, 1):
                ws.cell(15, c).value = v
            ws["J45"] = "a stray note below the totals"
        self.p = self.preview(self.variant("bad", edit))
        self.by_row = {e["_row"]: e for e in self.api._pending_import["entries"]}

    def has(self, level, *parts):
        hits = [t for t in texts(self.p, level) if all(x in t for x in parts)]
        self.assertTrue(hits, f"no {level} containing {parts}: {texts(self.p)}")

    def test_bad_cells_never_stop_the_import(self):
        self.assertEqual(sorted(self.by_row), list(range(7, 16)))   # stray note not imported

    def test_unreadable_values_are_left_blank_and_named(self):
        self.has("error", "Row 7, Time Departed (D7)", "\"8:6O\" isn't a time")
        self.assertFalse([t for t in texts(self.p, "warn") if t.startswith("Row 7: Missing")])  # not repeated
        self.assertIsNone(self.by_row[7]["dep_time"])
        self.has("error", "Row 7, Miles Traveled (return) (P7)", "negative")
        self.assertIsNone(self.by_row[7]["miles_ret"])
        self.has("error", "Row 8, Miles Traveled (H8)", "\"abc\" isn't a number of miles")
        self.has("error", "Row 11, Miles Traveled (H11)", "formula with no saved result")
        self.has("error", "Row 12, Date (A12)", "\"soon\" isn't a date")
        self.assertEqual(self.by_row[12]["date"], "")

    def test_automatic_fixes_are_reported(self):
        self.has("info", "Row 7, School (C7)", "changed to \"school2\"")
        self.assertEqual(self.by_row[7]["school"], "school2")
        self.has("info", "Row 10, Miles Traveled (H10)", "111.3 rounded up to 112")
        self.assertEqual(self.by_row[10]["miles_out"], 112)
        self.has("info", "Row 13, Ended Work (K13)", "3:37 PM rounded to 3:30 PM")
        self.assertEqual(self.by_row[11]["date"], "2026-12-04")      # text date understood

    def test_things_to_check(self):
        self.has("warn", "Row 8, School (C8)", "\"Mystery Academy\" isn't in your school list")
        self.has("warn", "Row 9 is for \"someone_else\"")
        self.has("warn", "Row 12: the sheet showed 6:00 travel hours (Q12)", "add up to 0:30")
        self.has("warn", "Row 14 looks the same as row 13")
        self.has("warn", "Row 15: Date 11/23/2026 is outside December 2026")

    def test_issue_counts_and_order(self):
        levels = [i["level"] for i in self.p["issues"]]
        self.assertEqual(levels, sorted(levels, key=["error", "warn", "info"].index))
        self.assertEqual(self.p["counts"]["error"], 5)


class WrongFiles(Base):
    def err(self, path):
        res = self.api.preview_import_file(str(path), "2026-12")
        self.assertIn("error", res)
        self.assertNotIn("Something unexpected", res["error"])
        return res["error"]

    def test_csv(self):
        p = self.tmp / "log.csv"; p.write_text("a,b\n")
        self.assertIn("is a CSV file", self.err(p))

    def test_old_xls(self):
        p = self.tmp / "log.xls"; p.write_bytes(b"\xd0\xcf\x11\xe0")
        self.assertIn("old .xls file", self.err(p))

    def test_not_excel(self):
        p = self.tmp / "notes.txt"; p.write_text("hi")
        self.assertIn("isn't an Excel workbook", self.err(p))

    def test_missing(self):
        self.assertIn("Couldn't find", self.err(self.tmp / "gone.xlsx"))

    def test_damaged_or_password_protected(self):
        p = self.tmp / "broken.xlsx"; p.write_bytes(b"\xd0\xcf\x11\xe0 not a zip")
        self.assertIn("password-protected or damaged", self.err(p))

    def test_some_other_spreadsheet(self):
        wb = openpyxl.Workbook(); wb.active["A1"] = "Budget"; wb.active["A6"] = "Item"
        p = self.tmp / "budget.xlsx"; wb.save(p)
        msg = self.err(p)
        self.assertIn("doesn't look like a worklog", msg)
        self.assertIn("Row 6 of \"Sheet\" has: Item", msg)

    def test_empty_worklog(self):
        p = self.tmp / "empty.xlsx"
        shutil.copy(APP / "worklog" / "assets" / "template.xlsx", p)
        self.assertIn("no filled rows", self.err(p))

    def test_worklog_on_second_sheet(self):
        wb = openpyxl.load_workbook(self.clean)
        wb.create_sheet("Notes", 0)
        p = self.tmp / "two-sheets.xlsx"; wb.save(p)
        self.assertEqual(self.preview(p)["sheet"], "Sheet1")

    def test_missing_totals_and_start_date(self):
        def edit(ws):
            ws["E32"] = ws["P32"] = ws["O1"] = None
        p = self.preview(self.variant("no-totals", edit))
        self.assertTrue(any("Couldn't find the totals block" in t for t in texts(p, "warn")))
        self.assertTrue(any("Start Date (O1) couldn't be read" in t for t in texts(p, "info")))
        self.assertEqual(p["month"], "2026-12")


class SaveAndUndo(Base):
    def test_add_skips_rows_already_there(self):
        api = month_api(self.tmp / "add")
        p = self.preview(self.clean, api)
        r = api.import_commit(p["token"], "add")
        self.assertEqual((r["added"], r["skipped"]), (0, 7))
        self.assertEqual(len(api._store.month_entries("2026-12")), 7)

    def test_replace_then_undo(self):
        api = month_api(self.tmp / "replace")
        before = copy.deepcopy(api._store.entries)
        p = self.preview(self.clean, api)
        r = api.import_commit(p["token"], "replace")
        self.assertEqual((r["added"], r["replaced"]), (7, 7))
        self.assertNotEqual({e["id"] for e in api._store.entries}, {e["id"] for e in before})
        self.assertTrue(list((api._store.root / "backups").glob("before-import-*.json")))
        self.assertEqual(api.import_undo(r["undo"]), {"ok": True})
        self.assertEqual(api._store.entries, before)
        self.assertEqual(Store(api._store.root).entries, before)   # saved to disk too
        self.assertIn("nothing to undo", api.import_undo(r["undo"])["error"])

    def test_stale_token(self):
        api = month_api(self.tmp / "stale")
        self.preview(self.clean, api)
        self.assertIn("no longer ready", api.import_commit("wrong", "add")["error"])

    def test_unexpected_errors_are_explained_and_logged(self):
        api = month_api(self.tmp / "boom")
        api._store.month_entries = lambda *a, **k: (_ for _ in ()).throw(RuntimeError("disk on fire"))
        msg = api.month_view("2026-12")["error"]
        self.assertIn("Something unexpected went wrong (RuntimeError: disk on fire)", msg)
        self.assertIn("error.log", msg)
        self.assertIn("disk on fire", (api._store.root / "error.log").read_text(encoding="utf-8"))


@unittest.skipUnless(REFERENCE and REFERENCE.exists(), "CEO-approved workbook not available on this machine")
class RealWorkbook(unittest.TestCase):
    def test_reference_imports_and_flags_the_november_row(self):
        settings = copy.deepcopy(SETTINGS)
        data = importer.read_workbook(REFERENCE, settings, "2026-12")
        self.assertEqual(len(data["entries"]), 8)
        self.assertEqual(data["month"], "2026-12")
        t = [i["text"] for i in data["issues"]]
        self.assertFalse([i for i in data["issues"] if i["level"] == "error"], t)
        self.assertTrue(any("Row 7: Date 11/23/2026 is outside December 2026" in x for x in t), t)
        # Excel saved the Total Hours results; they must agree with the times.
        self.assertFalse([x for x in t if "the sheet showed" in x], t)


if __name__ == "__main__":
    unittest.main()
