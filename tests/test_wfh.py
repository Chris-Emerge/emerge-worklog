"""Work-from-home rows. Run from the app folder:
    python -m unittest discover -s tests -t . -v

A work-from-home row is filled in like a trip: the school is who you worked
for, every place is home, the times are what you enter, and miles are blank.
"""
import copy
import shutil
import sys
import tempfile
import unittest
from datetime import time
from pathlib import Path

import openpyxl

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))

from worklog import core, importer  # noqa: E402
from worklog.api import Api  # noqa: E402
from worklog.storage import Store  # noqa: E402
from tests.fixture import SETTINGS, HOME, LOC  # noqa: E402

M = "2026-12"


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        store = Store(self.tmp / "data")
        store.settings = dict(copy.deepcopy(SETTINGS), export_dir=str(self.tmp / "out"))
        self.api = Api(store)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def save(self, raw):
        res = self.api.save_entry(raw, M)
        self.assertNotIn("error", res, res.get("error"))
        return res

    def problems(self):
        v = self.api.month_view(M)
        return [(r["sheet_row"], r["warnings"]) for r in v["rows"] if r["warnings"]] + v["sheet_warnings"]

    def export(self):
        return openpyxl.load_workbook(self.api.export(M)["path"]).active


class FullDay(Base):
    def setUp(self):
        super().setUp()
        self.res = self.save(dict(date="2026-12-10", school="school1", wfh=True, dep_from=HOME,
                                  dep_time="8:45 AM", arr_time="9:00 AM", begin="9:00 AM", end="5:00 PM",
                                  ret_dep="5:00 PM", ret_arr="5:00 PM", ret_where=HOME, activities="activity1"))

    def test_places_are_home_and_miles_blank(self):
        e = self.res["entry"]
        self.assertTrue(e["wfh"])
        self.assertEqual((e["dep_from"], e["arr_where"], e["ret_from"], e["ret_where"]), (HOME, HOME, HOME, HOME))
        self.assertEqual((e["miles_out"], e["miles_ret"]), (None, None))
        self.assertIsNone(self.res["next"])                       # going home ends the day

    def test_no_warnings_and_times_count(self):
        self.assertEqual(self.problems(), [])
        row = self.api.month_view(M)["rows"][0]
        self.assertEqual((row["travel"], row["work"]), ("0:15", "8:00"))   # whatever times you entered

    def test_sheet_row(self):
        ws = self.export()
        got = [ws.cell(7, c).value for c in range(1, 17)]
        self.assertEqual(got[1:], ["employee_name", "school1", time(8, 45), HOME, time(9, 0), HOME, None,
                                   time(9, 0), "activity1", time(17, 0), time(17, 0), HOME, time(17, 0), HOME, None])
        self.assertEqual(ws["Q7"].value, '=IF(P7="N/A","N/A",N7-L7+F7-D7)')
        self.assertEqual(ws["F32"].value, "=SUM(H7:H31)+SUM(P7:P31)")


class MixedDays(Base):
    def test_school_then_home(self):
        first = self.save(dict(date="2026-12-11", school="school3", dep_from=HOME, dep_time="7:45 AM",
                               arr_time="8:00 AM", miles_out=2, begin="8:00 AM", end="12:00 PM",
                               ret_dep="12:00 PM", ret_arr="12:15 PM", ret_where=HOME, miles_ret=2,
                               activities="activity1", next_wfh=True))
        nxt = first["next"]
        self.assertIsNotNone(nxt)
        self.assertEqual((nxt["school"], nxt["dep_from"], nxt["arr_where"], nxt["dep_time"], nxt["arr_time"],
                          nxt["miles_out"], nxt["wfh"]),
                         ("school3", LOC["school3"], HOME, 12 * 60, 12 * 60 + 15, None, True))
        raw = dict(nxt, activities="activity2", end="4:00 PM", ret_dep="4:00 PM", ret_arr="4:00 PM", ret_where=HOME)
        self.save(raw)
        self.assertEqual(self.problems(), [])
        v = self.api.month_view(M)
        self.assertEqual(v["totals"]["miles"], 4)                  # the drive home is counted once
        self.assertEqual([r["travel"] for r in v["rows"]], ["0:30", "0:15"])

    def test_home_then_school(self):
        first = self.save(dict(date="2026-12-12", school="school4", wfh=True, dep_from=HOME, dep_time="8:00 AM",
                               arr_time="8:00 AM", begin="8:00 AM", end="11:00 AM", ret_dep="11:00 AM",
                               ret_arr="11:15 AM", ret_where=LOC["school4"], miles_ret=4, activities="activity1"))
        nxt = first["next"]
        self.assertEqual((nxt["school"], nxt["dep_from"], nxt["arr_where"], nxt["miles_out"], nxt["wfh"]),
                         ("school4", HOME, LOC["school4"], None, False))
        self.save(dict(nxt, activities="activity2", end="3:00 PM", ret_dep="3:00 PM", ret_arr="3:15 PM",
                       ret_where=HOME, miles_ret=4))
        self.assertEqual(self.problems(), [])
        self.assertEqual(self.api.month_view(M)["totals"]["miles"], 8)

    def test_no_wfh_draft_when_not_asked(self):
        res = self.save(dict(date="2026-12-11", school="school3", dep_from=HOME, dep_time="7:45 AM",
                             arr_time="8:00 AM", miles_out=2, begin="8:00 AM", end="12:00 PM",
                             ret_dep="12:00 PM", ret_arr="12:15 PM", ret_where=HOME, miles_ret=2))
        self.assertIsNone(res["next"])


class ImportBack(Base):
    def test_exported_wfh_rows_import_cleanly(self):
        first = self.save(dict(date="2026-12-11", school="school3", dep_from=HOME, dep_time="7:45 AM",
                               arr_time="8:00 AM", miles_out=2, begin="8:00 AM", end="12:00 PM",
                               ret_dep="12:00 PM", ret_arr="12:15 PM", ret_where=HOME, miles_ret=2, next_wfh=True))
        self.save(dict(first["next"], end="4:00 PM", ret_dep="4:00 PM", ret_arr="4:00 PM", ret_where=HOME))
        path = self.api.export(M)["path"]
        p = self.api.preview_import_file(path, M)
        self.assertNotIn("error", p)
        self.assertEqual([i["text"] for i in p["issues"] if i["level"] in ("error", "warn")], [])
        flags = [e["wfh"] for e in self.api._pending_import["entries"]]
        self.assertEqual(flags, [False, True])

    def test_learning_settings_ignores_home(self):
        self.save(dict(date="2026-12-10", school="school1", wfh=True, dep_from=HOME, dep_time="9:00 AM",
                       arr_time="9:00 AM", begin="9:00 AM", end="5:00 PM", ret_dep="5:00 PM", ret_arr="5:00 PM",
                       ret_where=HOME))
        self.save(dict(date="2026-12-11", school="school2", wfh=True, dep_from=HOME, dep_time="9:00 AM",
                       arr_time="9:00 AM", begin="9:00 AM", end="5:00 PM", ret_dep="5:00 PM", ret_arr="5:00 PM",
                       ret_where=HOME))
        self.save(dict(date="2026-12-12", school="school1", dep_from=HOME, dep_time="8:15 AM", arr_time="8:30 AM",
                       miles_out=6, begin="8:30 AM", end="3:00 PM", ret_dep="3:00 PM", ret_arr="3:15 PM",
                       ret_where=HOME, miles_ret=6))
        path = self.api.export(M)["path"]
        blank = copy.deepcopy(core.DEFAULT_SETTINGS)
        sg = importer.read_workbook(path, blank, M)["suggestions"]
        self.assertEqual(sg["schools"], [{"name": "school1", "location": LOC["school1"]}])
        self.assertTrue(any("school2 only appears on work-from-home rows" in n for n in sg["notes"]))
        self.assertEqual(sg["home"]["to"], HOME)


if __name__ == "__main__":
    unittest.main()
