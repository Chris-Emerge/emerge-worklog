"""Run from the app folder:  python -m unittest discover -s tests -t . -v

All test data is anonymized (tests/fixture.py). The export is checked against
the bundled template. If the CEO-approved workbook is available locally, the
Reference tests also prove the template still matches it exactly; point the
REFERENCE env var at it, or keep it in the folder above the app as
"Work Log *.xlsx". It is never committed.
"""
import copy
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime, time
from pathlib import Path

import openpyxl

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))

from worklog import core, export  # noqa: E402
from worklog.api import Api  # noqa: E402
from worklog.storage import Store  # noqa: E402
from tests.fixture import MONTH, CONTINUE_REST, SETTINGS, HOME, LOC, acts  # noqa: E402

TEMPLATE = APP / "worklog" / "assets" / "template.xlsx"


def find_reference():
    if os.environ.get("REFERENCE"):
        return Path(os.environ["REFERENCE"])
    hits = sorted(APP.parent.glob("Work Log *.xlsx"))
    return hits[0] if hits else None


REFERENCE = find_reference()


def xml(style):
    from openpyxl.xml.functions import tostring
    return tostring(style.to_tree())


def new_api(tmp: Path) -> Api:
    store = Store(tmp / "data")
    store.settings = dict(copy.deepcopy(SETTINGS), export_dir=str(tmp / "out"))
    return Api(store)


def excel_text(path, cells):
    """Open a workbook in real Excel, recalculate, return the displayed text."""
    ps = f"""
$x = New-Object -ComObject Excel.Application; $x.DisplayAlerts = $false
try {{
  $wb = $x.Workbooks.Open('{path}'); $x.CalculateFull(); $ws = $wb.Worksheets.Item(1)
  ($({",".join(repr(c) for c in cells)}) | % {{ $ws.Range($_).Text.Trim() }}) -join '|'
  $wb.Close($false)
}} finally {{ $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }}
"""
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True,
                             text=True, timeout=180).stdout.strip().splitlines()
    except FileNotFoundError:
        return None
    return [" ".join(x.split()) for x in out[-1].split("|")] if out else None


def t(h, m):
    return time(h, m)


class Rules(unittest.TestCase):
    def test_quarter_rounding(self):
        self.assertEqual(core.parse_time("8:07 AM"), 8 * 60)
        self.assertEqual(core.parse_time("8:08 AM"), 8 * 60 + 15)
        self.assertEqual(core.parse_time("8:53 AM"), 9 * 60)
        self.assertEqual(core.parse_time("11:55 PM"), 0)  # wraps like a clock

    def test_parse_formats(self):
        self.assertEqual(core.parse_time("815"), 8 * 60 + 15)
        self.assertEqual(core.parse_time("815p"), 20 * 60 + 15)
        self.assertEqual(core.parse_time("12:45"), 12 * 60 + 45)
        self.assertEqual(core.parse_time("1:45"), 13 * 60 + 45)
        self.assertEqual(core.parse_time("17:30"), 17 * 60 + 30)
        self.assertEqual(core.parse_time("7:30", prev=16 * 60), 19 * 60 + 30)
        self.assertEqual(core.parse_time("6:30", prev=None), 6 * 60 + 30)
        with self.assertRaises(ValueError):
            core.parse_time("25:00")

    def test_miles_round_up(self):
        self.assertEqual(core.round_miles_up(4.1), 5)
        self.assertEqual(core.round_miles_up(4.0), 4)
        self.assertEqual(core.round_miles_up("126.2"), 127)

    def test_mileage_table_either_direction(self):
        self.assertEqual(core.lookup_miles(SETTINGS, LOC["school4"], LOC["school3"]), 4)
        self.assertEqual(core.lookup_miles(SETTINGS, HOME, LOC["school5"]), 112)
        self.assertIsNone(core.lookup_miles(SETTINGS, LOC["school3"], LOC["school1"]))

    def test_dollars_round_like_excel(self):
        self.assertEqual(core.money(774 * 0.76), 588.24)
        self.assertEqual(core.money(0.125), 0.13)

    def test_outside_month_warning(self):
        e = core.normalize_entry(dict(date="2026-11-23", school="school1"), SETTINGS)
        w = core.entry_warnings(e, SETTINGS, "2026-12", [e])
        self.assertTrue(any("outside December 2026" in x for x in w))

    def test_fresh_install_is_blank_and_needs_setup(self):
        s = copy.deepcopy(core.DEFAULT_SETTINGS)
        self.assertEqual(s["schools"], [])
        self.assertEqual(s["distances"], [])
        self.assertTrue(core.needs_setup(s))
        self.assertFalse(core.needs_setup(SETTINGS))

    def test_export_blocked_without_a_name(self):
        s = copy.deepcopy(core.DEFAULT_SETTINGS)
        w = core.month_warnings([], s)
        self.assertEqual([x["level"] for x in w], ["block"])
        self.assertEqual(core.month_warnings([], SETTINGS), [])

    def test_fresh_store_setup_flow(self):
        """A coworker's first run: blank app, add name + school, enter a day, export."""
        tmp = Path(tempfile.mkdtemp())
        try:
            store = Store(tmp / "data")
            store.settings = copy.deepcopy(core.DEFAULT_SETTINGS)
            store.settings["export_dir"] = str(tmp / "out")
            api = Api(store)
            self.assertTrue(api.bootstrap()["needs_setup"])
            self.assertIn("error", api.export("2026-12"))
            res = api.save_settings({**store.settings,
                                     "employees": [{"id": "employee", "first": "Pat", "last": "Doe", "short": "Pat"}],
                                     "schools": [{"name": "schoolA", "location": "schoolA_location"}]})
            self.assertNotIn("error", res)
            self.assertFalse(api.bootstrap()["needs_setup"])
            saved = api.save_entry(dict(date="2026-12-01", school="schoolA", dep_time="8:00 AM", dep_from="Home",
                                        arr_time="8:30 AM", miles_out=9.2, begin="8:30 AM", end="3:00 PM",
                                        ret_dep="3:00 PM", ret_arr="3:30 PM", ret_where="Home", miles_ret=9.2,
                                        activities="activity1"), "2026-12", True, True)
            self.assertNotIn("error", saved)
            self.assertEqual(core.lookup_miles(store.settings, "Home", "schoolA_location"), 10)  # saved, rounded up
            out = api.export("2026-12")
            self.assertNotIn("error", out)
            self.assertEqual(Path(out["path"]).name, "Work Log Pat Doe December 2026.xlsx")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_template_has_no_personal_data(self):
        wb = openpyxl.load_workbook(TEMPLATE)
        ws = wb.active
        for ref in ("A2", "O1", "O2", "O3"):
            self.assertIsNone(ws[ref].value, ref)
        self.assertTrue(all(ws.cell(r, c).value is None for r in range(7, 32) for c in range(1, 17)))
        self.assertIn(wb.properties.creator, (None, "openpyxl"))


class Acceptance(unittest.TestCase):
    """Enter a month through the app, including a two-school day, and export."""

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        cls.api = new_api(cls.tmp)
        nxt = None
        for item in MONTH:
            raw = dict(nxt, **CONTINUE_REST) if item == "CONTINUE" else item
            res = cls.api.save_entry(raw, "2026-12")
            assert "error" not in res, res
            nxt = res["next"]
        cls.view = cls.api.month_view("2026-12")
        res = cls.api.export("2026-12")
        assert "error" not in res, res
        cls.out = Path(res["path"])
        cls.tpl = openpyxl.load_workbook(TEMPLATE).active
        cls.got = openpyxl.load_workbook(cls.out).active

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_filename(self):
        self.assertEqual(self.out.name, "Work Log employee_first employee_last December 2026.xlsx")

    def test_multi_school_draft(self):
        e = self.view["rows"][2]["entry"]
        self.assertEqual((e["school"], e["dep_from"], e["dep_time"], e["arr_time"], e["miles_out"]),
                         ("school4", LOC["school3"], 12 * 60 + 45, 13 * 60 + 45, None))

    def test_no_warnings(self):
        problems = [(r["sheet_row"], r["warnings"]) for r in self.view["rows"] if r["warnings"]]
        self.assertEqual(problems, [])
        self.assertEqual(self.view["sheet_warnings"], [])

    def test_header(self):
        g = self.got
        self.assertEqual(g["A1"].value, "Emerge Consulting Group")
        self.assertEqual(g["A2"].value, "employee_first employee_last December 2026 Worklog")
        self.assertEqual(g["O1"].value, datetime(2026, 12, 1))
        self.assertEqual(g["O2"].value, datetime(2026, 12, 31))
        self.assertEqual(g["O3"].value, 6)            # 7 rows, but Dec 2 is one day
        self.assertEqual(g["F32"].value, "=SUM(H7:H31)+SUM(P7:P31)")
        self.assertEqual(g["F33"].value, "=ROUND(F32*0.76,2)")

    def test_data_rows(self):
        L3, L4 = LOC["school3"], LOC["school4"]
        want = [
            (datetime(2026, 12, 1), "school2", t(6, 30), HOME, t(9, 0), LOC["school2"], 127, t(9, 0), acts(12), t(16, 15), t(16, 15), LOC["school2"], t(19, 30), HOME, 127),
            (datetime(2026, 12, 2), "school3", t(7, 45), HOME, t(8, 0), L3, 2, t(9, 0), acts(12), t(12, 45), t(12, 45), L3, t(13, 45), L4, 4),
            (datetime(2026, 12, 2), "school4", t(12, 45), L3, t(13, 45), L4, None, t(13, 45), acts(7), t(17, 0), t(17, 0), L4, t(17, 15), HOME, 4),
            (datetime(2026, 12, 3), "school5", t(6, 30), HOME, t(9, 15), LOC["school5"], 112, t(9, 15), acts(8), t(15, 30), t(15, 30), LOC["school5"], t(18, 0), HOME, 112),
            (datetime(2026, 12, 4), "school4", t(8, 15), HOME, t(8, 30), L4, 4, t(8, 45), acts(14), t(17, 15), t(17, 15), L4, t(17, 30), HOME, 4),
            (datetime(2026, 12, 8), "school1", t(8, 15), HOME, t(8, 30), LOC["school1"], 6, t(8, 30), acts(20), t(16, 0), t(16, 0), LOC["school1"], t(16, 15), HOME, 6),
            (datetime(2026, 12, 9), "school2", t(6, 30), HOME, t(9, 0), LOC["school2"], 127, t(9, 0), acts(14), t(15, 30), t(15, 30), LOC["school2"], t(18, 0), HOME, 127),
        ]
        for i, w in enumerate(want):
            r = 7 + i
            got = [self.got.cell(r, c).value for c in range(1, 17)]
            self.assertEqual(got, [w[0], "employee_name", *w[1:]], f"row {r}")
            self.assertEqual(self.got.cell(r, 17).value, f'=IF(P{r}="N/A","N/A",N{r}-L{r}+F{r}-D{r})')
            self.assertEqual(self.got.cell(r, 18).value, f"=+K{r}-I{r}")
            self.assertEqual(self.got.row_dimensions[r].height, export.row_height(w[8]))

    def test_empty_rows_blank_with_formulas(self):
        for r in range(14, 32):
            self.assertTrue(all(self.got.cell(r, c).value is None for c in range(1, 17)), r)
            self.assertEqual(self.got.cell(r, 17).value, self.tpl.cell(r, 17).value)
            self.assertEqual(self.got.cell(r, 18).value, self.tpl.cell(r, 18).value)

    def test_labels_and_totals_unchanged(self):
        skip = {"A2", "O1", "O2", "O3", "F32", "F33"}
        for r in list(range(1, 7)) + list(range(32, 37)):
            for c in "ABCDEFGHIJKLMNOPQR":
                ref = f"{c}{r}"
                if ref not in skip:
                    self.assertEqual(self.got[ref].value, self.tpl[ref].value, ref)

    def test_every_cell_style_matches_template(self):
        """Filled rows look like the template's filled-row style (row 8);
        everything else is identical to the template."""
        for r in range(1, 41):
            tr = 8 if 7 <= r <= 13 else r
            for c in range(1, 19):
                a, b = self.tpl.cell(tr, c), self.got.cell(r, c)
                self.assertEqual(b.number_format, a.number_format, b.coordinate)
                self.assertEqual(xml(b.font), xml(a.font), b.coordinate)
                self.assertEqual(xml(b.border), xml(a.border), b.coordinate)
                self.assertEqual(xml(b.alignment), xml(a.alignment), b.coordinate)
                self.assertEqual(xml(b.fill), xml(a.fill), b.coordinate)

    def test_sheet_setup_matches_template(self):
        r, g = self.tpl, self.got
        self.assertEqual([str(x) for x in g.merged_cells.ranges], [str(x) for x in r.merged_cells.ranges])
        self.assertEqual(g.print_title_rows, r.print_title_rows)
        self.assertEqual(g.page_setup.orientation, r.page_setup.orientation)
        self.assertEqual(g.sheet_properties.pageSetUpPr.fitToPage, r.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(g.freeze_panes, r.freeze_panes)
        for col, d in r.column_dimensions.items():
            self.assertEqual(g.column_dimensions[col].width, d.width, col)

    def test_work_days_count_dates_not_rows(self):
        rows = self.view["rows"]
        self.assertEqual(len(rows), 7)
        self.assertEqual(len({r["entry"]["date"] for r in rows}), 6)
        self.assertEqual(self.view["totals"]["days"], 6)
        self.assertEqual(self.view["preview"][2][14], "6")       # O3 in the preview
        self.assertEqual(self.view["layout"]["last_data"], 31)   # sheet size still follows rows

    def test_app_totals(self):
        t_ = self.view["totals"]
        self.assertEqual((t_["miles"], t_["dollars"], t_["travel"], t_["work"], t_["grand"], t_["days"], t_["avg"]),
                         (762, 579.12, "19:30", "43:00", "62:30", 6, "10:25"))

    @unittest.skipUnless(sys.platform == "win32", "needs Excel")
    def test_excel_recalculates_same_totals(self):
        got = excel_text(self.out, ["O3", "F32", "F33", "Q32", "R32", "R34", "R36",
                                    "Q7", "R7", "Q8", "Q9", "R9", "Q20"])
        if not got:
            self.skipTest("Excel automation unavailable")
        self.assertEqual(got, ["6", "762", "$ 579.12", "19:30", "43:00", "62:30", "10:25",
                               "5:45", "7:15", "1:15", "1:15", "3:15", "0:00"])


class LongMonth(unittest.TestCase):
    """More than 25 rows: rows are inserted and the totals block moves down."""

    @classmethod
    def setUpClass(cls):
        cls.tmp = Path(tempfile.mkdtemp())
        cls.api = new_api(cls.tmp)
        for i in range(30):
            res = cls.api.save_entry(dict(
                date=f"2026-12-{1 + i % 28:02d}", school="school1", dep_time="8:00 AM", dep_from=HOME,
                arr_time="8:15 AM", miles_out=6, begin="8:15 AM", end="3:00 PM", ret_dep="3:00 PM",
                ret_arr="3:15 PM", ret_where=HOME, miles_ret=6, activities=acts(2)), "2026-12")
            assert "error" not in res, res
        cls.view = cls.api.month_view("2026-12")
        res = cls.api.export("2026-12")
        assert "error" not in res, res
        cls.out = Path(res["path"])
        cls.tpl = openpyxl.load_workbook(TEMPLATE).active
        cls.got = openpyxl.load_workbook(cls.out).active

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_no_cap_warning(self):
        self.assertEqual(self.view["sheet_warnings"], [])
        self.assertEqual(len(self.view["rows"]), 30)
        self.assertEqual(self.view["rows"][-1]["sheet_row"], 36)

    def test_totals_block_moved_with_formulas(self):
        g = self.got
        self.assertEqual(g["O3"].value, 28)           # 30 rows on 28 dates
        self.assertEqual(g["E37"].value, "Miles:")
        self.assertEqual(g["F37"].value, "=SUM(H7:H36)+SUM(P7:P36)")
        self.assertEqual(g["P37"].value, "TOTALS:")
        self.assertEqual(g["Q37"].value, "=SUM(Q7:Q36)")
        self.assertEqual(g["R37"].value, "=SUM(R7:R36)")
        self.assertEqual(g["E38"].value, "Dollars:")
        self.assertEqual(g["F38"].value, "=ROUND(F37*0.76,2)")
        self.assertEqual(g["Q39"].value, "GRAND TOTAL:")
        self.assertEqual(g["R39"].value, "=+R37+Q37")
        self.assertEqual(g["Q41"].value, "Average Hours/Day:")
        self.assertEqual(g["R41"].value, "=+R39/O3")
        self.assertEqual(g["Q36"].value, '=IF(P36="N/A","N/A",N36-L36+F36-D36)')
        self.assertEqual(g["A36"].value.day, 28)   # rows are in date order

    def test_styles_follow_the_template(self):
        for r in range(1, 42):
            tr = r if r <= 6 else (8 if r <= 36 else r - 5)
            for c in range(1, 19):
                a, b = self.tpl.cell(tr, c), self.got.cell(r, c)
                self.assertEqual(b.number_format, a.number_format, b.coordinate)
                self.assertEqual(xml(b.font), xml(a.font), b.coordinate)
                self.assertEqual(xml(b.border), xml(a.border), b.coordinate)
                self.assertEqual(xml(b.alignment), xml(a.alignment), b.coordinate)

    @unittest.skipUnless(sys.platform == "win32", "needs Excel")
    def test_excel_counts_every_row(self):
        got = excel_text(self.out, ["O3", "F37", "F38", "Q37", "R37", "R39", "R41"])
        if not got:
            self.skipTest("Excel automation unavailable")
        t_ = self.view["totals"]
        self.assertEqual(t_["miles"], 360)            # 30 rows x 12 miles, none dropped
        self.assertEqual(got, ["28", "360", f"$ {t_['dollars']:,.2f}", t_["travel"], t_["work"], t_["grand"], t_["avg"]])


@unittest.skipUnless(REFERENCE and REFERENCE.exists(), "CEO-approved workbook not available on this machine")
class Reference(unittest.TestCase):
    """The template must stay identical in look to the CEO-approved workbook."""

    @classmethod
    def setUpClass(cls):
        cls.ref = openpyxl.load_workbook(REFERENCE).active
        cls.tpl = openpyxl.load_workbook(TEMPLATE).active

    def test_template_styles_match_reference(self):
        for r in range(1, 41):
            for c in range(1, 19):
                a, b = self.ref.cell(r, c), self.tpl.cell(r, c)
                self.assertEqual(b.number_format, a.number_format, b.coordinate)
                self.assertEqual(xml(b.font), xml(a.font), b.coordinate)
                self.assertEqual(xml(b.border), xml(a.border), b.coordinate)
                self.assertEqual(xml(b.alignment), xml(a.alignment), b.coordinate)
                self.assertEqual(xml(b.fill), xml(a.fill), b.coordinate)

    def test_template_labels_and_formulas_match_reference(self):
        changed = {"A2", "O1", "O2", "O3"}
        for r in list(range(1, 7)) + list(range(32, 37)):
            for c in "ABCDEFGHIJKLMNOPQR":
                ref = f"{c}{r}"
                if ref not in changed:
                    self.assertEqual(self.tpl[ref].value, self.ref[ref].value, ref)
        for r in range(7, 32):
            self.assertEqual(self.tpl.cell(r, 17).value, self.ref.cell(r, 17).value)
            self.assertEqual(self.tpl.cell(r, 18).value, self.ref.cell(r, 18).value)

    def test_sheet_setup_matches_reference(self):
        r, g = self.ref, self.tpl
        self.assertEqual([str(x) for x in g.merged_cells.ranges], [str(x) for x in r.merged_cells.ranges])
        self.assertEqual(g.print_title_rows, r.print_title_rows)
        self.assertEqual(g.page_setup.orientation, r.page_setup.orientation)
        self.assertEqual(g.freeze_panes, r.freeze_panes)
        for col, d in r.column_dimensions.items():
            self.assertEqual(g.column_dimensions[col].width, d.width, col)

    def test_row_height_rule_matches_reference(self):
        for r in range(7, 15):
            self.assertEqual(export.row_height(self.ref.cell(r, 10).value), self.ref.row_dimensions[r].height, r)


if __name__ == "__main__":
    unittest.main()
