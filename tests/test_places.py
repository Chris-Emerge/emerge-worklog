"""A row with a blank place column (e.g. Arrived Where on the return) is flagged.
Run from the app folder:  python -m unittest discover -s tests -t . -v
"""
import copy
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from worklog import core  # noqa: E402
from tests.fixture import SETTINGS, HOME  # noqa: E402

BASE = dict(date="2026-12-01", school="school2", dep_from=HOME, dep_time="6:00 AM", arr_time="9:15 AM",
            miles_out=127, begin="9:15 AM", end="4:30 PM", ret_dep="4:30 PM", ret_arr="8:00 PM",
            ret_where=HOME, miles_ret=127)


def warnings(**change):
    e = core.normalize_entry(dict(BASE, **change), SETTINGS)
    return core.entry_warnings(e, SETTINGS, "2026-12", [e])


class Places(unittest.TestCase):
    def test_complete_row_is_fine(self):
        self.assertEqual(warnings(), [])

    def test_blank_return_destination_is_flagged(self):
        self.assertIn("Missing: Arrived Where (return).", warnings(ret_where=""))
        self.assertIn("Missing: Arrived Where (return).", warnings(ret_where=None))

    def test_blank_start_is_flagged(self):
        self.assertIn("Missing: Departed From.", warnings(dep_from=""))

    def test_stale_home_name_is_flagged(self):
        # A row saved with the old default home ("Home") after the home was renamed.
        w = warnings(dep_from="Home", ret_where="Home")
        self.assertTrue(any('"Home" isn\'t one of your locations' in x for x in w), w)

    def test_no_travel_rows_need_no_places(self):
        w = warnings(no_travel=True, dep_from="", ret_where="", dep_time=None, arr_time=None,
                     ret_dep=None, ret_arr=None)
        self.assertEqual(w, [])


if __name__ == "__main__":
    unittest.main()
