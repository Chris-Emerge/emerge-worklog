"""Settings export/import. Run from the app folder:
    python -m unittest discover -s tests -t . -v
"""
import copy
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))

from worklog import settings_io  # noqa: E402
from worklog.api import Api  # noqa: E402
from worklog.storage import Store  # noqa: E402
from tests.fixture import SETTINGS, HOME, LOC  # noqa: E402

PORTABLE = settings_io.PORTABLE


def make_api(root: Path, settings=None) -> Api:
    store = Store(root)
    store.settings = copy.deepcopy(settings or SETTINGS)
    store.settings["export_dir"] = str(root / "exports")
    store.save_settings()
    return Api(store)


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def ok(self, res):
        self.assertNotIn("error", res, res.get("error"))
        return res


class ExportImport(Base):
    def test_export_file_contents(self):
        api = make_api(self.tmp / "a")
        path = Path(self.ok(api.export_settings_to(str(self.tmp / "mine")))["path"])
        self.assertEqual(path.suffix, ".json")                      # added automatically
        data = json.loads(path.read_text(encoding="utf-8"))
        self.assertEqual((data["format"], data["version"]), ("emerge-worklog-settings", 1))
        self.assertNotIn("export_dir", data["settings"])            # a folder on this PC stays here
        self.assertEqual(data["settings"]["schools"], SETTINGS["schools"])

    def test_default_filename(self):
        self.assertEqual(settings_io.default_filename(SETTINGS),
                         "Emerge Worklog settings - employee_first employee_last.json")

    def test_replace_on_a_new_pc(self):
        old = make_api(self.tmp / "old")
        f = self.ok(old.export_settings_to(str(self.tmp / "s.json")))["path"]
        blank = copy.deepcopy(SETTINGS)
        blank.update(schools=[], distances=[], rate=0.5,
                     employees=[{"id": "x", "first": "Temp", "last": "User", "short": "Temp"}], active_employee="x")
        new = make_api(self.tmp / "new", blank)
        p = self.ok(new.preview_settings_file(f))
        self.assertTrue(any("Temp User becomes employee_first employee_last" in x for x in p["replace"]))
        self.assertTrue(any("$0.50 becomes $0.76" in x for x in p["replace"]))
        self.assertEqual(settings_io._rate(0.655), "$0.655")
        r = self.ok(new.settings_import_commit(p["token"], "replace"))
        for k in PORTABLE:
            self.assertEqual(r["settings"][k], old._s[k], k)
        self.assertEqual(r["settings"]["export_dir"], str(self.tmp / "new" / "exports"))
        self.assertEqual(Store(self.tmp / "new").settings["schools"], old._s["schools"])  # saved to disk

    def test_merge_for_a_coworker(self):
        mine = copy.deepcopy(SETTINGS)
        mine["schools"] = mine["schools"][:2]                   # school1, school2
        mine["distances"] = [{"a": HOME, "b": LOC["school1"], "miles": 6}]
        mine["extra_locations"] = []
        api = make_api(self.tmp / "me", mine)
        theirs = copy.deepcopy(SETTINGS)
        theirs["schools"][0]["location"] = "somewhere_else"     # conflicting location for school1
        theirs["schools"].append({"name": "SCHOOL2", "location": LOC["school2"]})  # case clash dropped below
        theirs["schools"] = [s for s in theirs["schools"] if s["name"] != "SCHOOL2"]
        theirs["distances"].append({"a": LOC["school1"], "b": LOC["school2"], "miles": 9})
        theirs["rate"] = 0.5
        f = self.tmp / "theirs.json"
        settings_io.write_file(f, theirs)
        p = self.ok(api.preview_settings_file(str(f)))
        self.assertIn("Adds schools: school3, school4, school5.", p["merge"])
        self.assertIn("Adds 2 mileage legs between schools.", p["merge"])        # school3-school4, school1-school2
        self.assertTrue(any("Kept your location for school1" in n for n in p["merge_notes"]))
        self.assertTrue(any("Skipped 5 mileage legs from the file's home" in n for n in p["merge_notes"]))
        r = self.ok(api.settings_import_commit(p["token"], "merge"))
        s = r["settings"]
        self.assertEqual(s["rate"], 0.76)                                       # mine kept
        self.assertEqual(s["employees"], mine["employees"])
        self.assertEqual(len(s["schools"]), 5)
        self.assertEqual(next(x for x in s["schools"] if x["name"] == "school1")["location"], LOC["school1"])
        self.assertEqual(len(s["distances"]), 3)

    def test_merge_keeps_my_spelling(self):
        api = make_api(self.tmp / "me")
        theirs = copy.deepcopy(SETTINGS)
        theirs["schools"][0]["name"] = "SCHOOL1"
        f = self.tmp / "t.json"; settings_io.write_file(f, theirs)
        p = self.ok(api.preview_settings_file(str(f)))
        self.assertTrue(any("Kept your spelling \"school1\"" in n for n in p["merge_notes"]))
        self.assertNotIn("SCHOOL1", " ".join(p["merge"]))

    def test_raw_settings_json_from_another_pc(self):
        other = make_api(self.tmp / "other")
        api = make_api(self.tmp / "me")
        p = self.ok(api.preview_settings_file(str(self.tmp / "other" / "settings.json")))
        self.assertEqual(p["schools"], 5)
        _ = other

    def test_undo_and_backup(self):
        api = make_api(self.tmp / "me")
        before = copy.deepcopy(api._s)
        theirs = copy.deepcopy(SETTINGS); theirs["rate"] = 0.6; theirs["schools"] = theirs["schools"][:1]
        f = self.tmp / "t.json"; settings_io.write_file(f, theirs)
        p = self.ok(api.preview_settings_file(str(f)))
        self.assertTrue(any("Removes schools" in x and "will be flagged" in x for x in p["replace"]))
        r = self.ok(api.settings_import_commit(p["token"], "replace"))
        self.assertEqual(r["settings"]["rate"], 0.6)
        self.assertTrue(list((self.tmp / "me" / "backups").glob("settings-before-import-*.json")))
        u = self.ok(api.settings_import_undo(r["undo"]))
        self.assertEqual(u["settings"], before)
        self.assertEqual(Store(self.tmp / "me").settings, before)
        self.assertIn("nothing to undo", api.settings_import_undo(r["undo"])["error"])
        self.assertIn("no longer ready", api.settings_import_commit(p["token"], "merge")["error"])


class BadFiles(Base):
    def err(self, path, contains):
        api = make_api(self.tmp / "me")
        res = api.preview_settings_file(str(path))
        self.assertIn("error", res)
        self.assertIn(contains, res["error"])
        self.assertNotIn("Something unexpected", res["error"])
        self.assertEqual(api._s["schools"], SETTINGS["schools"])     # nothing changed

    def write(self, name, text):
        p = self.tmp / name
        p.write_text(text, encoding="utf-8") if isinstance(text, str) else p.write_bytes(text)
        return p

    def wrapped(self, settings, version=1):
        return json.dumps({"format": "emerge-worklog-settings", "version": version, "settings": settings})

    def test_missing(self):
        self.err(self.tmp / "gone.json", "Couldn't find")

    def test_spreadsheet(self):
        self.err(self.write("log.xlsx", b"PK"), "is a spreadsheet")

    def test_damaged_json(self):
        self.err(self.write("s.json", '{"format": "emerge-worklog-settings",\n "version": 1,\n oops'), "problem is on line 3")

    def test_binary(self):
        self.err(self.write("s.json", b"\xff\xfe\x00\x81\x82"), "isn't a settings file")

    def test_entries_file(self):
        self.err(self.write("entries.json", "[]"), "holds worklog entries")

    def test_some_other_json(self):
        self.err(self.write("x.json", '{"name": "something"}'), "isn't an Emerge Worklog settings file")

    def test_newer_version(self):
        self.err(self.write("s.json", self.wrapped({}, version=99)), "newer version of Emerge Worklog")

    def test_bad_rate(self):
        self.err(self.write("s.json", self.wrapped({"rate": "abc"})), "The mileage rate \"abc\" isn't a number")

    def test_duplicate_schools(self):
        s = {"schools": [{"name": "A", "location": "a"}, {"name": "A", "location": "b"}]}
        self.err(self.write("s.json", self.wrapped(s)), "Two schools are named \"A\"")

    def test_bad_miles(self):
        s = {"distances": [{"a": "x", "b": "y", "miles": "far"}]}
        self.err(self.write("s.json", self.wrapped(s)), "Miles for x to y (\"far\") isn't a number")

    def test_wrong_shape(self):
        self.err(self.write("s.json", self.wrapped({"schools": "school1"})), "Schools should be a list")

    def test_nameless_person(self):
        self.err(self.write("s.json", self.wrapped({"employees": [{"first": "", "last": ""}]})), "first and last name")


class SettingsForm(Base):
    def test_bad_rate_message_is_clear(self):
        api = make_api(self.tmp / "me")
        self.assertIn("isn't a number. Enter dollars per mile", api.save_settings({"rate": "seventy"})["error"])
        self.assertIn("looks wrong", api.save_settings({"rate": 76})["error"])
        self.assertEqual(api.save_settings({"rate": "$0.70"})["settings"]["rate"], 0.7)


if __name__ == "__main__":
    unittest.main()
