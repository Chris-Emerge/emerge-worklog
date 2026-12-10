"""Old versions kept a browser cache in <data>/webview, which made updated
versions show the previous version's screens. The app now deletes it and keeps
no cache. Run from the app folder:  python -m unittest discover -s tests -t . -v
"""
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import main  # noqa: E402


class BrowserCache(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        (self.tmp / "webview" / "EBWebView" / "Default" / "Cache").mkdir(parents=True)
        (self.tmp / "webview" / "EBWebView" / "Default" / "Cache" / "data_0").write_bytes(b"old screens")
        (self.tmp / "entries.json").write_text("[]", encoding="utf-8")
        (self.tmp / "settings.json").write_text("{}", encoding="utf-8")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_old_cache_removed_data_kept(self):
        with mock.patch.object(main, "DATA_DIR", self.tmp):
            main.remove_old_browser_cache()
        self.assertFalse((self.tmp / "webview").exists())
        self.assertTrue((self.tmp / "entries.json").exists())
        self.assertTrue((self.tmp / "settings.json").exists())

    def test_no_cache_folder_is_fine(self):
        shutil.rmtree(self.tmp / "webview")
        with mock.patch.object(main, "DATA_DIR", self.tmp):
            main.remove_old_browser_cache()   # no error

    def test_app_keeps_no_cache(self):
        src = (Path(main.__file__)).read_text(encoding="utf-8")
        self.assertIn("private_mode=True", src)
        self.assertNotIn("storage_path=", src.split("def remove_old_browser_cache")[0].split("def main")[1])


if __name__ == "__main__":
    unittest.main()
