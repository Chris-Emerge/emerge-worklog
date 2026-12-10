"""Library -> Ubuntu package names (the rule used when telling users what to install).
Run from the app folder:  python -m unittest discover -s tests -t . -v
"""
import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import main  # noqa: E402

CASES = {
    "libpulse.so.0": "libpulse0", "libva.so.2": "libva2", "libva-drm.so.2": "libva-drm2",
    "libwayland-server.so.0": "libwayland-server0", "libEGL.so.1": "libegl1", "libGL.so.1": "libgl1",
    "libXtst.so.6": "libxtst6", "libxkbcommon-x11.so.0": "libxkbcommon-x11-0", "libdbus-1.so.3": "libdbus-1-3",
    "libnss3.so": "libnss3", "libxcb-cursor.so.0": "libxcb-cursor0", "libasound.so.2": "libasound2",
}


class PackageNames(unittest.TestCase):
    def test_rule(self):
        with mock.patch("shutil.which", return_value=None):   # no apt: just the naming rule
            for lib, want in CASES.items():
                self.assertEqual(main.linux_package(lib), want, lib)


if __name__ == "__main__":
    unittest.main()
