"""Seed a data folder with the anonymized test month for manual/visual checks.

    $env:EMERGE_WORKLOG_DATA = "$env:TEMP\\worklog-demo"; python tests\\seed_demo.py
"""
import copy
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from worklog.api import Api  # noqa: E402
from worklog.storage import Store  # noqa: E402
from tests.fixture import MONTH, CONTINUE_REST, SETTINGS  # noqa: E402

store = Store()
store.settings = dict(copy.deepcopy(SETTINGS), export_dir=store.settings["export_dir"])
store.save_settings()
api = Api(store)
api._store.entries = []
nxt = None
for item in MONTH:
    raw = dict(nxt, **CONTINUE_REST) if item == "CONTINUE" else item
    res = api.save_entry(raw, "2026-12")
    assert "error" not in res, res
    nxt = res["next"]
print("seeded", len(api._store.entries), "rows into", api._store.root)
