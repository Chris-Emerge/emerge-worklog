"""JSON storage in the user's app-data folder:
  Windows  %APPDATA%\\Emerge Worklog
  Mac      ~/Library/Application Support/Emerge Worklog
Writes are atomic and the previous version is kept as a .bak file."""
from __future__ import annotations

import copy
import json
import os
import sys
from pathlib import Path

from .core import default_settings

APP_NAME = "Emerge Worklog"


def data_path() -> Path:
    """Where this user's entries and settings live (not created)."""
    if os.environ.get("EMERGE_WORKLOG_DATA"):
        return Path(os.environ["EMERGE_WORKLOG_DATA"])
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / APP_NAME
    if os.name == "nt":
        return Path(os.environ.get("APPDATA", str(Path.home()))) / APP_NAME
    return Path(os.environ.get("XDG_DATA_HOME", str(Path.home() / ".local" / "share"))) / APP_NAME


def data_dir() -> Path:
    p = data_path()
    p.mkdir(parents=True, exist_ok=True)
    return p


def default_export_dir() -> str:
    return str(Path.home() / "Documents" / "Worklogs")


def _read(path: Path, default):
    if not path.exists():
        return copy.deepcopy(default)
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        bak = path.with_suffix(path.suffix + ".bak")
        if bak.exists():
            return json.loads(bak.read_text(encoding="utf-8"))
        raise


def _write(path: Path, data) -> None:
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, indent=2), encoding="utf-8")
    if path.exists():
        bak = path.with_suffix(path.suffix + ".bak")
        try:
            if bak.exists():
                bak.unlink()
            path.replace(bak)
        except OSError:
            pass
    tmp.replace(path)


class Store:
    def __init__(self, root: Path | None = None):
        self.root = Path(root) if root else data_dir()
        self.root.mkdir(parents=True, exist_ok=True)
        self.settings_path = self.root / "settings.json"
        self.entries_path = self.root / "entries.json"
        self.settings = self._load_settings()
        self.entries: list[dict] = _read(self.entries_path, [])

    def _load_settings(self) -> dict:
        defaults = default_settings()
        s = _read(self.settings_path, defaults)
        for k, v in defaults.items():
            s.setdefault(k, copy.deepcopy(v))
        if not s.get("export_dir"):
            s["export_dir"] = default_export_dir()
        return s

    def save_settings(self) -> None:
        _write(self.settings_path, self.settings)

    def save_entries(self) -> None:
        _write(self.entries_path, self.entries)

    def month_entries(self, month: str, emp_id: str | None = None) -> list[dict]:
        emp_id = emp_id or self.settings["active_employee"]
        return [e for e in self.entries
                if e.get("sheet_month") == month and e.get("employee_id") == emp_id]

    def months(self, emp_id: str | None = None) -> list[str]:
        emp_id = emp_id or self.settings["active_employee"]
        return sorted({e["sheet_month"] for e in self.entries if e.get("employee_id") == emp_id})

    def upsert(self, entry: dict) -> dict:
        for i, e in enumerate(self.entries):
            if e["id"] == entry["id"]:
                self.entries[i] = entry
                break
        else:
            self.entries.append(entry)
        self.save_entries()
        return entry

    def backup(self, label: str, data=None, keep: int = 20) -> Path:
        """Copy `data` (default: all entries) to backups/<label>-<timestamp>.json
        (newest `keep` kept)."""
        from datetime import datetime
        folder = self.root / "backups"
        folder.mkdir(exist_ok=True)
        path = folder / f"{label}-{datetime.now():%Y%m%d-%H%M%S-%f}.json"
        path.write_text(json.dumps(self.entries if data is None else data, indent=2), encoding="utf-8")
        for old in sorted(folder.glob("*.json"), key=lambda q: q.stat().st_mtime)[:-keep]:
            try:
                old.unlink()
            except OSError:
                pass
        return path

    def delete(self, entry_id: str) -> bool:
        before = len(self.entries)
        self.entries = [e for e in self.entries if e["id"] != entry_id]
        if len(self.entries) != before:
            self.save_entries()
            return True
        return False
