"""Settings: validation, export to a .json file, and import (replace or merge).

clean_settings() is the single place settings are checked, used both by the
Settings screen and by import, so a bad file is rejected with the same plain
messages as a bad form.
"""
from __future__ import annotations

import copy
import json
import re
from datetime import datetime
from pathlib import Path

from . import core

FORMAT = "emerge-worklog-settings"
VERSION = 1
# Settings that travel with the file. export_dir is a folder on this PC, so it stays.
PORTABLE = ("company", "rate", "home_location", "schools", "extra_locations", "distances",
            "employees", "active_employee")


# ------------------------------------------------------------- validation --

def _text(v, what: str) -> str:
    if v is None:
        return ""
    if isinstance(v, bool) or not isinstance(v, (str, int, float)):
        raise ValueError(f"{what} should be text.")
    return " ".join(str(v).split())


def _list(v, what: str) -> list:
    if v is None:
        return []
    if not isinstance(v, list):
        raise ValueError(f"{what} should be a list.")
    return v


def _miles(v, a: str, b: str) -> int:
    if v is None or (isinstance(v, str) and not v.strip()):
        raise ValueError(f"Miles are missing for {a} to {b}.")
    try:
        f = float(str(v).strip())
    except ValueError:
        raise ValueError(f"Miles for {a} to {b} (\"{v}\") isn't a number.") from None
    if f < 0 or f != f:
        raise ValueError(f"Miles for {a} to {b} can't be negative.")
    return core.round_miles_up(f)


def clean_settings(new: dict, base: dict) -> dict:
    """Return base updated with the keys present in `new`, checked and tidied.
    Raises ValueError with a message the user can act on."""
    if not isinstance(new, dict):
        raise ValueError("The settings are in the wrong shape.")
    s = copy.deepcopy(base)

    if "rate" in new:
        raw = new["rate"]
        try:
            rate = float(str(raw).strip().lstrip("$"))
        except ValueError:
            raise ValueError(f"The mileage rate \"{raw}\" isn't a number. Enter dollars per mile, like 0.76.") from None
        if not (0 < rate < 10):
            raise ValueError(f"The mileage rate ${rate:g} looks wrong. Enter dollars per mile, like 0.76.")
        s["rate"] = rate

    for key, label in (("company", "Company"), ("home_location", "Home location"), ("export_dir", "Export folder")):
        if key in new:
            s[key] = _text(new[key], label)
    if not s.get("home_location"):
        raise ValueError("Home location can't be blank.")

    if "schools" in new:
        schools = []
        for i, x in enumerate(_list(new["schools"], "Schools"), 1):
            if not isinstance(x, dict):
                raise ValueError(f"School {i} is in the wrong shape.")
            name = _text(x.get("name"), f"School {i}'s name")
            loc = _text(x.get("location"), f"{name or f'School {i}'}'s location")
            if not name:
                continue
            if not loc:
                raise ValueError(f"{name} needs a location.")
            schools.append({"name": name, "location": loc})
        names = [x["name"] for x in schools]
        dup = next((n for n in names if names.count(n) > 1), None)
        if dup:
            raise ValueError(f"Two schools are named \"{dup}\".")
        s["schools"] = schools

    if "extra_locations" in new:
        locs = []
        for i, x in enumerate(_list(new["extra_locations"], "Other locations"), 1):
            t = _text(x, f"Location {i}")
            if t and t not in locs:
                locs.append(t)
        s["extra_locations"] = locs

    if "distances" in new:
        legs = []
        for i, d in enumerate(_list(new["distances"], "The mileage table"), 1):
            if not isinstance(d, dict):
                raise ValueError(f"Mileage row {i} is in the wrong shape.")
            a, b = _text(d.get("a"), f"Mileage row {i}"), _text(d.get("b"), f"Mileage row {i}")
            if not a or not b:
                continue
            if a == b:
                raise ValueError(f"A mileage row goes from {a} to itself.")
            if any({x["a"], x["b"]} == {a, b} for x in legs):
                raise ValueError(f"{a} to {b} is in the mileage table twice.")
            legs.append({"a": a, "b": b, "miles": _miles(d.get("miles"), a, b)})
        s["distances"] = legs

    if "employees" in new:
        people = []
        for i, x in enumerate(_list(new["employees"], "People"), 1):
            if not isinstance(x, dict):
                raise ValueError(f"Person {i} is in the wrong shape.")
            first, last = _text(x.get("first"), "First name"), _text(x.get("last"), "Last name")
            if not first or not last:
                raise ValueError("Each person needs a first and last name.")
            people.append({"id": _text(x.get("id"), "Person id") or core.new_id(), "first": first, "last": last,
                           "short": _text(x.get("short"), "Personel column") or first})
        if not people:
            raise ValueError("At least one person is needed.")
        s["employees"] = people

    if new.get("active_employee"):
        s["active_employee"] = _text(new["active_employee"], "Active person")
    if not any(e["id"] == s.get("active_employee") for e in s["employees"]):
        s["active_employee"] = s["employees"][0]["id"]
    _keep_leg_locations(s)
    return s


def _keep_leg_locations(s: dict) -> None:
    """Every place used in the mileage table shows up in the location lists."""
    known = set(core.all_locations(s))
    for d in s.get("distances", []):
        for loc in (d["a"], d["b"]):
            if loc not in known:
                s.setdefault("extra_locations", []).append(loc)
                known.add(loc)


# ----------------------------------------------------------------- export --

def export_payload(settings: dict) -> dict:
    return {"format": FORMAT, "version": VERSION, "app": "Emerge Worklog",
            "exported": datetime.now().isoformat(timespec="seconds"),
            "settings": {k: copy.deepcopy(settings[k]) for k in PORTABLE if k in settings}}


def default_filename(settings: dict) -> str:
    e = core.employee(settings)
    who = re.sub(r'[\\/:*?"<>|]', "", f"{e.get('first', '')} {e.get('last', '')}").strip()
    return f"Emerge Worklog settings - {who}.json" if who else "Emerge Worklog settings.json"


def write_file(path, settings: dict) -> Path:
    p = Path(path)
    if p.suffix.lower() != ".json":
        p = p.with_name(p.name + ".json")
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(export_payload(settings), indent=2), encoding="utf-8")
    except PermissionError:
        raise ValueError(f"Couldn't save to {p.parent}. Choose a folder you can save files in.") from None
    except OSError as ex:
        raise ValueError(f"Couldn't save the settings file ({ex.strerror or ex}).") from None
    return p


# ----------------------------------------------------------------- import --

def read_file(path) -> dict:
    """Return the raw settings dict from a file, or raise a clear ValueError."""
    p = Path(path)
    if not p.exists():
        raise ValueError(f"Couldn't find \"{p.name}\". It may have been moved or deleted.")
    if p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv"):
        raise ValueError(f"\"{p.name}\" is a spreadsheet. Settings files end in .json. To bring in worklog "
                         "rows, use Import .xlsx on the Month Log.")
    if p.stat().st_size > 5_000_000:
        raise ValueError(f"\"{p.name}\" is too big to be a settings file.")
    try:
        text = p.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        raise ValueError(f"\"{p.name}\" isn't a settings file. Choose a file made with Export settings.") from None
    except PermissionError:
        raise ValueError(f"Couldn't open \"{p.name}\". Close it in any program that has it open and try again.") from None
    try:
        data = json.loads(text)
    except json.JSONDecodeError as ex:
        raise ValueError(f"\"{p.name}\" is damaged or isn't a settings file (the problem is on line {ex.lineno}).") from None

    if isinstance(data, list):
        raise ValueError(f"\"{p.name}\" holds worklog entries, not settings. Choose a file made with Export settings.")
    if not isinstance(data, dict):
        raise ValueError(f"\"{p.name}\" isn't an Emerge Worklog settings file.")
    if data.get("format") == FORMAT:
        v = data.get("version")
        if not isinstance(v, int) or v < 1:
            raise ValueError(f"\"{p.name}\" is damaged (its version is missing).")
        if v > VERSION:
            raise ValueError(f"\"{p.name}\" was made by a newer version of Emerge Worklog. Download the latest "
                             "version and import it there.")
        s = data.get("settings")
        if not isinstance(s, dict):
            raise ValueError(f"\"{p.name}\" is damaged (it has no settings in it).")
        return s
    if "schools" in data and "distances" in data:   # the app's own settings.json, copied from another PC
        return data
    raise ValueError(f"\"{p.name}\" isn't an Emerge Worklog settings file. Choose a file made with Export settings.")


def _rate(r: float) -> str:
    """$0.70, $0.76, $0.655 (always at least two decimals)."""
    s = f"{r:.3f}".rstrip("0")
    whole, _, frac = s.partition(".")
    return f"${whole}.{frac.ljust(2, '0')}"


def _name(s):
    e = core.employee(s)
    return f"{e.get('first', '')} {e.get('last', '')}".strip() or "(no name)"


def _join(items, limit=6):
    items = list(items)
    return ", ".join(items[:limit]) + (f" and {len(items) - limit} more" if len(items) > limit else "")


def plan_replace(current: dict, incoming: dict) -> tuple[dict, list[str]]:
    """Use the file's settings (keeping this PC's export folder)."""
    portable = {k: incoming[k] for k in PORTABLE if k in incoming}
    new = clean_settings(portable, current)
    new["export_dir"] = current.get("export_dir", "")
    lines = []
    if _name(new) != _name(current):
        lines.append(f"Name: {_name(current)} becomes {_name(new)}.")
    if new["rate"] != current["rate"]:
        lines.append(f"Mileage rate: {_rate(current['rate'])} becomes {_rate(new['rate'])} per mile.")
    if new["company"] != current["company"]:
        lines.append(f"Company: \"{current['company']}\" becomes \"{new['company']}\".")
    if new["home_location"] != current["home_location"]:
        lines.append(f"Home location: \"{current['home_location']}\" becomes \"{new['home_location']}\".")
    mine, theirs = [x["name"] for x in current["schools"]], [x["name"] for x in new["schools"]]
    added, removed = [n for n in theirs if n not in mine], [n for n in mine if n not in theirs]
    if added:
        lines.append(f"Adds schools: {_join(added)}.")
    if removed:
        lines.append(f"Removes schools: {_join(removed)}. Rows that use them will be flagged.")
    moved = [x["name"] for x in new["schools"]
             if x["name"] in mine and x["location"] != next(m["location"] for m in current["schools"] if m["name"] == x["name"])]
    if moved:
        lines.append(f"Changes the location of: {_join(moved)}.")
    key = lambda d: (frozenset((d["a"], d["b"])), d["miles"])
    if {key(d) for d in new["distances"]} != {key(d) for d in current["distances"]}:
        lines.append(f"Mileage table: {len(current['distances'])} legs become {len(new['distances'])} legs.")
    if len(new["employees"]) != len(current["employees"]):
        lines.append(f"People: {len(current['employees'])} become {len(new['employees'])}.")
    return new, lines


def plan_merge(current: dict, incoming: dict) -> tuple[dict, list[str], list[str]]:
    """Add the file's schools, locations and school-to-school mileage. Keeps your
    name, rate, company, home location and every value you already have."""
    their = clean_settings({k: incoming[k] for k in ("home_location", "schools", "extra_locations", "distances")
                            if k in incoming}, current)
    s = copy.deepcopy(current)
    changes, notes = [], []
    mine = {x["name"]: x for x in s["schools"]}
    mine_lower = {n.lower(): n for n in mine}
    added = []
    for x in their["schools"]:
        if x["name"] not in mine and x["name"].lower() in mine_lower:
            notes.append(f"Kept your spelling \"{mine_lower[x['name'].lower()]}\". The file spells it \"{x['name']}\".")
            continue
        if x["name"] not in mine:
            s["schools"].append(x)
            added.append(x["name"])
        elif mine[x["name"]]["location"] != x["location"]:
            notes.append(f"Kept your location for {x['name']} (\"{mine[x['name']]['location']}\"). "
                         f"The file has \"{x['location']}\".")
    their_home = their["home_location"] if "home_location" in incoming else None
    legs_added, skipped = 0, 0
    for d in their["distances"]:
        if their_home and their_home in (d["a"], d["b"]):
            skipped += 1
            continue
        have = next((x for x in s["distances"] if {x["a"], x["b"]} == {d["a"], d["b"]}), None)
        if not have:
            s["distances"].append(d)
            legs_added += 1
        elif have["miles"] != d["miles"]:
            notes.append(f"Kept your {have['miles']} miles for {d['a']} to {d['b']}. The file has {d['miles']}.")
    known = set(core.all_locations(s))
    locs = [l for l in their["extra_locations"] if l not in known and l != their_home]
    s["extra_locations"] = s.get("extra_locations", []) + locs
    _keep_leg_locations(s)
    if added:
        changes.append(f"Adds schools: {_join(added)}.")
    if legs_added:
        changes.append(f"Adds {legs_added} mileage {'leg' if legs_added == 1 else 'legs'} between schools.")
    if locs:
        changes.append(f"Adds locations: {_join(locs)}.")
    if skipped:
        notes.append(f"Skipped {skipped} mileage {'leg' if skipped == 1 else 'legs'} from the file's home "
                     f"(\"{their_home}\"), because everyone's home is different. Add your own in the mileage table.")
    return s, changes, notes
