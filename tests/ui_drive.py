"""Drive the real UI end to end and take screenshots.

    set EMERGE_WORKLOG_DATA=%TEMP%\\worklog-demo && python tests\\ui_drive.py
Writes results to %TEMP%\\wl_ui.txt and screenshots to %TEMP%\\wl_ui_*.png.
"""
import json
import os
import subprocess
import sys
import time
import traceback
from pathlib import Path

APP = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(APP))
os.chdir(APP)

import webview  # noqa: E402
from worklog.api import Api  # noqa: E402

TMP = Path(os.environ["TEMP"])
LOG = open(TMP / "wl_ui.txt", "w", encoding="utf-8")
FAILS = []


def log(*a):
    print(*a, file=LOG, flush=True)


def shot(name):
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                    str(APP / "tests" / "screenshot.ps1"), "-Out", str(TMP / f"wl_ui_{name}.png")],
                   capture_output=True)


def check(label, got, want):
    ok = got == want
    log(("PASS " if ok else "FAIL ") + label, "" if ok else f"got={got!r} want={want!r}")
    if not ok:
        FAILS.append(label)


def drive(w):
    js = w.evaluate_js
    def form():
        return json.loads(js("JSON.stringify(S.form)"))
    def pick(field, hour, minute, ampm=None, done=True):
        """Click the time button, then the hour, minute (and AM/PM) buttons."""
        js(f"document.getElementById('f-{field}').click()"); time.sleep(0.2)
        js(f"document.querySelector('.tp-pop [data-h=\"{hour}\"]').click()"); time.sleep(0.1)
        js(f"document.querySelector('.tp-pop [data-m=\"{minute}\"]').click()"); time.sleep(0.1)
        if ampm:
            js(f"document.querySelector('.tp-pop [data-ap=\"{ampm}\"]').click()"); time.sleep(0.1)
        if done:
            js("document.querySelector('.tp-pop [data-act=\"done\"]').click()")
        time.sleep(0.3)
    def click(sel):
        js(f"document.querySelector({json.dumps(sel)}).click()")
        time.sleep(0.5)
    try:
        for _ in range(40):
            if js("typeof S !== 'undefined' && !!S.mv"):
                break
            time.sleep(0.25)
        time.sleep(1)
        shot("1_blank")
        check("no N/A button on a new entry", js("!document.getElementById('f-no_travel')"), True)

        js("document.getElementById('f-date').value = '2026-12-10'; document.getElementById('f-date').dispatchEvent(new Event('change'))")
        click('[data-school="school3"]')
        pick("dep_time", 7, 45)
        pick("arr_time", 8, 0)
        pick("end", 12, 45, done=False)
        shot("2a_picker")
        js("document.querySelector('.tp-pop [data-act=\"done\"]').click()"); time.sleep(0.3)
        click('[data-next="school4_location"]')
        pick("ret_arr", 1, 45)
        js("(() => { const a = document.getElementById('f-activities'); a.value = 'activity1, activity2'; a.dispatchEvent(new Event('input')); })()")
        time.sleep(0.6)
        f = form()
        check("school3 dep 7:45", f["dep_time"], 7 * 60 + 45)
        check("school3 arr 8:00", f["arr_time"], 8 * 60)
        check("begin auto = arrival", f["begin"], 8 * 60)
        check("end 12:45 PM", f["end"], 12 * 60 + 45)
        check("return departs at end", f["ret_dep"], 12 * 60 + 45)
        check("1:45 read as PM", f["ret_arr"], 13 * 60 + 45)
        check("miles out from table", f["miles_out"], 2)
        check("miles school3->school4 from table", f["miles_ret"], 4)
        check("save & continue button shown", js("!!document.getElementById('save-next')"), True)
        check("summary travel", js("document.getElementById('sum-travel').textContent"), "1:15")
        check("summary work", js("document.getElementById('sum-work').textContent"), "4:45")
        shot("2_school3")

        click("#save-next")
        time.sleep(0.8)
        f = form()
        check("next row school", f["school"], "school4")
        check("next row from", f["dep_from"], "school3_location")
        check("next row dep = school3 departure", f["dep_time"], 12 * 60 + 45)
        check("next row arr = school3 return arrival", f["arr_time"], 13 * 60 + 45)
        check("next row outbound miles blank", f["miles_out"], None)
        check("next row return miles school4->home", f["miles_ret"], 4)
        check("chained toggle on", js("document.getElementById('f-chained').checked"), True)
        pick("end", 5, 0)
        js("document.getElementById('f-ret_arr').click()"); time.sleep(0.2)
        js("document.querySelector('.tp-pop [data-act=\"same\"]').click()"); time.sleep(0.2)
        js("document.querySelector('.tp-pop [data-act=\"done\"]').click()"); time.sleep(0.2)
        check("same-as-previous = 5:00 PM", form()["ret_arr"], 17 * 60)
        js("document.querySelector('[data-step=\"ret_arr\"][data-by=\"15\"]').click()"); time.sleep(0.3)
        check("+ button adds 15 min", form()["ret_arr"], 17 * 60 + 15)
        check("display shows 5:15 PM", js("document.getElementById('f-ret_arr').textContent"), "5:15 PM")
        pick("ret_arr", 5, 15, ampm="am"); pick("ret_arr", 5, 15, ampm="pm")
        check("AM/PM toggle back to PM", form()["ret_arr"], 17 * 60 + 15)
        f = form()
        check("5 read as PM after 1:45", f["end"], 17 * 60)
        check("ret_dep auto 5:00 PM", f["ret_dep"], 17 * 60)
        shot("3_school4")
        click("#save-entry")
        time.sleep(0.8)
        check("rows after save", js("S.mv.rows.length"), 9)
        check("month warnings", js("S.mv.warning_count"), 0)
        check("topbar miles", js("S.mv.totals.miles"), 772)

        js("setView('log')"); time.sleep(0.6); shot("4_log")
        js("setView('sheet')"); time.sleep(0.6); shot("5_sheet")
        js("setView('settings')"); time.sleep(0.6); shot("6_settings")

        # edit a past entry from the log, change activities, update
        js("setView('log')"); time.sleep(0.4)
        click("tr[data-row]")
        check("edit mode", js("!!S.editingId"), True)
        check("editing first row", form()["date"], "2026-12-01")
        shot("7_edit")
        js("(() => { const a = document.getElementById('f-activities'); a.value += ', Edited'; a.dispatchEvent(new Event('input')); })()")
        click("#save-entry")
        time.sleep(0.6)
        check("edit saved", js("S.mv.rows[0].entry.activities.endsWith('Edited')"), True)
        check("still 9 rows after edit", js("S.mv.rows.length"), 9)

        # out-of-month warning in the log
        res = w._api_ref.save_entry(dict(date="2026-11-23", school="school1", begin="9:00 AM", end="2:00 PM",
                                         no_travel=True), "2026-12")
        js("loadMonth().then(() => setView('log'))"); time.sleep(0.8)
        check("outside-month flagged", js("S.mv.warning_count") >= 1, True)
        shot("8_warn")
        # That row is an old-style N/A row: its checkbox shows, so it can be unticked.
        js("loadEntry(S.mv.rows.find((r) => r.entry.no_travel).entry); setView('entry')"); time.sleep(0.6)
        check("N/A checkbox shown on an N/A row", js("!!document.getElementById('f-no_travel') && document.getElementById('f-no_travel').checked"), True)
        js("newForm(); renderEntry()"); time.sleep(0.4)
        js(f"window.pywebview.api.delete_entry({json.dumps(res['entry']['id'])}, '2026-12').then(() => loadMonth())")
        time.sleep(0.6)
    except Exception:
        log(traceback.format_exc()); FAILS.append("exception")
    finally:
        log("RESULT", "OK" if not FAILS else f"{len(FAILS)} failed: {FAILS}")
        LOG.close()
        w.destroy()


if __name__ == "__main__":
    api = Api()
    win = webview.create_window("Emerge Worklog", str(APP / "ui" / "index.html"), js_api=api,
                                width=1280, height=720, maximized=True)
    api._bind(win)
    win._api_ref = api
    webview.start(drive, win)
