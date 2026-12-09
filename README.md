# Emerge Worklog

A Windows desktop app for the monthly payroll worklog. You enter each day by clicking
(school, times, next stop, activities), and it exports the month as
`Work Log <First> <Last> <Month> <Year>.xlsx` in the exact company format, with live Excel formulas.

## Get the app (no install needed)

1. Go to **[Releases](https://github.com/Chris-Emerge/emerge-worklog/releases/latest)** and download
   **Emerge-Worklog-vX.Y.Z.zip**. Use that file, not the green "Code" button. "Code" downloads the source.
2. Right-click the ZIP, choose **Extract All…**, and put it somewhere like `Documents`.
3. Open the extracted **Emerge Worklog** folder and double-click **Emerge Worklog.exe**.
   Tip: right-click it and choose **Send to, Desktop (create shortcut)**.
4. **First launch** opens **Settings**: enter your name, your schools (exactly as payroll codes them)
   and your mileage, then click **Save settings**.

**Updating:** download the newest release and extract it over the old folder. Your entries and
settings are stored in `%APPDATA%\Emerge Worklog`, so they're kept.

If Windows shows "Windows protected your PC", click **More info** and then **Run anyway**. The app isn't
code-signed, so Windows shows this the first time.

## Build it yourself (developers)

1. **Install Python and Git** (one time). In PowerShell:
   ```powershell
   winget install --id Python.Python.3.12 -e --scope user
   winget install --id Git.Git -e
   ```
   Close and reopen PowerShell afterwards.
2. **Download the app:**
   ```powershell
   git clone https://github.com/Chris-Emerge/emerge-worklog.git
   cd emerge-worklog
   ```
3. **Build it:**
   ```powershell
   powershell -ExecutionPolicy Bypass -File build.ps1
   ```
   This installs what the app needs and creates `dist\Emerge Worklog\Emerge Worklog.exe`, plus an
   **Emerge Worklog** shortcut on your desktop.
4. **First launch:** the app opens on **Settings**. Enter:
   - your first and last name (used in the title, the file name and the Personel column)
   - your **schools**, spelled exactly as payroll codes them, and each school's location name
   - the one-way miles you know in the **mileage table**. Unknown legs can be saved to the table
     later, while you enter a day.
   - the current federal mileage rate

   Then click **Save settings**.

Your entries and settings are saved in `%APPDATA%\Emerge Worklog` on your PC. They are never part of
this repository, and rebuilding or updating the app doesn't touch them.

## Daily use

- **Daily Entry:** pick the school, click each time, pick your next stop (Home or another school),
  type your activities and save. On a multi-school day, **Save & start … row** fills in the shared leg.
- **Month Log:** edit or delete any row. Rows with problems (for example a date outside the month) are flagged.
- **Sheet Preview:** shows exactly what the exported sheet will look like.
- **Export .xlsx** saves the file (default folder: `Documents\Worklogs`).

## Publishing a new version (maintainers)

Commit and push your changes, then:

```powershell
powershell -ExecutionPolicy Bypass -File release.ps1 1.1.0
```

This makes a clean build with no personal defaults, checks it for personal data, zips it and
publishes it on the Releases page. Never share your own `dist` folder: it contains your
`defaults.local.json`.

## Optional: pre-filled defaults

`worklog\assets\defaults.local.json` (git-ignored) can pre-fill name, schools, locations and
mileage for one person's build. It uses the same keys as Settings. If it's missing, the app starts
blank and asks for setup.

## For maintainers

- Tests: `python -m unittest discover -s tests -t . -v` (some tests drive real Excel and are skipped
  without it; the reference-workbook tests only run if the approved workbook is present locally).
- `tools\make_template.py` rebuilds `worklog\assets\template.xlsx` from an approved workbook and
  strips personal data.
- `set_icon.ps1` changes the app icon.
