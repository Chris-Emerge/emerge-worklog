#!/bin/bash
# Build "Emerge Worklog.app" for Macs with Apple chips (2020 and later), test
# it, and zip it. Runs on a Mac: GitHub's Mac machines run it for every release
# (.github/workflows/mac.yml), or run it yourself:  bash build_mac.sh
set -euo pipefail
cd "$(dirname "$0")"
PY="${PYTHON:-python3}"

"$PY" -m pip install --disable-pip-version-check --quiet -r requirements.txt

rm -rf build-mac release-mac "Emerge Worklog.spec"
# Never bundle personal defaults into a shared build.
"$PY" -m PyInstaller --noconfirm --clean --windowed --onedir --name "Emerge Worklog" \
    --icon "worklog/assets/icon.png" \
    --osx-bundle-identifier "com.emergeconsulting.worklog" \
    --add-data "ui:ui" \
    --add-data "worklog/assets/template.xlsx:worklog/assets" \
    --distpath release-mac --workpath build-mac main.py
rm -rf build-mac "Emerge Worklog.spec"

APP="release-mac/Emerge Worklog.app"
if find "$APP" -name "defaults.local.json" | grep -q .; then
    echo "Build contains personal defaults. Not safe to share." >&2; exit 1
fi

# Self-test: blank data, save an entry, export a worklog, load the screens.
TMP="$(mktemp -d)"
RESULT="$TMP/result.json"
EMERGE_WORKLOG_DATA="$TMP/data" WORKLOG_SELFTEST="$RESULT" "$APP/Contents/MacOS/Emerge Worklog" &
PID=$!
for _ in $(seq 1 120); do
    kill -0 "$PID" 2>/dev/null || break
    sleep 1
done
kill "$PID" 2>/dev/null || true
if [ ! -f "$RESULT" ]; then
    echo "self-test: no result" >&2
    [ -f "$TMP/data/error.log" ] && tail -n 20 "$TMP/data/error.log" >&2
    exit 1
fi
cat "$RESULT"
"$PY" - "$RESULT" <<'EOF'
import json, sys
r = json.load(open(sys.argv[1]))
ok = r.get("saved") and r.get("export_ok") and r.get("ui_loaded") and not r.get("error")
print("self-test:", "PASS" if ok else "FAIL")
sys.exit(0 if ok else 1)
EOF
rm -rf "$TMP"

# Stop here if the app's signature is broken, rather than shipping an app
# that macOS would call "damaged".
codesign --verify --deep --strict --verbose=2 "$APP"

# ditto keeps the app's signature intact (plain zip can break it).
ditto -c -k --keepParent "$APP" "release-mac/Emerge-Worklog-Mac.zip"
echo "Built: release-mac/Emerge-Worklog-Mac.zip"
