#!/bin/bash
# Build Emerge Worklog for Ubuntu (22.04 and newer, x86_64), test it, and pack
# it as Emerge-Worklog-Linux.tar.gz. GitHub's Ubuntu machines run this for every
# release (.github/workflows/linux.yml), or run it yourself:  bash build_linux.sh
set -euo pipefail
cd "$(dirname "$0")"
PY="${PYTHON:-python3}"

"$PY" -m pip install --disable-pip-version-check --quiet -r requirements.txt

rm -rf build-linux release-linux "Emerge Worklog.spec"
# Never bundle personal defaults into a shared build.
"$PY" -m PyInstaller --noconfirm --clean --windowed --onedir --name "Emerge Worklog" \
    --add-data "ui:ui" \
    --add-data "worklog/assets/template.xlsx:worklog/assets" \
    --distpath release-linux --workpath build-linux main.py
rm -rf build-linux "Emerge Worklog.spec"

APP="release-linux/Emerge Worklog"
if find "$APP" -name "defaults.local.json" | grep -q .; then
    echo "Build contains personal defaults. Not safe to share." >&2; exit 1
fi

# Self-test: blank data, save an entry, export a worklog, load the screens.
# xvfb-run gives it a screen when there isn't one (GitHub's machines).
TMP="$(mktemp -d)"
RESULT="$TMP/result.json"
RUN=()
if [ -z "${DISPLAY:-}${WAYLAND_DISPLAY:-}" ] && command -v xvfb-run >/dev/null; then
    RUN=(xvfb-run -a -s "-screen 0 1600x1000x24")
fi
EMERGE_WORKLOG_DATA="$TMP/data" WORKLOG_SELFTEST="$RESULT" timeout 150 "${RUN[@]}" "$APP/Emerge Worklog" || true
if [ ! -f "$RESULT" ]; then
    echo "self-test: no result" >&2
    [ -f "$TMP/data/error.log" ] && tail -n 30 "$TMP/data/error.log" >&2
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

# Package: app + installer + icon, in one folder.
PKG="release-linux/Emerge-Worklog"
rm -rf "$PKG"
mkdir -p "$PKG"
mv "$APP" "$PKG/app"
cp linux/install.sh "$PKG/install.sh"
cp worklog/assets/icon.png "$PKG/icon.png"
chmod +x "$PKG/install.sh" "$PKG/app/Emerge Worklog"
tar -C release-linux -czf "release-linux/Emerge-Worklog-Linux.tar.gz" "Emerge-Worklog"
echo "Built: release-linux/Emerge-Worklog-Linux.tar.gz"
