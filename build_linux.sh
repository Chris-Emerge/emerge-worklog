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
bash linux/selftest.sh "$APP/Emerge Worklog"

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
