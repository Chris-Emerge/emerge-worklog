#!/bin/bash
# Install Emerge Worklog for this user (no admin needed) and add it to the app menu.
#   bash install.sh
# Run it again to update. Your entries and settings are kept.
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
DEST="$HOME/.local/share/emerge-worklog"
MENU="$HOME/.local/share/applications"

if [ ! -x "$HERE/app/Emerge Worklog" ]; then
    echo "Run this from the extracted Emerge-Worklog folder (the one with install.sh in it)." >&2
    exit 1
fi

echo "Installing Emerge Worklog..."
rm -rf "$DEST"
mkdir -p "$DEST" "$MENU"
cp -a "$HERE/app/." "$DEST/"
cp "$HERE/icon.png" "$DEST/icon.png"

cat > "$MENU/emerge-worklog.desktop" <<EOF
[Desktop Entry]
Type=Application
Name=Emerge Worklog
Comment=Emerge Consulting Group work log
Exec="$DEST/Emerge Worklog"
Icon=$DEST/icon.png
Terminal=false
Categories=Office;
StartupWMClass=Emerge Worklog
EOF
chmod +x "$MENU/emerge-worklog.desktop"
command -v update-desktop-database >/dev/null && update-desktop-database "$MENU" >/dev/null 2>&1 || true

# Qt needs a few system libraries that most Ubuntu desktops already have.
missing=()
for lib in libxcb-cursor.so.0 libnss3.so libxkbcommon-x11.so.0; do
    ldconfig -p 2>/dev/null | grep -q "$lib" || missing+=("$lib")
done
if [ ${#missing[@]} -gt 0 ]; then
    echo
    echo "One more step: install a few system libraries the app needs:"
    echo "    sudo apt install libxcb-cursor0 libnss3 libxkbcommon-x11-0"
    echo
fi

echo "Done. Open Emerge Worklog from your app menu (press the Super key and type Emerge)."
