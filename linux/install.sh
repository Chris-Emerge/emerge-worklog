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

# Find system libraries the app's Qt files need but this PC doesn't have.
package_for() {
    case "$1" in
        libwayland-server.so.0) echo libwayland-server0 ;;
        libwayland-client.so.0) echo libwayland-client0 ;;
        libwayland-cursor.so.0) echo libwayland-cursor0 ;;
        libwayland-egl.so.1) echo libwayland-egl1 ;;
        libgbm.so.1) echo libgbm1 ;;
        libEGL.so.1) echo libegl1 ;;
        libGL.so.1) echo libgl1 ;;
        libOpenGL.so.0) echo libopengl0 ;;
        libxcb-cursor.so.0) echo libxcb-cursor0 ;;
        libxkbcommon.so.0) echo libxkbcommon0 ;;
        libxkbcommon-x11.so.0) echo libxkbcommon-x11-0 ;;
        libnss3.so) echo libnss3 ;;
        libnspr4.so) echo libnspr4 ;;
        libasound.so.2) if grep -qE 'VERSION_ID="(2[4-9])' /etc/os-release 2>/dev/null; then echo libasound2t64; else echo libasound2; fi ;;
        libXcomposite.so.1) echo libxcomposite1 ;;
        libXdamage.so.1) echo libxdamage1 ;;
        libXrandr.so.2) echo libxrandr2 ;;
        libXtst.so.6) echo libxtst6 ;;
        libxshmfence.so.1) echo libxshmfence1 ;;
        libdrm.so.2) echo libdrm2 ;;
        libfontconfig.so.1) echo libfontconfig1 ;;
        libdbus-1.so.3) echo libdbus-1-3 ;;
        libxcb-icccm.so.4) echo libxcb-icccm4 ;;
        libxcb-image.so.0) echo libxcb-image0 ;;
        libxcb-keysyms.so.1) echo libxcb-keysyms1 ;;
        libxcb-randr.so.0) echo libxcb-randr0 ;;
        libxcb-render-util.so.0) echo libxcb-render-util0 ;;
        libxcb-shape.so.0) echo libxcb-shape0 ;;
        libxcb-xinerama.so.0) echo libxcb-xinerama0 ;;
        libxcb-xkb.so.1) echo libxcb-xkb1 ;;
        *) echo "${1%%.so*}" ;;
    esac
}
QTLIB="$DEST/_internal/PyQt6/Qt6"
missing_libs="$(
    find "$QTLIB/lib" "$QTLIB/plugins/platforms" "$QTLIB/libexec" -type f \( -name '*.so*' -o -name 'QtWebEngineProcess' \) 2>/dev/null |
    while read -r f; do LD_LIBRARY_PATH="$QTLIB/lib:$DEST/_internal" ldd "$f" 2>/dev/null; done |
    awk '/not found/ {print $1}' | sort -u
)"
# Qt can show its window through X11 (xcb) or Wayland; only one is needed, so
# don't insist on libraries used by the other.
needed=()
for lib in $missing_libs; do
    case "$lib" in libQt6*|libicu*|libpython*) continue ;; esac   # bundled with the app
    needed+=("$(package_for "$lib")")
done

if [ ${#needed[@]} -gt 0 ]; then
    pkgs="$(printf '%s\n' "${needed[@]}" | sort -u | tr '\n' ' ')"
    echo
    echo "One more step: this PC is missing some system libraries the app needs. Run:"
    echo "    sudo apt install $pkgs"
    echo
fi

echo "Done. Open Emerge Worklog from your app menu (press the Super key and type Emerge)."
