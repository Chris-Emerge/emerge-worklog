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
# Ubuntu names library packages after the library: libfoo.so.2 -> libfoo2,
# libfoo-1.so.3 -> libfoo-1-3, always lowercase. Ubuntu 24.04 added "t64" to
# some names, so each guess is checked against Ubuntu's package list.
package_for() {
    local lib="$1" name ver pkg
    name="${lib%%.so*}"
    ver="${lib#*.so}"; ver="${ver#.}"; ver="${ver%%.*}"
    if [ -z "$ver" ]; then pkg="$name"
    elif [[ "$name" =~ [0-9]$ ]]; then pkg="$name-$ver"
    else pkg="$name$ver"; fi
    pkg="$(echo "$pkg" | tr '[:upper:]' '[:lower:]')"
    if command -v apt-cache >/dev/null; then
        if apt-cache show "$pkg" >/dev/null 2>&1; then :
        elif apt-cache show "${pkg}t64" >/dev/null 2>&1; then pkg="${pkg}t64"
        else
            # Fall back to asking which package provides the file.
            local hit
            hit="$(apt-file search -l "/$lib" 2>/dev/null | head -n 1 || true)"
            [ -n "$hit" ] && pkg="$hit"
        fi
    fi
    echo "$pkg"
}
QT="$DEST/_internal/PyQt6/Qt6"
# Only the files the app actually loads (not every optional part of Qt).
scan_files() {
    echo "$DEST/Emerge Worklog"
    find "$DEST/_internal" -maxdepth 1 -name 'libpython*.so*'
    find "$DEST/_internal" -path '*lib-dynload*' -name '*.so'
    find "$DEST/_internal/PIL" -name '*.so' 2>/dev/null
    for m in QtCore QtGui QtWidgets QtNetwork QtWebEngineCore QtWebEngineWidgets QtWebChannel QtPrintSupport; do
        find "$DEST/_internal/PyQt6" -maxdepth 1 -name "$m.*so"
    done
    for m in Core Gui Widgets Network DBus OpenGL PrintSupport Qml QmlModels Quick QuickWidgets Positioning \
             WebChannel WebEngineCore WebEngineWidgets XcbQpa WaylandClient; do
        find "$QT/lib" "$DEST/_internal" -maxdepth 1 -name "libQt6$m.so*"
    done
    find "$QT/plugins/platforms" "$QT/plugins/xcbglintegrations" -name '*.so' 2>/dev/null
    find "$QT/libexec" -name 'QtWebEngineProcess' 2>/dev/null
}
missing_libs="$(
    scan_files | sort -u | while read -r f; do
        [ -f "$f" ] && LD_LIBRARY_PATH="$QT/lib:$DEST/_internal" ldd "$f" 2>/dev/null
    done | awk '/not found/ {print $1}' | sort -u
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
