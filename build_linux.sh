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

# Don't ship copies of libraries every Ubuntu desktop already has. Copies from
# the build machine (22.04) clash with newer Ubuntu's graphics drivers (seen as
# "Could not initialize GLX" on 24.04). The app still bundles its own Python,
# Qt and browser engine. install.sh names anything a PC is missing.
SYSTEM_LIBS='^lib(X[A-Za-z0-9]*|xcb.*|xkbcommon.*|xkbfile|GL.*|EGL|OpenGL|epoxy|gbm|drm.*|wayland-.*|glib-2\.0|gobject-2\.0|gio-2\.0|gmodule-2\.0|gthread-2\.0|gtk-3|gdk-3|gdk_pixbuf-2\.0|atk-1\.0|atk-bridge-2\.0|atspi|cairo|cairo-gobject|pango-1\.0|pangocairo-1\.0|pangoft2-1\.0|harfbuzz|fontconfig|freetype|fribidi|thai|datrie|graphite2|pixman-1|png16|jpeg|stdc\+\+|gcc_s|z|expat|ffi|dbus-1|systemd|udev|selinux|mount|blkid|pcre|pcre2-8|uuid|cap|md|bsd|cups|avahi-client|avahi-common|gssapi_krb5|krb5|krb5support|k5crypto|com_err|keyutils|gnutls|nettle|hogweed|gmp|tasn1|p11-kit|idn2|unistring|gcrypt|gpg-error|lz4|lzma|zstd|bz2|brotlidec|brotlicommon|asound)\.so'
removed=0
for f in "$APP/_internal"/lib*.so*; do
    b="$(basename "$f")"
    # Keep wheel-vendored copies (they carry a hash, e.g. libxcb-9065bb12.so).
    [[ "$b" =~ -[0-9a-f]{8}\.so ]] && continue
    if [[ "$b" =~ $SYSTEM_LIBS ]]; then rm -f "$f"; removed=$((removed + 1)); fi
done
# Qt's GTK theme plugin would pull GTK back in; the app doesn't use it.
rm -f "$APP/_internal/PyQt6/Qt6/plugins/platformthemes/libqgtk3.so"
echo "Left out $removed system libraries that Ubuntu provides."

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
