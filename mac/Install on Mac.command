#!/bin/bash
# One-time setup of the Body Scan Tracker for the current Mac user.
# Run from Terminal:  bash "/path/to/Body-Scan-Tracker/mac/Install on Mac.command"
set -euo pipefail

SOURCE_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_DIR="$(dirname "$SOURCE_DIR")"
ASSETS_DIR="$REPO_DIR/assets"
APP_DIR="$HOME/Library/Application Support/Body Scan Tracker"
LAUNCHER="$HOME/Desktop/Update Body Scans.app"
OLD_LAUNCHER="$HOME/Desktop/Update Body Scans.command"
BUILD_DIR="$(mktemp -d)"
trap 'rm -rf "$BUILD_DIR"' EXIT
APP="$BUILD_DIR/Update Body Scans.app"

find_python() {
  local candidate
  # Skip /usr/bin/python3: it is Apple's older developer-tools Python.
  for candidate in \
    /Library/Frameworks/Python.framework/Versions/Current/bin/python3 \
    /Library/Frameworks/Python.framework/Versions/3.*/bin/python3 \
    /opt/homebrew/bin/python3 \
    /usr/local/bin/python3; do
    if [[ -x "$candidate" ]] &&
      "$candidate" -c 'import sys; sys.exit(sys.version_info < (3, 10))' 2>/dev/null; then
      printf '%s\n' "$candidate"
      return 0
    fi
  done
  return 1
}

# Replaces the generic AppleScript icon with icon-app.png (icon.png on Apple's icon grid).
apply_icon() {
  local iconset="$BUILD_DIR/icon.iconset" size
  mkdir -p "$iconset" || return 1
  for size in 16 32 128 256 512; do
    sips -z "$size" "$size" "$ASSETS_DIR/icon-app.png" \
      --out "$iconset/icon_${size}x${size}.png" >/dev/null &&
      sips -z $((size * 2)) $((size * 2)) "$ASSETS_DIR/icon-app.png" \
        --out "$iconset/icon_${size}x${size}@2x.png" >/dev/null || return 1
  done
  iconutil -c icns "$iconset" -o "$APP/Contents/Resources/applet.icns" || return 1
  # Newer macOS versions prefer an asset-catalog icon over applet.icns.
  rm -f "$APP/Contents/Resources/Assets.car"
  /usr/libexec/PlistBuddy -c "Delete :CFBundleIconName" "$APP/Contents/Info.plist" \
    >/dev/null 2>&1 || true
}

echo "Installing Body Scan Tracker"
echo "============================"

if ! PYTHON="$(find_python)"; then
  echo "Python 3.10 or newer is required."
  echo "Install it from https://www.python.org/downloads/macos/ and run this installer again."
  exit 1
fi
echo "Using $("$PYTHON" --version) at $PYTHON"

mkdir -p "$APP_DIR"
if [[ -f "$SOURCE_DIR/config.sh" ]]; then
  cp "$SOURCE_DIR/config.sh" "$APP_DIR/config.sh"
elif [[ ! -f "$APP_DIR/config.sh" ]]; then
  cp "$SOURCE_DIR/config.example.sh" "$SOURCE_DIR/config.sh"
  echo "Created mac/config.sh next to this installer."
  echo "Edit SHARE_URL and SCANS_SUBPATH in config.sh, then run this installer again."
  exit 1
fi
cp "$REPO_DIR/src/body_scan_tracker.py" "$REPO_DIR/requirements.txt" \
  "$SOURCE_DIR/update_body_scans.sh" "$APP_DIR/"
# Files copied from a download or network share can be flagged by Gatekeeper.
xattr -dr com.apple.quarantine "$APP_DIR" 2>/dev/null || true

echo "Creating a private Python environment..."
"$PYTHON" -m venv --clear "$APP_DIR/venv"
echo "Installing PDF and Excel libraries..."
"$APP_DIR/venv/bin/python" -m pip install --quiet --disable-pip-version-check \
  -r "$APP_DIR/requirements.txt"
"$APP_DIR/venv/bin/python" -c "import pymupdf, openpyxl"

echo "Building the Update Body Scans app..."
osacompile -o "$APP" "$SOURCE_DIR/Update Body Scans.applescript"
if ! apply_icon; then
  echo "Note: could not apply the app icon. Everything else is installed."
fi
# The bundle changed after osacompile signed it, so sign it again locally.
codesign --force --sign - "$APP" >/dev/null 2>&1 || true

rm -rf "$LAUNCHER"
mv "$APP" "$LAUNCHER"
rm -f "$OLD_LAUNCHER"

# A custom Finder icon shows icon.png as-is; newer macOS versions otherwise place
# app icons on a light tile.
icon_set="$(osascript -l JavaScript \
  -e 'ObjC.import("AppKit")' \
  -e 'function run(argv) {
        const image = $.NSImage.alloc.initWithContentsOfFile(argv[0]);
        return !image.isNil() && $.NSWorkspace.sharedWorkspace.setIconForFileOptions(image, argv[1], 0);
      }' \
  "$ASSETS_DIR/icon.png" "$LAUNCHER" 2>/dev/null || true)"
if [[ "$icon_set" != "true" ]]; then
  echo "Note: could not apply the Desktop icon. Everything else is installed."
fi

echo
echo "Done. Double-click \"Update Body Scans\" on your Desktop to update the workbook."
