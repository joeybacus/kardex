#!/bin/bash
# Build "Kardex Browser.app", a double-clickable Mac app, from this folder.
#
#   ./make_app.sh                 # builds ./Kardex Browser.app
#   ./make_app.sh ~/Applications  # builds ~/Applications/Kardex Browser.app
#
# The app carries its own copy of kardex_browser.py and runs it with the
# Python 3 already on this Mac (it needs tkinter). No Terminal window opens.
# install.sh runs this for you.
set -euo pipefail

SRC="$(cd "$(dirname "$0")" && pwd)"
OUT_DIR="${1:-$SRC}"
APP="$OUT_DIR/Kardex Browser.app"
VERSION="$(cd "$SRC" && git rev-parse --short HEAD 2>/dev/null || date +%Y.%m.%d)"

mkdir -p "$OUT_DIR"
rm -rf "$APP"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"

cp "$SRC/kardex_browser.py" "$APP/Contents/Resources/"
[ -f "$SRC/logo-mark.png" ] && cp "$SRC/logo-mark.png" "$APP/Contents/Resources/"

# Icon: icon.png (1024 px) -> AppIcon.icns, with tools built into macOS.
if [ -f "$SRC/icon.png" ] && command -v iconutil >/dev/null; then
  TMP="$(mktemp -d)"
  SET="$TMP/AppIcon.iconset"
  mkdir "$SET"
  for s in 16 32 128 256 512; do
    sips -z $s $s "$SRC/icon.png" --out "$SET/icon_${s}x${s}.png" >/dev/null
    sips -z $((s*2)) $((s*2)) "$SRC/icon.png" --out "$SET/icon_${s}x${s}@2x.png" >/dev/null
  done
  iconutil -c icns "$SET" -o "$APP/Contents/Resources/AppIcon.icns"
  rm -rf "$TMP"
fi

cat > "$APP/Contents/Info.plist" <<PLIST
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>CFBundleName</key><string>Kardex Browser</string>
  <key>CFBundleDisplayName</key><string>Kardex Browser</string>
  <key>CFBundleIdentifier</key><string>io.github.joeybacus.kardex</string>
  <key>CFBundleExecutable</key><string>Kardex Browser</string>
  <key>CFBundleIconFile</key><string>AppIcon</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>$VERSION</string>
  <key>CFBundleVersion</key><string>$VERSION</string>
  <key>LSMinimumSystemVersion</key><string>10.13</string>
  <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
PLIST

cat > "$APP/Contents/MacOS/Kardex Browser" <<'LAUNCHER'
#!/bin/bash
# Starts Kardex Browser with the first Python 3 on this Mac that has tkinter.
HERE="$(cd "$(dirname "$0")/../Resources" && pwd)"
LOG_DIR="$HOME/.kardex_browser"
LOG="$LOG_DIR/app.log"
mkdir -p "$LOG_DIR"
export PATH="/opt/homebrew/bin:/usr/local/bin:$PATH"

alert() {
  /usr/bin/osascript -e "display alert \"Kardex Browser\" message \"$1\" as critical" >/dev/null 2>&1
}

CANDIDATES=(
  /Library/Frameworks/Python.framework/Versions/Current/bin/python3
  /opt/homebrew/bin/python3
  /usr/local/bin/python3
  /opt/anaconda3/bin/python3
  "$HOME/anaconda3/bin/python3"
  "$HOME/miniconda3/bin/python3"
)
# Apple's /usr/bin/python3 only works once the Command Line Tools are installed;
# otherwise calling it pops up an installer, so check first.
if /usr/bin/xcode-select -p >/dev/null 2>&1; then CANDIDATES+=(/usr/bin/python3); fi

for py in "${CANDIDATES[@]}"; do
  if [ -x "$py" ] && "$py" -c "import tkinter" >/dev/null 2>&1; then
    {
      echo "--- $(date '+%Y-%m-%d %H:%M:%S')  $py"
    } >> "$LOG"
    exec "$py" "$HERE/kardex_browser.py" >> "$LOG" 2>&1
  fi
done

alert "Python 3 was not found on this Mac. Install it from python.org/downloads, then open Kardex Browser again."
/usr/bin/open "https://www.python.org/downloads/"
exit 1
LAUNCHER
chmod +x "$APP/Contents/MacOS/Kardex Browser"

# Built locally, so no quarantine flag; clear any left from a downloaded copy.
xattr -dr com.apple.quarantine "$APP" 2>/dev/null || true
# Ad-hoc signature keeps newer macOS versions happy on Apple silicon.
codesign --force --deep --sign - "$APP" >/dev/null 2>&1 || true

echo "Built $APP"
