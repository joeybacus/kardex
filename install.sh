#!/bin/bash
# Kardex Browser installer for macOS.
#
#   curl -fsSL https://joeybacus.github.io/kardex/install.sh | bash
#
# Downloads the latest Kardex Browser into ~/KardexBrowser (or $KARDEX_DIR) and
# builds "Kardex Browser.app" in ~/Applications, with a shortcut on the Desktop.
# The app is built on this Mac, so it has no "downloaded from the internet"
# quarantine flag and opens with a double-click, with no "Apple could not
# verify" warning. Run the same line again to update; your settings in
# ~/.kardex_browser are kept.
set -euo pipefail

DEST="${KARDEX_DIR:-$HOME/KardexBrowser}"
ZIP_URL="https://github.com/joeybacus/kardex/archive/refs/heads/main.zip"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

echo "Downloading Kardex Browser …"
curl -fsSL "$ZIP_URL" -o "$TMP/kardex.zip"
unzip -q "$TMP/kardex.zip" -d "$TMP"

mkdir -p "$DEST"
cp -R "$TMP"/kardex-main/. "$DEST"/
chmod +x "$DEST/Kardex Browser.command" "$DEST/kardex_browser.py"
# In case an older copy here came from a browser download:
xattr -dr com.apple.quarantine "$DEST" 2>/dev/null || true

chmod +x "$DEST/make_app.sh"

# The app, in ~/Applications so it shows in Launchpad and Spotlight.
APPS="${KARDEX_APPS_DIR:-$HOME/Applications}"
"$DEST/make_app.sh" "$APPS"
APP="$APPS/Kardex Browser.app"

# Replace the old Terminal shortcut with one to the app.
if [ -z "${KARDEX_NO_SHORTCUT:-}" ] && [ -d "$HOME/Desktop" ]; then
  rm -f "$HOME/Desktop/Kardex Browser.command"
  ln -sfn "$APP" "$HOME/Desktop/Kardex Browser"
  echo "Added \"Kardex Browser\" to your Desktop."
fi

echo "Installed in $APP"
echo "Tip: while it's open, right-click its Dock icon > Options > Keep in Dock."
if [ -z "${KARDEX_NO_OPEN:-}" ]; then
  open "$APP"
fi
