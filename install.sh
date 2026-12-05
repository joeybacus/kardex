#!/bin/bash
# Kardex Browser installer for macOS.
#
#   curl -fsSL https://joeybacus.github.io/kardex/install.sh | bash
#
# Downloads the latest Kardex Browser into ~/KardexBrowser (or $KARDEX_DIR).
# Files fetched with curl don't get macOS's "downloaded from the internet"
# quarantine flag, so "Kardex Browser.command" then opens with a double-click,
# with no "Apple could not verify" warning. Run the same line again to update;
# your settings in ~/.kardex_browser are kept.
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

# A shortcut on the Desktop that opens the app.
if [ -z "${KARDEX_NO_SHORTCUT:-}" ] && [ -d "$HOME/Desktop" ]; then
  DESKTOP_LINK="$HOME/Desktop/Kardex Browser.command"
  printf '#!/bin/zsh\nexec "%s/Kardex Browser.command"\n' "$DEST" > "$DESKTOP_LINK"
  chmod +x "$DESKTOP_LINK"
  echo "Added \"Kardex Browser\" to your Desktop."
fi

echo "Installed in $DEST"
if [ -z "${KARDEX_NO_OPEN:-}" ]; then
  open "$DEST/Kardex Browser.command"
fi
