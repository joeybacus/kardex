#!/bin/zsh
# Double-click to open the Kardex Browser (macOS).
cd "$(dirname "$0")"
for py in /opt/anaconda3/bin/python3 /opt/homebrew/bin/python3 /usr/local/bin/python3 python3; do
  if command -v "$py" >/dev/null 2>&1 && "$py" -c "import tkinter" 2>/dev/null; then
    exec "$py" kardex_browser.py
  fi
done
echo "Python 3 with Tkinter was not found. Install it from https://www.python.org/downloads/"
read -k1
