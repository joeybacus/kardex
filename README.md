# Kardex Browser

A small desktop program for doctors to see the nurses' **latest kardex** for every patient on their census. The kardex files come from the wards' Google Drive folders.

Website: https://joeybacus.github.io/kardex/

## What it does

- Reads your census, a Google Sheet or `.xlsx` with **column B = patient name** and **column C = hospital number**.
- Scans one or more kardex folders on Google Drive, one per ward computer, including subfolders such as monthly "ENDORSEMENT" folders. It reads `.xlsx` files and native Google Sheets.
- For each patient it opens the **newest** kardex:
  1. the date and time in the file name (`ACSU - 1 SANTOS, MARIO 12-05-2026 6AM.xlsx`), or
  2. the `DATE:` line written inside the kardex, for files named without a date and overwritten each shift, or
  3. Drive's last-edit date, for live Google Sheets whose `DATE:` line is blank.
- **Flags in red** any patient whose newest kardex is older than 24 hours (you can change this), or who has no kardex at all.
- Checks that the **hospital #** inside the kardex matches your census.
- Lets you step back through older versions, open a kardex in Excel or in Drive, and **search every kardex** by name.

## Install

1. Install **Python 3** from <https://www.python.org/downloads/>. On Windows, tick "Add Python to PATH".
2. Download this project ([ZIP](https://github.com/joeybacus/kardex/archive/refs/heads/main.zip)) and unzip it.
3. Double-click **`Kardex Browser.command`** (Mac) or **`Kardex Browser.bat`** (Windows).
   - On a Mac the first time, right-click, choose **Open**, then **Open** again.
   - The first run installs `openpyxl` automatically.

Or from a terminal:

```bash
python3 kardex_browser.py
```

## Set up

Click **Settings…** and paste:

- the **census** link, and
- one **kardex folder** link per line, one for each ward's Google Drive.

Each of these must be shared as **"Anyone with the link can view"**. No Google sign-in is used.

## Privacy

- This repository contains **no links and no patient data**.
- Your links are saved only on your computer in `~/.kardex_browser/config.json`.
- Downloaded kardex are cached in `~/.kardex_browser/cache`. Delete that folder any time.
- Anyone who has a folder's link can see what's in it. Share those links only with your team.

## Check the file-name parser

```bash
python3 kardex_browser.py --self-test
```
