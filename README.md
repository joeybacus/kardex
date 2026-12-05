# Kardex Browser

A small Mac and Windows app for doctors to see the nurses' **latest kardex** for every patient on their census. The kardex files come from the wards' Google Drive folders.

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

### Mac, the easy way (no security warning)

Open **Terminal** and paste:

```bash
curl -fsSL https://joeybacus.github.io/kardex/install.sh | bash
```

This installs **Kardex Browser.app** in `~/Applications` (so it's in Launchpad and Spotlight), adds a shortcut to your Desktop and opens it. It's a normal Mac app with its own icon and no Terminal window; right-click its Dock icon → Options → **Keep in Dock** to pin it. Run the same line again any time to update; your settings are kept.

### Download the ZIP (Mac or Windows)

1. Install **Python 3** from <https://www.python.org/downloads/>. On Windows, tick "Add Python to PATH".
2. Download this project ([ZIP](https://github.com/joeybacus/kardex/archive/refs/heads/main.zip)) and unzip it.
3. Double-click **`Kardex Browser.command`** (Mac) or **`Kardex Browser.bat`** (Windows). The first run installs `openpyxl` automatically.
4. Mac, optional: to turn it into a proper app, open Terminal in the unzipped folder and run `./make_app.sh ~/Applications`.

### Mac: "Not Opened" / "Apple could not verify…"

macOS blocks programs downloaded from the internet that aren't from the App Store or signed by a registered developer. Either:

- follow **`MAC - READ ME FIRST.txt`** in the ZIP: two lines to paste into Terminal, one to remove the block from the `kardex-main` folder and one to build and open the app; or
- allow it once in System Settings:

1. Double-click `Kardex Browser.command`. When the warning appears, click **Done**.
2. Open **System Settings → Privacy & Security** and scroll down to **Security**.
3. Next to *"Kardex Browser.command" was blocked*, click **Open Anyway**, then **Open Anyway** again and enter your Mac password.

After that, double-clicking works normally. To skip the warning entirely, run it from Terminal instead:

```bash
python3 ~/Downloads/kardex-main/kardex_browser.py
```

### Windows: "Windows protected your PC"

Click **More info**, then **Run anyway**.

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

## Build the Mac app yourself

```bash
./make_app.sh ~/Applications
```

This makes `Kardex Browser.app` with its own icon (`icon.png`). It runs the Python 3 already on the Mac; errors are logged to `~/.kardex_browser/app.log`.

## Check the file-name parser

```bash
python3 kardex_browser.py --self-test
```
