#!/usr/bin/env python3
"""Kardex Browser — view the nurses' latest kardex for each patient on my census.

How it works
  * My census (a Google Sheet or .xlsx, shared "anyone with the link"):
      column B = patient name, column C = hospital number.
  * One or more kardex folders on Google Drive (one per ward computer), shared
    "anyone with the link". Subfolders (e.g. "ENDORSEMENT DECEMBER 2026") are
    scanned too. Each kardex file name contains the patient's last name and the
    date/time it was updated, e.g. "ACSU - 1 SANTOS, MARIO 12-05-2026 6AM.xlsx".
  * For each census patient the newest kardex (by the date/time written in the
    file name) is found, downloaded and shown. The hospital number written inside
    the kardex is checked against the census.
  * The "Search all kardex" tab lets me look up any patient who has a kardex.

Privacy: no links or patient data live in this file. Links are typed into the
app and saved in ~/.kardex_browser/config.json; downloaded kardex are cached in
~/.kardex_browser/cache (delete that folder any time).

Needs: Python 3.9+ with tkinter, and openpyxl (pip install openpyxl).
"""
from __future__ import annotations

import html
import queue
import json
import os
import re
import subprocess
import sys
import threading
import unicodedata
import urllib.request
import webbrowser
from dataclasses import dataclass, field
from datetime import datetime, time as dt_time
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, simpledialog, ttk

try:
    import openpyxl
except ImportError:  # pragma: no cover — first run on a new computer
    import subprocess as _sp
    print("Installing openpyxl (needed to read Excel files) …")
    try:
        _sp.check_call([sys.executable, "-m", "pip", "install", "--user", "openpyxl"])
        import openpyxl
    except Exception:
        _msg = f"Could not install openpyxl. In Terminal, run:\n\n{sys.executable} -m pip install openpyxl"
        print(_msg)
        try:  # opened as an app there is no Terminal window, so show it too
            _r = tk.Tk(); _r.withdraw()
            messagebox.showerror("Kardex Browser", _msg)
        except Exception:
            pass
        sys.exit(1)

APP_DIR = Path.home() / ".kardex_browser"
CACHE_DIR = APP_DIR / "cache"
CONFIG_PATH = APP_DIR / "config.json"
UA = {"User-Agent": "Mozilla/5.0 (KardexBrowser)"}
SPREADSHEET_EXT = (".xlsx", ".xlsm")
MAX_FOLDER_DEPTH = 3
OLD_AFTER_HOURS = 24      # latest kardex older than this is flagged OLD (changeable in Settings)
FUTURE_SLACK_HOURS = 2    # file-name dates later than now + this are treated as typos
INSIDE_SLACK_HOURS = 12   # nurses often fill in the coming shift early ("DATE: 12/05 10PM-6AM")
# Drive's folder listing shows "last modified" as a date in US Pacific time (16 h behind
# Manila). A file shown as "Dec 2" was saved at latest Dec 3 ~4 PM Manila time, so the
# app uses that most generous moment — it never calls a kardex older than it might be.
DRIVE_DATE_LEEWAY_HOURS = 40

# ----------------------------------------------------------------------------
# Google Drive access (public "anyone with the link" items, no login needed)
# ----------------------------------------------------------------------------

_SSL_CTX = None


def ssl_context():
    """Certificates for https downloads.

    Python from python.org on a Mac ships without trusted root certificates until its
    "Install Certificates" step is run, which gives CERTIFICATE_VERIFY_FAILED. So use
    certifi's certificates when available, otherwise the Mac's own system roots."""
    global _SSL_CTX
    if _SSL_CTX is not None:
        return _SSL_CTX
    import ssl
    try:
        import certifi
        _SSL_CTX = ssl.create_default_context(cafile=certifi.where())
        return _SSL_CTX
    except Exception:  # noqa: BLE001
        pass
    ctx = ssl.create_default_context()
    if sys.platform == "darwin" and not ctx.get_ca_certs():
        pem = APP_DIR / "macos-root-certificates.pem"
        try:
            APP_DIR.mkdir(parents=True, exist_ok=True)
            out = subprocess.run(
                ["/usr/bin/security", "find-certificate", "-a", "-p",
                 "/System/Library/Keychains/SystemRootCertificates.keychain"],
                capture_output=True, check=True, timeout=30).stdout
            pem.write_bytes(out)
            ctx.load_verify_locations(cafile=str(pem))
        except Exception:  # noqa: BLE001
            pass
    _SSL_CTX = ctx
    return ctx


def http_get(url: str, timeout: int = 60) -> bytes:
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout, context=ssl_context()) as r:
        return r.read()


def drive_id_from_url(url: str) -> tuple[str, str]:
    """Return (kind, id) where kind is 'folder', 'sheet', 'file' or 'local'."""
    url = url.strip()
    if os.path.exists(os.path.expanduser(url)):
        return "local", os.path.expanduser(url)
    m = re.search(r"/folders/([\w-]+)", url)
    if m:
        return "folder", m.group(1)
    m = re.search(r"/spreadsheets/d/([\w-]+)", url)
    if m:
        return "sheet", m.group(1)
    m = re.search(r"/file/d/([\w-]+)", url) or re.search(r"[?&]id=([\w-]+)", url)
    if m:
        return "file", m.group(1)
    if re.fullmatch(r"[\w-]{20,}", url):
        return "folder", url
    raise ValueError("Not a Google Drive / Sheets link or a file on this Mac.")


@dataclass
class DriveItem:
    id: str
    name: str
    is_folder: bool
    path: str = ""  # folder path inside the root, for display
    kind: str = "file"  # "file" (uploaded file), "sheet" (Google Sheet), "doc" (other Google file)
    modified: str = ""  # Drive's "last modified" text, e.g. "Dec 2" or "3:53 AM"


def list_folder(folder_id: str) -> list[DriveItem]:
    page = http_get(f"https://drive.google.com/embeddedfolderview?id={folder_id}").decode("utf-8", "replace")
    items = []
    for block in page.split('<div class="flip-entry" id="entry-')[1:]:
        m = re.match(r'([\w-]+)".*?<a href="([^"]*)".*?flip-entry-title">([^<]*)<', block, re.S)
        if not m:
            continue
        fid, href, title = m.group(1), m.group(2), html.unescape(m.group(3)).strip()
        mm = re.search(r'flip-entry-last-modified"><div>([^<]*)<', block)
        modified = html.unescape(mm.group(1)).strip() if mm else ""
        kind = ("sheet" if "/spreadsheets/" in href else
                "doc" if "docs.google.com" in href else "file")
        items.append(DriveItem(fid, title, "/folders/" in href, kind=kind, modified=modified))
    return items


def walk_folder(folder_id: str, path: str = "", depth: int = 0, progress=None) -> list[DriveItem]:
    """List every file under a folder; subfolders are read in parallel."""
    from concurrent.futures import ThreadPoolExecutor
    if progress:
        progress(f"Reading folder {path or '(top)'} …")
    out, subs = [], []
    for it in list_folder(folder_id):
        if it.is_folder:
            if depth < MAX_FOLDER_DEPTH:
                subs.append(it)
        else:
            it.path = path
            out.append(it)
    if subs:
        with ThreadPoolExecutor(max_workers=8) as ex:
            for res in ex.map(lambda f: walk_folder(f.id, f"{path}/{f.name}".strip("/"), depth + 1, progress), subs):
                out += res
    return out


def download_item(item: "DriveItem", force: bool = False) -> Path:
    return download_file(item.id, export_sheet=(item.kind == "sheet"), force=force)


def download_file(file_id: str, export_sheet: bool = False, force: bool = False) -> Path:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    dest = CACHE_DIR / f"{file_id}.xlsx"
    if dest.exists() and not force:
        return dest
    if export_sheet:
        url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"
    else:
        url = f"https://drive.google.com/uc?export=download&id={file_id}"
    data = http_get(url)
    if not data.startswith(b"PK"):
        raise RuntimeError("Google did not send a spreadsheet. Is the file shared "
                           "as 'Anyone with the link'?")
    dest.write_bytes(data)
    return dest


# ----------------------------------------------------------------------------
# File-name parsing and name matching
# ----------------------------------------------------------------------------

def norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9 ,]", " ", s.upper())


SUFFIXES = {"JR", "SR", "II", "III", "IV", "MA", "MARIA"}
DATE_RE = re.compile(r"(?<!\d)(\d{1,2})\s*[-./]+\s*(\d{1,2})\s*(?:[-./]+|\s)\s*(\d{4}|\d{2})(?!\d)")
TIME_RE = re.compile(r"(?<!\d)(\d{1,2})(?:[ :.]?(\d{2}))?\s*(AM|PM|NN|MN)\b", re.I)


@dataclass
class Kardex:
    item: DriveItem
    ward: str
    bed: str
    last: str
    first: str
    when: datetime | None
    inside_when: datetime | None = None   # from the DATE: line inside the kardex
    inside_checked: bool = False
    inside_text: str = ""
    not_kardex: bool = False

    @property
    def name_date_ok(self) -> bool:
        return bool(self.when) and not self.future

    @property
    def needs_inside_date(self) -> bool:
        return not self.name_date_ok and not self.inside_checked

    @property
    def date_source(self) -> str:
        """Where the kardex's date comes from: 'name', 'inside', 'drive' or ''."""
        if self.name_date_ok:
            return "name"
        if self.inside_when and (self.inside_when - datetime.now()).total_seconds() <= INSIDE_SLACK_HOURS * 3600:
            return "inside"
        if self.inside_checked and parse_drive_modified(self.item.modified):
            return "drive"
        return ""

    @property
    def effective(self) -> datetime | None:
        """Date used for sorting/age: the file name's, else the DATE: line inside the kardex,
        else (for live Google Sheets with a blank DATE:) Drive's last-modified date."""
        src = self.date_source
        if src == "name":
            return self.when
        if src == "inside":
            return self.inside_when
        if src == "drive":
            return parse_drive_modified(self.item.modified)
        return None

    @property
    def display_name(self) -> str:
        return f"{self.last}, {self.first}".strip(", ")

    @property
    def future(self) -> bool:
        """File-name date is in the future: almost surely a typo by the nurse."""
        return bool(self.when) and (self.when - datetime.now()).total_seconds() > FUTURE_SLACK_HOURS * 3600

    @property
    def when_text(self) -> str:
        e, src = self.effective, self.date_source
        if e is None:
            if self.needs_inside_date:
                return (f"Drive: {self.item.modified} · open to read kardex date" if self.item.modified
                        else "date in kardex (not read yet)")
            return "no date in file name, kardex or Drive"
        if src == "inside":
            shift = re.sub(r"^.*?\d{1,2}\s*[-./]+\s*\d{1,2}\s*(?:[-./]+|\s)\s*\d{2,4}", "", self.inside_text).strip()
            return e.strftime("%b %d, %Y") + (f" {shift}" if shift else "") + " (in kardex)"
        if src == "drive":
            return f"{self.item.modified} (Drive last edit; kardex DATE blank)"
        return e.strftime("%b %d, %Y %I:%M %p")

    def age_hours(self) -> float | None:
        e = self.effective
        if e is None:
            return None
        return max(0.0, (datetime.now() - e).total_seconds() / 3600)

    def age_text(self) -> str:
        h = self.age_hours()
        if h is None:
            return "unknown"
        if h < 1:
            return "<1 h"
        if h < 48:
            return f"{h:.0f} h"
        return f"{h / 24:.0f} days"

    def is_old(self, limit_hours: float) -> bool:
        h = self.age_hours()
        return h is None or h > limit_hours


def newest_first(k: "Kardex"):
    """Sort key: by file-name date, or the date inside the kardex; undated files last."""
    e = k.effective
    return (1, e) if e else (0, datetime.min)


def parse_kardex_name(item: DriveItem) -> Kardex | None:
    name = item.name.strip()
    is_sheet = item.kind == "sheet"
    if name.startswith("~") or not (is_sheet or name.lower().endswith(SPREADSHEET_EXT)):
        return None
    stem = re.sub(r"\.(xlsx|xlsm)$", "", name, flags=re.I)
    stem = re.sub(r"^\s*copy of\s+", "", stem, flags=re.I)
    stem = re.sub(r"^\s*kardex\b\s*[-:]?\s*", "", stem, flags=re.I)   # "KARDEX  CASTRO"
    stem = re.sub(r"\s*[-:]?\s*\bkardex\s*$", "", stem, flags=re.I)   # "CASTRO KARDEX"

    when = None
    dm = DATE_RE.search(stem)
    if dm:
        mo, dy, yr = (int(x) for x in dm.groups())
        yr += 2000 if yr < 100 else 0
        hour = minute = 0
        tm = TIME_RE.search(stem, dm.end())
        if tm:
            hour, minute = int(tm.group(1)) % 12, int(tm.group(2) or 0)
            ap = tm.group(3).upper()
            if ap == "PM" or (ap == "NN"):
                hour = hour + 12 if ap == "PM" else 12
        try:
            when = datetime(yr, mo, dy, hour, minute)
        except ValueError:
            when = None
        name_part = stem[: dm.start()]
        if not re.search(r"[A-Za-z]{2}", name_part):  # date first: "11/11/26 FLORES"
            name_part = TIME_RE.sub(" ", stem[dm.end():])
    else:
        name_part = stem

    # Leading ward / bed, e.g. "ACSU - 1 ", "ACSU 6 - ", "NCCU-3 ", "BED 4 "
    ward, bed = "", ""
    wm = re.match(r"\s*([A-Za-z]{2,6})?\s*-?\s*(?:BED\s*)?(\d{1,3})\s*-?\s*", name_part, re.I)
    if wm and wm.group(2):
        ward, bed = (wm.group(1) or "").upper(), wm.group(2)
        name_part = name_part[wm.end():]
    clean = norm(name_part).strip(" ,")
    if not clean:
        return None
    if "," in clean:
        last, first = clean.split(",", 1)
    else:
        parts = clean.split()
        last, first = parts[0], " ".join(parts[1:])
    last = " ".join(t for t in last.split() if t not in SUFFIXES) or last.strip()
    return Kardex(item, ward or item.path, bed, last.strip(), " ".join(first.split()), when)


def split_census_name(name: str) -> tuple[str, str]:
    name = re.sub(r"\b\d{1,3}\s*(?:y/?o)?\s*/?\s*[MF]\b", " ", name, flags=re.I)  # "52/M", "60 F"
    clean = norm(name).strip(" ,")
    if "," in clean:
        last, first = clean.split(",", 1)
    else:
        parts = clean.split()
        # Census without a comma: assume "FIRST ... LAST"? Most PH censuses use LAST, FIRST.
        last, first = (parts[0], " ".join(parts[1:])) if parts else ("", "")
    last = " ".join(t for t in last.split() if t not in SUFFIXES) or last.strip()
    return last.strip(), " ".join(first.split())


def first_token(s: str) -> str:
    toks = [t for t in s.split() if t not in SUFFIXES and len(t) > 1]
    return toks[0] if toks else ""


def same_person(k: Kardex, last: str, first: str) -> bool:
    if k.last.replace(" ", "") != last.replace(" ", ""):
        return False
    a, b = first_token(k.first), first_token(first)
    return not a or not b or a.startswith(b) or b.startswith(a)


def group_key(k: Kardex) -> str:
    return f"{k.last.replace(' ', '')}|{first_token(k.first)}"


# ----------------------------------------------------------------------------
# Reading workbooks
# ----------------------------------------------------------------------------

def read_census(path: Path, sheet: str | None) -> list[tuple[str, str]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb.worksheets[0]
    patients = []
    for row in ws.iter_rows(min_col=2, max_col=3, values_only=True):
        name, hosp = (row + (None, None))[:2]
        if not name or not str(name).strip():
            continue
        name = str(name).strip()
        hosp = re.sub(r"\.0$", "", str(hosp).strip()) if hosp is not None else ""
        if re.search(r"\bname\b|patient", name, re.I) and not re.search(r"\d", hosp):
            continue  # header row
        if not re.search(r"[A-Za-z]{2}", name) or not re.search(r"[A-Za-z]{2}.*[A-Za-z]{2}", name):
            continue  # a date, number or other non-patient row
        patients.append((name, hosp))
    wb.close()
    return patients


HOSP_RE = re.compile(r"hosp(?:ital)?\.?\s*(?:#|no\.?|number)\s*:?\s*([0-9][0-9-]*)", re.I)


def read_kardex(path: Path) -> tuple[str, dict]:
    """Return (text rendering, facts) for a kardex workbook."""
    wb = openpyxl.load_workbook(path, data_only=True)
    facts: dict = {}
    out = []
    for ws in wb.worksheets:
        if len(wb.worksheets) > 1:
            out.append(f"══ Sheet: {ws.title} ══")
        for row in ws.iter_rows():
            left, right = [], []
            for c in row:
                v = c.value
                if v is None or str(v).strip() == "":
                    continue
                if isinstance(v, datetime):
                    v = v.strftime("%m/%d/%Y %I:%M%p").replace(" 12:00AM", "")
                elif isinstance(v, dt_time):
                    v = v.strftime("%I:%M%p")
                text = " ".join(str(v).split())
                (left if c.column <= 4 else right).append(text)
                low = text.lower()
                m = HOSP_RE.search(text)
                if m and "hosp" not in facts:
                    facts["hosp"] = m.group(1).replace("-", "")
                if "diagnosis" in low and "dx" not in facts:
                    facts["dx"] = text.split(":", 1)[-1].strip()
                if re.match(r"date\s*:", low) and "date" not in facts:
                    facts["date"] = None  # filled from the whole left half of this row below
            if facts.get("date", "") is None:
                facts["date"] = re.sub(r"^date\s*:\s*", "", "  ".join(left), flags=re.I).strip()
            if left or right:
                l = "   ".join(left)
                out.append(f"{l:<58} │ {'   '.join(right)}" if right else l)
    wb.close()
    return "\n".join(out), facts


MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def parse_drive_modified(text: str) -> datetime | None:
    """Latest possible local time for Drive's 'last modified' text (see DRIVE_DATE_LEEWAY_HOURS)."""
    from datetime import timedelta
    text = (text or "").strip()
    now = datetime.now()
    if re.fullmatch(r"\d{1,2}:\d{2}\s*[AP]M", text, re.I):  # modified today (US time)
        return now
    m = re.fullmatch(r"([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2})(?:,\s*(\d{4}))?", text)
    if m and m.group(1).lower() in MONTHS:
        mo, dy = MONTHS[m.group(1).lower()], int(m.group(2))
        yr = int(m.group(3)) if m.group(3) else now.year
        try:
            d = datetime(yr, mo, dy)
        except ValueError:
            return None
        if not m.group(3) and d > now + timedelta(days=1):
            d = d.replace(year=yr - 1)
    else:
        m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", text)
        if not m:
            return None
        mo, dy, yr = (int(x) for x in m.groups())
        try:
            d = datetime(yr + (2000 if yr < 100 else 0), mo, dy)
        except ValueError:
            return None
    return min(now, d + timedelta(hours=DRIVE_DATE_LEEWAY_HOURS))


def parse_inside_date(text: str) -> datetime | None:
    """Date (and shift time if written) from the kardex's own 'DATE:' line."""
    dm = DATE_RE.search(text or "")
    if not dm:
        return None
    mo, dy, yr = (int(x) for x in dm.groups())
    hour = minute = 0
    tm = TIME_RE.search(text, dm.end())
    if tm:
        hour, minute = int(tm.group(1)) % 12, int(tm.group(2) or 0)
        ap = tm.group(3).upper()
        hour = hour + 12 if ap == "PM" else (12 if ap == "NN" else hour)
    try:
        return datetime(yr + (2000 if yr < 100 else 0), mo, dy, hour, minute)
    except ValueError:
        return None


def same_hosp(a: str, b: str) -> bool:
    a, b = re.sub(r"\D", "", a or ""), re.sub(r"\D", "", b or "")
    return bool(a) and a.lstrip("0") == b.lstrip("0")


# ----------------------------------------------------------------------------
# Config
# ----------------------------------------------------------------------------

def load_config() -> dict:
    try:
        return json.loads(CONFIG_PATH.read_text())
    except Exception:
        return {"census": "", "census_sheet": "", "folders": []}


def save_config(cfg: dict) -> None:
    APP_DIR.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(json.dumps(cfg, indent=2))
    os.chmod(CONFIG_PATH, 0o600)


# ----------------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------------

@dataclass
class Patient:
    name: str
    hosp: str
    last: str
    first: str
    versions: list[Kardex] = field(default_factory=list)  # newest first
    status: str = ""


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Bacus Kardex Browser")
        self.geometry("1350x800")
        self.cfg = load_config()
        self.kardex: list[Kardex] = []
        self.patients: list[Patient] = []
        self.groups: dict[str, list[Kardex]] = {}
        self.facts_cache: dict[str, dict] = {}
        self.current_versions: list[Kardex] = []
        self.current_hosp = ""
        self._q: queue.Queue = queue.Queue()
        self._build()
        self._pump()
        if not self.cfg.get("folders"):
            self.after(200, self.settings_dialog)
        else:
            self.after(200, self.refresh)

    # ---------- layout ----------
    def _build(self):
        top = ttk.Frame(self, padding=6)
        top.pack(fill="x")
        # Logo: window/Dock icon, plus a small mark at the left of the toolbar.
        self._logo = None
        logo_path = Path(__file__).with_name("logo-mark.png")
        if logo_path.exists():
            try:
                big = tk.PhotoImage(file=str(logo_path))
                self.iconphoto(True, big)
                self._logo = big.subsample(max(1, big.height() // 30))
                ttk.Label(top, image=self._logo).pack(side="left", padx=(0, 6))
                ttk.Label(top, text="Bacus Kardex Browser", font=("Helvetica", 14, "bold"),
                          foreground="#1c4f86").pack(side="left", padx=(0, 14))
            except tk.TclError:
                pass
        ttk.Button(top, text="⟳ Refresh", command=self.refresh).pack(side="left")
        ttk.Button(top, text="Settings…", command=self.settings_dialog).pack(side="left", padx=6)
        self.status = tk.StringVar(value="")
        ttk.Label(top, textvariable=self.status, foreground="#555").pack(side="left", padx=10)

        pan = ttk.PanedWindow(self, orient="horizontal")
        pan.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        self.tabs = ttk.Notebook(pan)
        pan.add(self.tabs, weight=2)

        # My patients
        f1 = ttk.Frame(self.tabs)
        self.tabs.add(f1, text="My patients")
        cols = ("name", "hosp", "ward", "latest", "age", "check")
        self.tree = ttk.Treeview(f1, columns=cols, show="headings", selectmode="browse")
        for c, w, t in [("name", 200, "Patient"), ("hosp", 80, "Hosp #"), ("ward", 70, "Ward/Bed"),
                        ("latest", 190, "Latest kardex"), ("age", 90, "Age"), ("check", 140, "Hosp # check")]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w")
        self.tree.tag_configure("none", foreground="#b00")
        self.tree.tag_configure("warn", foreground="#b60")
        self.tree.tag_configure("old", background="#ffd6d6", foreground="#900")
        sb = ttk.Scrollbar(f1, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", self.on_patient)

        # Search
        f2 = ttk.Frame(self.tabs)
        self.tabs.add(f2, text="Search all kardex")
        sf = ttk.Frame(f2, padding=(0, 4))
        sf.pack(fill="x")
        ttk.Label(sf, text="Name:").pack(side="left")
        self.q = tk.StringVar()
        e = ttk.Entry(sf, textvariable=self.q)
        e.pack(side="left", fill="x", expand=True, padx=4)
        self.q.trace_add("write", lambda *_: self.do_search())
        cols2 = ("name", "ward", "latest", "age", "count")
        self.stree = ttk.Treeview(f2, columns=cols2, show="headings", selectmode="browse")
        for c, w, t in [("name", 230, "Patient (from file name)"), ("ward", 80, "Ward/Bed"),
                        ("latest", 190, "Latest kardex"), ("age", 80, "Age"), ("count", 50, "Files")]:
            self.stree.heading(c, text=t)
            self.stree.column(c, width=w, anchor="w")
        self.stree.tag_configure("old", foreground="#999")
        self.stree.pack(fill="both", expand=True)
        self.stree.bind("<<TreeviewSelect>>", self.on_search_pick)

        # Viewer
        right = ttk.Frame(pan)
        pan.add(right, weight=3)
        bar = ttk.Frame(right)
        bar.pack(fill="x")
        ttk.Label(bar, text="Version:").pack(side="left")
        self.ver = ttk.Combobox(bar, state="readonly", width=60)
        self.ver.pack(side="left", padx=4)
        self.ver.bind("<<ComboboxSelected>>", lambda e: self.show_version(self.ver.current()))
        ttk.Button(bar, text="Open in Excel", command=self.open_local).pack(side="left", padx=2)
        ttk.Button(bar, text="Open in Drive", command=self.open_drive).pack(side="left", padx=2)
        self.info = tk.StringVar()
        self.banner = tk.Label(right, text="", bg="#c00", fg="white", font=("Helvetica", 14, "bold"),
                               anchor="w", padx=8, pady=4)
        self.info_label = ttk.Label(right, textvariable=self.info, foreground="#036", padding=(0, 4))
        self.info_label.pack(fill="x")
        self.text = tk.Text(right, wrap="none", font=("Menlo", 12))
        ys = ttk.Scrollbar(right, command=self.text.yview)
        xs = ttk.Scrollbar(right, orient="horizontal", command=self.text.xview)
        self.text.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        xs.pack(side="bottom", fill="x")
        ys.pack(side="right", fill="y")
        self.text.pack(fill="both", expand=True)

    # ---------- helpers ----------
    def ui(self, fn):
        """Run fn on the Tk main thread (safe to call from worker threads)."""
        self._q.put(fn)

    def _pump(self):
        try:
            while True:
                self._q.get_nowait()()
        except queue.Empty:
            pass
        self.after(80, self._pump)

    def bg(self, fn, done=None, err_title="Error"):
        def run():
            try:
                res = fn()
                if done:
                    self.ui(lambda: done(res))
            except Exception as ex:  # noqa: BLE001
                msg = str(ex)
                self.ui(lambda: (self.set_status(""), messagebox.showerror(err_title, msg)))
        threading.Thread(target=run, daemon=True).start()

    def set_status(self, s):
        self.status.set(s)

    def progress(self, s):
        self.ui(lambda: self.set_status(s))

    # ---------- settings ----------
    def settings_dialog(self):
        d = tk.Toplevel(self)
        d.title("Settings")
        d.transient(self)
        d.grab_set()
        frm = ttk.Frame(d, padding=12)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Census link (Google Sheet, Drive .xlsx, or a file on this Mac).\n"
                            "Column B = name, column C = hospital number.").pack(anchor="w")
        census = tk.StringVar(value=self.cfg.get("census", ""))
        ttk.Entry(frm, textvariable=census, width=90).pack(fill="x", pady=(2, 6))
        ttk.Label(frm, text="Census tab name (blank = first tab):").pack(anchor="w")
        sheet = tk.StringVar(value=self.cfg.get("census_sheet", ""))
        ttk.Entry(frm, textvariable=sheet, width=30).pack(anchor="w", pady=(2, 10))
        ttk.Label(frm, text="Flag a kardex as OLD when its newest version is older than (hours):").pack(anchor="w")
        old_h = tk.StringVar(value=str(self.cfg.get("old_after_hours") or OLD_AFTER_HOURS))
        ttk.Entry(frm, textvariable=old_h, width=8).pack(anchor="w", pady=(2, 10))
        ttk.Label(frm, text="Kardex folder links — one per line (one per ward's Google Drive).\n"
                            "Subfolders such as monthly ENDORSEMENT folders are included.").pack(anchor="w")
        folders = tk.Text(frm, height=6, width=90)
        folders.insert("1.0", "\n".join(self.cfg.get("folders", [])))
        folders.pack(fill="x", pady=(2, 8))
        ttk.Label(frm, text="Items must be shared as “Anyone with the link can view”. "
                            f"Saved only on this Mac in {CONFIG_PATH}.", foreground="#666").pack(anchor="w")

        def save():
            fl = [l.strip() for l in folders.get("1.0", "end").splitlines() if l.strip()]
            try:
                for l in fl:
                    if drive_id_from_url(l)[0] != "folder":
                        raise ValueError(f"Not a folder link:\n{l}")
                if census.get().strip():
                    drive_id_from_url(census.get())
            except ValueError as ex:
                messagebox.showerror("Check the links", str(ex), parent=d)
                return
            try:
                hrs = float(old_h.get())
            except ValueError:
                messagebox.showerror("Check the hours", "Enter a number of hours, e.g. 24.", parent=d)
                return
            self.cfg.update(census=census.get().strip(), census_sheet=sheet.get().strip(), folders=fl,
                            old_after_hours=hrs)
            save_config(self.cfg)
            d.destroy()
            self.refresh()

        b = ttk.Frame(frm)
        b.pack(fill="x")
        ttk.Button(b, text="Save", command=save).pack(side="right")
        ttk.Button(b, text="Cancel", command=d.destroy).pack(side="right", padx=6)

    # ---------- loading ----------
    def refresh(self):
        cfg = dict(self.cfg)
        self.facts_cache = {}

        def work():
            items = []
            for url in cfg.get("folders", []):
                items += walk_folder(drive_id_from_url(url)[1], progress=self.progress)
            kardex = [k for k in (parse_kardex_name(i) for i in items) if k]
            census = []
            if cfg.get("census"):
                self.progress("Reading census …")
                kind, ident = drive_id_from_url(cfg["census"])
                if kind == "local":
                    path = Path(ident)
                elif kind == "folder":
                    raise RuntimeError("The census link is a folder. Paste the link of the census "
                                       "spreadsheet itself.")
                else:
                    path = download_file(ident, export_sheet=(kind == "sheet"), force=True)
                census = read_census(path, cfg.get("census_sheet"))
            return kardex, census

        self.set_status("Loading …")
        self.bg(work, self.loaded, "Could not load")

    def loaded(self, res):
        self.kardex, census = res
        newest = newest_first
        self.groups = {}
        for k in sorted(self.kardex, key=newest, reverse=True):
            self.groups.setdefault(group_key(k), []).append(k)

        self.patients = []
        for name, hosp in census:
            last, first = split_census_name(name)
            vers = sorted([k for k in self.kardex if same_person(k, last, first)], key=newest, reverse=True)
            self.patients.append(Patient(name, hosp, last, first, vers))
        self.fill_patients()
        self.do_search()
        n_found = sum(1 for p in self.patients if p.versions)
        n_old = sum(1 for p in self.patients if not p.versions or p.versions[0].is_old(self.old_limit()))
        flag = f"⚠ {n_old} OLD/MISSING · " if n_old else ""
        self.set_status(f"{flag}{len(self.kardex)} kardex files · {len(self.groups)} patients with kardex · "
                        f"{n_found}/{len(self.patients)} census patients matched · "
                        f"updated {datetime.now():%I:%M %p}")
        if not self.cfg.get("census"):
            self.tabs.select(1)
        self.verify_all()

    def old_limit(self) -> float:
        try:
            return float(self.cfg.get("old_after_hours") or OLD_AFTER_HOURS)
        except ValueError:
            return OLD_AFTER_HOURS

    def row_for(self, p: Patient):
        if not p.versions:
            return (p.name, p.hosp, "", "⚠ NO KARDEX FOUND", "", p.status), ("old",)
        k = p.versions[0]
        ward = f"{k.ward} {k.bed}".strip()
        if k.is_old(self.old_limit()):
            latest = f"⚠ OLD · {k.when_text}"
            tags = ("old",)
        else:
            latest = k.when_text
            tags = ("warn",) if p.status.startswith("⚠") else ()
        return (p.name, p.hosp, ward, latest, k.age_text(), p.status), tags

    def fill_patients(self):
        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(self.patients):
            vals, tags = self.row_for(p)
            self.tree.insert("", "end", iid=str(i), values=vals, tags=tags)

    def verify_all(self):
        """Download each patient's latest kardex in the background and check the hospital #."""
        todo = [(i, p) for i, p in enumerate(self.patients) if p.versions]

        def work():
            for n, (i, p) in enumerate(todo, 1):
                self.progress(f"Checking dates and hospital numbers {n}/{len(todo)} …")
                try:
                    p.versions = self.resolve_dates(p.versions)
                    facts = self.facts_for(p.versions[0])
                    kh = facts.get("hosp", "")
                    if not p.hosp or not kh:
                        p.status = "not checked (no #)"
                    elif same_hosp(kh, p.hosp):
                        p.status = "✓ matches"
                    else:
                        p.status = f"⚠ kardex says {kh}"
                except Exception as ex:  # noqa: BLE001
                    p.status = f"download failed: {ex}"[:60]
                self.ui(lambda i=i, p=p: self.update_row(i, p))
            return None

        if todo:
            base = self.status.get()
            self.bg(work, lambda _: self.after_verify(base))

    def after_verify(self, base: str):
        n_old = sum(1 for p in self.patients if not p.versions or p.versions[0].is_old(self.old_limit()))
        base = re.sub(r"^⚠ \d+ OLD/MISSING · ", "", base)
        self.set_status((f"⚠ {n_old} OLD/MISSING · " if n_old else "✓ all kardex current · ") + base
                        + " · dates and hospital #s checked")
        sel = self.tree.selection()
        if sel:  # re-show the selected patient with the corrected order
            self.on_patient()

    def update_row(self, i, p):
        if self.tree.exists(str(i)):
            vals, tags = self.row_for(p)
            self.tree.item(str(i), values=vals, tags=tags)

    def facts_for(self, k: Kardex, force=False) -> dict:
        if k.item.id not in self.facts_cache or force:
            # Files without a date in the name (and Google Sheets) are overwritten in place by
            # the nurses, so fetch a fresh copy once per refresh instead of using the cache.
            fresh = force or k.item.kind == "sheet" or not k.name_date_ok
            path = download_item(k.item, force=fresh)
            text, facts = read_kardex(path)
            facts["text"] = text
            facts["is_kardex"] = "KARDEX" in text.upper()
            self.facts_cache[k.item.id] = facts
        facts = self.facts_cache[k.item.id]
        k.inside_text = " ".join((facts.get("date") or "").split())
        k.inside_when = parse_inside_date(k.inside_text)
        k.not_kardex = not facts.get("is_kardex", True)
        k.inside_checked = True
        return facts

    def resolve_dates(self, versions: list[Kardex]) -> list[Kardex]:
        """(Worker thread) read the DATE: line inside every version whose file name has no
        usable date, then return the versions newest first."""
        for k in versions:
            if k.needs_inside_date:
                try:
                    self.facts_for(k)
                except Exception:  # noqa: BLE001 — leave it undated
                    k.inside_checked = True
        # Drop files in the folder that turned out not to be kardex (e.g. "CASTRO - Nephro stat").
        keep = [k for k in versions if not k.not_kardex]
        return sorted(keep, key=newest_first, reverse=True)

    # ---------- viewing ----------
    def on_patient(self, _e=None):
        sel = self.tree.selection()
        if not sel:
            return
        p = self.patients[int(sel[0])]
        self.current_hosp = p.hosp
        self.load_versions(p.versions, f"{p.name}  (census hosp # {p.hosp or '—'})")

    def on_search_pick(self, _e=None):
        sel = self.stree.selection()
        if sel:
            self.current_hosp = ""
            vers = self.groups.get(sel[0], [])
            self.load_versions(vers, vers[0].display_name if vers else "")

    def load_versions(self, versions, title):
        self.current_versions = versions
        self.current_title = title
        if not versions:
            self.ver["values"] = []
            self.ver.set("")
            self.text.delete("1.0", "end")
            self.info.set(f"{title} — no kardex file found. Check how the last name is spelled "
                          "in the census and in the nurses' file names (Search tab).")
            return
        if any(k.needs_inside_date for k in versions):
            self.info.set(f"{title}\nReading the dates written inside the kardex files …")
            self.set_banner("")
            self.text.delete("1.0", "end")
            want = versions

            def done(sorted_versions):
                versions[:] = sorted_versions  # keeps the patient / search group in step
                if self.current_versions is want:
                    self.load_versions(versions, title)
            self.bg(lambda: self.resolve_dates(list(versions)), done, "Could not read kardex dates")
            return
        self.ver["values"] = [("LATEST · " if i == 0 else "old · ") + f"{k.when_text}   ·   {k.item.name}"
                              for i, k in enumerate(versions)]
        self.ver.current(0)
        self.show_version(0)

    def set_banner(self, text: str):
        if text:
            self.banner.configure(text=text)
            self.banner.pack(fill="x", before=self.info_label)
        else:
            self.banner.pack_forget()

    def show_version(self, idx):
        k = self.current_versions[idx]
        self.set_banner("")
        self.info.set(f"Loading {k.item.name} …")
        self.text.delete("1.0", "end")

        def done(facts):
            if self.current_versions and self.current_versions[self.ver.current()] is not k:
                return
            if not facts.get("is_kardex", True):
                # Not a kardex (e.g. a lab or "Nephro stat" sheet saved in the same folder): drop it.
                self.current_versions.remove(k)
                self.load_versions(self.current_versions, self.current_title)
                return
            latest = "LATEST" if idx == 0 else f"older version ({idx + 1} of {len(self.current_versions)})"
            check = ""
            if self.current_hosp and facts.get("hosp"):
                check = ("  ·  hosp # ✓" if same_hosp(facts["hosp"], self.current_hosp)
                         else f"  ·  ⚠ kardex hosp # {facts['hosp']} ≠ census {self.current_hosp}")
            folder = f"  ·  folder: {k.item.path}" if k.item.path else ""
            warn = []
            if idx > 0:
                warn.append(f"OLD VERSION — a newer kardex exists ({self.current_versions[0].when_text})")
            if k.effective is None:
                warn.append("DATE UNKNOWN — no date in the file name and none written inside the kardex")
            elif k.is_old(self.old_limit()):
                warn.append(f"OLD FILE — last updated {k.age_text()} ago ({k.when_text}); "
                            "ask the nurse for an updated kardex")
            inside = facts.get("date") or ""
            if k.name_date_ok and k.inside_when and abs((k.inside_when.date() - k.when.date()).days) > 1:
                inside += f"  (file name says {k.when:%m/%d/%Y})"
            self.set_banner("⚠ " + "\n⚠ ".join(warn) if warn else "")
            folder += f"  ·  date inside kardex: {inside}" if inside else ""
            self.info.set(f"{self.current_title}\n{latest}: {k.when_text}{check}{folder}\n"
                          f"Dx: {facts.get('dx', '—')}")
            self.text.delete("1.0", "end")
            self.text.insert("1.0", facts.get("text", ""))

        self.bg(lambda: self.facts_for(k), done, "Could not open kardex")

    def current(self) -> Kardex | None:
        if self.current_versions and self.ver.current() >= 0:
            return self.current_versions[self.ver.current()]
        return None

    def open_local(self):
        k = self.current()
        if k:
            path = download_item(k.item)
            opener = "open" if sys.platform == "darwin" else ("start" if os.name == "nt" else "xdg-open")
            if os.name == "nt":
                os.startfile(path)  # type: ignore[attr-defined]
            else:
                subprocess.Popen([opener, str(path)])

    def open_drive(self):
        k = self.current()
        if k:
            webbrowser.open(f"https://drive.google.com/file/d/{k.item.id}/view")

    # ---------- search ----------
    def do_search(self):
        q = norm(self.q.get()).replace(",", " ").split()
        self.stree.delete(*self.stree.get_children())
        rows = []
        for key, vers in self.groups.items():
            k = vers[0]
            hay = norm(" ".join({v.display_name for v in vers}))
            if all(t in hay for t in q):
                rows.append((not (q and k.last.startswith(q[0])), newest_first(k), k.display_name, key, k, len(vers)))
        rows.sort(key=lambda r: (r[0], (-r[1][0], -r[1][1].timestamp() if r[1][1] != datetime.min else 0)))
        for _, _, name, key, k, n in rows:
            old = k.is_old(self.old_limit())
            self.stree.insert("", "end", iid=key, tags=("old",) if old else (),
                              values=(name, f"{k.ward} {k.bed}".strip(), k.when_text, k.age_text(), n))


def self_test():
    """Quick checks of the file-name parser (no network)."""
    cases = {
        "ACSU - 1 SANTOS, MARIO 12-05-2026 6AM.xlsx": ("SANTOS", "MARIO", datetime(2026, 12, 5, 6)),
        "ACSU 7 - REYES SR, PEDRO 12-03-26 2PM.xlsx": ("REYES", "PEDRO", datetime(2026, 12, 3, 14)),
        "ACSU-1 SANTOS, MARIO 12-03-2026 6PM.xlsx": ("SANTOS", "MARIO", datetime(2026, 12, 3, 18)),
        "Copy of ACSU - 5 TORRES JUAN 12-01-26  6 00AM.xlsx": ("TORRES", "JUAN", datetime(2026, 12, 1, 6)),
        "ACSU - 8  GARCIA MA LUISA P. 12-1-26 6AM.xlsx": ("GARCIA", "MA LUISA P", datetime(2026, 12, 1, 6)),
        "ACSU 8 - PEÑA, CARLOS RAMOS 12-04-2026 10PM.xlsx": ("PENA", "CARLOS RAMOS", datetime(2026, 12, 4, 22)),
        "ACSU - 4 MENDOZA, JOSE LUIS 12-5-26 6PM.xlsx": ("MENDOZA", "JOSE LUIS", datetime(2026, 12, 5, 18)),
        "ACSU - 1 DE LEON, MARK  04-29- 2026 6PM.xlsx": ("DE LEON", "MARK", datetime(2026, 4, 29, 18)),
        "NCCU-5 LIM PAUL 07-17 2026 6AM.xlsx": ("LIM", "PAUL", datetime(2026, 7, 17, 6)),
        "ACSU - 4 BAUTISTA, ANA MARIE 6-1--26 6AM.xlsx": ("BAUTISTA", "ANA MARIE", datetime(2026, 6, 1, 6)),
        "NCCU 3 DELA CRUZ, JUAN 1-2-27 12NN.xlsx": ("DELA CRUZ", "JUAN", datetime(2027, 1, 2, 12)),
    }
    bad = 0
    for fn, (last, first, when) in cases.items():
        k = parse_kardex_name(DriveItem("x", fn, False))
        got = (k.last, k.first, k.when) if k else None
        if got != (last, first, when):
            bad += 1
            print("FAIL", fn, got)
    assert parse_kardex_name(DriveItem("x", "~$ SUPPLIES.docx", False)) is None
    k = parse_kardex_name(DriveItem("x", "KARDEX  CASTRO", False, kind="sheet"))
    assert k and k.last == "CASTRO", k
    k = parse_kardex_name(DriveItem("x", " KARDEX NAVARRO, LEO", False, kind="sheet"))
    assert k and (k.last, k.first) == ("NAVARRO", "LEO"), k
    k = parse_kardex_name(DriveItem("x", "11/11/26 FLORES.xlsx", False))
    assert k and k.last == "FLORES" and k.when == datetime(2026, 11, 11), k
    assert parse_kardex_name(DriveItem("x", "Letter of Invitation", False, kind="doc")) is None
    assert same_person(parse_kardex_name(DriveItem("x", "ACSU - 3 TORRES JUAN 12-04-26 6PM.xlsx", False)),
                       *split_census_name("Torres, Juan B."))
    print("self-test:", "OK" if not bad else f"{bad} failed")
    return bad


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        sys.exit(self_test())
    App().mainloop()
