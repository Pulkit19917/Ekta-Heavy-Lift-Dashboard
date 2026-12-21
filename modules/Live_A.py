"""
Ekta Heavylift Logistics Limited
Live WhatsApp Photo Monitoring Dashboard

TWO TABS:
    📷 Photo Monitoring  - the existing live dashboard (unchanged behaviour)
    📊 Monthly Summary   - NEW: per-machine monthly table read from SQL Server
                           view dbo.vw_monthly_summary (step12_dashboard_view.sql)

Photo Monitoring also shows an "Entry Status" column per site/group:
    (If no photo was received for the group, Entry Status is always
     Pending Entry, whatever the logsheet says.)
    Done Entry     -> the selected date's row in the site logsheet has at
                      least one typed value (anything that is not a formula)
    Pending Entry  -> that row has only formulas, no typed values
    No Date Row    -> the selected date isn't in the logsheet
    No Sheet       -> no logsheet workbook matched this group
    Read Error     -> workbook couldn't be opened (locked / corrupt)

Requires:  pip install streamlit pandas pyodbc
           (pandas + pyodbc are only used by the Monthly Summary tab; if they
            are missing, that tab shows a message and the rest still works)
"""

from __future__ import annotations

import difflib
import io
import json
import math
import os
import re
import threading
import time
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from pathlib import Path

import streamlit as st

import ui_kit   # shared KPI cards, site coordinates, helpers (ui_kit.py)


# ============================================================
# 1. PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Ekta Management Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ============================================================
# 2. PROJECT PATH & SETTINGS
# ============================================================

import config   # every folder and database setting lives in config.py - nothing is typed here

CURRENT_FILE = Path(__file__).resolve()

# Folders come from config.py (relative to the project folder)
WA_FOLDER = config.WA_FOLDER
OUTPUT_DIR = config.OUTPUT_DIR

IMAGE_EXTENSIONS = {
    ".jpg",
    ".jpeg",
    ".png",
    ".webp",
    ".gif",
    ".bmp",
    ".tif",
    ".tiff",
}

DEFAULT_REFRESH_SECONDS = 30

# Same site-list files wa_site_image_bot.py itself reads/writes to - so a
# site added there (typed at the "New WhatsApp group" prompt, which gets
# saved into site_names.json) shows up here automatically on next refresh,
# with no manual syncing needed.
SITE_NAMES_FILE = WA_FOLDER / "site_names.json"
SITE_NAMES_EXAMPLE_FILE = WA_FOLDER / "site_names.example.json"

# ---- Logsheet entry check --------------------------------------------
# Top folder that holds the site logsheet workbooks. Sub folders are
# searched too, so the workbooks can sit anywhere underneath it.
LOGSHEET_DIR = config.LOGSHEET_SOURCE_DIR   # live site logsheets; change it in config.py

LOGSHEET_HEADER_ROWS = 4   # rows 1-4 are headers, data starts at row 5
LOGSHEET_DATE_COLS = 6     # look for the date in the first N columns of a row

# Speed limits - each workbook is only read down to this many rows / across
# this many columns (a logsheet has roughly one row per day, so this is
# plenty). Raise them if a sheet is longer/wider than this.
LOGSHEET_MAX_ROWS = 1000
LOGSHEET_MAX_COLS = 60
# How many workbooks are checked at the same time in the background.
LOGSHEET_WORKERS = 3
# Results are remembered in this file (next to the dashboard), so restarting
# the dashboard doesn't re-read every workbook again.
LOGSHEET_CACHE_FILE = config.JSON_DIR / "logsheet_entry_cache.json"
# The logsheet folder tree is re-listed at most this often (seconds).
LOGSHEET_LISTING_TTL = 60

# Only needed when auto-matching picks the wrong workbook or none.
# Left  = group name exactly as shown on the dashboard
# Right = workbook file name (without .xlsx)
LOGSHEET_FILE_MAP = {
    # "Ahmedabaad": "Ahemdabaad-26",
    # "Mundra EXIM": "MUNDRA - 26-EXIM",
}

# ---- Monthly Summary tab (SQL Server) ---------------------------------
# Same server / database / driver you use in SSMS and load_fetched.py.
SQL_CONN_STR = config.SQL_CONN_STR     # server / database are set in config.py
SUMMARY_VIEW = "dbo.vw_monthly_summary"
SUMMARY_CACHE_SECONDS = 300            # re-read the view from SQL at most every 5 min


def load_registered_site_names() -> list[str]:
    """Reads the current real site list (fresh every call - Streamlit
    reruns this script on every refresh, so no caching is needed for
    this to reflect a site added moments ago)."""
    import json

    for path in (SITE_NAMES_FILE, SITE_NAMES_EXAMPLE_FILE):
        if path.is_file():
            try:
                with open(path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                continue
    return []


# ============================================================
# 3. HIGH-CONTRAST & LAYOUT FIXED CSS
# ============================================================

st.markdown(
    """
    <style>
    /* --------------------------------------------------------
       1. GLOBAL PAGE CANVAS & BANNER OVERLAP FIX
    -------------------------------------------------------- */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    .stApp {
        background-color: #f4f7f6 !important;
    }

    /* PUSH MAIN CANVAS DOWN BELOW TOP NAVIGATION BAR */
    .block-container {
        padding-top: 3.5rem !important;
        padding-bottom: 2.5rem !important;
        max-width: 1600px !important;
    }

    header[data-testid="stHeader"] {
        background-color: rgba(244, 247, 246, 0.95) !important;
        z-index: 99 !important;
    }

    /* --------------------------------------------------------
       2. SIDEBAR & INPUT CONTRAST FIXES
    -------------------------------------------------------- */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #091f19 0%, #11362e 100%) !important;
        border-right: 1px solid #081d18;
    }

    /* Sidebar Base Typography */
    [data-testid="stSidebar"] *, 
    [data-testid="stSidebar"] label, 
    [data-testid="stSidebar"] p, 
    [data-testid="stSidebar"] span,
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3 {
        color: #ffffff !important;
    }

    /* Sidebar Brand Logo Header */
    .sidebar-brand {
        text-align: center;
        padding: 10px 0 15px 0;
        border-bottom: 1px solid rgba(255, 255, 255, 0.12);
        margin-bottom: 15px;
    }
    .sidebar-brand-title {
        font-size: 26px;
        font-weight: 900;
        letter-spacing: 2px;
        color: #ffffff !important;
    }
    .sidebar-brand-sub {
        font-size: 10px;
        letter-spacing: 2px;
        color: #00e676 !important;
        font-weight: 700;
        text-transform: uppercase;
        margin-top: 2px;
    }

    /* PERMANENT FIX: MONITORING DATE TEXT INPUT STYLING */
    [data-testid="stSidebar"] div[data-baseweb="input"],
    [data-testid="stSidebar"] div[data-baseweb="base-input"] {
        background-color: #051410 !important;
        border: 1px solid #00e676 !important;
        border-radius: 8px !important;
    }

    [data-testid="stSidebar"] input[type="text"],
    [data-testid="stSidebar"] input {
        background-color: #051410 !important;
        color: #00e676 !important;
        -webkit-text-fill-color: #00e676 !important;
        font-weight: 800 !important;
        font-size: 1rem !important;
        letter-spacing: 0.5px !important;
    }

    /* CODE BLOCK (OUTPUT FOLDER) DISPLAY FIX */
    [data-testid="stSidebar"] [data-testid="stCodeBlock"],
    [data-testid="stSidebar"] [data-testid="stCode"],
    [data-testid="stSidebar"] pre,
    [data-testid="stSidebar"] code {
        background-color: #051410 !important;
        color: #00e676 !important;
        border: 1px solid rgba(255, 255, 255, 0.15) !important;
        border-radius: 8px !important;
        font-family: monospace !important;
        font-size: 0.8rem !important;
        white-space: pre-wrap !important;
        word-break: break-all !important;
    }

    [data-testid="stSidebar"] button[aria-label="Copy to clipboard"] {
        display: none !important;
    }

    [data-testid="stSidebar"] [data-baseweb="checkbox"] span {
        color: #ffffff !important;
    }

    [data-testid="stSidebar"] hr {
        border-color: rgba(255, 255, 255, 0.12) !important;
    }

    /* --------------------------------------------------------
       3. RESPONSIVE ENTERPRISE HEADER BANNER
    -------------------------------------------------------- */
    .ekta-header {
        background: linear-gradient(135deg, #09211b 0%, #0e3d30 50%, #155745 100%);
        border-radius: 14px;
        padding: 24px 30px;
        margin-bottom: 25px;
        box-shadow: 0 8px 24px rgba(9, 33, 27, 0.15);
        color: #ffffff;
        border: 1px solid rgba(255, 255, 255, 0.08);
    }

    .ekta-header-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 16px;
        flex-wrap: wrap;
    }

    .ekta-brand-section {
        display: flex;
        align-items: center;
        gap: 16px;
    }

    .ekta-logo {
        width: 54px;
        height: 54px;
        display: flex;
        align-items: center;
        justify-content: center;
        border-radius: 12px;
        background: #ffffff;
        color: #0e3d30;
        font-size: 18px;
        font-weight: 900;
        letter-spacing: -0.5px;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.2);
    }

    .ekta-company {
        font-size: 1.35rem;
        font-weight: 800;
        line-height: 1.2;
        color: #ffffff;
        margin-bottom: 2px;
    }

    .ekta-company-subtitle {
        font-size: 0.85rem;
        color: #a0d4c3;
        font-weight: 500;
    }

    .ekta-live-badge {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        background: rgba(0, 230, 118, 0.12);
        border: 1px solid rgba(0, 230, 118, 0.35);
        padding: 6px 14px;
        border-radius: 30px;
        color: #00e676;
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 0.5px;
    }

    .ekta-live-dot {
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: #00e676;
        box-shadow: 0 0 10px #00e676;
    }

    .ekta-header-divider {
        height: 1px;
        background: rgba(255, 255, 255, 0.12);
        margin: 16px 0;
    }

    .ekta-dashboard-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #ffffff;
        margin-bottom: 4px;
    }

    .ekta-dashboard-subtitle {
        font-size: 0.85rem;
        color: #c2e5d9;
    }

    .ekta-info-row {
        display: flex;
        gap: 12px;
        flex-wrap: wrap;
        margin-top: 16px;
    }

    .ekta-info-box {
        background: rgba(0, 0, 0, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.12);
        border-radius: 8px;
        padding: 8px 14px;
        min-width: 140px;
    }

    .ekta-info-label {
        color: #83c4b1;
        font-size: 0.68rem;
        font-weight: 700;
        letter-spacing: 0.5px;
        margin-bottom: 2px;
    }

    .ekta-info-value {
        color: #ffffff;
        font-size: 0.9rem;
        font-weight: 700;
    }

    /* --------------------------------------------------------
       4b. CUSTOM METRIC CARDS (color-accented)
    -------------------------------------------------------- */
    .ekta-metric-card {
        background: #ffffff;
        border: 1px solid #e1e8e5;
        border-left: 5px solid var(--accent-color, #0e3d30);
        border-radius: 12px;
        padding: 16px 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.04);
        height: 100%;
    }
    .ekta-metric-label {
        color: #5c7069;
        font-size: 0.8rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 6px;
    }
    .ekta-metric-value {
        font-size: 1.9rem;
        font-weight: 800;
        color: var(--accent-color, #0e3d30);
        line-height: 1.1;
    }

    /* Threshold-colored progress bar */
    .ekta-progress-track {
        width: 100%;
        height: 14px;
        background: #e1e8e5;
        border-radius: 10px;
        overflow: hidden;
        margin-top: 6px;
    }
    .ekta-progress-fill {
        height: 100%;
        border-radius: 10px;
        transition: width 0.4s ease;
    }

    /* Status badges */
    .ekta-badge {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        padding: 3px 12px;
        border-radius: 20px;
        font-size: 0.82rem;
        font-weight: 700;
    }
    .ekta-badge-received {
        background: rgba(0, 200, 83, 0.12);
        color: #00873e;
    }
    .ekta-badge-pending {
        background: rgba(244, 67, 54, 0.10);
        color: #d32f2f;
    }

    /* --------------------------------------------------------
       4. MAIN DASHBOARD CARDS & DATA TABLE
    -------------------------------------------------------- */
    .section-heading {
        color: #0e3d30;
        font-size: 1.1rem;
        font-weight: 800;
        margin-top: 18px;
        margin-bottom: 12px;
        letter-spacing: -0.3px;
    }

    /* Metrics Cards */
    [data-testid="stMetric"] {
        background: #ffffff !important;
        border: 1px solid #e1e8e5 !important;
        border-radius: 12px !important;
        padding: 16px 20px !important;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.04) !important;
    }

    [data-testid="stMetricLabel"] {
        color: #5c7069 !important;
        font-size: 0.8rem !important;
        font-weight: 600 !important;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }

    [data-testid="stMetricValue"] {
        color: #0e3d30 !important;
        font-size: 1.8rem !important;
        font-weight: 800 !important;
    }

    /* Progress Bar */
    [data-testid="stProgressBar"] > div > div > div {
        background-color: #0e3d30 !important;
        border-radius: 10px;
    }

    /* Dataframe Container */
    [data-testid="stDataFrame"] {
        background: #ffffff;
        border-radius: 12px;
        border: 1px solid #e1e8e5;
        padding: 6px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.03);
    }

    /* Action Buttons */
    .stButton > button {
        background: #00e676 !important;
        color: #051410 !important;
        border-radius: 8px !important;
        border: none !important;
        font-weight: 800 !important;
        transition: all 0.2s ease;
    }

    .stButton > button:hover {
        background: #00c853 !important;
        box-shadow: 0 4px 12px rgba(0, 230, 118, 0.3);
    }

    /* --------------------------------------------------------
       5. TABS (Photo Monitoring / Monthly Summary)
    -------------------------------------------------------- */
    [data-baseweb="tab"] p {
        font-weight: 700 !important;
        font-size: 1rem !important;
        color: #0e3d30 !important;
    }
    /* --------------------------------------------------------
       5. MANAGEMENT UI POLISH
    -------------------------------------------------------- */
    .block-container { max-width: 1680px !important; padding-left: 2rem !important; padding-right: 2rem !important; }
    [data-testid="stTabs"] [data-baseweb="tab-list"] { gap: 8px; border-bottom: 1px solid #d8e4df; }
    [data-testid="stTabs"] button[role="tab"] {
        background: #ffffff; border: 1px solid #e1e8e5; border-radius: 10px 10px 0 0;
        padding: 10px 16px; color: #34564b; font-weight: 650;
    }
    [data-testid="stTabs"] button[aria-selected="true"] {
        background: #e7f5ef; color: #075b43; border-bottom: 3px solid #00a86b;
    }
    [data-testid="stDataFrame"] { border: 1px solid #dce7e2; border-radius: 12px; overflow: hidden; }
    [data-testid="stDownloadButton"] button, [data-testid="stButton"] button {
        border-radius: 9px; font-weight: 650; border: 1px solid #cbdcd4;
    }
    div[data-testid="stAlert"] { border-radius: 10px; }

    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# 4. HELPER FUNCTIONS
# ============================================================

def is_image_file(path: Path) -> bool:
    return path.is_file() and path.suffix.lower() in IMAGE_EXTENSIONS

def get_image_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    try:
        return [p for p in folder.rglob("*") if is_image_file(p)]
    except OSError:
        return []

def get_date_folder(selected_date: date) -> Path:
    return OUTPUT_DIR / selected_date.strftime("%Y-%m-%d")

def get_site_folders(selected_date: date) -> list[Path]:
    date_folder = get_date_folder(selected_date)
    if not date_folder.is_dir():
        return []
    try:
        return sorted([p for p in date_folder.iterdir() if p.is_dir()], key=lambda p: p.name.lower())
    except OSError:
        return []

def get_last_received_time(images: list[Path]) -> str:
    if not images:
        return "-"
    latest_ts = None
    for img in images:
        try:
            ts = img.stat().st_mtime
            if latest_ts is None or ts > latest_ts:
                latest_ts = ts
        except OSError:
            continue
    return datetime.fromtimestamp(latest_ts).strftime("%d-%m-%Y %I:%M:%S %p") if latest_ts else "-"


# ------------------------------------------------------------
# LOGSHEET ENTRY CHECK  (Done Entry / Pending Entry)
# ------------------------------------------------------------

def _norm(s: str) -> str:
    """Lower-case and keep only letters/digits, for forgiving name matching."""
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def _as_date(v):
    """Return a date if v is a date/datetime or a date-looking string, else None."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d/%m/%y"):
            try:
                return datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


_XL_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_SHEET_XML = re.compile(r"^xl/worksheets/sheet\d+\.xml$")
_EXCEL_EPOCH = date(1899, 12, 30)


def _read_shared_strings(zf) -> list:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    out = []
    with zf.open("xl/sharedStrings.xml") as f:
        for _ev, el in ET.iterparse(f, events=("end",)):
            if el.tag == _XL_NS + "si":
                out.append("".join(t.text or "" for t in el.iter(_XL_NS + "t")))
                el.clear()
    return out


def _col_index(ref: str) -> int:
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n


def _cell_value(c, sst):
    """(is_number, value) of a raw <c> element. Formula cells return their
    cached result, exactly as Excel last saved it."""
    t = c.get("t")
    if t == "inlineStr":
        is_el = c.find(_XL_NS + "is")
        text = "".join(x.text or "" for x in is_el.iter(_XL_NS + "t")) if is_el is not None else None
        return False, text
    v_el = c.find(_XL_NS + "v")
    v = v_el.text if v_el is not None else None
    if v is None:
        return False, None
    if t == "s":
        try:
            return False, sst[int(v)]
        except (ValueError, IndexError):
            return False, None
    if t in ("str", "e", "b"):
        return False, v
    return True, v          # plain number (this is also how dates are stored)


def _is_target_date(is_num: bool, val, serial: int, target: date) -> bool:
    if val is None:
        return False
    if is_num:
        try:
            return math.floor(float(val)) == serial
        except ValueError:
            return False
    return _as_date(val) == target


def _scan_sheet(zf, name: str, sst: list, target: date, serial: int):
    """'done' as soon as a filled row for the date is found, else 'pending'
    if a row for the date has only formulas, else None. Reads the sheet's
    XML in one streaming pass - formulas and cached values together."""
    pending = False
    with zf.open(name) as f:
        for _ev, el in ET.iterparse(f, events=("end",)):
            if el.tag != _XL_NS + "row":
                continue
            try:
                r = int(el.get("r") or 0)
            except ValueError:
                r = 0
            if r > LOGSHEET_MAX_ROWS:
                break
            if r > LOGSHEET_HEADER_ROWS:
                cells, is_date_row, col = [], False, 0
                for c in el.findall(_XL_NS + "c"):
                    col = _col_index(c.get("r") or "") or (col + 1)
                    if col > LOGSHEET_MAX_COLS:
                        continue
                    has_f = c.find(_XL_NS + "f") is not None
                    is_num, val = _cell_value(c, sst)
                    cells.append((has_f, is_num, val))
                    if col <= LOGSHEET_DATE_COLS and _is_target_date(is_num, val, serial, target):
                        is_date_row = True
                if is_date_row:
                    has_formula = False
                    for has_f, is_num, val in cells:
                        if has_f:
                            has_formula = True
                            continue
                        if val is None or (isinstance(val, str) and not val.strip()):
                            continue
                        if _is_target_date(is_num, val, serial, target):
                            continue                    # the date cell itself
                        if not is_num and _as_date(val) is not None:
                            continue                    # some other date text
                        return "done"                   # a typed value = entry done
                    if has_formula:
                        pending = True
            el.clear()
    return "pending" if pending else None


def _check_workbook(path: Path, target: date) -> str:
    serial = (target - _EXCEL_EPOCH).days
    found_pending = False
    # One sequential read of the whole file (much faster over a network
    # share than many small reads), then everything is parsed from memory.
    data = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        sst = _read_shared_strings(zf)
        for name in zf.namelist():
            if not _SHEET_XML.match(name):
                continue
            res = _scan_sheet(zf, name, sst, target, serial)
            if res == "done":
                return "Done Entry"
            if res == "pending":
                found_pending = True
    return "Pending Entry" if found_pending else "No Date Row"


def _site_key(stem: str) -> str:
    """Strip the year part of a workbook name and normalise it:
    'Hind Terminal-25-26' -> 'hindterminal', 'MUNDRA - 26-EXIM' -> 'mundraexim',
    'SARADHANA-MAY26' -> 'saradhana'."""
    s = re.sub(r"[-\s]*\b(?:may)?(?:20)?\d{2}(?:-(?:20)?\d{2})?\b", "", stem, flags=re.I)
    return _norm(s)


def _load_entry_cache() -> dict:
    """{(date_iso, relative path): (file mtime, status, checked_at)} from disk."""
    try:
        with open(LOGSHEET_CACHE_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        return {tuple(k.split("|", 1)): (v[0], v[1], 0.0) for k, v in raw.items()}
    except Exception:
        return {}


def _save_entry_cache(results: dict) -> None:
    """Called with the store lock held. Keeps the last 30 days only."""
    try:
        oldest = (date.today() - timedelta(days=30)).isoformat()
        raw = {
            f"{d}|{rel}": [m, s]
            for (d, rel), (m, s, _t) in results.items()
            if d >= oldest and s not in ("Read Error", "Checking...")
        }
        tmp = str(LOGSHEET_CACHE_FILE) + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(raw, f)
        os.replace(tmp, LOGSHEET_CACHE_FILE)
    except Exception:
        pass


@st.cache_resource
def _entry_store() -> dict:
    """Shared across reruns: finished results, running jobs, timings."""
    return {
        "lock": threading.Lock(),
        "results": _load_entry_cache(),   # (date_iso, rel) -> (mtime, status, checked_at)
        "jobs": set(),                    # dates currently being scanned
        "timings": {},                    # rel -> seconds the last read took
        "listing": (0.0, []),             # (when listed, [(rel, mtime), ...])
    }


def entry_scan_running() -> bool:
    return bool(_entry_store()["jobs"])


def _entry_worker(store: dict, folder: str, date_iso: str, files: list) -> None:
    """Runs in a background thread (no Streamlit calls in here)."""
    target = date.fromisoformat(date_iso)

    def one(item):
        rel, mtime = item
        t0 = time.time()
        try:
            status = _check_workbook(Path(folder) / rel, target)
        except Exception:
            status = "Read Error"
        took = round(time.time() - t0, 2)
        with store["lock"]:
            store["results"][(date_iso, rel)] = (mtime, status, time.time())
            store["timings"][rel] = took
            _save_entry_cache(store["results"])

    try:
        with ThreadPoolExecutor(max_workers=LOGSHEET_WORKERS) as ex:
            list(ex.map(one, files))
    finally:
        with store["lock"]:
            store["jobs"].discard(date_iso)


def _list_logsheets(store: dict) -> list:
    """[(relative path, mtime)] of every workbook under LOGSHEET_DIR,
    sub folders included. Re-listed at most every LOGSHEET_LISTING_TTL
    seconds (walking a network share on every refresh is slow)."""
    when, items = store["listing"]
    if items and time.time() - when < LOGSHEET_LISTING_TTL:
        return items
    try:
        files = []
        for pattern in ("*.xlsx", "*.xlsm"):
            files += [p for p in LOGSHEET_DIR.rglob(pattern) if not p.name.startswith("~$")]
        items = sorted((str(p.relative_to(LOGSHEET_DIR)), p.stat().st_mtime) for p in files)
        store["listing"] = (time.time(), items)
    except OSError:
        pass
    return items


def load_entry_status_map(selected_date: date) -> dict:
    """{relative path: status} for every logsheet workbook.

    The slow part - reading each workbook over the network - runs in a
    background thread, so the dashboard appears immediately. Workbooks not
    read yet show "Checking..." and fill in on the next refresh. A workbook
    is only re-read when it is saved or the date changes, and finished
    results are remembered on disk between restarts."""
    if not LOGSHEET_DIR.is_dir():
        return {}
    date_iso = selected_date.isoformat()
    store = _entry_store()
    items = _list_logsheets(store)
    now = time.time()

    status_map, todo = {}, []
    with store["lock"]:
        for rel, mtime in items:
            entry = store["results"].get((date_iso, rel))
            fresh = (
                entry is not None
                and entry[0] == mtime
                and not (entry[1] == "Read Error" and now - entry[2] > 120)  # retry errors
            )
            if not fresh:
                todo.append((rel, mtime))
            # show the previous answer while a changed file is re-read
            status_map[rel] = entry[1] if entry else "Checking..."
        if todo and date_iso not in store["jobs"]:
            store["jobs"].add(date_iso)
            threading.Thread(
                target=_entry_worker,
                args=(store, str(LOGSHEET_DIR), date_iso, todo),
                daemon=True,
            ).start()
    return status_map


def lookup_entry_status(status_map: dict, group_name: str) -> str:
    if not LOGSHEET_DIR.is_dir():
        return "Logsheet folder not found"
    if not status_map:
        return "No Sheet"

    base_name = re.sub(r"-\d$", "", group_name.strip())      # "Arakkonam-2" -> "Arakkonam"
    stems = {rel: Path(rel).stem for rel in status_map}      # relative path -> file name

    mapped = LOGSHEET_FILE_MAP.get(group_name) or LOGSHEET_FILE_MAP.get(base_name)
    if mapped:
        wanted = _norm(mapped)
        matches = [rel for rel, stem in stems.items() if _norm(stem) == wanted]
    else:
        gb = _norm(base_name)
        keys = {rel: _site_key(stem) for rel, stem in stems.items()}
        # 1) exact site match   2) one contains the other   3) close spelling
        matches = [rel for rel, k in keys.items() if k == gb]
        if not matches:
            matches = [rel for rel, k in keys.items() if k and gb and (gb in k or k in gb)]
        if not matches:
            best = difflib.get_close_matches(gb, set(keys.values()), n=1, cutoff=0.75)
            if best:
                matches = [rel for rel, k in keys.items() if k == best[0]]

    if not matches:
        return "No Sheet"
    hits = [status_map[rel] for rel in matches]
    if "Done Entry" in hits:
        return "Done Entry"
    if "Checking..." in hits:          # another matching workbook is still being read
        return "Checking..."
    if "Pending Entry" in hits:
        return "Pending Entry"
    return hits[0]


def entry_status_label(status: str) -> str:
    if status == "Done Entry":
        return "🟢 Done Entry"
    if status == "Pending Entry":
        return "🟠 Pending Entry"
    if status == "Checking...":
        return "⏳ Checking..."
    return f"⚪ {status}"


# ------------------------------------------------------------
# DASHBOARD SCAN
# ------------------------------------------------------------

def scan_dashboard(selected_date: date) -> list[dict]:
    rows = []
    seen_names = set()

    # Actual folders on disk for this date - this naturally includes
    # multi-group variants like "Hind Terminal-2" (a second WhatsApp group
    # matching the same registered site name), and any one-off/typed
    # folder names that aren't in site_names.json at all.
    site_folders_by_name = {f.name: f for f in get_site_folders(selected_date)}

    # 1. Every REGISTERED site name (including ones hardcoded into
    #    wa_site_image_bot.py at runtime) - shown even with zero photos,
    #    so a silent site is visibly "Pending" instead of missing entirely.
    for site_name in load_registered_site_names():
        seen_names.add(site_name)
        folder = site_folders_by_name.get(site_name)
        images = get_image_files(folder) if folder else []
        photo_count = len(images)
        received = photo_count > 0
        rows.append({
            "Site / Group": site_name,
            "Expected": "Yes",
            "Photo Received": "Yes" if received else "No",
            "Status": "Received" if received else "Pending",
            "Photo Count": photo_count,
            "Last Received": get_last_received_time(images),
            "Folder": str(folder) if folder else "(no photos yet)",
        })

    # 2. Any folder actually on disk that isn't an exact registered name
    #    (e.g. "Hind Terminal-2" for a second group on the same site, or a
    #    one-off name typed at the "New WhatsApp group" prompt) - keep
    #    these visible too, since they represent real incoming photos.
    for name, folder in site_folders_by_name.items():
        if name in seen_names:
            continue
        images = get_image_files(folder)
        photo_count = len(images)
        rows.append({
            "Site / Group": name,
            "Expected": "No",
            "Photo Received": "Yes" if photo_count > 0 else "No",
            "Status": "Received" if photo_count > 0 else "Pending",
            "Photo Count": photo_count,
            "Last Received": get_last_received_time(images),
            "Folder": str(folder),
        })

    # 3. Logsheet entry status for the selected date (Done / Pending Entry).
    #    Rule: no photo received for the group = entry is also Pending,
    #    whatever the logsheet workbook says.
    status_map = load_entry_status_map(selected_date)
    for r in rows:
        if r["Status"] == "Pending":
            r["Entry Status"] = "Pending Entry"
        else:
            r["Entry Status"] = lookup_entry_status(status_map, r["Site / Group"])

    return sorted(rows, key=lambda r: r["Site / Group"].lower())

def scan_all_dates() -> list[str]:
    if not OUTPUT_DIR.is_dir():
        return []
    date_folders = []
    for folder in OUTPUT_DIR.iterdir():
        if not folder.is_dir():
            continue
        try:
            datetime.strptime(folder.name, "%Y-%m-%d")
            date_folders.append(folder.name)
        except ValueError:
            continue
    return sorted(date_folders, reverse=True)


# ------------------------------------------------------------
# SUMMARY CARD HELPERS (used by the Photo Monitoring tab)
# ------------------------------------------------------------

def metric_card(label: str, value, accent_color: str):
    st.markdown(
        f"""
        <div class="ekta-metric-card" style="--accent-color: {accent_color};">
            <div class="ekta-metric-label">{label}</div>
            <div class="ekta-metric-value">{value}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def completion_color(pct: float) -> str:
    """Dark green at 100%, light green 80-99%, yellow/amber 50-79%, red below 50%."""
    if pct >= 100:
        return "#00701a"   # dark green
    if pct >= 80:
        return "#00c853"   # light green
    if pct >= 50:
        return "#f9a825"   # yellow/amber
    return "#d32f2f"       # red


# ============================================================
# 5. MANAGEMENT SIDEBAR
# ============================================================

with st.sidebar:
    st.markdown(
        '<div class="sidebar-brand">'
        '<div class="sidebar-brand-title">EKTA</div>'
        '<div class="sidebar-brand-sub">HEAVYLIFT LOGISTICS</div>'
        '</div>',
        unsafe_allow_html=True,
    )
    st.header("📊 Management Dashboard")
    st.caption("Read-only reporting and fleet performance overview.")
    st.divider()
    st.markdown("**Dashboard Navigation**")
    st.markdown("- Executive Overview")
    st.markdown("- Performance Analytics")
    st.markdown("- Service Sheet Tracker")
    st.markdown("- Fleet & Asset Register")

selected_date = date.today()


# ============================================================
# 6. HEADER BANNER
# ============================================================

current_time = datetime.now().strftime("%I:%M:%S %p")
formatted_date = selected_date.strftime("%d-%m-%Y")

st.markdown(
    f"""
    <div class="ekta-header">
        <div class="ekta-header-top">
            <div class="ekta-brand-section">
                <div class="ekta-logo">EKTA</div>
                <div>
                    <div class="ekta-company">Ekta Heavylift Logistics Limited</div>
                    <div class="ekta-company-subtitle">Management • Fleet • Performance</div>
                </div>
            </div>
            <div class="ekta-live-badge">
                <span class="ekta-live-dot"></span>
                MANAGEMENT VIEW
            </div>
        </div>
        <div class="ekta-header-divider"></div>
        <div class="ekta-dashboard-title">Management Dashboard</div>
        <div class="ekta-dashboard-subtitle">Fleet performance, monthly reporting and management insights</div>
        <div class="ekta-info-row">
            <div class="ekta-info-box">
                <div class="ekta-info-label">REPORTING DATE</div>
                <div class="ekta-info-value">📅 {formatted_date}</div>
            </div>
            <div class="ekta-info-box">
                <div class="ekta-info-label">LAST UPDATED</div>
                <div class="ekta-info-value">🕒 {current_time}</div>
            </div>
            <div class="ekta-info-box">
                <div class="ekta-info-label">ACCESS MODE</div>
                <div class="ekta-info-value">🔒 Read-only</div>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# 7. TAB 1 - PHOTO MONITORING  (the existing dashboard)
#    Wrapped in a function so "return" replaces the old st.stop():
#    a missing output folder must not hide the Monthly Summary tab.
# ============================================================

def render_photo_monitoring():
    if not OUTPUT_DIR.exists():
        st.error("Output folder not found!")
        st.code(str(OUTPUT_DIR), language="text")
        st.info("Please check that the output folder exists inside your specified network directory.")
        return

    DATE_FOLDER = get_date_folder(selected_date)

    if not DATE_FOLDER.exists():
        st.warning(f"No folder found for {selected_date.strftime('%d-%m-%Y')}.")
        st.code(str(DATE_FOLDER), language="text")
        st.info("Choose another date or wait until photos are received.")
        return

    rows = scan_dashboard(selected_date)

    total_sites = len(rows)
    received_sites = sum(1 for row in rows if row["Status"] == "Received")
    pending_sites = sum(1 for row in rows if row["Status"] == "Pending")
    total_photos = sum(row["Photo Count"] for row in rows)
    completion_percentage = (received_sites / total_sites * 100) if total_sites > 0 else 0

    # --------------------------------------------------------
    # 8. SUMMARY CARDS
    # --------------------------------------------------------

    st.markdown('<div class="section-heading">📈 Today\'s Photo Summary</div>', unsafe_allow_html=True)

    completion_clr = completion_color(completion_percentage)

    col1, col2, col3, col4 = st.columns(4)
    with col1:
        metric_card("Total Groups / Sites", total_sites, "#0e3d30")  # neutral brand color
    with col2:
        metric_card("Photos Received", received_sites, "#00873e")   # green
    with col3:
        metric_card("Pending Groups", pending_sites, "#d32f2f")     # red
    with col4:
        metric_card("Completion", f"{completion_percentage:.1f}%", completion_clr)

    # Threshold-colored progress bar (same banding as the Completion card):
    # 100% dark green, 80-99% light green, 50-79% yellow, below 50% red.
    fill_pct = max(0, min(100, completion_percentage))
    st.markdown(
        f"""
        <div class="ekta-progress-track">
            <div class="ekta-progress-fill" style="width: {fill_pct}%; background: {completion_clr};"></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.caption(f"Total image files found: {total_photos}")

    # --------------------------------------------------------
    # 9. SITE / GROUP STATUS TABLE
    # --------------------------------------------------------

    st.markdown('<div class="section-heading">📋 Site / Group Status</div>', unsafe_allow_html=True)

    if not LOGSHEET_DIR.is_dir():
        st.warning(
            "Logsheet folder not found - the Entry Status column can't be filled. "
            "Set the logsheet folder in config.py."
        )

    checking_count = sum(1 for r in rows if r["Entry Status"] == "Checking...")
    if checking_count:
        st.info(
            f"⏳ Reading logsheets in the background - {checking_count} of {len(rows)} "
            "Entry Status values still loading. They fill in automatically."
        )
    elif entry_scan_running():
        st.caption("⏳ Updating Entry Status from recently saved logsheets...")

    if not rows:
        st.warning("No site/group folders found for this date.")
    else:
        filter_col1, filter_col2 = st.columns([2, 1])
        with filter_col1:
            site_pick = ui_kit.dropdown("Site / Group", [r["Site / Group"] for r in rows],
                                        key="photo_site_pick", all_label="All sites")
        with filter_col2:
            status_filter = st.selectbox("Filter Status", ["All", "Received", "Pending"])

        filtered_rows = rows
        if site_pick:
            filtered_rows = [r for r in filtered_rows if r["Site / Group"] == site_pick]

        if status_filter != "All":
            filtered_rows = [r for r in filtered_rows if r["Status"] == status_filter]

        st.write(f"Showing **{len(filtered_rows)}** of **{len(rows)}** groups/sites")

        display_rows = [
            {
                "Site / Group": r["Site / Group"],
                "Expected": r["Expected"],
                "Photo Received": r["Photo Received"],
                "Status": "🟢 Received" if r["Status"] == "Received" else "🔴 Pending",
                "Photo Count": r["Photo Count"],
                "Last Received": r["Last Received"],
                "Entry Status": entry_status_label(r["Entry Status"]),
            }
            for r in filtered_rows
        ]

        st.dataframe(
            display_rows,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Site / Group": st.column_config.TextColumn("Site / Group", help="Name of the monitored site"),
                "Status": st.column_config.TextColumn("Status", help="🟢 Received a photo today  ·  🔴 Still pending"),
                "Photo Count": st.column_config.NumberColumn("Photo Count", format="%d 📷"),
                "Entry Status": st.column_config.TextColumn(
                    "Entry Status",
                    help="🟢 Done Entry = photo received AND selected date's row has typed values  ·  "
                         "🟠 Pending Entry = no photo received, or row has only formulas",
                ),
            },
        )

    # --------------------------------------------------------
    # 10. PENDING GROUPS
    # --------------------------------------------------------

    st.divider()
    st.markdown('<div class="section-heading">⚠️ Pending Groups</div>', unsafe_allow_html=True)

    pending_rows = [r for r in rows if r["Status"] == "Pending"]

    if pending_rows:
        st.warning(f"{len(pending_rows)} group/site(s) have not received photos.")
        st.dataframe(
            [
                {
                    "Site / Group": r["Site / Group"],
                    "Status": "🔴 Pending",
                    "Photo Count": r["Photo Count"],
                    "Folder": r["Folder"],
                }
                for r in pending_rows
            ],
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.success("All discovered groups/sites have received photos.")

    # --------------------------------------------------------
    # 11. FOOTER / SYSTEM EXPANDERS
    # --------------------------------------------------------

    with st.expander("📅 Available Date Folders"):
        available_dates = scan_all_dates()
        if available_dates:
            st.write(available_dates)
        else:
            st.write("No date folders found.")

    with st.expander("⚙️ System Information"):
        st.write("Dashboard file:")
        st.code(str(CURRENT_FILE), language="text")
        st.write("WA Folder:")
        st.code(str(WA_FOLDER), language="text")
        st.write("Output folder:")
        st.code(str(OUTPUT_DIR), language="text")
        st.write("Logsheet folder:")
        st.code(str(LOGSHEET_DIR), language="text")

    with st.expander("⏱️ Logsheet check timings"):
        _timings = dict(_entry_store()["timings"])
        if _timings:
            st.write("Seconds the last read of each workbook took (slowest first):")
            st.dataframe(
                [{"Workbook": k, "Seconds": v} for k, v in sorted(_timings.items(), key=lambda kv: -kv[1])],
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.write("No workbook has been read in this session yet (results came from the saved cache).")


# ============================================================
# 7b. TAB 2 - MONTHLY SUMMARY  (NEW, from SQL Server)
# ============================================================

@st.cache_data(ttl=SUMMARY_CACHE_SECONDS, show_spinner="Reading summary from SQL Server ...")
def load_monthly_summary():
    """Reads the whole view once and keeps it in memory for
    SUMMARY_CACHE_SECONDS, so the 30-second auto refresh does not hit SQL
    Server every time. pandas / pyodbc are imported here so that the rest
    of the dashboard still runs if they are not installed."""
    import pandas as pd
    import demo_data

    if demo_data.use_demo():                  # online copy: read CSV, not SQL Server
        return demo_data.read(SUMMARY_VIEW)
    import pyodbc

    conn = pyodbc.connect(SQL_CONN_STR)
    try:
        return pd.read_sql(f"SELECT * FROM {SUMMARY_VIEW} ORDER BY [Month Start], UID", conn)
    finally:
        conn.close()



# ---- PO Register: Diesel Sites summary cards ----------------------------
# PO_Register is usually stored beside Live_A.py or in the EXCEL folder.
PO_REGISTER_CANDIDATES = [
    config.WORKSHEETS_DIR / "PO_Register.xlsx",
    config.WORKSHEETS_DIR / "PO_Register.xlsm",
    config.WORKSHEETS_DIR / "PO Register.xlsx",
    config.WORKSHEETS_DIR / "PO_Register.csv",
    CURRENT_FILE.parent / "PO_Register.xlsx",
    CURRENT_FILE.parent / "PO_Register.xlsm",
    CURRENT_FILE.parent / "PO Register.xlsx",
    CURRENT_FILE.parent / "PO_Register.csv",
    CURRENT_FILE.parent / "EXCEL" / "PO_Register.xlsx",
    CURRENT_FILE.parent / "EXCEL" / "PO_Register.xlsm",
    CURRENT_FILE.parent / "EXCEL" / "PO_Register.csv",
    CURRENT_FILE.parent.parent / "PO_Register.xlsx",
    CURRENT_FILE.parent.parent / "PO_Register.xlsm",
    CURRENT_FILE.parent.parent / "PO Register.xlsx",
    CURRENT_FILE.parent.parent / "PO_Register.csv",
    CURRENT_FILE.parent.parent / "EXCEL" / "PO_Register.xlsx",
    CURRENT_FILE.parent.parent / "EXCEL" / "PO_Register.xlsm",
    CURRENT_FILE.parent.parent / "EXCEL" / "PO_Register.csv",
]


def _normalise_header(value) -> str:
    """Normalise Excel column/sheet names for forgiving matching."""
    return re.sub(r"[^a-z0-9]+", " ", str(value or "").strip().lower()).strip()


@st.cache_data(ttl=SUMMARY_CACHE_SECONDS, show_spinner=False)
def load_diesel_site_kpis():
    """Return unique site count and unique sites assigned to Ekta/others
    from the PO_Register 'Diesel Sites' worksheet."""
    import pandas as pd

    po_path = next((p for p in PO_REGISTER_CANDIDATES if p.is_file()), None)
    if po_path is None:
        # Last-resort search only in the dashboard folder and its parent.
        search_roots = [config.WORKSHEETS_DIR, CURRENT_FILE.parent, CURRENT_FILE.parent.parent]
        for root in search_roots:
            try:
                matches = list(root.glob("PO_Register.*")) + list(root.glob("PO Register.*"))
                po_path = next((p for p in matches if p.suffix.lower() in {".xlsx", ".xlsm", ".csv"}), None)
                if po_path:
                    break
            except OSError:
                continue

    if po_path is None:
        return {"total_sites": None, "ekta_sites": None, "other_sites": None,
                "source": None, "error": "PO_Register file was not found."}

    try:
        if po_path.suffix.lower() == ".csv":
            data = pd.read_csv(po_path)
        else:
            excel = pd.ExcelFile(po_path)
            sheet = next((s for s in excel.sheet_names if _normalise_header(s) == "diesel sites"), None)
            if sheet is None:
                return {"total_sites": None, "ekta_sites": None, "other_sites": None,
                        "source": str(po_path), "error": "The 'Diesel Sites' worksheet was not found."}
            data = pd.read_excel(po_path, sheet_name=sheet)

        if data.empty or len(data.columns) == 0:
            return {"total_sites": 0, "ekta_sites": 0, "other_sites": 0,
                    "source": str(po_path), "error": None}

        # Find the site-name column.
        site_aliases = {"site", "sites", "site name", "location", "location name", "diesel site"}
        site_col = next((c for c in data.columns if _normalise_header(c) in site_aliases), None)
        if site_col is None:
            # Use the first column that contains mostly non-empty text values,
            # excluding columns that look like provider/category columns.
            candidates = [
                c for c in data.columns
                if not any(word in _normalise_header(c) for word in ("ekta", "provider", "issued by", "source", "type", "category"))
            ]
            site_col = candidates[0] if candidates else data.columns[0]

        site_values = data[site_col].astype("string").str.strip()
        valid = site_values.notna() & site_values.ne("") & site_values.str.lower().ne("nan")
        clean = data.loc[valid].copy()
        clean["_site_key"] = clean[site_col].astype(str).str.strip().str.casefold()
        total_sites = int(clean["_site_key"].nunique())

        # Identify a provider/issuer column using header names first.
        provider_aliases = {"provider", "issued by", "diesel issued by", "diesel source",
                            "source", "supplier", "responsibility", "category", "type"}
        provider_col = next(
            (c for c in clean.columns
             if c != site_col and (
                 _normalise_header(c) in provider_aliases
                 or "issued by" in _normalise_header(c)
                 or "provider" in _normalise_header(c)
                 or "source" in _normalise_header(c)
             )),
            None,
        )

        if provider_col is not None:
            provider_text = clean[provider_col].astype("string").fillna("").str.strip().str.casefold()
            ekta_mask = provider_text.str.contains(r"\bekta\b", regex=True, na=False)
        else:
            # Some versions of the worksheet may not have a clearly named
            # provider column; in that case, treat a row as Ekta when any
            # other cell in that row explicitly contains the word "Ekta".
            other_cols = [c for c in clean.columns if c != site_col]
            if other_cols:
                ekta_mask = clean[other_cols].astype("string").fillna("").apply(
                    lambda row: row.str.contains(r"\bekta\b", case=False, regex=True).any(), axis=1
                )
            else:
                ekta_mask = pd.Series(False, index=clean.index)

        ekta_sites = int(clean.loc[ekta_mask, "_site_key"].nunique())
        all_site_keys = set(clean["_site_key"].dropna())
        ekta_site_keys = set(clean.loc[ekta_mask, "_site_key"].dropna())
        other_sites = len(all_site_keys - ekta_site_keys)

        return {"total_sites": total_sites, "ekta_sites": ekta_sites,
                "other_sites": other_sites, "source": str(po_path), "error": None}
    except Exception as exc:
        return {"total_sites": None, "ekta_sites": None, "other_sites": None,
                "source": str(po_path), "error": f"{type(exc).__name__}: {exc}"}


def render_summary_kpi_card(label: str, value: str, accent: str, sub: str = ""):
    """Consistent, compact KPI card for Monthly Summary."""
    st.markdown(
        f"""
        <div class="ekta-metric-card" style="--accent-color:{accent}; min-height:112px;">
            <div class="ekta-metric-label">{label}</div>
            <div class="ekta-metric-value">{value}</div>
            <div style="color:#71827c;font-size:.76rem;margin-top:5px;">{sub}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_monthly_summary():
    import pandas as pd

    st.markdown('<div class="section-heading">Executive Fleet Overview</div>', unsafe_allow_html=True)
    st.caption("Management view · Monthly operating performance across machines and mapped site locations.")

    try:
        df = load_monthly_summary()
    except ImportError as e:
        st.error(f"Missing package: {e}. Run:  pip install pandas pyodbc")
        return
    except Exception as e:
        st.error(f"Could not read {SUMMARY_VIEW}: {type(e).__name__}: {e}")
        st.info("Check that SQL Server is running and that step12_dashboard_view.sql was run in SSMS.")
        return

    if df.empty:
        st.warning("The summary view returned no rows.")
        return

    df = df.copy()
    df["Month Start"] = pd.to_datetime(df["Month Start"])
    df["_label"] = df["Month Start"].dt.strftime("%b-%Y")
    months_sorted = sorted(df["Month Start"].unique())
    label_of = {m: pd.Timestamp(m).strftime("%b-%Y") for m in months_sorted}
    month_labels = [label_of[m] for m in months_sorted]

    # ---- filters: month + machine drop-down + reload button ----
    f1, f2, f3 = st.columns([2, 2, 1])
    with f1:
        picked = st.multiselect("Month", month_labels, default=month_labels, key="sum_months")
    with f2:
        uid_pick = ui_kit.dropdown("Machine (UID)", df["UID"], key="sum_uid_pick", all_label="All machines")
    with f3:
        st.write("")   # lines the button up with the inputs
        if st.button("Reload from SQL", key="sum_reload", **ui_kit.STRETCH):
            load_monthly_summary.clear()
            st.rerun()

    # `base` = UID filter only (needed so "last month" exists for the % change);
    # `view` = UID + month filter (what the map, chart and table show).
    base = df
    if uid_pick:
        base = df[df["UID"].astype(str) == uid_pick]
    view = base[base["_label"].isin(picked)].copy()

    if view.empty:
        st.info("Nothing matches the current filters.")
        return

    def _num(frame, column):
        if column in frame.columns:
            return pd.to_numeric(frame[column], errors="coerce").fillna(0)
        return pd.Series(0.0, index=frame.index)

    def _totals(frame):
        return {
            "machines": frame["UID"].nunique() if "UID" in frame.columns else len(frame),
            "diesel": _num(frame, "Total Diesel Issued").sum(),
        }

    # ---- KPI cards: keep Machine + Diesel Issued, add site/provider counts ----
    picked_months = [m for m in months_sorted if label_of[m] in picked]
    if not picked_months:
        st.info("Select at least one month to display the summary cards and charts.")
        return

    cur_m = picked_months[-1]
    cur = _totals(base[base["Month Start"] == cur_m])

    site_kpis = load_diesel_site_kpis()
    k1, k2, k3, k4, k5 = st.columns(5)
    # Requested order: Sites → Machines → Diesel Issued → By Ekta → By Others.
    with k1:
        value = f"{site_kpis['total_sites']:,}" if site_kpis["total_sites"] is not None else "—"
        render_summary_kpi_card("📍 Total Sites", value, "#2563eb",
                                "Unique sites · PO Register / Diesel Sites")
    with k2:
        render_summary_kpi_card("🚜 Machines", f"{cur['machines']:,}", "#0e3d30",
                                f"Reporting in {label_of[cur_m]}")
    with k3:
        render_summary_kpi_card("⛽ Diesel Issued (L)", f"{cur['diesel']:,.1f}", "#087f8c",
                                f"Reporting in {label_of[cur_m]}")
    with k4:
        value = f"{site_kpis['ekta_sites']:,}" if site_kpis["ekta_sites"] is not None else "—"
        render_summary_kpi_card("⛽ Diesel Issued by Ekta", value, "#059669",
                                "Unique sites marked Ekta")
    with k5:
        value = f"{site_kpis['other_sites']:,}" if site_kpis["other_sites"] is not None else "—"
        render_summary_kpi_card("⛽ Diesel Issued Others", value, "#d97706",
                                "Unique sites not marked Ekta")

    if site_kpis["error"]:
        st.caption(f"PO Register note: {site_kpis['error']}")
    elif site_kpis["source"]:
        st.caption(f"Site KPIs sourced from PO Register: {Path(site_kpis['source']).name} · Diesel Sites worksheet.")
    st.caption(f"Monthly operating cards show **{label_of[cur_m]}**. Machine and Diesel Issued follow the selected machine and month filters; site/provider counts are based on the PO Register Diesel Sites worksheet.")

    # ---- map (left) + Top 5 machines (right) ----
    map_col, top_col = st.columns([1.8, 1])

    with map_col:
        st.markdown('<div class="section-heading">Fleet Locations</div>', unsafe_allow_html=True)
        map_df = view.copy()
        map_df["_prefix"] = map_df["UID"].astype(str).str.split("-").str[0].str.strip()
        map_df["_hit"] = map_df["_prefix"].map(ui_kit.coords_for_site)
        unmapped_names = sorted(map_df.loc[map_df["_hit"].isna(), "_prefix"].unique())
        map_df = map_df[map_df["_hit"].notna()].copy()
        if map_df.empty:
            st.info("No selected machine UIDs matched the site-coordinate list (SITE_COORDS in ui_kit.py).")
        else:
            map_df["Mapped Site"] = map_df["_hit"].map(lambda h: h[0])
            map_df["Latitude"] = map_df["_hit"].map(lambda h: h[1])
            map_df["Longitude"] = map_df["_hit"].map(lambda h: h[2])
            map_df["_hmr"] = _num(map_df, "Total HMR")
            map_df["_dsl"] = _num(map_df, "Total Diesel Issued")
            site_map = map_df.groupby(["Mapped Site", "Latitude", "Longitude"], as_index=False).agg(
                machines=("UID", "nunique"), hmr=("_hmr", "sum"), diesel=("_dsl", "sum"))
            # machines of each site (for the site view that opens when a dot is clicked)
            unit_df = (map_df.groupby(["Mapped Site", "UID"], as_index=False)
                       .agg(hmr=("_hmr", "sum"), diesel=("_dsl", "sum")).sort_values(["Mapped Site", "UID"]))
            months_by_uid = ui_kit.machine_months(df, n=3)    # last 3 months of every machine, for the machine page
            units_by_site = {}
            for _, u in unit_df.iterrows():
                kind, icon, color = ui_kit.machine_kind(u["UID"])
                units_by_site.setdefault(u["Mapped Site"], []).append({
                    "uid": str(u["UID"]), "short": ui_kit.machine_short_name(u["UID"]),
                    "kind": kind, "icon": icon, "color": color,
                    "hmr": float(u["hmr"]), "diesel": float(u["diesel"]),
                    "months": months_by_uid.get(str(u["UID"]), []),
                })
            points = [
                {
                    "Site": r["Mapped Site"], "Latitude": r["Latitude"], "Longitude": r["Longitude"],
                    "units": units_by_site.get(r["Mapped Site"], []),
                    "hover": (f"<b>{r['Mapped Site']}</b><br>Machines: {int(r['machines'])}"
                              f"<br>HMR: {r['hmr']:,.0f}<br>Diesel: {r['diesel']:,.0f} L"),
                }
                for _, r in site_map.iterrows()
            ]
            try:
                with st.container(border=True):
                    ui_kit.render_fleet_map(points, height=520)
                st.caption(f"{len(site_map)} city location(s) · hover a pin for machines, HMR and diesel; click a pin to open the site, then click a machine for its 3-month KPIs. Pins that sit close together are spread slightly - a small dot and thin line mark the true location.")
                if unmapped_names:
                    with st.expander(f"📍 {len(unmapped_names)} site name(s) not on the map yet"):
                        st.write(", ".join(unmapped_names))
                        st.caption("Add each to SITE_COORDS in ui_kit.py (or tell Claude the state / city).")
            except ImportError:
                st.info("Install Plotly to display the map: pip install plotly")

    with top_col:
        st.markdown('<div class="section-heading">Top 5 Machines · Diesel Issued</div>', unsafe_allow_html=True)
        agg = (
            view.assign(_hmr=_num(view, "Total HMR"), _dsl=_num(view, "Total Diesel Issued"))
            .groupby("UID", as_index=False)[["_hmr", "_dsl"]].sum()
            .nlargest(5, "_dsl")
            .rename(columns={"_hmr": "HMR", "_dsl": "Diesel (L)"})
        )
        with st.container(border=True):
            if agg.empty or agg["Diesel (L)"].max() <= 0:
                st.caption("No diesel data for the selected months.")
            else:
                st.dataframe(
                    agg, hide_index=True, **ui_kit.STRETCH,
                    column_config={
                        "UID": st.column_config.TextColumn("Machine"),
                        "HMR": st.column_config.NumberColumn("HMR", format="%.1f"),
                        "Diesel (L)": st.column_config.ProgressColumn(
                            "Diesel (L)", min_value=0, max_value=float(agg["Diesel (L)"].max()), format="%.0f"),
                    },
                )

        st.markdown('<div class="section-heading">Top 5 Sites · Operating HMR</div>', unsafe_allow_html=True)
        site_hmr = (
            view.assign(Site=view["UID"].astype(str).str.split("-").str[0].str.strip(), _hmr=_num(view, "Total HMR"))
            .groupby("Site", as_index=False)["_hmr"].sum()
            .nlargest(5, "_hmr").rename(columns={"_hmr": "HMR"})
        )
        with st.container(border=True):
            if site_hmr.empty or site_hmr["HMR"].max() <= 0:
                st.caption("No HMR data for the selected months.")
            else:
                st.dataframe(
                    site_hmr, hide_index=True, **ui_kit.STRETCH,
                    column_config={
                        "HMR": st.column_config.ProgressColumn(
                            "HMR", min_value=0, max_value=float(site_hmr["HMR"].max()), format="%.0f"),
                    },
                )



# ============================================================
# MANAGEMENT DASHBOARD SECTIONS
# ============================================================

try:
    import analysis_tabs
except ImportError:
    analysis_tabs = None

try:
    import billing_ses_tabs
except ImportError:
    billing_ses_tabs = None

try:
    import asset_dashboard_management as asset_dashboard
except ImportError:
    asset_dashboard = None


ui_kit.inject_css()

# UI-only presentation layer. Does not alter data, calculations, SQL, or callbacks.
st.markdown(
    """
    <style>
    :root {
        --ekta-navy: #17324d;
        --ekta-blue: #286da8;
        --ekta-teal: #168477;
        --ekta-ink: #243447;
        --ekta-muted: #6b7c8f;
        --ekta-line: #e2e8ef;
        --ekta-canvas: #f4f7fb;
    }

    .stApp { background: var(--ekta-canvas); }
    .block-container {
        max-width: 1720px !important;
        padding-top: 1.8rem !important;
        padding-bottom: 2.4rem !important;
    }

    .page-title {
        color: var(--ekta-navy) !important;
        font-size: 1.85rem !important;
        font-weight: 800 !important;
        letter-spacing: -0.55px !important;
        margin: 0 0 3px 0 !important;
    }
    .page-sub {
        color: var(--ekta-muted) !important;
        font-size: .91rem !important;
        margin-bottom: 1.15rem !important;
    }

    [data-testid="stTabs"] [data-baseweb="tab-list"] {
        gap: 7px;
        border-bottom: 1px solid var(--ekta-line);
        padding: 0 2px;
    }
    [data-testid="stTabs"] button[role="tab"] {
        background: #fff;
        border: 1px solid var(--ekta-line);
        border-bottom: 0;
        border-radius: 9px 9px 0 0;
        padding: 11px 17px;
        min-height: 45px;
        color: #526579;
        font-size: .91rem;
        font-weight: 650;
        transition: background .15s ease, color .15s ease;
    }
    [data-testid="stTabs"] button[role="tab"]:hover {
        background: #edf4fa;
        color: var(--ekta-navy);
    }
    [data-testid="stTabs"] button[aria-selected="true"] {
        background: #eaf2f9;
        color: var(--ekta-navy);
        border-bottom: 3px solid var(--ekta-blue);
        font-weight: 750;
    }

    .section-heading {
        color: var(--ekta-navy) !important;
        font-size: 1.02rem !important;
        font-weight: 750 !important;
        letter-spacing: -.15px !important;
        margin: 1.25rem 0 .65rem !important;
        padding-bottom: .48rem;
        border-bottom: 1px solid var(--ekta-line);
    }

    [data-testid="stMetric"],
    [data-testid="stDataFrame"],
    [data-testid="stTable"],
    [data-testid="stPlotlyChart"],
    [data-testid="stVegaLiteChart"] {
        border-radius: 11px !important;
    }
    [data-testid="stMetric"] {
        background: #fff;
        border: 1px solid var(--ekta-line);
        padding: 15px 17px;
        box-shadow: 0 2px 8px rgba(25, 48, 75, .035);
    }
    [data-testid="stMetricLabel"] {
        color: var(--ekta-muted) !important;
        font-size: .78rem !important;
        font-weight: 650 !important;
    }
    [data-testid="stMetricValue"] {
        color: var(--ekta-navy) !important;
        font-weight: 780 !important;
    }
    [data-testid="stDataFrame"] {
        border: 1px solid var(--ekta-line);
        background: #fff;
        overflow: hidden;
    }

    div[data-testid="stVerticalBlockBorderWrapper"] {
        border-color: var(--ekta-line) !important;
        border-radius: 12px !important;
        background: #fff;
    }
    div[data-testid="stAlert"] { border-radius: 10px; }
    [data-testid="stExpander"] {
        border: 1px solid var(--ekta-line);
        border-radius: 10px;
        background: #fff;
    }

    .stButton > button,
    [data-testid="stDownloadButton"] button {
        border-radius: 8px !important;
        font-weight: 650 !important;
        min-height: 2.45rem;
    }
    [data-baseweb="select"] > div,
    [data-baseweb="input"] > div,
    [data-testid="stDateInput"] input {
        border-radius: 8px !important;
    }

    @media (max-width: 900px) {
        .block-container {
            padding-left: 1rem !important;
            padding-right: 1rem !important;
        }
        .page-title { font-size: 1.45rem !important; }
        [data-testid="stTabs"] [data-baseweb="tab-list"] {
            gap: 4px;
            flex-wrap: wrap;
        }
        [data-testid="stTabs"] button[role="tab"] {
            padding: 8px 11px;
            font-size: .82rem;
        }
    }

    @media (max-width: 640px) {
        .block-container {
            padding-left: .6rem !important;
            padding-right: .6rem !important;
        }
        .page-title { font-size: 1.2rem !important; }
        .page-sub { font-size: .8rem !important; }
        /* tabs stay on one line and can be swiped */
        [data-testid="stTabs"] [data-baseweb="tab-list"] {
            flex-wrap: nowrap !important;
            overflow-x: auto !important;
        }
        [data-testid="stTabs"] button[role="tab"] { flex: 0 0 auto; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)
st.markdown('<div class="page-title">Ekta | Management Control Centre</div>', unsafe_allow_html=True)
st.markdown('<div class="page-sub">Management reporting · Fleet operations · Live monitoring</div>', unsafe_allow_html=True)

summary_tab, analysis_tab, ses_tab, asset_tab = st.tabs(
    ["Executive Overview", "Performance Analytics", "Service Sheet Tracker", "Fleet & Asset Register"]
)

with summary_tab:
    render_monthly_summary()

with analysis_tab:
    if analysis_tabs is None:
        st.error("analysis_tabs.py was not found next to this dashboard file.")
    else:
        analysis_tabs.render_analysis_tabs(SQL_CONN_STR)

with ses_tab:
    if billing_ses_tabs is None:
        st.error("billing_ses_tabs.py was not found next to this dashboard file.")
    else:
        billing_ses_tabs.render_ses_status(SQL_CONN_STR)

with asset_tab:
    if asset_dashboard is None:
        st.error("asset_dashboard_management.py was not found next to this dashboard file.")
    else:
        asset_dashboard.render_asset_dashboard(SQL_CONN_STR)